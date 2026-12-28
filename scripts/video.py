"""Copy MP4 bytes from HTML, then pair each PowerPoint video with its own playback controls."""
import base64
import hashlib
from pathlib import Path
from urllib.parse import unquote_to_bytes, urlsplit
from urllib.request import url2pathname

from pptx.media import Video
from pptx.oxml.shapes.picture import CT_Picture

P = '{http://schemas.openxmlformats.org/presentationml/2006/main}'
A = '{http://schemas.openxmlformats.org/drawingml/2006/main}'
R = '{http://schemas.openxmlformats.org/officeDocument/2006/relationships}'
P14 = '{http://schemas.microsoft.com/office/powerpoint/2010/main}'


def is_mp4(data):
    """Reject partial downloads, audio-only files, other containers and HTML error pages."""
    boxes = set()
    offset = 0
    while offset + 8 <= len(data):
        size = int.from_bytes(data[offset:offset + 4], 'big')
        kind = data[offset + 4:offset + 8]
        header = 8
        if size == 1:
            size = int.from_bytes(data[offset + 8:offset + 16], 'big')
            header = 16
        elif size == 0:
            size = len(data) - offset
        if size < header or offset + size > len(data):
            return False
        if kind == b'ftyp' and data[offset + header:offset + header + 4] == b'qt  ':
            return False
        if kind == b'moov' and data.find(b'vide', offset, offset + size) < 0:
            return False
        boxes.add(kind)
        offset += size
    return offset == len(data) and {b'ftyp', b'moov', b'mdat'} <= boxes


async def read_source(page, url):
    scheme = urlsplit(url).scheme
    if scheme == 'file':
        parts = urlsplit(url)
        if urlsplit(page.url).scheme != 'file' or parts.netloc not in ('', 'localhost'):
            raise ValueError('inaccessible file')
        return Path(url2pathname(parts.path)).read_bytes()
    if scheme == 'data':
        header, payload = url.split(',', 1)
        data = unquote_to_bytes(payload)
        return base64.b64decode(data) if ';base64' in header.lower() else data
    if scheme == 'blob':
        # Only ordinary blobs can be read this way. MediaSource streams fall back to a frame.
        encoded = await page.evaluate("""async url => {
            const response = await fetch(url, {signal: AbortSignal.timeout(15000)});
            if (!response.ok) throw Error('unavailable blob');
            const blob = await response.blob();
            return new Promise((resolve, reject) => {
                const reader = new FileReader();
                reader.onload = () => resolve(reader.result.split(',')[1]);
                reader.onerror = reject;
                reader.readAsDataURL(blob);
            });
        }""", url)
        return base64.b64decode(encoded)
    if scheme in ('http', 'https'):
        response = await page.context.request.get(url, timeout=60000)
        try:
            if response.status != 200:
                raise ValueError('incomplete or inaccessible video')
            return await response.body()
        finally:
            await response.dispose()
    raise ValueError('unsupported source')


async def capture(page, item, folder, cache):
    """Keep source URLs, including signed query strings, out of the capture files."""
    from playwright.async_api import Error as BrowserError

    source = item.pop('src').split('#', 1)[0]
    if source not in cache:
        try:
            data = await read_source(page, source)
        except (BrowserError, OSError, ValueError):
            data = b''
        if not is_mp4(data):
            cache[source] = None
        else:
            digest = hashlib.sha256(data).hexdigest()
            path = folder / f'{digest}.mp4'
            if not path.exists():
                path.write_bytes(data)
            cache[source] = digest
    digest = cache[source]
    if digest:
        item['video']['sha256'] = digest
    else:
        item.pop('video')
        item.update(k='raster', how='tree', why='unavailable or unsupported MP4, captured a still frame')
    return bool(digest)


def add_movie(slide, shape_id, item, folder, bounds):
    settings = item['video']
    digest = settings['sha256']
    path = folder / f'{digest}.mp4'
    movie = Video.from_path_or_file_like(str(path), 'video/mp4')
    if hashlib.sha256(movie.blob).hexdigest() != digest:
        raise ValueError(f'MP4 changed after capture: {path.name}. Run capture again.')
    media_id, video_id = slide.part.get_or_add_video_media_part(movie)
    _, poster_id = slide.part.get_or_add_image_part(str(folder / item['file']))
    pic = CT_Picture.new_video_pic(shape_id, f'Video {shape_id}', video_id, media_id, poster_id, *bounds)
    if item.get('alt'):
        pic.find(P + 'nvPicPr/' + P + 'cNvPr').set('descr', item['alt'])
    slide.shapes._spTree.append(pic)


def command(shape_id, name, duration, node_id):
    return (f'<p:cmd type="call" cmd="{name}"><p:cBhvr>'
            f'<p:cTn id="{node_id}" dur="{duration}" fill="hold"/>'
            f'<p:tgtEl><p:spTgt spid="{shape_id}"/></p:tgtEl></p:cBhvr></p:cmd>')


def player_xml(shape_id, settings, next_id):
    """PowerPoint uses a media clock and a separate shape-only click sequence."""
    target = f'<p:tgtEl><p:spTgt spid="{shape_id}"/></p:tgtEl>'
    repeat = ' repeatCount="indefinite"' if settings['loop'] else ''
    mute = ' mute="1"' if settings['muted'] else ''
    clock = (
        f'<p:video><p:cMediaNode vol="{settings["volume"]}"{mute}>'
        f'<p:cTn id="{next_id()}"{repeat} fill="hold" display="0">'
        '<p:stCondLst><p:cond delay="indefinite"/></p:stCondLst>'
        f'</p:cTn>{target}</p:cMediaNode></p:video>'
    )
    click = f'<p:cond evt="onClick" delay="0">{target}</p:cond>'
    start = '<p:stCondLst><p:cond delay="0"/></p:stCondLst>'
    sequence = (
        '<p:seq concurrent="1" nextAc="seek">'
        f'<p:cTn id="{next_id()}" restart="whenNotActive" fill="hold" '
        'evtFilter="cancelBubble" nodeType="interactiveSeq">'
        f'<p:stCondLst>{click}</p:stCondLst>'
        '<p:endSync evt="end" delay="0"><p:rtn val="all"/></p:endSync>'
        f'<p:childTnLst><p:par><p:cTn id="{next_id()}" fill="hold">{start}'
        f'<p:childTnLst><p:par><p:cTn id="{next_id()}" fill="hold">{start}'
        f'<p:childTnLst><p:par><p:cTn id="{next_id()}" presetID="2" '
        f'presetClass="mediacall" presetSubtype="0" fill="hold" nodeType="clickEffect">{start}'
        f'<p:childTnLst>{command(shape_id, "togglePause", 1, next_id())}</p:childTnLst>'
        '</p:cTn></p:par></p:childTnLst></p:cTn></p:par></p:childTnLst>'
        f'</p:cTn></p:par></p:childTnLst></p:cTn><p:nextCondLst>{click}</p:nextCondLst></p:seq>'
    )
    return clock + sequence


def inspect_player(slide, shape_id):
    """Read the saved slide, including both media relationships and the shape click target."""
    root = slide._element
    sid = str(shape_id)
    pic = next((x for x in root.iter(P + 'pic')
                if x.find(f'.//{P}cNvPr[@id="{sid}"]') is not None), None)
    if pic is None:
        return {}
    def part(tag, attribute, kind):
        node = pic.find('.//' + tag)
        rel = slide.part.rels.get(node.get(R + attribute)) if node is not None else None
        if rel and not rel.is_external and rel.reltype.endswith('/' + kind):
            return rel.target_part

    media = part(P14 + 'media', 'embed', 'media')
    video_file = part(A + 'videoFile', 'link', 'video')
    linked = media is not None and media is video_file and media.content_type == 'video/mp4'
    def targets(node):
        return node.find(f'.//{P}spTgt[@spid="{sid}"]') is not None

    def has_call(node, cmd):
        return any(c.get('cmd') == cmd and targets(c) for c in node.iter(P + 'cmd'))

    clock = next((c for c in root.iter(P + 'cMediaNode') if targets(c)), None)
    automatic = any(has_call(seq, 'playFrom(0.0)') for seq in
                    root.findall(f'.//{P}cTn[@nodeType="mainSeq"]'))
    click = any(has_call(seq, 'togglePause') and
                any(targets(c) for c in seq.findall(f'{P}stCondLst/{P}cond[@evt="onClick"]'))
                for seq in root.findall(f'.//{P}cTn[@nodeType="interactiveSeq"]'))
    volume = clock.get('vol', '') if clock is not None else ''
    return dict(
        sha256=hashlib.sha256(media.blob).hexdigest() if linked else None,
        poster=part(A + 'blip', 'embed', 'image') is not None,
        autoplay=automatic,
        click=click and pic.find(f'.//{A}hlinkClick[@action="ppaction://media"]') is not None,
        loop=clock is not None and clock.find(f'{P}cTn[@repeatCount="indefinite"]') is not None,
        muted=clock is not None and clock.get('mute') in ('1', 'true'),
        volume=int(volume) if volume.isdecimal() else None,
    )
