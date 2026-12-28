"""Colours and fonts of a company presentation, read from its slide master. Nothing else is taken from that file."""
import colorsys, hashlib, posixpath, re, zipfile
from lxml import etree
A = '{http://schemas.openxmlformats.org/drawingml/2006/main}'; P = '{http://schemas.openxmlformats.org/presentationml/2006/main}'; R = '{http://schemas.openxmlformats.org/officeDocument/2006/relationships}'
SLOTS = ['dk1', 'lt1', 'dk2', 'lt2', 'accent1', 'accent2', 'accent3', 'accent4', 'accent5', 'accent6', 'hlink', 'folHlink']
class TemplateError(Exception): pass
def _rels(z, part):
    d, f = posixpath.split(part); n = f'{d}/_rels/{f}.rels'
    if n not in z.namelist(): return {}
    return {r.get('Id'): (r.get('Type').rsplit('/', 1)[1], r.get('Target') if r.get('TargetMode') == 'External' else posixpath.normpath(posixpath.join(d, r.get('Target'))) if not r.get('Target').startswith('/') else r.get('Target')[1:]) for r in etree.fromstring(z.read(n), PARSER)}
PARSER = etree.XMLParser(resolve_entities=False, no_network=True)
def _colour(el):
    for c in el:
        if c.tag == A + 'srgbClr': return c.get('val').upper()
        if c.tag == A + 'sysClr': return (c.get('lastClr') or {'windowText': '000000', 'window': 'FFFFFF'}.get(c.get('val'), '000000')).upper()
def read(path, master=None):
    """-> dict(sha256, masters=[...], chosen, reason, colors={slot: hex}, clrMap, major, minor, name). The file is only opened for reading."""
    try: raw = open(path, 'rb').read()
    except OSError as x: raise TemplateError(f'cannot read the template {path}: {x.strerror}')
    if raw[:4] == b'\xd0\xcf\x11\xe0': raise TemplateError(f'{path} is an old .ppt file or protected with a password or a sensitivity label that encrypts it. Save an unprotected .pptx copy and use that')
    try: z = zipfile.ZipFile(path); pres = etree.fromstring(z.read('ppt/presentation.xml'), PARSER)
    except (zipfile.BadZipFile, KeyError, etree.XMLSyntaxError) as x: raise TemplateError(f'{path} is not a readable PowerPoint file ({type(x).__name__}). Open it in PowerPoint and save it again as .pptx')
    pr = _rels(z, 'ppt/presentation.xml'); names = set(z.namelist()); M = []
    for k, m in enumerate(pres.iter(P + 'sldMasterId'), 1):
        part = pr.get(m.get(R + 'id'), ('', ''))[1]
        if part not in names: continue
        rel = _rels(z, part); th = next((t for y, t in rel.values() if y == 'theme'), None)
        if th not in names: continue
        x = etree.fromstring(z.read(part), PARSER); t = etree.fromstring(z.read(th), PARSER); cs = t.find(f'.//{A}clrScheme'); fs = t.find(f'.//{A}fontScheme'); col = {c.tag.rsplit('}', 1)[1]: _colour(c) for c in cs} if cs is not None else {}
        if any(not col.get(s) for s in SLOTS[:10]): continue
        face = lambda w, s: (lambda q: (q.get('typeface') or '').strip() if q is not None else '')(fs.find(f'{A}{w}Font/{A}{s}')) if fs is not None else ''
        cm = x.find(P + 'clrMap'); lay = {t for y, t in rel.values() if y == 'slideLayout'}
        M.append(dict(index=k, part=part, theme=th, name=t.get('name') or f'Master {k}', colors=col, clrMap=dict(cm.attrib) if cm is not None else {}, major=face('major', 'latin'), minor=face('minor', 'latin'), layouts=lay, slides=0))
    if not M: raise TemplateError(f'{path} has no slide master with a complete theme')
    for s in pres.iter(P + 'sldId'):
        part = pr.get(s.get(R + 'id'), ('', ''))[1]; lay = next((t for y, t in _rels(z, part).values() if y == 'slideLayout'), None)
        for m in M: m['slides'] += lay in m['layouts']
    if master:
        c = next((m for m in M if str(m['index']) == str(master) or m['name'].lower() == str(master).lower()), None); why = 'chosen with --template-master'
        if not c: raise TemplateError(f'no master "{master}" in the template. It has: ' + ', '.join(f'{m["index"]} = {m["name"]}' for m in M))
    else:
        c = max(M, key=lambda m: (m['slides'], -m['index'])); why = 'the only master' if len(M) == 1 else f'most slides of the template use it ({c["slides"]})' if c['slides'] else 'the first master (the template has no slides that show which one is in use)'
    return dict(file=str(path), sha256=hashlib.sha256(raw).hexdigest(), masters=[dict(index=m['index'], name=m['name'], slides=m['slides']) for m in M], chosen=c['index'], name=c['name'], reason=why, colors=c['colors'], clrMap=c['clrMap'], major=c['major'], minor=c['minor'])
rgb = lambda h: tuple(int(h[i:i + 2], 16) / 255 for i in (0, 2, 4)); hls = lambda h: colorsys.rgb_to_hls(*rgb(h))
lum = lambda h: sum(k * v for k, v in zip((.299, .587, .114), rgb(h))) * 255
def contrast(a, b):
    f = lambda h: sum(k * (v / 12.92 if v <= .03928 else ((v + .055) / 1.055) ** 2.4) for k, v in zip((.2126, .7152, .0722), rgb(h))); x, y = sorted((f(a), f(b))); return (y + .05) / (x + .05)
def chroma(h): r = rgb(h); return max(r) - min(r)
def signal(h):
    """red, amber or green strong enough to be read as a signal"""
    H, L, S = hls(h); d = H * 360
    if chroma(h) < .32 or not .12 < L < .8: return None
    return 'red' if d >= 342 or d < 17 else 'amber' if 33 <= d < 62 else 'green' if 80 <= d < 172 else None
NAMED = re.compile(r'(?<![a-z])(lamp|light|traffic|status|state|signal|ampul|lamba|trafik|durum|led|ok|ko|good|bad|pass|fail(?:ed)?|success|error|danger|warn(?:ing)?|alert|positive|negative|gain|loss|up|down|red|green|yellow|amber|kirmizi|kırmızı|yesil|yeşil|sari|sarı|rag)(?![a-z])', re.I); BRAND = re.compile(r'(?<![a-z])(logo|brand|marka|wordmark|emblem)(?![a-z])', re.I)
def mapping(use, tpl, force={}, ink=None):
    """use: {hex: weight} of the unprotected objects, in deck colours. -> ({hex: (scheme colour, lumMod, lumOff, resulting hex)}, {hex: reason it stays})"""
    cm = tpl['clrMap']; T = {s: tpl['colors'][cm.get(s, dict(tx1='dk1', bg1='lt1', tx2='dk2', bg2='lt2').get(s, s))] for s in ('tx1', 'bg1', 'tx2', 'bg2', *(f'accent{i}' for i in range(1, 7)))}
    dark, light = sorted(('tx1', 'bg1'), key=lambda s: lum(T[s])); dark2, light2 = sorted(('tx2', 'bg2'), key=lambda s: lum(T[s])); out, keep = {}, {}; order = sorted(use, key=lambda h: -use[h]); sig = {h: signal(h) for h in order}; kinds = {v for v in sig.values() if v}
    for h, s in force.items():
        if s in ('keep', 'none'): keep[h] = 'kept with --theme-map'
        elif s in T: out[h] = (s, 100000, 0, T[s])
    todo = [h for h in order if h not in out and h not in keep]
    for h in list(todo):
        if sig[h] and {'red', 'green'} <= kinds: keep[h] = f'{sig[h]} next to {" and ".join(sorted(kinds - {sig[h]}))}: reads as a status or data colour'; todo.remove(h)
    D = [h for h in todo if lum(h) < 75 and hls(h)[1] < .33 and chroma(h) < .42]; Lt = [h for h in todo if lum(h) > 225 and chroma(h) < .14]
    ink = ink or use; tw = {h: ink.get(h, 0) for h in D}; D.sort(key=lambda h: -tw[h])  # the main text colour becomes the text colour of the theme, a dark panel the second dark
    for l, a, b in ((D, dark, dark2), (Lt, light, light2)):
        for k, h in enumerate(l[:2]):
            s = a if k == 0 else b
            if k and abs(lum(T[s]) - lum(h)) > 70: keep[h] = 'no second dark or light of similar brightness in the template'
            else: out[h] = (s, 100000, 0, T[s])
        for h in l[2:]:
            if h == T[a]: out[h] = (a, 100000, 0, h)
            else: keep[h] = 'a third dark or light tone'
    ac = []
    for h in [h for h in todo if h not in out and h not in keep]:
        if chroma(h) < .12: keep[h] = 'a neutral grey, it goes with any theme'; continue
        base = next((b for b, s in ac if min(abs(hls(b)[0] - hls(h)[0]), 1 - abs(hls(b)[0] - hls(h)[0])) * 360 < 14), None)
        if base:  # a tint or shade of an accent that is already mapped keeps its brightness
            s = out[base][0]; la, lt = hls(T[s])[1], hls(h)[1]; H_, _, S_ = hls(T[s])
            if abs(la - lt) < .04: m, o = 1, 0
            elif lt > la: m = (1 - lt) / max(.01, 1 - la); o = 1 - m
            else: m, o = lt / max(.01, la), 0
            res = colorsys.hls_to_rgb(H_, max(0, min(1, la * m + o)), S_); out[h] = (s, int(m * 100000), int(o * 100000), '%02X%02X%02X' % tuple(round(v * 255) for v in res)); continue
        if len(ac) < 6: s = f'accent{len(ac) + 1}'; ac.append((h, s)); out[h] = (s, 100000, 0, T[s])
        else: keep[h] = 'more than six accent colours in the deck'
    return out, keep
