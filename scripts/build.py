#!/usr/bin/env python3
"""deck.json -> native, animated .pptx      build.py work -o deck.pptx [--fonts DIR ...] [--no-embed] [--no-scene]
          [--template company.pptx [--theme-mode colors|fonts|both] [--template-master N|name] [--theme-map HEX=accent1|keep]]
Writes work/build.json as well: which source object became which PowerPoint object, for report.py."""
import argparse, hashlib, json, math, os, pathlib, re, sys
from collections import Counter
from xml.sax.saxutils import escape as _e
from lxml import etree
from PIL import Image
from pptx import Presentation
import video
from pptx.util import Emu
from pptx.opc.package import Part
from pptx.opc.packuri import PackURI
from fontTools.svgLib.path import SVGPath
from fontTools.pens.recordingPen import RecordingPen
sys.path.insert(0, str(pathlib.Path(__file__).parent)); import motion as mo, fonts as ft, theme as th
for _f in (sys.stdout, sys.stderr):  # a legacy console code page must not stop the run
    try: _f.reconfigure(encoding='utf-8', errors='replace')
    except Exception: pass
ap = argparse.ArgumentParser(); ap.add_argument('work'); ap.add_argument('-o', '--out', default='deck.pptx'); ap.add_argument('--fonts', action='append', default=[]); ap.add_argument('--font-map', action='append', default=[], help='"CSS name=Real name"'); ap.add_argument('--licensed', action='append', default=[], help='family you are allowed to embed'); ap.add_argument('--no-embed', action='store_true'); ap.add_argument('--no-scene', action='store_true'); ap.add_argument('--fade', type=int, default=250)
ap.add_argument('--template', help='company .pptx/.potx: its theme colours and heading/body fonts are used, nothing else is copied'); ap.add_argument('--theme-mode', choices=('colors', 'fonts', 'both'), help='what to take from --template (default both)'); ap.add_argument('--template-master', help='number or name of the slide master, if the template has several'); ap.add_argument('--theme-map', action='append', default=[], help='"HEX=accent1" or "HEX=keep": decide the mapping of one deck colour yourself')
ap.add_argument('--min-line', type=float, default=.5, help='thinnest line in pt that is written; thinner ones are raised to it (default 0.5)'); A = ap.parse_args()
if A.theme_mode and not A.template: ap.error('--theme-mode needs --template company.pptx')
try: TPL = th.read(A.template, A.template_master) if A.template else None
except th.TemplateError as x: sys.exit(f'ERROR: {x}')
MODE = (A.theme_mode or 'both') if TPL else None; TC = MODE in ('colors', 'both'); TF = MODE in ('fonts', 'both')
WK = pathlib.Path(A.work); J = json.load(open(WK / 'deck.json', encoding='utf-8')); W, H = J['w'], J['h']; PAR = J['parents']; IMG = WK / 'img'
E = 12192000 / W; e = lambda v: int(round(v * E)); PT = 12192000 / 12700 / W; mo.SW = W; THIN = A.min_line / PT  # px -> EMU, px -> pt; thinnest line in px
TR, V = A.fade, 150  # slide fade; hidden set-up time before scene objects start to move
NS = 'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"'
a_ = '{http://schemas.openxmlformats.org/drawingml/2006/main}'; p_ = '{http://schemas.openxmlformats.org/presentationml/2006/main}'
X = lambda s: etree.fromstring(re.sub(r'^<([\w:]+)', lambda m: f'<{m[1]} {NS}', s.strip(), count=1)); esc = lambda s: _e(re.sub(r'[\x00-\x08\x0b\x0c\x0e-\x1f]', '', s or ''), {'"': '&quot;'}); Q = '"'
# ---------- fonts of the company template: headings and body text separately. A family the user mapped, code and icon fonts stay
MAPPED = {x.split('=', 1)[0].strip().lower() for x in A.font_map}; HB = min(W, H) * .055; KEPTF = {}
if TF:
    for d in J['slides']:
        for i in d['items']:
            for z in [*i.get('runs', []), *[z for w in i.get('rows', []) for c in w['cells'] for z in c['runs']]]:
                if not z.get('t'): continue
                f = z['fam'].split(',')[0].strip(' "\''); role = 'major' if i.get('tag') in ('H1', 'H2', 'H3') or z['fs'] > HB else 'minor'
                why = 'mapped with --font-map' if f.lower() in MAPPED else 'fixed-width text' if i.get('code') or re.search(r'mono|courier|consol|menlo', z['fam'], re.I) else 'icon font' if any(0xE000 <= ord(c) <= 0xF8FF for c in z['t']) else f'the template names no {role} font' if not TPL[role] else ''
                if why: KEPTF[f] = why
                else: z['theme'] = role
# ---------- theme colours: the deck's own most used colours
def paints(i):
    """every (dict, key) of one item that holds a colour"""
    for z in ('c', 'fill', 'st', 'bc'):
        if isinstance(i.get(z), dict) and i[z].get('h'): yield i[z], 'h'
    for g in (i.get('g') or {}).get('st', []): yield g, 'h'
    for z in i.get('runs', []):
        if z.get('t'): yield z, 'c'
    for w in i.get('rows', []):
        for c in w['cells']:
            for q in [c.get('bg'), *[b and b['c'] for b in c.get('b', [])]]:
                if q: yield q, 'h'
            for z in c['runs']:
                if z.get('t'): yield z, 'c'
CMAP, CKEEP, CPROT = {}, {}, {}
if TC:
    use = Counter(); inkw = Counter(); seen = set()
    for d in J['slides']:
        use[d['root']] += 6; hop = [d['entry'], *d['steps']]
        for i in d['items']:
            nm_ = i.get('role', '') + ' ' + i.get('nm', ''); ps = list(paints(i)); changing = i['k'] in ('box', 'shape') and any(mo.recolor(c, i) for c in hop)
            why = 'part of a logo or brand mark' if th.BRAND.search(nm_) else 'its colour changes during the show, so it carries a state' if changing else 'named as a status element' if th.NAMED.search(nm_) and any(th.signal(o[k]) for o, k in ps) else ''
            for o, k in ps:
                if id(o) in seen: continue
                seen.add(id(o)); h = o[k]
                if why and not (why.startswith('named') and not th.signal(h)): CPROT.setdefault((h, why), []).append(dict(slide=d['n'], el=i.get('nm', ''))); continue
                area = min(1, i['r'][2] * i['r'][3] / (W * H)) if 'r' in i else 0; use[h] += (.3 + len(o.get('t', '')) / 60) if k == 'c' else .5 + 6 * area; inkw[h] += len(o.get('t', '')) * (o['fs'] <= HB) + .01 * len(o.get('t', '')) if k == 'c' else 0; o[k] = '@' + h
    CMAP, CKEEP = th.mapping(use, TPL, {q.split('=')[0].strip('# ').upper(): q.split('=')[1].strip() for q in A.theme_map}, inkw)
CC = Counter()
for d in J['slides'] if not TC else []:
    for i in d['items']:
        ar = min(1, i['r'][2] * i['r'][3] / (W * H)) if 'r' in i else 0
        if i['k'] == 'box' and i.get('c'): CC[i['c']['h']] += 1 + 6 * ar
        for r in i.get('runs', []):
            if r.get('t'): CC[r['c']] += .2 + len(r['t']) / 60
        for z in ('fill', 'st'):
            if i.get(z): CC[i[z]['h']] += .3
lum = lambda h: sum(k * int(h[i:i + 2], 16) for k, i in ((.299, 0), (.587, 2), (.114, 4)))
def near(h, l, t=26): return any(max(abs(int(h[i:i + 2], 16) - int(x[i:i + 2], 16)) for i in (0, 2, 4)) < t for x in l)
order = [h for h, _ in CC.most_common()]; dk = next((h for h in order if lum(h) < 70), '111111'); lt = next((h for h in order if lum(h) > 235), 'FFFFFF'); pal = [dk, lt]
for h in order:
    if len(pal) < 10 and not near(h, pal): pal.append(h)
for h in ('44546A', 'E7E6E6', '4472C4', 'ED7D31', 'A5A5A5', 'FFC000', '5B9BD5', '70AD47'):
    if len(pal) < 10: pal.append(h)
SLOT = dict(zip(pal, ['tx1', 'bg1', 'accent1', 'accent2', 'accent3', 'accent4', 'accent5', 'accent6', 'tx2', 'bg2'])); THEME = dict(zip(['dk1', 'lt1', 'accent1', 'accent2', 'accent3', 'accent4', 'accent5', 'accent6', 'dk2', 'lt2'], pal))
real = lambda h: CMAP.get(h[1:], (0, 0, 0, h[1:]))[3] if h[0] == '@' else h  # the colour that is finally seen
def clr(h, a=1):
    al = f'<a:alpha val="{int(a*100000)}"/>' if a < .995 else ''
    if h[0] == '@':
        m = CMAP.get(h[1:])
        if not m: return f'<a:srgbClr val="{h[1:]}">{al}</a:srgbClr>'
        return f'<a:schemeClr val="{m[0]}">' + (f'<a:lumMod val="{m[1]}"/>' if m[1] != 100000 else '') + (f'<a:lumOff val="{m[2]}"/>' if m[2] else '') + f'{al}</a:schemeClr>'
    if TC: return f'<a:srgbClr val="{h}">{al}</a:srgbClr>'
    al = f'<a:alpha val="{int(a*100000)}"/>' if a < .995 else ''; return f'<a:schemeClr val="{SLOT[h]}">{al}</a:schemeClr>' if h in SLOT else f'<a:srgbClr val="{h}">{al}</a:srgbClr>'
fill = lambda c: f'<a:solidFill>{clr(c["h"], c["a"])}</a:solidFill>' if c else '<a:noFill/>'
def gfill(g, a=1): return '<a:gradFill rotWithShape="1"><a:gsLst>' + ''.join(f'<a:gs pos="{int(max(0,min(100,s["p"]))*1000)}">{clr(s["h"], s["a"]*a)}</a:gs>' for s in sorted(g['st'], key=lambda s: s['p'])) + f'</a:gsLst><a:lin ang="{int((g["ang"]-90)%360*60000)}" scaled="0"/></a:gradFill>'
def ln(c, w, cap='flat', dash=''): return f'<a:ln w="{max(1,e(max(w,THIN)))}" cap="{dict(round="rnd",square="sq").get(cap,"flat")}">{fill(c)}{f"<a:prstDash val={Q}{dash}{Q}/>" if dash else ""}<a:round/></a:ln>' if c and w > 0 else '<a:ln><a:noFill/></a:ln>'
def shadow(s):
    if not s or s == 'none' or 'inset' in s: return ''
    m = re.match(r'(rgba?\([^)]+\))\s+(-?[\d.]+)px\s+(-?[\d.]+)px\s+([\d.]+)px(?:\s+(-?[\d.]+)px)?', s)
    if not m: return ''
    c = mo.rgba(m[1]); dx, dy, bl = map(float, m.groups()[1:4]); sp = float(m[5] or 0)
    if c[3] < .02: return ''
    return f'<a:effectLst><a:outerShdw blurRad="{e(max(0,bl+sp*.6))}" dist="{e(math.hypot(dx,dy))}" dir="{int(math.degrees(math.atan2(dy,dx))%360*60000)}" algn="ctr" rotWithShape="0"><a:srgbClr val="{"%02X%02X%02X"%tuple(int(v) for v in c[:3])}"><a:alpha val="{int(c[3]*100000)}"/></a:srgbClr></a:outerShdw></a:effectLst>'
R2 = lambda x, y, d: (x * math.cos(math.radians(d)) - y * math.sin(math.radians(d)), x * math.sin(math.radians(d)) + y * math.cos(math.radians(d)))
RECT = '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>'
def rgeom(r, rad):
    if rad < .6: return RECT
    m = min(r[2], r[3]) or 1; return '<a:prstGeom prst="ellipse"><a:avLst/></a:prstGeom>' if rad >= m / 2 - .6 and abs(r[2] - r[3]) < 1.5 else f'<a:prstGeom prst="roundRect"><a:avLst><a:gd name="adj" fmla="val {min(50000,int(rad/m*100000))}"/></a:avLst></a:prstGeom>'
def rgeom4(r, q):
    w, h = r[2], r[3]; k = .5523; a, b, c, d = q; m = lambda *p: [(op, tuple((r[0] + x, r[1] + y) for x, y in pts)) for op, pts in p]
    return custom(m(('moveTo', ((a, 0),)), ('lineTo', ((w - b, 0),)), ('curveTo', ((w - b + b * k, 0), (w, b - b * k), (w, b))), ('lineTo', ((w, h - c),)), ('curveTo', ((w, h - c + c * k), (w - c + c * k, h), (w - c, h))), ('lineTo', ((d, h),)), ('curveTo', ((d - d * k, h), (0, h - d + d * k), (0, h - d))), ('lineTo', ((0, a),)), ('curveTo', ((0, a - a * k), (a - a * k, 0), (a, 0))), ('closePath', ())), r, False)
# ---------- SVG
def path_of(it):
    at = {k: v for k, v in it['at'].items() if k in ('d', 'x', 'y', 'width', 'height', 'rx', 'ry', 'cx', 'cy', 'r', 'x1', 'y1', 'x2', 'y2', 'points')}
    for k in ('x', 'y', 'cx', 'cy', 'x1', 'y1', 'x2', 'y2'):
        if it['tag'] in dict(rect=1, circle=1, ellipse=1, line=1) and k in dict(rect=('x', 'y'), circle=('cx', 'cy'), ellipse=('cx', 'cy'), line=('x1', 'y1', 'x2', 'y2'))[it['tag']]: at.setdefault(k, 0)
    p = RecordingPen(); SVGPath.fromstring(('<svg xmlns="http://www.w3.org/2000/svg"><%s %s/></svg>' % (it['tag'], ' '.join(f'{k}="{esc(str(v))}"' for k, v in at.items()))).encode()).draw(p); a, b, c, d, x0, y0 = it['m']
    return [(o, tuple((a * q[0] + c * q[1] + x0, b * q[0] + d * q[1] + y0) for q in pts)) for o, pts in p.value]
def custom(paths, r, nofill):
    k = 100; q = lambda pt: f'<a:pt x="{int(round((pt[0]-r[0])*k))}" y="{int(round((pt[1]-r[1])*k))}"/>'; o = ''
    for op, pts in paths:
        if op == 'moveTo': o += f'<a:moveTo>{q(pts[0])}</a:moveTo>'
        elif op == 'lineTo': o += f'<a:lnTo>{q(pts[0])}</a:lnTo>'
        elif op == 'curveTo' and len(pts) == 3: o += '<a:cubicBezTo>' + ''.join(map(q, pts)) + '</a:cubicBezTo>'
        elif op == 'qCurveTo' and len(pts) == 2: o += '<a:quadBezTo>' + ''.join(map(q, pts)) + '</a:quadBezTo>'
        elif op == 'closePath': o += '<a:close/>'
    return f'<a:custGeom><a:avLst/><a:gdLst/><a:ahLst/><a:cxnLst/><a:rect l="0" t="0" r="r" b="b"/><a:pathLst><a:path w="{max(1,int(r[2]*k))}" h="{max(1,int(r[3]*k))}"{" fill="+Q+"none"+Q if nofill else ""}>{o}</a:path></a:pathLst></a:custGeom>'
# ---------- fonts
famof = lambda f: f.split(',')[0].strip(' "\''); uses = {}
for d in J['slides']:
    for i in d['items']:
        for r in i.get('runs', []):
            if r.get('t') and not r.get('theme'): uses.setdefault((famof(r['fam']), r['w'], r['st'], bool(r['it'])), []).append(r['t'])
uses = {k: ''.join(v) for k, v in uses.items()}; FM, EMB, FMSG = ft.plan(uses, [WK / 'fonts_seen', *A.fonts], WK / 'fonts', dict(x.split('=', 1) for x in A.font_map), A.licensed); import textfit; FMSG = [f'{m.split(":")[0]}: comes with Windows and Office, not embedded' if m.split(':')[0].lower() in textfit.OFFICE else m for m in FMSG]
CJK = re.compile(r'JP|KR|SC|TC|CJK|Gothic|Mincho|Ming|Hei|YaHei|Song|Kaku|Malgun|Nanum|Hiragino|Meiryo|Pretendard|Zen ', re.I); CPLX = re.compile(r'Arab|Naskh|Kufi|Cairo|Tajawal|Almarai|Amiri|Heb|Rubik|Heebo|Assistant|Thai|Sarabun|Kanit|Devanagari|Hind|Mukta', re.I)
fm = lambda z: (TPL[z['theme']], z['w'] >= 560, bool(z['it']), False) if z.get('theme') else FM[(famof(z['fam']), z['w'], z['st'], bool(z['it']))]
def second(z, first):
    """(East Asian font, complex-script font) for one run: the deck's own font if it can draw the text, else the next one in the CSS list, else what Windows and Office ship"""
    t = [c for c in z['t'] if ft.ROUTED(c)]
    if not t: return first, first
    n = fm(z)
    if n[3] and all(ord(c) in ft.COVER.get(n[0], ()) for c in t): return first, first
    stack = [x.strip(' "\'') for x in z['fam'].split(',')]; o = [ord(c) for c in t]; has = lambda *R: any(a <= c <= b for c in o for a, b in R); lang = (z.get('lang') or LANG).lower()
    ea = next((x for x in stack if CJK.search(x)), None) or ('Malgun Gothic' if has((0x1100, 0x11FF), (0xAC00, 0xD7AF)) else 'Yu Gothic' if has((0x3040, 0x30FF)) or lang.startswith('ja') else 'Microsoft JhengHei' if re.match('zh-(tw|hk|hant)', lang) else 'Microsoft YaHei')
    cs = next((x for x in stack if CPLX.search(x)), None) or ('Leelawadee UI' if has((0xE00, 0xE7F)) else 'Nirmala UI' if has((0x900, 0xDFF)) else 'Arial')
    return (ea if has((0x1100, 0x11FF), (0x2E80, 0x9FFF), (0xA960, 0xA97F), (0xAC00, 0xD7FF), (0xF900, 0xFAFF), (0xFE30, 0xFE4F), (0xFF00, 0xFFEF), (0x20000, 0x3FFFF)) else first), (cs if has((0x590, 0x10FF), (0x1780, 0x18AF), (0xFB1D, 0xFDFF), (0xFE70, 0xFEFF)) else first)
size = Counter(); big = Counter()
for d in J['slides']:
    for i in d['items']:
        for r in i.get('runs', []):
            if r.get('t') and not r.get('theme'): n = fm(r)[0]; size[n] += len(r['t']); big[n] += len(r['t']) * (r['fs'] > HB)
MIN = size.most_common(1)[0][0] if size else 'Calibri'; MAJ = big.most_common(1)[0][0] if big and big.most_common(1)[0][1] else MIN
if TF: MAJ, MIN = TPL['major'] or MAJ, TPL['minor'] or MIN
face = lambda n, z=None: dict(major='+mj-lt', minor='+mn-lt')[z['theme']] if z and z.get('theme') else '+mj-lt' if n == MAJ else '+mn-lt' if n == MIN else esc(n)
# ---------- slide writer
class S:
    def __init__(s, prs):
        s.s = prs.slides.add_slide(prs.slide_layouts[0]); s.t = s.s.shapes._spTree; [s.t.remove(x._element) for x in list(s.s.placeholders)]; s.i = 1; s.fx = []; s.sp = set(); s.titled = False; s.log = []; s.thin = []
        s.videos = {}
    def nid(s): s.i += 1; return s.i
    def xf(s, r, rot=0, flip=False): return f'<a:xfrm{f" rot={Q}{int(rot*60000)%21600000}{Q}" if abs(rot)>.03 else ""}{" flipH="+Q+"1"+Q if flip else ""}><a:off x="{e(r[0])}" y="{e(r[1])}"/><a:ext cx="{max(1,e(r[2]))}" cy="{max(1,e(r[3]))}"/></a:xfrm>'
    def shape(s, name, r, g, f, l, rot=0, eff='', par=None):
        i = s.nid(); s.sp.add(i); (s.t if par is None else par).append(X(f'<p:sp><p:nvSpPr><p:cNvPr id="{i}" name="{esc(name)[:60]}"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr>{s.xf(r,rot)}{g}{f}{l}{eff}</p:spPr></p:sp>')); return i
    def pic(s, name, f, r, crop=None, g=RECT, l='', rot=0, eff='', alt='', a=1, flip=False, par=None):
        i = s.nid(); _, rid = s.s.part.get_or_add_image_part(str(IMG / f)); c = '<a:srcRect ' + ' '.join(f'{k}="{int(v*100000)}"' for k, v in zip('ltrb', crop) if v > .0005) + '/>' if crop else ''
        (s.t if par is None else par).append(X(f'<p:pic><p:nvPicPr><p:cNvPr id="{i}" name="{esc(name)[:60]}" descr="{esc(alt)}"/><p:cNvPicPr><a:picLocks noChangeAspect="1"/></p:cNvPicPr><p:nvPr/></p:nvPicPr><p:blipFill><a:blip r:embed="{rid}">{f"<a:alphaModFix amt={Q}{int(a*100000)}{Q}/>" if a<.995 else ""}</a:blip>{c}<a:stretch><a:fillRect/></a:stretch></p:blipFill><p:spPr>{s.xf(r,rot,flip)}{g}{l}{eff}</p:spPr></p:pic>')); return i
    def text(s, q, par=None, title=False):
        fs, lh, L = q['fs'], q['lh'], [x for x in q['lines']] or ['']; rs = [dict(z) for z in q['runs']]; tx = [z for z in rs if z.get('t')]; (None if q.get('code') else (tx[0].update(t=tx[0]['t'].lstrip()), tx[-1].update(t=tx[-1]['t'].rstrip())))
        F0 = fm(tx[0]); desc = .25 if F0[3] else .22; b0 = (.8 * lh + lh - desc * fs) / 2; y = q['base'] - b0; r = list(q['r']); nb = sum(1 for z in rs if z.get('br')); one = len(L) == 1; exact = nb + 1 == len(L)
        balanced = not q.get('code') and not any(z.get('sp') for z in rs) and (q['tag'] in ('H1', 'H2', 'H3') or q['al'] == 'center') and len(tx) == 1 and not nb and not one; wrap = 'none' if one or exact or balanced or q.get('pre') else 'square'
        def run(t, z):
            n, B, I, _ = fm(z); f = face(n, z); z.setdefault('lang', q.get('lang')); ea, cx = second(z, f); return f'<a:r><a:rPr lang="{q.get("lang") or LANG}" sz="{max(100,int(round(z["fs"]*PT*100)))}" b="{int(B)}"{" i="+Q+"1"+Q if I else ""}{" u="+Q+"sng"+Q if z.get("u") else ""} spc="{int(round(q["ls"]*PT*100))}" dirty="0">{fill(dict(h=z["c"],a=z["a"]))}<a:latin typeface="{f}"/><a:ea typeface="{ea}"/><a:cs typeface="{cx}"/></a:rPr><a:t>{esc(t)}</a:t></a:r>'
        gap = lambda px: f'<a:r><a:rPr lang="{LANG}" sz="100" spc="{int(round(max(0, px - .27 / PT) * PT * 100))}" dirty="0"/><a:t>\u00a0</a:t></a:r>'
        br = f'<a:br><a:rPr lang="{LANG}" sz="{int(round(fs*PT*100))}"/></a:br>'; body = br.join(run(t, tx[0]) for t in L) if balanced else ''.join(br if z.get('br') else gap(z['sp']) if z.get('sp') else run(z['t'], z) if z.get('t') else '' for z in rs)
        if wrap == 'none' and not q.get('rot'): w = r[2] * 1.15; r[0] += {'center': (r[2] - w) / 2, 'right': r[2] - w}.get(q['al'], 0); r[2] = w  # slack for a substituted font
        if wrap == 'square' and q.get('lw') and not q.get('rot'):  # as wide as the longest line, so words wrap where the browser wrapped them
            w = (q['lw'] + fs * .12 if r[2] < q['lw'] + 2 else min(r[2], q['lw'] + fs * .12)) * (1.006 if F0[3] else 1.02); r[0] += {'center': (r[2] - w) / 2, 'right': r[2] - w}.get(q['al'], 0); r[2] = w
        elif wrap == 'square': r[2] *= 1.012
        i = s.nid(); s.sp.add(i); al = dict(left='l', center='ctr', right='r').get(q['al'], 'l'); ph = '<p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr><p:ph type="title"/></p:nvPr>' if title else '<p:cNvSpPr txBox="1"/><p:nvPr/>'; bu, ind = '<a:buNone/>', ' marL="0" indent="0"'
        sa = f' startAt="{q["start"]}"' if q.get('start', 1) > 1 else ''
        if q.get('mark'): g = e(fs * 1.1); r[0] -= 0 if q.get('rtl') else fs * 1.1; r[2] += fs * 1.1; ind = f' marL="{g}" indent="-{g}"'; bu = f'<a:buAutoNum type="arabicPeriod"{sa}/>' if q['mark'] == 'num' else '<a:buFont typeface="Arial"/><a:buChar char="•"/>'
        bx = [r[0], y, r[2], len(L) * lh]
        if q.get('rot') and q.get('cc'): v = R2(bx[0] + bx[2] / 2 - q['cc'][0], bx[1] + bx[3] / 2 - q['cc'][1], q['rot']); bx[0], bx[1] = q['cc'][0] + v[0] - bx[2] / 2, q['cc'][1] + v[1] - bx[3] / 2
        q['box'] = bx; q['wrap'] = wrap
        (s.t if par is None else par).append(X(f'<p:sp><p:nvSpPr><p:cNvPr id="{i}" name="{esc(" ".join(L)[:48])}"/>{ph}</p:nvSpPr><p:spPr>{s.xf(bx,q.get("rot",0))}{RECT}<a:noFill/></p:spPr><p:txBody><a:bodyPr wrap="{wrap}" lIns="0" tIns="0" rIns="0" bIns="0" anchor="t"><a:noAutofit/></a:bodyPr><a:lstStyle/><a:p><a:pPr{ind} algn="{al}"{RTL if q.get("rtl") else ""}><a:lnSpc><a:spcPts val="{int(round(lh*PT*100))}"/></a:lnSpc><a:spcBef><a:spcPts val="0"/></a:spcBef>{bu}</a:pPr>{body}</a:p></p:txBody></p:sp>')); return i
    def table(s, q, par=None):
        if q.get('rtl'): q = dict(q, cols=q['cols'][::-1], rows=[dict(r, cells=r['cells'][::-1]) for r in q['rows']])  # written in the order seen: players disagree on right-to-left tables
        i = s.nid(); SIDE = dict(left='R', right='L')  # the free side keeps little margin: slack for a substituted font
        mg = lambda z, b: ''.join(f' mar{k}="{max(0, e(v * (.25 if k in SIDE.get(z['al'], 'LR') else 1)))}"' for k, v in zip('LTRB', z['pad'])); o = ''
        def cell(z):
            t = ''
            for r in z['runs']:
                if r.get('br'): t += '<a:br/>'
                elif r.get('t'): n, B, I, _ = fm(r); f = face(n, r); r.setdefault('lang', z.get('lang')); ea, cx = second(r, f); t += f'<a:r><a:rPr lang="{z.get("lang") or LANG}" sz="{max(100, int(round(r["fs"] * PT * 100)))}" b="{int(B)}"{" i="+Q+"1"+Q if I else ""} spc="{int(round(z["ls"] * PT * 100))}" dirty="0">{fill(dict(h=r["c"], a=r["a"]))}<a:latin typeface="{f}"/><a:ea typeface="{ea}"/><a:cs typeface="{cx}"/></a:rPr><a:t>{esc(r["t"])}</a:t></a:r>'
            bd = ''.join(f'<a:ln{k} w="{max(1, e(max(b["w"], THIN)))}">{fill(b["c"])}</a:ln{k}>' if b else f'<a:ln{k} w="0"><a:noFill/></a:ln{k}>' for k, b in zip('LRTB', z['b'])); sp = f' gridSpan="{z["span"]}"' if z['span'] > 1 else ''
            return f'<a:tc{sp}><a:txBody><a:bodyPr/><a:lstStyle/><a:p><a:pPr algn="{dict(center="ctr", right="r").get(z["al"], "l")}"{RTL if z.get("rtl") else ""}><a:lnSpc><a:spcPts val="{int(round(z["lh"] * PT * 100))}"/></a:lnSpc></a:pPr>{t or "<a:endParaRPr sz="+Q+"100"+Q+"/>"}</a:p></a:txBody><a:tcPr{mg(z, 0)} anchor="{dict(top="t", bottom="b").get(z["va"], "ctr")}">{bd}{fill(z["bg"])}</a:tcPr></a:tc>' + '<a:tc hMerge="1"><a:txBody><a:bodyPr/><a:lstStyle/><a:p/></a:txBody><a:tcPr/></a:tc>' * (z['span'] - 1)
        for r in q['rows']: o += f'<a:tr h="{e(r["h"])}">{"".join(map(cell, r["cells"]))}</a:tr>'
        (s.t if par is None else par).append(X(f'<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="{i}" name="Table"/><p:cNvGraphicFramePr><a:graphicFrameLocks noGrp="1"/></p:cNvGraphicFramePr><p:nvPr/></p:nvGraphicFramePr><p:xfrm><a:off x="{e(q["r"][0])}" y="{e(q["r"][1])}"/><a:ext cx="{e(q["r"][2])}" cy="{e(q["r"][3])}"/></p:xfrm><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table"><a:tbl><a:tblPr{" firstRow="+Q+"1"+Q if q["head"] else ""}/><a:tblGrid>{"".join(f"<a:gridCol w={Q}{e(w)}{Q}/>" for w in q["cols"])}</a:tblGrid>{o}</a:tbl></a:graphicData></a:graphic></p:graphicFrame>')); return i
    def group(s, name): i = s.nid(); g = X(f'<p:grpSp><p:nvGrpSpPr><p:cNvPr id="{i}" name="{esc(name)[:60]}"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/></p:grpSp>'); s.t.append(g); return i, g
    def close(s, g):
        b = [(int(o.get('x')), int(o.get('y')), int(c.get('cx')), int(c.get('cy'))) for x in g for f in [*x.iter(a_ + 'xfrm'), *x.iter(p_ + 'xfrm')] for o, c in [(f.find(a_ + 'off'), f.find(a_ + 'ext'))]]; x, y = min(q[0] for q in b), min(q[1] for q in b); w, h = max(q[0] + q[2] for q in b) - x, max(q[1] + q[3] for q in b) - y
        g.find(p_ + 'grpSpPr').append(X(f'<a:xfrm><a:off x="{x}" y="{y}"/><a:ext cx="{w}" cy="{h}"/><a:chOff x="{x}" y="{y}"/><a:chExt cx="{w}" cy="{h}"/></a:xfrm>')); return [x / E, y / E, w / E, h / E]
    def on(s, i, kind, at=0, dur=600, step=0, **k): s.fx.append(dict(i=i, kind=kind, at=max(0, int(at)), dur=max(1, int(dur)), step=step, **k))
def bbox(P, pad=0): xs = [p[0] for _, a in P for p in a]; ys = [p[1] for _, a in P for p in a]; return [min(xs), min(ys), max(1, max(xs) - min(xs)), max(1, max(ys) - min(ys))]
def prim(s, it, par=None, title=False, over=None):
    i, b = draw(s, it, par, title, over)
    if i is not None:
        w = [it['bw']] if it.get('bw') else [it['sw']] if it.get('st') and it.get('sw') else [q['w'] for r in it.get('rows', []) for c in r['cells'] for q in c['b'] if q]; w += [min(it['r'][2:])] if it['k'] == 'box' and 0 < min(it['r'][2:]) <= 4 else []; w += [it['w']] if it['k'] == 'edge' else []
        for v in sorted(set(round(v, 3) for v in w)):
            if 0 < v * PT <= 2.05: s.thin.append(dict(id=i, el=it.get('nm', ''), cid=it['cid'], px=v, pt=round(v * PT, 3), written_pt=round(max(v, THIN) * PT, 3), raised=v < THIN - 1e-6))
        s.log.append(dict(id=i, cid=it['cid'], cids=[z['cid'] for z in it.get('all', [])] or [it['cid']], k=it['k'], el=it.get('nm', ''), sc=bool(it.get('sc')), gone=it.get('gone'), born=it.get('born'), stand_in=over is not None, title=title, al=it.get('al'), rot=it.get('rot', 0), why=it.get('why', ''), asked=bool(it.get('asked')), lines=it.get('lines', []), code=bool(it.get('code')), wrap=it.get('wrap'), ls=it.get('ls', 0), lh=it.get('lh'),
            runs=[dict(t=z.get('t', ''), br=bool(z.get('br')), sp=z.get('sp'), p=z.get('p'), req=z.get('fam', ''), w=z.get('w'), it=bool(z.get('it')), fs=z.get('fs'), face=fm(z)[0] if z.get('t') else None, b=bool(fm(z)[1]) if z.get('t') else None, embedded=bool(fm(z)[3] and not A.no_embed) if z.get('t') else None, theme=z.get('theme'), known=bool(fm(z)[3]) if z.get('t') else None) for z in it.get('runs', [])] if it['k'] == 'text' else [], cells=[[dict(runs=[dict(t=z['t'], fs=z['fs'], w=z['w'], it=bool(z['it']), req=z['fam'], p=z.get('p'), face=fm(z)[0], b=bool(fm(z)[1]), embedded=bool(fm(z)[3] and not A.no_embed), theme=z.get('theme'), known=bool(fm(z)[3])) for z in c['runs'] if z.get('t')], w=sum(it['cols'][x0:x0 + c['span']]) - c['pad'][0] - c['pad'][2], n=c.get('n'), ls=c['ls']) for c, x0 in zip(r['cells'], [sum(q['span'] for q in r['cells'][:j]) for j in range(len(r['cells']))])] for r in it['rows']] if it['k'] == 'table' else None))
    return i, b
def thick(r):  # a hairline that no screen could show is raised to the thinnest visible width, around its centre line
    r = list(r)
    for a, b in ((0, 2), (1, 3)):
        if 0 < r[b] < THIN: r[a] -= (THIN - r[b]) / 2; r[b] = THIN
    return r
def draw(s, it, par=None, title=False, over=None):
    k = it['k']; nm = it.get('nm', k)
    if k == 'video':
        i = s.nid()
        video.add_movie(s.s, i, it, IMG, [e(v) for v in it['r']])
        s.videos[i] = dict(it['video'], step=it.get('born', 0))
        return i, it['r']
    if k == 'text': return s.text(it, par, title), it['box']
    if k == 'table': return s.table(it, par), it['r']
    if k == 'box': it = dict(it, r=thick(it['r'])); bw = it['bw']; R_ = [it['r'][0] + bw / 2, it['r'][1] + bw / 2, it['r'][2] - bw, it['r'][3] - bw] if bw and it['r'][2] > bw * 2 and it['r'][3] > bw * 2 else it['r']; return s.shape(nm, R_, rgeom4(R_, it['rad4']) if it.get('rad4') else rgeom(R_, max(0, it['rad'] - bw / 2)), fill(over or it['c']) if not it.get('g') or over else gfill(it['g'], it['a']), ln(it['bc'], it['bw'], dash=it.get('bd', '')).replace('<a:round/>', '<a:round/>' if it['rad'] > 1 or it.get('rad4') else '<a:miter lim="800000"/>') if it['bw'] else ln(None, 0), it['rot'], shadow(it.get('sh')), par), it['r']
    if k == 'edge':  # top border of a (rotated) box
        x, y, w, h = it['r']; it = dict(it, w=max(it['w'], THIN)); t = math.radians(it['rot']); cx, cy = x + w / 2, y + h / 2; mx, my = cx + math.sin(t) * h / 2, cy - math.cos(t) * h / 2; r = [mx - w / 2, my - it['w'] / 2, w, it['w']]; return s.shape(nm + ' edge', r, RECT, fill(it['c']), ln(None, 0), it['rot'], '', par), r
    if k == 'img':
        r = list(it['r']); b = it['bw']; l = ''
        if b: r = [r[0] + b / 2, r[1] + b / 2, r[2] - b, r[3] - b]; l = ln(it['bc'], b)
        return s.pic(it['alt'] or nm, it['file'], r, it['crop'], rgeom(r, max(0, it['rad'] - b / 2)), l, it['rot'], shadow(it.get('sh')), it['alt'], it['a'], it.get('flip'), par), it['r']
    if k == 'raster': return s.pic(it['alt'] or nm, it['file'], it['r'], alt=it['alt'], par=par), it['r']
    if k == 'shape':
        P = [q for z in it['all'] for q in path_of(z)]; 
        if not P: return None, None
        r = bbox(P); mul = lambda c: c and dict(h=c['h'], a=c['a'] * it['o']); return s.shape(nm if it['tag'] == 'path' else it['tag'], r, custom(P, r, not it['fill']), fill(over or mul(it['fill'])), ln(mul(it['st']), it['sw'], it['cap'], it['dash']), par=par), r
# ---------- timing
def timing(s):
    if not s.fx and not s.videos: return ''
    c = [2]; nid = lambda: (c.__setitem__(0, c[0] + 1), c[0])[1]; T = lambda i: f'<p:tgtEl><p:spTgt spid="{i}"/></p:tgtEl>'; dl = lambda x: f'<p:stCondLst><p:cond delay="{int(x)}"/></p:stCondLst>'; sv = lambda v: f'<p:strVal val="{v}"/>'
    vis = lambda i, v='visible', d=0: f'<p:set><p:cBhvr><p:cTn id="{nid()}" dur="1" fill="hold">{dl(d)}</p:cTn>{T(i)}<p:attrNameLst><p:attrName>style.visibility</p:attrName></p:attrNameLst></p:cBhvr><p:to>{sv(v)}</p:to></p:set>'
    eff = lambda i, f, d, io='in', at=0: f'<p:animEffect transition="{io}" filter="{f}"><p:cBhvr><p:cTn id="{nid()}" dur="{d}">{dl(at)}</p:cTn>{T(i)}</p:cBhvr></p:animEffect>'
    sgn = lambda a, v: sv(f'#{a}{v:+.5f}' if abs(v) > 1e-5 else f'#{a}')
    def rot(i, segs): return ''.join(f'<p:animRot by="{by}"><p:cBhvr><p:cTn id="{nid()}" dur="{int(d)}" fill="hold"' + (f' accel="{int(ac*100000)}"' if ac else '') + (f' decel="{int(de*100000)}"' if de else '') + f'>{dl(at)}</p:cTn>{T(i)}<p:attrNameLst><p:attrName>r</p:attrName></p:attrNameLst></p:cBhvr></p:animRot>' for at, d, by, ac, de in segs if by)
    def one(f, first, click):
        i, d, k = f['i'], f['dur'], f['kind']; me = nid(); ex = ''
        if k == 'play':
            pr = (1, 'mediacall', 0)
            b = video.command(i, 'playFrom(0.0)', s.videos[i]['duration'], nid())
        elif k == 'move':  # everything an object does while entering, in one effect; v = hidden set-up time
            v = f.get('v', 0); pr = (2, 'entr', 4); b = vis(i, 'visible', v + f.get('show', 0))
            if f.get('fade'): b += eff(i, 'fade', max(1, int(f['fade'][1])), at=v + f['fade'][0])
            if f.get('keys'):
                K = f['keys']
                def tav(at, vals): return f'<p:anim calcmode="lin" valueType="num"><p:cBhvr{" additive="+Q+"base"+Q if at in ("ppt_x","ppt_y") else ""}><p:cTn id="{nid()}" dur="{d}" fill="hold">{dl(v)}</p:cTn>{T(i)}<p:attrNameLst><p:attrName>{at}</p:attrName></p:attrNameLst></p:cBhvr><p:tavLst>' + ''.join(f'<p:tav tm="{t}"><p:val>{x}</p:val></p:tav>' for t, x in zip(K['tm'], vals)) + '</p:tavLst></p:anim>'
                if any(abs(x) > .3 for x in K['dx'] + K['dy']): b += tav('ppt_x', [sgn('ppt_x', x / W) for x in K['dx']]) + tav('ppt_y', [sgn('ppt_y', x / H) for x in K['dy']])
                if any(abs(x - 1) > .004 for x in K['sx'] + K['sy']): b += tav('ppt_w', [sv(f'#ppt_w*{max(.001,x):.4f}') for x in K['sx']]) + tav('ppt_h', [sv(f'#ppt_h*{max(.001,x):.4f}') for x in K['sy']])
            if f.get('rot'): b += rot(i, f['rot'])
        elif k == 'fade': pr = (10, 'entr', 0); b = vis(i) + eff(i, 'fade', d)
        elif k == 'appear': pr = (1, 'entr', 0); b = vis(i)
        elif k == 'wipe': pr = (22, 'entr', dict(left=8, down=4, up=1, right=2)[f['dir']]); b = vis(i) + eff(i, f'wipe({f["dir"]})', d)
        elif k == 'vanish': pr = (10 if d > 1 else 1, 'exit', 0); b = (eff(i, 'fade', d, 'out') if d > 1 else '') + vis(i, 'hidden', max(0, d - 1))
        elif k == 'path': pr = (0, 'path', 0); b = f'<p:animMotion origin="layout" path="{f["d"]}" pathEditMode="relative" rAng="0" ptsTypes=""><p:cBhvr><p:cTn id="{nid()}" dur="{d}" fill="hold"/>{T(i)}<p:attrNameLst><p:attrName>ppt_x</p:attrName><p:attrName>ppt_y</p:attrName></p:attrNameLst></p:cBhvr></p:animMotion>'
        elif k == 'spin': pr = (8, 'emph', 0); b = rot(i, [(0, d, int(f['by'] * 60000), .5 if f.get('loop') == 'rev' else 0, .5 if f.get('loop') == 'rev' else 0)])
        elif k == 'grow': pr = (6, 'emph', 0); z = int(f['by'] * 100000); b = f'<p:animScale><p:cBhvr><p:cTn id="{nid()}" dur="{d}" fill="hold"/>{T(i)}</p:cBhvr><p:by x="{z}" y="{z}"/></p:animScale>'
        elif k == 'blink': pr = (26, 'emph', 0); b = f'<p:animEffect transition="out" filter="fade"><p:cBhvr><p:cTn id="{nid()}" dur="{d}" tmFilter="0, 0; .2, .5; .8, .5; 1, 0"/>{T(i)}</p:cBhvr></p:animEffect>'
        if f.get('loop'): ex = ' repeatCount="indefinite"' + (' autoRev="1"' if f['loop'] == 'rev' else '')
        g = '' 
        if i in s.sp: n = bl.get(i, -1) + 1; bl[i] = n; g = f' grpId="{n}"'
        return f'<p:par><p:cTn id="{me}" presetID="{pr[0]}" presetClass="{pr[1]}" presetSubtype="{pr[2]}"{ex} fill="hold"{g} nodeType="{"clickEffect" if click and first else "withEffect"}">{dl(f["at"])}<p:childTnLst>{b}</p:childTnLst></p:cTn></p:par>'
    out, bl = '', {}
    for st in sorted({f['step'] for f in s.fx}):
        a, b = nid(), nid(); inner = ''.join(one(f, j == 0, st > 0) for j, f in enumerate(sorted((f for f in s.fx if f['step'] == st), key=lambda f: f['at']))); cond = '<p:cond delay="indefinite"/>' + ('' if st else '<p:cond evt="onBegin" delay="0"><p:tn val="2"/></p:cond>')
        out += f'<p:par><p:cTn id="{a}" fill="hold"><p:stCondLst>{cond}</p:stCondLst><p:childTnLst><p:par><p:cTn id="{b}" fill="hold"><p:stCondLst><p:cond delay="0"/></p:stCondLst><p:childTnLst>{inner}</p:childTnLst></p:cTn></p:par></p:childTnLst></p:cTn></p:par>'
    txt = {x.find('.//' + p_ + 'cNvPr').get('id') for x in s.t.iter(p_ + 'sp') if x.find(p_ + 'txBody') is not None}; bd = ''.join(f'<p:bldP spid="{i}" grpId="{g}"{"" if str(i) in txt else " animBg="+Q+"1"+Q}/>' for i, m in bl.items() for g in range(m + 1))
    players = ''.join(video.player_xml(i, opts, nid) for i, opts in s.videos.items())
    return f'<p:timing><p:tnLst><p:par><p:cTn id="1" dur="indefinite" restart="never" nodeType="tmRoot"><p:childTnLst><p:seq concurrent="1" nextAc="seek"><p:cTn id="2" dur="indefinite" nodeType="mainSeq"><p:childTnLst>{out}</p:childTnLst></p:cTn><p:prevCondLst><p:cond evt="onPrev" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:prevCondLst><p:nextCondLst><p:cond evt="onNext" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:nextCondLst></p:seq>{players}</p:childTnLst></p:cTn></p:par></p:tnLst>{f"<p:bldLst>{bd}</p:bldLst>" if bd else ""}</p:timing>'
def transition(kind, ms, d=''):
    if kind == 'none': return None
    t = f'<p:{kind}{d}/>'; return f'<mc:AlternateContent {NS} xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"><mc:Choice xmlns:p14="http://schemas.microsoft.com/office/powerpoint/2010/main" Requires="p14"><p:transition spd="{"fast" if ms<500 else "med"}" p14:dur="{int(ms)}">{t}</p:transition></mc:Choice><mc:Fallback><p:transition spd="fast">{t}</p:transition></mc:Fallback></mc:AlternateContent>'
# ---------- presentation shell: one theme, one "title only" layout
prs = Presentation(); prs.slide_width, prs.slide_height = Emu(12192000), Emu(e(H)); prs.part._element.find(p_ + 'sldSz').attrib.pop('type', None); M = prs.slide_master; keep = [l for l in M.slide_layouts if l.name == 'Title Only'][0]
for l in list(M.slide_layouts):
    if l is not keep: M.slide_layouts.remove(l)
for o in (M, keep):
    for sp in list(o.placeholders):
        t = str(sp.placeholder_format.type); box = (W * .06, H * .07, W * .88, H * .13) if 'TITLE' in t else (W * .06, H * .24, W * .88, H * .65) if 'BODY' in t else None
        if box: sp.left, sp.top, sp.width, sp.height = (Emu(e(v)) for v in box)
        else: sp._element.getparent().remove(sp._element)
keep.name = 'Deck'; M._element.find(p_ + 'txStyles/' + p_ + 'titleStyle/' + a_ + 'lvl1pPr').set('algn', 'l'); LANG = 'en-US'; RTL = ' rtl="1"'
try: LANG = json.load(open(WK / 'meta.json', encoding='utf-8')).get('lang') or LANG
except Exception: pass
lost = []
def effects(s, ids, box, unit, d, scene, cont, step=0, tcolor=None, role=''):
    """apply one unit's recorded motion to its shape(s). role: '' | 'mover' (rotating copy) """
    cap = d['steps'][step - 1] if step else d['entry']; tr = mo.traj(cap, unit, PAR, d['slide'], not scene and not (d.get('slides_in') and not step)); R = mo.analyse(tr, not scene)
    if R is None: return 0
    off = V if (scene and cont) else 0; base = 0 if (scene and cont) or step else wait0; g = (box[0] + box[2] / 2, box[1] + box[3] / 2); fin = tr[-1]; rel = (g[0] - fin[1], g[1] - fin[2]); segs = []; r0 = 0; endt = 0
    if R['rot'] and max(abs(q[1]) for q in R['rot']) > (.12 if scene else 8): segs = mo.rot_segments(R['rot']); r0 = R['rot'][0][1]; endt = R['rot'][-1][0]
    keys = None; a = R['t0']; K = R['keys']; big = max(abs(rel[0]), abs(rel[1])) > 2
    P = K['P'] if K else ([(q[0], 0, 0, 1, 1) for q in R['rot']] if segs and big else None)
    if P:
        a = K['a'] if K else R['t0']; b = max(K['b'] if K else endt, endt); a = min(a, R['t0'] if segs else a); Z = []
        for t, dx, dy, sx, sy in P:
            if t < a - 1 or t > b + 1: continue
            rr = mo.rot_at(segs, r0, t) if segs else 0; v = R2(rel[0] * sx, rel[1] * sy, rr); Z.append((t, dx + v[0] - rel[0], dy + v[1] - rel[1], sx, sy))
        if len(Z) > 1:
            z = Z[-1]; Z = mo.thin(Z, (.7, .7, .004, .004)); 
            if not R['drift']: Z[-1] = (z[0], 0, 0, 1, 1)
            span = Z[-1][0] - Z[0][0]; endt = max(endt, Z[-1][0])
            if span > 20: keys = dict(tm=[int(round((q[0] - Z[0][0]) / span * 100000)) for q in Z], dx=[q[1] for q in Z], dy=[q[2] for q in Z], sx=[q[3] for q in Z], sy=[q[4] for q in Z]); a = Z[0][0]
    fd = R['fade']; w = R['wipe']; t0 = a if keys or segs else (fd[0] if fd else R['t0']); 
    if fd: t0 = min(t0, fd[0])
    if keys and fd and keys and a > t0 + 15:  # motion starts after the fade: stretch keys back to the common start
        span = a - t0 + (Z[-1][0] - Z[0][0]); keys['tm'] = [0] + [int(round((q[0] - t0) / span * 100000)) for q in Z]; [keys[k].insert(0, keys[k][0]) for k in ('dx', 'dy', 'sx', 'sy')]
    dur = (Z[-1][0] - t0) if keys else 600; at = max(0, t0 - base); 
    for i in ids:
        if w and not keys: s.on(i, 'wipe', max(0, w[1] - base) + off, max(80, w[2] - w[1]), step, dir=w[0]); continue
        if not (fd or keys or segs): 
            if cont and scene: s.on(i, 'appear', V, 1, step)
            continue
        pre = 0
        if segs: pre = off or V; at2 = max(0, at - (0 if off else V)) 
        else: pre = off; at2 = at
        rr = [(0, 20, int(round(r0 * 60000)), 0, 0)] + [(q[0] - t0 + pre, q[1], int(round(q[2] * 60000)), q[3], q[4]) for q in segs] if segs else None
        if rr: rr[-1] = (*rr[-1][:2], rr[-1][2] - sum(q[2] for q in rr), *rr[-1][3:])
        f = (max(0, fd[0] - t0), fd[1]) if fd else None
        if tcolor: f = (max(0, tcolor[1] - t0), tcolor[2])
        s.on(i, 'move', at2, max(40, dur), step, v=pre, fade=f, show=f[0] if f else 0, keys=keys, rot=rr)
    if R['drift']:
        vx, vy = R['drift']; T = 40000
        for i in ids: s.on(i, 'path', at + off + dur + 5, T, step, d=f'M 0 0 L {vx*T/W:.4f} {vy*T/H:.4f}')
    return at + off + max(dur if keys else 0, (endt - t0) if segs else 0, (fd[0] + fd[1] - t0) if fd else 0, (w[2] - t0) if w else 0) + (V if segs and not off else 0)
def loop(s, ids, box, unit, L, at, d):
    P = L['P']; T = max(60, int(L['dur'])); dx = max(abs(p[0]) for p in P); dy = max(abs(p[1]) for p in P); rt = max(abs(p[2]) for p in P); sc = max(P, key=lambda p: abs(p[3] - 1))[3]; op = [p[4] for p in P]; cl = abs(P[-1][0] - P[0][0]) + abs(P[-1][1] - P[0][1]) < 1; m = lambda p: f'{p[0]/W:.5f} {p[1]/H:.5f}'
    for i in ids:
        if dx > .8 or dy > .8: s.on(i, 'path', at, T, d='M 0 0 ' + ' '.join('L ' + m(p) for p in P[1:]), loop='rev' if L['alt'] else 'go')
        if rt > .3:
            full = abs(abs(P[-1][2]) - rt) < 1 and rt > 300; s.on(i, 'spin', at, T if full or L['alt'] else T // 2, by=P[-1][2] if full or L['alt'] else max(P, key=lambda p: abs(p[2]))[2], loop='go' if full else 'rev')
        if abs(sc - 1) > .008: s.on(i, 'grow', at, T if L['alt'] else T // 2, by=sc, loop='rev')
        if max(op) - min(op) > .12: s.on(i, 'blink', at, T * (2 if L['alt'] else 1), loop='go')
BJ = []
for n, d in enumerate(J['slides']):
    s = S(prs); cap = d['entry']; cont = d.get('plates') and not A.no_scene; items = d['items']; full = [0, 0, W, H]
    # merge SVG shapes with the same paint into one freeform; keep moving ones apart
    mv0 = mo.movers(cap, PAR, d['slide']); mvS = [mo.movers(c, PAR, d['slide']) for c in d['steps']]; loops = {int(k): v for k, v in d['loops'].items()}; allm = mv0 | set().union(*mvS) | set(loops) if mvS else mv0 | set(loops)
    unit = lambda it: next((a for a in it['anc'] if a in allm and a != d['slide']), None); merged = []
    for it in items:
        it['u'] = unit(it); it['rc'] = mo.recolor(cap, it) if it['k'] in ('box', 'shape') else None; it['rcs'] = next(((k + 1, q) for k, c in enumerate(d['steps']) for q in [mo.recolor(c, it)] if q), None)
        if it['k'] == 'shape':
            q = merged[-1] if merged else None
            if q and q['k'] == 'shape' and q['svg'] == it['svg'] and all(q[k] == it[k] for k in ('u', 'fill', 'st', 'sw', 'dash', 'o', 'rc', 'cap')) and q.get('gone') == it.get('gone') and q.get('born') == it.get('born') and not it.get('motion') and not q.get('motion') and len(q['all']) < 60: q['all'].append(it); continue
            it['all'] = [it]
        merged.append(it)
    items = merged
    # backdrop: first object that covers the whole slide, else the page colour
    bi = next((k for k, it in enumerate(items[:14]) if mo.covers(it, W, H)), None); lead = items[:bi] if bi is not None else []
    if bi is not None and all(z.get('sc') or mo.covers(z, W, H) for z in lead): last = max(k for k, it in enumerate(items) if mo.covers(it, W, H) and k <= bi + 6 and all(mo.covers(q, W, H) or k2 >= k for k2, q in enumerate(items[bi:k + 1], bi))); back = items[last]; items = items[last + 1:]
    else: back = dict(cid=-1, anc=[], k='box', r=full, rot=0, c=dict(h=('@' if TC else '') + d['root'], a=1), g=None, a=1, rad=0, bw=0, bc=None, sh='', nm='Background', sc=True, u=None, rc=None, rcs=None)
    bf = gfill(back['g'], back['a']) if back.get('g') else fill(back['c']); bg = s.s._element.find(p_ + 'cSld'); mk = lambda f: bg.insert(0, X(f'<p:bg><p:bgPr>{f}<a:effectLst/></p:bgPr></p:bg>'))
    if cont:
        # the background picture is the last frame of the previous scene; this slide's own backdrop covers it in the editor
        _, rid = s.s.part.get_or_add_image_part(str(IMG / f'plate{d["n"]}a.jpg')); mk(f'<a:blipFill dpi="0" rotWithShape="1"><a:blip r:embed="{rid}"/><a:srcRect/><a:stretch><a:fillRect/></a:stretch></a:blipFill>')
        i = s.pic('Previous scene', f'plate{d["n"]}b.jpg', full); s.on(i, 'appear', V, 1); i = s.shape('Backdrop', full, RECT, bf, ln(None, 0)); q = mo.analyse(mo.traj(cap, back['cid'], PAR, d['slide'], False), False) if back['cid'] >= 0 and str(back['cid']) in cap['rec'] else None; rc = back.get('rc')
        ft_ = q['fade'] if q and q['fade'] else (0, rc[2]) if rc else None; s.on(i, 'fade', V + (ft_[0] if ft_ else 0), ft_[1]) if ft_ else s.on(i, 'appear', V, 1)
    else: mk(bf)
    # transition: what the slide elements themselves do
    kind, ms, dr = 'fade', TR, ''
    if n and not cont:
        sr = cap['rec'].get(str(d['slide'])); 
        if sr and not cont:
            x0, y0 = [sr[0][mo.F[k]] - sr[-1][mo.F[k]] for k in ('x', 'y')]; mvx = [q[0] for q in sr if q[0] > 0]
            via = len({(round(q[mo.F['x']]), round(q[mo.F['y']])) for q in sr if q[0] > 0 and W * .02 < abs(q[mo.F['x']] - sr[-1][mo.F['x']]) + abs(q[mo.F['y']] - sr[-1][mo.F['y']]) < max(abs(x0), abs(y0)) * .98}) > 1  # seen on the way, not just put in place
            if via and (abs(x0) > W * .3 or abs(y0) > H * .3): kind = 'push'; dr = f' dir="{"l" if x0>W*.3 else "r" if x0<-W*.3 else "u" if y0>0 else "d"}"'; ms = max(250, min(1500, (mvx[-1] if mvx else 600)))
            else:
                ops = [q[0] for q in sr if .03 < float(q[3]) < .97]; ms = max(150, min(350, ops[-1] - ops[0])) if len(ops) > 1 else 0
                if not ms: kind = 'none'  # the web deck cuts
        else: kind = 'none'
    wait0 = -V if cont else ms if kind == 'push' else TR if kind == 'fade' else 0  # with a carried-over scene everything waits for the hidden set-up, so text and scene keep their distance in time
    # the scene goes on while the slide itself travels in: its content travels with it
    sr = cap['rec'].get(str(d['slide'])) if cont else None; d['slides_in'] = bool(sr and (abs(sr[0][mo.F['x']] - sr[-1][mo.F['x']]) > W * .3 or abs(sr[0][mo.F['y']] - sr[-1][mo.F['y']]) > H * .3))
    # units in paint order
    runs = []
    for it in items:
        key = (it['u'], bool(it.get('sc')), it.get('gone'), it.get('born')) if it['k'] != 'video' and it['u'] is not None and not it['rc'] and not it['rcs'] and not it.get('motion') else None
        if runs and key and runs[-1][0] == key: runs[-1][1].append(it)
        else: runs.append((key, [it]))
    for key, its in runs:
        it = its[0]; u = it['u']; scene = bool(it.get('sc')); a0 = [a for a in it['anc'] if a in mv0 and a != d['slide']]; ent = a0[0] if a0 else d['slide'] if d['slides_in'] and not scene else None; stp = next(((k + 1, a) for k, m in enumerate(mvS) for a in it['anc'] if a in m and a != d['slide']), None); lp = next((a for a in it['anc'] if a in loops), None); rc = it['rc']; under = None
        i_first = s.i + 1
        def make(over=None):
            if len(its) == 1:
                ti = it['k'] == 'text' and it['tag'] in ('H1', 'H2', 'H3') and not s.titled; s.titled |= ti; i, b = prim(s, it, title=ti, over=over); return i, b
            i, g = s.group(next((' '.join(z['lines']) for z in its if z['k'] == 'text'), it.get('nm', 'Group'))); [prim(s, z, g) for z in its]; return i, s.close(g)
        if it.get('motion'):  # SMIL dot travelling along a path
            m = it['motion']; q = dict(tag='path', at=dict(d=m['d']), m=m['m']); P = path_of(q); x0, y0 = P[0][1][0]; r = bbox(path_of(it)); r = [x0 - r[2] / 2, y0 - r[3] / 2, r[2], r[3]]; i = s.shape('Dot', r, '<a:prstGeom prst="ellipse"><a:avLst/></a:prstGeom>', fill(it['fill']), ln(None, 0)); f = lambda p: f'{(p[0]-x0)/W:.5f} {(p[1]-y0)/H:.5f}'; dd = 'M 0 0' + ''.join(' L ' + f(p[0]) if o == 'lineTo' else ' C ' + ' '.join(map(f, p)) if o == 'curveTo' else '' for o, p in P[1:])
            t0 = 0
            if ent is not None: R = mo.analyse(mo.traj(cap, ent, PAR, d['slide'], not scene), not scene); t0 = max(0, (R['fade'][0] if R and R['fade'] else 0) - TR)
            s.on(i, 'appear', t0 + m['begin'], 1); s.on(i, 'path', t0 + m['begin'] + 5, m['dur'], d=dd, loop='go' if m['rep'] else None); continue
        R = mo.analyse(mo.traj(cap, ent, PAR, d['slide'], not scene), not scene) if ent is not None and scene else None; spin = bool(scene and cont and R and R['rot'] and max(abs(q[1]) for q in R['rot']) > .12)
        if rc and scene and not cont: rc = None
        if rc: i0, b0 = make(dict(h='%02X%02X%02X' % tuple(int(v) for v in rc[0][:3]), a=rc[0][3])); under = i0
        ck = it['rcs'] if not rc else None
        if ck: under, b0 = make(dict(h='%02X%02X%02X' % tuple(int(v) for v in ck[1][0][:3]), a=ck[1][0][3]))
        i, b = make()
        if i is None: continue
        hops = []  # clicks that move this object later on
        for k, m in enumerate(mvS):
            if it.get('gone') and k + 1 >= it['gone']: break
            for a in it['anc']:
                if a in m and a != d['slide']:
                    tr = mo.traj(d['steps'][k], a, PAR, d['slide'], not scene); p, q = tr[0], tr[-1]; seen = p[6] > .25 * max(q[6], .02) and not mo.wipe(tr); far = math.hypot(p[1] - q[1], p[2] - q[2])
                    if not seen or far > 12 or abs(p[5] - q[5]) > 1.5 or abs(p[3] / (q[3] or 1) - 1) > .03 or mo.wipe(tr): hops.append((k + 1, a, seen, p[1] - q[1], p[2] - q[2]))
                    break
        bn = it.get('born') or 0; hops = [h for h in hops if h[0] > bn or (h[0] == bn and not h[2])] if bn else hops  # before its own click an object is not there, so it has nothing to move away from
        placed = lambda q, j: [q[0] + sum(h[3] for h in hops[j:] if h[2]), q[1] + sum(h[4] for h in hops[j:] if h[2]), *q[2:]]  # where it rests after its j-th move: turning and scaling happen around that place, not around the last one
        bF = b; b = placed(b, 0); b0 = placed(b0, 0) if under else None
        if spin:  # rotate a stand-in, then swap in the clean object: the end position is exact in every player
            i0m = i; clean, _ = make(); t = effects(s, [i], b, ent, d, scene, cont, tcolor=rc); t = max(t, V + rc[1] + rc[2] if rc else 0); s.on(clean, 'appear', t + 10, 1); s.on(i, 'vanish', t + 40, 1)
            if under: t2 = effects(s, [under], b0, ent, d, scene, cont); s.on(under, 'vanish', t + 20, 1)
            i = clean; end = t + 60
            for f in s.fx:
                if f['kind'] == 'path' and f['i'] == i0m and f['at'] >= t - 40 and f.get('d', '').startswith('M 0 0 L') and not f.get('loop') and f['dur'] == 40000: f['i'] = clean; f['at'] = int(end)
            s.fx = [f for f in s.fx if not (under and f['kind'] == 'path' and f['i'] == under)]
        elif rc:
            if ent is None: 
                if cont and scene: s.on(under, 'appear', V, 1)
                s.on(i, 'fade', max(0, rc[1] - (0 if cont and scene else wait0)) + (V if cont and scene else 0), rc[2]); s.on(under, 'vanish', max(0, rc[1] - (0 if cont and scene else wait0)) + rc[2] + (V if cont and scene else 0) + 20, 1); end = rc[1] + rc[2]
            else: effects(s, [under], b0, ent, d, scene, cont); end = effects(s, [i], b, ent, d, scene, cont, tcolor=rc); s.on(under, 'vanish', max(end, rc[1] + rc[2]) + 20, 1)
        elif ent is not None: end = effects(s, [i], b, ent, d, scene, cont)
        elif stp is None and cont and not scene: s.on(i, 'fade', 60, 300); end = 360
        elif cont and scene and it['cid'] not in {z['cid'] for z in (J['slides'][n - 1]['items'] if n else [])}: s.on(i, 'fade', V, 400); end = 600
        elif cont and scene and it['cid'] in d.get('live', []): s.on(i, 'appear', V, 1); end = V
        else: end = 0
        made = [x for x in range(i_first, s.i + 1)]
        if ck and not hops and not ck[1] is None:  # only the colour changes with the click
            s.on(i, 'fade', ck[1][1], ck[1][2], ck[0]); s.on(under, 'vanish', ck[1][1] + ck[1][2] + 20, 1, ck[0])
            for f in s.fx:
                if f['i'] == i and not f['step']: f['i'] = under
        elif hops:
            if not hops[0][2]: s.fx = [f for f in s.fx if f['i'] not in made]  # it only becomes visible with this click
            rest = [sum(h[3] for h in hops[j:] if h[2]) for j in range(len(hops) + 1)], [sum(h[4] for h in hops[j:] if h[2]) for j in range(len(hops) + 1)]
            def shift(fs, dx, dy):
                if abs(dx) + abs(dy) < 1: return
                for f in fs:
                    if f['kind'] != 'move': f.update(kind='move', v=0, fade=(0, f['dur']) if f['kind'] == 'fade' else None, show=0, rot=None, keys=None)
                    K = f['keys'] = f.get('keys') or dict(tm=[0, 100000], dx=[0, 0], dy=[0, 0], sx=[1, 1], sy=[1, 1]); K['dx'] = [x + dx for x in K['dx']]; K['dy'] = [y + dy for y in K['dy']]
            if hops[0][2]:  # until the click it stands where the web deck had it
                old = [f for f in s.fx if f['i'] in made and f['kind'] in ('move', 'fade', 'appear', 'wipe')] if not bn else []; s.fx = [f for f in s.fx if not bn or f['i'] not in made]
                if not old: s.on(i, 'move', 0, 1, bn, v=0, fade=None, show=0, rot=None, keys=None); old = [s.fx[-1]]
                shift(old, rest[0][0], rest[1][0])
            for j, (k, a, seen, *_) in enumerate(hops):
                n0 = len(s.fx); bj = placed(bF, j + 1); z = effects(s, [i], bj, a, d, scene, False, step=k, tcolor=ck[1] if ck and ck[0] == k else None); shift(s.fx[n0:], rest[0][j + 1], rest[1][j + 1])
                if ck and ck[0] == k: effects(s, [under], bj, a, d, scene, False, step=k); s.on(under, 'vanish', max(z, ck[1][1] + ck[1][2]) + 20, 1, k)
        if it.get('born') and not any(f['i'] in made and f['step'] == it['born'] for f in s.fx): s.fx = [f for f in s.fx if f['i'] not in made]; s.on(i, 'fade' if not it.get('gone') else 'appear', 0, 200, it['born'])
        if it.get('gone'):
            g = it['gone']; tr = next((mo.traj(d['steps'][g - 1], a, PAR, d['slide'], not scene) for a in it['anc'] if a in mvS[g - 1]), None); op = [q[0] for q in tr or [] if .03 < q[6] < .97 * max(.02, tr[0][6])]; s.on(i, 'vanish', op[0] if op else 0, max(60, op[-1] - op[0]) if op else 1, g)
        if lp is not None: loop(s, [i], b, lp, loops[lp], end + 20 + (0 if end else loops[lp]['delay']), d)
    el = s.s._element; old = el.find(p_ + 'timing'); 
    if old is not None: el.remove(old)
    t = transition(kind, ms, dr); idx = list(el).index(el.find(p_ + 'clrMapOvr')) + 1
    if t: el.insert(idx, etree.fromstring(t)); idx += 1
    for i, settings in s.videos.items():
        if settings['autoplay']:
            length = settings['duration']
            s.on(i, 'play', step=settings['step'], dur=length if isinstance(length, int) else 1)
    tm = timing(s)
    if tm: el.insert(idx, X(tm))
    if d.get('notes'): s.s.notes_slide.notes_text_frame.text = d['notes']
    pos = {}
    for x in s.t.iter(p_ + 'sp', p_ + 'pic', p_ + 'grpSp', p_ + 'graphicFrame'):
        q = x.find('.//' + p_ + 'cNvPr'); f = x.find(p_ + 'xfrm') if x.tag.endswith('graphicFrame') else x[1].find(a_ + 'xfrm')
        if f is not None: pos[int(q.get('id'))] = [int(f.find(a_ + 'off').get('x')), int(f.find(a_ + 'off').get('y')), int(f.find(a_ + 'ext').get('cx')), int(f.find(a_ + 'ext').get('cy'))]
    for o in s.log: o['xfrm'] = pos.get(o['id']); o['grp'] = next((int(g.find('.//' + p_ + 'cNvPr').get('id')) for g in s.t.iter(p_ + 'grpSp') if any(z.get('id') == str(o['id']) for z in g[2:] for z in z.iter(p_ + 'cNvPr'))), None)
    BJ.append(dict(n=d['n'], objs=s.log, videos=s.videos, thin=s.thin, back=back['cid'], covered=[z['cid'] for z in d['items'] if mo.covers(z, W, H)] if back['cid'] >= 0 else [], plates=bool(cont), transition=kind, transition_ms=ms if kind != 'none' else 0, base=0 if cont else wait0, lead=V if cont else 0, clicks=len(d['steps']), fx=[dict(i=f['i'], kind=f['kind'], at=f['at'], dur=f['dur'], step=f['step'], loop=bool(f.get('loop'))) for f in s.fx]))
tp = [r.target_part for r in M.part.rels.values() if r.reltype.endswith('/theme')][0]; t = tp.blob.decode(); THEME.update(hlink=THEME['accent1'], folHlink=THEME['accent2'])
if TC: THEME = {k: TPL['colors'].get(k) or TPL['colors']['accent1'] for k in th.SLOTS}; [M._element.find(p_ + 'clrMap').set(k, v) for k, v in TPL['clrMap'].items()]
for k, v in THEME.items(): t = re.sub(rf'<a:{k}>.*?</a:{k}>', f'<a:{k}><a:srgbClr val="{v}"/></a:{k}>', t, flags=re.S)
t = re.sub(r'(<a:majorFont>\s*<a:latin typeface=")[^"]*', lambda m: m[1] + esc(MAJ), t); t = re.sub(r'(<a:minorFont>\s*<a:latin typeface=")[^"]*', lambda m: m[1] + esc(MIN), t); tp._blob = t.encode()
if EMB and not A.no_embed:
    pe = prs.part._element; RT = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/font'; o = ''; k = 0
    for fam, fs in EMB.items():
        o += f'<p:embeddedFont><p:font typeface="{esc(fam)}"/>'
        for tag, sub in (('regular', 'Regular'), ('bold', 'Bold'), ('italic', 'Italic'), ('boldItalic', 'Bold Italic')):
            f = next((p for q, p in fs if q == sub), None)
            if f: k += 1; rid = prs.part.relate_to(Part(PackURI(f'/ppt/fonts/font{k}.fntdata'), 'application/x-fontdata', prs.part.package, ft.eot(f, fam, sub)), RT); o += f'<p:{tag} r:id="{rid}"/>'
        o += '</p:embeddedFont>'
    pe.find(p_ + 'notesSz').addnext(X(f'<p:embeddedFontLst>{o}</p:embeddedFontLst>')); pe.set('saveSubsetFonts', '1'); pe.set('embedTrueTypeFonts', '1')
low = []
if TC:  # new colours may bring text and its background too close together
    for d, q in zip(J['slides'], BJ):
        for k, i in enumerate(d['items']):
            z = next((z for z in i.get('runs', []) if z.get('t', '').strip()), None)
            if i['k'] != 'text' or not z: continue
            x, y = i['r'][0] + i['r'][2] / 2, i['r'][1] + i['r'][3] / 2; b = next((o['c']['h'] for o in reversed(d['items'][:k]) if o['k'] == 'box' and o.get('c') and o['c']['a'] > .9 and o['r'][0] <= x <= o['r'][0] + o['r'][2] and o['r'][1] <= y <= o['r'][1] + o['r'][3]), '@' + d['root']); c0, c1 = th.contrast(z['c'].lstrip('@'), b.lstrip('@')), th.contrast(real(z['c']), real(b)); lim = 3 if z['fs'] * PT >= 18 else 4.5
            if c1 < lim <= c0: low.append(dict(slide=d['n'], id=next((o['id'] for o in q['objs'] if o['cid'] == i['cid'] and o['k'] == 'text'), None), el=i.get('nm', ''), before=round(c0, 2), after=round(c1, 2)))
prs.save(A.out); print(f'{A.out}: {len(J["slides"])} slides, {os.path.getsize(A.out)//1024} KB; fonts embedded: {list(EMB) if not A.no_embed else "none"}')
for m in FMSG + lost: print('  note:', m)
if TPL:
    print(f"template: {A.template}, master {TPL['chosen']} \"{TPL['name']}\" ({TPL['reason']}); taken over: {MODE}" + (f"; headings {TPL['major']}, body {TPL['minor']}" if TF else ''))
    for h, m in CMAP.items(): print(f'  {h} -> {m[0]}' + (f' (brightness kept: {m[3]})' if m[1] != 100000 else f' ({m[3]})'))
    for h, w in CKEEP.items(): print(f'  {h} stays: {w}')
    for (h, w), l in CPROT.items(): print(f'  {h} stays on {len(l)} object(s): {w}')
    for l in low: print(f"  WARNING slide {l['slide']}: {l['el']} has a contrast of {l['after']} with the template colours (was {l['before']})")
up = sum(t['raised'] for q in BJ for t in q['thin']); up and print(f'  note: {up} line(s) thinner than {A.min_line} pt were raised to {A.min_line} pt')
json.dump(dict(out=os.path.basename(A.out), sha256=hashlib.sha256(open(A.out, 'rb').read()).hexdigest(), run=J.get('run', {}).get('id', ''), w=W, h=H, emu=[12192000, e(H)], min_line_pt=A.min_line, embedded=list(EMB) if not A.no_embed else [], font_notes=FMSG, major=MAJ, minor=MIN, notes=lost, low_contrast=low, fades=TR, font_map=dict(x.split('=', 1) for x in A.font_map),
    template=dict({k: TPL[k] for k in ('file', 'sha256', 'masters', 'chosen', 'name', 'reason', 'major', 'minor')}, mode=MODE, colors=[dict(hex=h, slot=m[0], result=m[3], tint=m[1] != 100000) for h, m in CMAP.items()], kept=[dict(hex=h, reason=w) for h, w in CKEEP.items()], protected=[dict(hex=h, reason=w, where=l[:12]) for (h, w), l in CPROT.items()], fonts_kept=[dict(family=f, reason=w) for f, w in KEPTF.items()]) if TPL else None, slides=BJ), open(WK / 'build.json', 'w', encoding='utf-8'), ensure_ascii=False)
