"""Reads what is really in a .pptx (objects, text, fonts, the main animation sequence) and works out what is on screen at any click and time.

It knows nothing about build.py: it follows the timing tree the way PowerPoint does. One click = one group in the main sequence that waits
for a click, however many effects run in it."""
import colorsys, math, re
from pptx import Presentation
A = '{http://schemas.openxmlformats.org/drawingml/2006/main}'; P = '{http://schemas.openxmlformats.org/presentationml/2006/main}'
KIND = {'sp': 'shape', 'pic': 'picture', 'grpSp': 'group', 'graphicFrame': 'table', 'cxnSp': 'shape'}
class Slide:
    def __init__(s, sl, W, H, emu, theme, colors=None):
        s.colors = colors or {}; s.W, s.H, s.k = W, H, W / emu[0]; s.el = sl._element; s.shapes = {}; s.theme = theme; s.order = []; s._walk(s.el.find(f'{P}cSld/{P}spTree'), None); s.clicks = []; s.auto = []; s.faults = []; s._timing()
        t = s.el.find(f'.//{P}transition'); s.transition = (list(t)[0].tag.rsplit('}', 1)[1] if t is not None and len(t) else None)
        s.first = {}
        for g in [s.auto, *s.clicks]:
            for f in sorted(g, key=lambda f: f['at']):
                for b in f['b']:
                    if b['k'] == 'set' and f['id'] not in s.first: s.first[f['id']] = b['v']
    def _walk(s, tree, par):
        for x in tree:
            t = x.tag.rsplit('}', 1)[-1]
            if t not in KIND: continue
            q = x.find(f'./*/{P}cNvPr'); i = int(q.get('id')); f = x.find(P + 'xfrm') if t == 'graphicFrame' else x.find(P + ('grpSpPr' if t == 'grpSp' else 'spPr') + '/' + A + 'xfrm'); r = None
            if f is not None and f.find(A + 'off') is not None: o, e = f.find(A + 'off'), f.find(A + 'ext'); r = [int(o.get('x')) * s.k, int(o.get('y')) * s.k, int(e.get('cx')) * s.k, int(e.get('cy')) * s.k]
            runs = []
            if t != 'grpSp':
                for z in x.iter(A + 'r', A + 'br'):
                    if z.tag == A + 'br': runs.append(dict(t='\n')); continue
                    p = z.find(A + 'rPr'); l = p.find(A + 'latin') if p is not None else None; g = lambda n: (lambda q: s.face(q.get('typeface')) if q is not None else None)(p.find(A + n)) if p is not None else None
                    runs.append(dict(t=z.findtext(A + 't') or '', face=s.face(l.get('typeface')) if l is not None else s.face('+mn-lt'), raw=l.get('typeface') if l is not None else None, ea=g('ea'), cs=g('cs'), b=p is not None and p.get('b') == '1', i=p is not None and p.get('i') == '1', sz=int(p.get('sz') or 1800) / 100 if p is not None else 18, spc=int(p.get('spc') or 0) / 100 if p is not None else 0, c=s.colour(p.find(A + 'solidFill')) if p is not None else None))
            bp = x.find(f'{P}txBody/{A}bodyPr'); kind = KIND[t]
            if kind == 'picture' and x.find('.//' + A + 'videoFile') is not None:
                kind = 'video'
            if kind == 'shape' and any(z['t'].strip() for z in runs): kind = 'text'
            al = x.find(f'{P}txBody/{A}p/{A}pPr'); ln = x.find(f'{P}spPr/{A}ln')
            s.shapes[i] = dict(id=i, name=q.get('name'), kind=kind, r=r, rot=int(f.get('rot') or 0) / 60000 if f is not None else 0, runs=runs, text=''.join(z['t'] for z in runs), par=par, wrap=bp.get('wrap') if bp is not None else None, al=al.get('algn') if al is not None else None, line=int(ln.get('w') or 0) / 12700 if ln is not None and ln.find(A + 'noFill') is None else 0, xml=x, fill=s.colour(x.find(f'{P}spPr/{A}solidFill'))); s.order.append(i)
            if t == 'grpSp': s._walk(x, i)
    def colour(s, f):
        """hex of a solid fill, theme colours resolved"""
        if f is None or not len(f): return None
        e = f[0]; h = e.get('val') if e.tag == A + 'srgbClr' else s.colors.get(e.get('val')); m = e.find(A + 'lumMod'); o = e.find(A + 'lumOff')
        if h and m is not None: H_, l, S_ = colorsys.rgb_to_hls(*(int(h[i:i + 2], 16) / 255 for i in (0, 2, 4))); h = '%02X%02X%02X' % tuple(round(v * 255) for v in colorsys.hls_to_rgb(H_, max(0, min(1, l * int(m.get('val')) / 1e5 + (int(o.get('val')) / 1e5 if o is not None else 0))), S_))
        return h.upper() if h else None
    def face(s, n): return s.theme.get(n, n)
    def _timing(s):
        m = next((c for c in s.el.iter(P + 'cTn') if c.get('nodeType') == 'mainSeq'), None)
        if m is None: return
        num = lambda v: 0 if v in (None, 'indefinite') else int(v)
        def leaf(x, at):
            t = x.tag.rsplit('}', 1)[1]; c = x.find('.//' + P + 'cTn'); d = c.find(f'{P}stCondLst/{P}cond'); b = dict(k=t, at=at + num(d.get('delay') if d is not None else 0), dur=num(c.get('dur'))); q = x.find('.//' + P + 'spTgt'); b['id'] = int(q.get('spid')) if q is not None else None; n = [z.text for z in x.iter(P + 'attrName')]
            if t == 'set': b['v'] = next(x.iter(P + 'strVal')).get('val'); b['k'] = 'set' if 'style.visibility' in n else 'other'
            elif t == 'animEffect': b['io'] = x.get('transition'); b['f'] = x.get('filter')
            elif t == 'anim': b['attr'] = n[0]; b['tav'] = [(int(v.get('tm')) / 100000, v.find('.//' + P + 'strVal').get('val')) for v in x.iter(P + 'tav') if v.find('.//' + P + 'strVal') is not None]
            elif t == 'animRot': b['by'] = int(x.get('by') or 0) / 60000; b['ease'] = (num(c.get('accel')) / 1e5, num(c.get('decel')) / 1e5)
            elif t == 'animMotion': b['path'] = x.get('path')
            elif t == 'animScale': z = x.find(P + 'by'); b['by'] = int(z.get('x')) / 100000 if z is not None else 1
            return b
        def effects(node, at, out):
            for x in (node.find(P + 'childTnLst') if node.find(P + 'childTnLst') is not None else []):
                c = x.find(P + 'cTn')
                if c is None: continue
                d = [q.get('delay') for q in c.findall(f'{P}stCondLst/{P}cond')]; a = at + max([num(v) for v in d] or [0])
                if c.get('presetClass') or c.get('nodeType') in ('clickEffect', 'withEffect', 'afterEffect'):
                    b = [leaf(y, a) for y in (c.find(P + 'childTnLst') if c.find(P + 'childTnLst') is not None else [])]; out.append(dict(node=c.get('nodeType'), cls=c.get('presetClass'), preset=c.get('presetID'), at=a, rep=c.get('repeatCount'), id=next((q['id'] for q in b if q['id']), None), b=b)); continue
                effects(c, a, out)
        for x in m.find(P + 'childTnLst'):
            c = x.find(P + 'cTn'); cond = c.findall(f'{P}stCondLst/{P}cond'); click = any(q.get('delay') == 'indefinite' for q in cond) and not any(q.get('evt') == 'onBegin' for q in cond); out = []; effects(c, 0, out); nc = sum(f['node'] == 'clickEffect' for f in out)
            if click:
                s.clicks.append(out)
                if nc != 1: s.faults.append(f'click {len(s.clicks)}: the group waits for a click but holds {nc} effects marked as the one that is clicked')
                elif out[0]['node'] != 'clickEffect': s.faults.append(f'click {len(s.clicks)}: the clicked effect is not the first one of its group')
            else:
                (s.auto if not s.clicks else s.clicks[-1]).extend(out)
                if nc: s.faults.append('an effect marked as clicked sits in a group that starts by itself')
            for f in out:
                if f['id'] not in s.shapes: s.faults.append(f'an effect points at object {f["id"]}, which does not exist')
    def at(s, step, t=None):
        """{id: dict(vis, op, x, y, w, h, rot)} after `step` clicks, t ms after the last of them (None: when everything has finished). x, y = centre in px"""
        o = {}
        for i, q in s.shapes.items():
            if q['r']: o[i] = dict(vis=s.first.get(i) != 'visible', op=1.0, x=q['r'][0] + q['r'][2] / 2, y=q['r'][1] + q['r'][3] / 2, w=q['r'][2], h=q['r'][3], rot=q['rot'], dx=0, dy=0)
        for g, G in enumerate([s.auto, *s.clicks][:step + 1]):
            now = t if g == step and t is not None else 1e9; B = sorted(((b, f) for f in G for b in f['b'] if b['at'] <= now), key=lambda z: z[0]['at'])
            for b, f in B:
                q = o.get(b['id']); 
                if q is None: continue
                r = s.shapes[b['id']]['r']; d = b['dur'] or 1; u = min(1, (now - b['at']) / d); k = b['k']
                if f['rep'] == 'indefinite': u = 0 if now >= 1e9 else ((now - b['at']) % d) / d
                if k == 'set': q['vis'] = b['v'] == 'visible'; q['op'] = 1.0 if q['vis'] else q['op']
                elif k == 'animEffect': q['op'] = u if b['io'] == 'in' else 1 - u
                elif k == 'anim' and b['tav']:
                    T = b['tav']; j = next((n for n in range(1, len(T)) if T[n][0] >= u), len(T) - 1); a, c = T[max(0, j - 1)], T[j]; z = 1 if c[0] == a[0] else max(0, min(1, (u - a[0]) / (c[0] - a[0]))); f_ = lambda v: s.val(v, b['attr']); v = f_(a[1]) + (f_(c[1]) - f_(a[1])) * z
                    if b['attr'] == 'ppt_x': q['x'] = r[0] + r[2] / 2 + v * s.W
                    elif b['attr'] == 'ppt_y': q['y'] = r[1] + r[3] / 2 + v * s.H
                    elif b['attr'] == 'ppt_w': q['w'] = r[2] * v
                    elif b['attr'] == 'ppt_h': q['h'] = r[3] * v
                elif k == 'animRot': ac, de = b.get('ease', (0, 0)); q['rot'] += b['by'] * u
                elif k == 'animMotion' and b.get('path') and f['rep'] != 'indefinite' and b['dur'] < 30000: v = s.path(b['path'], u); q['dx'], q['dy'] = v[0] * s.W, v[1] * s.H
        for i, q in o.items(): q['x'] += q['dx']; q['y'] += q['dy']; q['vis'] = q['vis'] and q['op'] > .02
        for i in s.order:  # a group carries its children
            p = s.shapes[i]['par']
            if p in o and i in o: g, z, r = o[p], o[i], s.shapes[p]['r']; z['vis'] = z['vis'] and g['vis']; z['op'] *= g['op']; kx, ky = g['w'] / (r[2] or 1), g['h'] / (r[3] or 1); vx, vy = (z['x'] - r[0] - r[2] / 2) * kx, (z['y'] - r[1] - r[3] / 2) * ky; a = math.radians(g['rot'] - s.shapes[p]['rot']); z['x'], z['y'] = g['x'] + vx * math.cos(a) - vy * math.sin(a), g['y'] + vx * math.sin(a) + vy * math.cos(a); z['w'] *= kx; z['h'] *= ky; z['rot'] += g['rot'] - s.shapes[p]['rot']
        return o
    @staticmethod
    def val(v, attr):
        m = re.match(r'#ppt_[xywh]([+-][\d.]+)?(?:\*([\d.]+))?$', v)
        if not m: return 0 if attr in ('ppt_x', 'ppt_y') else 1
        return float(m[1] or 0) if attr in ('ppt_x', 'ppt_y') else float(m[2] or 1)
    @staticmethod
    def path(p, u):
        n = [float(x) for x in re.findall(r'-?\d*\.?\d+(?:e-?\d+)?', p)]; q = list(zip(n[::2], n[1::2])); return q[-1] if u >= 1 or len(q) < 2 else (lambda k: (q[int(k)][0] + (q[min(int(k) + 1, len(q) - 1)][0] - q[int(k)][0]) * (k % 1), q[int(k)][1] + (q[min(int(k) + 1, len(q) - 1)][1] - q[int(k)][1]) * (k % 1)))(u * (len(q) - 1))
def fonts_of(prs):
    from lxml import etree
    t = next(r.target_part.blob for r in prs.slide_master.part.rels.values() if r.reltype.endswith('/theme')); x = etree.fromstring(t); g = lambda w, k: (lambda q: q.get('typeface') if q is not None else '')(x.find(f'.//{A}{w}Font/{A}{k}'))
    return {'+mj-lt': g('major', 'latin'), '+mn-lt': g('minor', 'latin'), '+mj-ea': g('major', 'ea'), '+mn-ea': g('minor', 'ea'), '+mj-cs': g('major', 'cs'), '+mn-cs': g('minor', 'cs')}
def colors_of(prs):
    from lxml import etree
    t = next(r.target_part.blob for r in prs.slide_master.part.rels.values() if r.reltype.endswith('/theme')); c = {e.tag.rsplit('}', 1)[1]: (e[0].get('val') if e[0].tag == A + 'srgbClr' else e[0].get('lastClr')) for e in etree.fromstring(t).find(f'.//{A}clrScheme')}; m = prs.slide_master._element.find(P + 'clrMap').attrib
    return {**c, **{k: c.get(v) for k, v in m.items()}}
def load(path, W=None):
    prs = Presentation(str(path)); emu = (prs.slide_width, prs.slide_height); W = W or 1920; th = fonts_of(prs); co = colors_of(prs); return prs, [Slide(s, W, W * emu[1] / emu[0], emu, th, co) for s in prs.slides]
