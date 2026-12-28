"""Turn recorded frames into PowerPoint-sized motion: offsets from the final position, few keyframes."""
import math, re
F = dict(t=0, tr=1, ro=2, op=3, clip=4, dash=5, vis=6, disp=7, bg=8, fill=9, x=10, y=11, w=12, h=13)
def mat(s):
    m = re.match(r'matrix\(([^)]+)\)', s or ''); 
    if m: a, b, c, d, *_ = map(float, m[1].split(','))
    else:
        m = re.match(r'matrix3d\(([^)]+)\)', s or '')
        if not m: return 0, 1, 1
        v = list(map(float, m[1].split(','))); a, b, c, d = v[0], v[1], v[4], v[5]
    return math.degrees(math.atan2(b, a)), math.hypot(a, b), math.hypot(c, d)
def rgba(s):
    m = re.search(r'rgba?\(([^)]+)\)', s or '')
    if not m: return None
    v = [float(x) for x in re.split(r'[ ,/]+', m[1].strip()) if x]; return tuple(v[:3]) + ((v[3] if len(v) > 3 else 1),)
def sample(rec, t):
    """row at time t (ms); numbers interpolated"""
    if t <= rec[0][0]: return rec[0]
    for a, b in zip(rec, rec[1:]):
        if b[0] >= t:
            u = (t - a[0]) / ((b[0] - a[0]) or 1); r = list(b if u > .5 else a)
            for k in (F['x'], F['y'], F['w'], F['h']): r[k] = a[k] + (b[k] - a[k]) * u
            r[F['op']] = float(a[3]) + (float(b[3]) - float(a[3])) * u; return r
    return rec[-1]
def num(s): 
    m = re.match(r'-?[\d.]+', s or ''); return float(m[0]) if m else 0
def self_moves(cap, cid, parents, slide):
    """does this element move/fade by itself (and not only because its parent does)?"""
    r = cap['rec'].get(str(cid))
    if not r or cid == slide: return False
    a = {}
    for k in ('tr', 'ro', 'op', 'clip', 'dash'): a[k] = {q[F[k]] for q in r if q[F['t']] >= 0 or q is r[0]}
    if len(a['tr']) > 1:
        m = [mat(x) for x in a['tr']]; xs = [q for q in r]; 
        if max(q[F['x']] for q in xs) - min(q[F['x']] for q in xs) > .6 or max(q[F['y']] for q in xs) - min(q[F['y']] for q in xs) > .6 or max(z[0] for z in m) - min(z[0] for z in m) > .15 or max(z[1] for z in m) - min(z[1] for z in m) > .004 or max(z[2] for z in m) - min(z[2] for z in m) > .004: return True
    if len(a['ro']) > 1 or len(a['clip']) > 1 or len(a['dash']) > 1: return True
    ops = [float(x) for x in a['op']]
    if max(ops) - min(ops) > .03: return True
    vis = [q[F['vis']] for q in r]; 
    # layout animation (left/top/width): moves although no ancestor is recorded as moving
    p = parents.get(str(cid)); 
    while p is not None and str(p) not in cap['rec']: p = parents.get(str(p))
    if p is None or p == slide:
        off = lambda q: (q[F['x']] + q[F['w']] / 2, q[F['y']] + q[F['h']] / 2, q[F['w']], q[F['h']])
        rs = r
        if p == slide and str(slide) in cap['rec']:
            s = cap['rec'][str(slide)]; o0 = [off(q) for q in r]; o1 = [off(sample(s, q[0])) for q in r]; v = [(a_[0] - b_[0], a_[1] - b_[1], a_[2], a_[3]) for a_, b_ in zip(o0, o1)]
        else: v = [off(q) for q in rs]
        if any(max(c) - min(c) > 1.5 for c in zip(*v)) and rs[-1][F['w']] > 0: return True
    return False
def chain(cid, parents, stop=None):
    out = []; p = cid
    while p is not None and p != stop: out.append(p); p = parents.get(str(p))
    return out
def traj(cap, cid, parents, slide, content):
    """absolute trajectory of an element: [(t,cx,cy,sx,sy,rot,op,clip,dash)]"""
    rec = cap['rec']; ch = chain(cid, parents, slide if content else None); T = {0, cap['end']}
    for c in ch:
        for q in rec.get(str(c), []):
            if q[0] >= 0: T.add(q[0])
    T = sorted(T); own = rec.get(str(cid)); sl = rec.get(str(slide)); out = []; anc = [rec[str(c)] for c in ch if str(c) in rec]
    for t in T:
        rot = 0; sx = sy = 1; op = 1
        for r in anc:
            q = sample(r, t); a, x, y = mat(q[1]); rot += a + (num(q[2]) if q[2] else 0); sx *= x; sy *= y; op *= float(q[3])
        q = sample(own, t) if own else None; cx = cy = w = h = 0
        if q: w, h = q[F['w']], q[F['h']]; cx = q[F['x']] + w / 2; cy = q[F['y']] + h / 2
        if q and sl and content: s = sample(sl, t); f = sl[-1]; cx -= s[F['x']] - f[F['x']]; cy -= s[F['y']] - f[F['y']]
        if q and content and not q[F['disp']]: op = 0
        out.append((t, cx, cy, sx, sy, rot, op, q[F['clip']] if q else 'none', num(q[F['dash']]) if q else 0, w, h))
    wf, hf = out[-1][9], out[-1][10]
    if wf and hf and all(abs(o[3] - 1) < .002 and abs(o[4] - 1) < .002 and abs(o[5]) < .05 for o in out): out = [(*o[:3], o[9] / wf, o[10] / hf, *o[5:9]) if o[9] or o[10] else (*o[:3], 0.001 if wf > hf else 1, 1 if wf > hf else .001, *o[5:9]) for o in out]  # width/height animation
    return [o[:9] for o in out]
def movers(cap, parents, slide): return {int(c) for c in cap['rec'] if self_moves(cap, int(c), parents, slide)}
def scene_plan(D, n, parents, W=1920, H=1080):
    """slide n continues the scene of slide n-1 when something outside the slides moves or changes"""
    d = D[n]; mv = movers(d['entry'], parents, d['slide']); sc = [i for i in d['items'] if i.get('sc')]; ids = {i['cid'] for i in sc}; prev = {i['cid'] for i in D[n - 1]['items'] if i.get('sc')}
    ch = [i for i in sc if any(a in mv for a in i['anc'])]; paint = [i for i in sc if recolor(d['entry'], i)]
    if not ch and not paint and ids == prev: return None
    if not sc: return None
    small = lambda i: i['r'][2] * i['r'][3] < W * H * .004 if i.get('r') else False  # page number, progress bar: not worth a scene
    if all(small(i) for i in ch + paint) and all(small(i) for i in sc if i['cid'] not in prev) and all(small(i) for i in D[n - 1]['items'] if i.get('sc') and i['cid'] not in ids): return None
    live = {i['cid'] for i in ch + paint}; top = max([k for k, i in enumerate(sc) if i['cid'] in live or i['cid'] not in prev] or [-1]); live |= {i['cid'] for k, i in enumerate(sc) if k < top and not covers(i, W, H)}  # what lies under a mover must wait with it
    still = {i['cid'] for i in sc if i['cid'] not in live and i['cid'] in prev and not covers(i, W, H)}
    return dict(live=sorted(live), still=sorted(still), skip=[])
def covers(i, W=1920, H=1080):
    if i['k'] != 'box': return False
    r = i['r']; return abs(i.get('rot', 0)) < .05 and r[0] <= 2 and r[1] <= 2 and r[0] + r[2] >= W - 2 and r[1] + r[3] >= H - 2 and ((i.get('c') and i['c']['a'] > .99) or (i.get('g') and all(s['a'] > .99 for s in i['g']['st']) and i['a'] > .99))
def recolor(cap, it):
    """(old colour, start ms, duration ms) when the fill changes while the object is on screen"""
    r = cap['rec'].get(str(it['cid']))
    if not r or it['k'] not in ('box', 'shape'): return None
    k = F['bg'] if it['k'] == 'box' else F['fill']; 
    if it['k'] == 'box' and it.get('rule'): return None
    if it['k'] == 'shape' and not it.get('fill'): return None
    v = [(q[0], rgba(q[k])) for q in r]; 
    if any(c is None for _, c in v): return None
    a, b = [c for t, c in v if t <= 30][-1:] or [v[0][1]], v[-1][1]; a = a[0]; dist = lambda p, q: max(abs(x - y) for x, y in zip(p[:3], q[:3])) + abs(p[3] - q[3]) * 255
    if dist(v[0][1], a) < 25: a = v[0][1]  # the fade had just begun at 30 ms: the colour before it is the first one
    if dist(a, b) < 40 or a[3] < .3: return None
    t0 = max([t for t, c in v if dist(a, c) < 6] or [0]); t1 = min([t for t, c in v if dist(b, c) < 8 and t >= t0] or [t0]); return a, max(0, t0), max(30, t1 - t0)
def rdp(P, eps):
    if len(P) < 3: return P
    a, b = P[0], P[-1]; m = 0; k = 0
    for i in range(1, len(P) - 1):
        u = (P[i][0] - a[0]) / ((b[0] - a[0]) or 1); e = max(abs(P[i][j] - (a[j] + (b[j] - a[j]) * u)) / eps[j - 1] for j in range(1, len(a)))
        if e > m: m, k = e, i
    return [a, b] if m <= 1 else rdp(P[:k + 1], eps)[:-1] + rdp(P[k:], eps)
def thin(P, eps, most=44):
    k = 1; Q = rdp(P, eps)
    while len(Q) > most: k *= 1.5; Q = rdp(P, [e * k for e in eps])
    return Q
def inset(c):
    m = re.match(r'inset\(([^)]*?)(?: round.*)?\)', c or '')
    if not m: return None
    v = [float(x.rstrip('%pxcalc( ')) if re.match(r'-?[\d.]', x) else 0 for x in m[1].split()]; v += [v[0]] if len(v) == 1 else []; v += [v[0]] if len(v) == 2 else []; v += [v[1]] if len(v) == 3 else []; return v[:4]
def poly(c):
    m = re.match(r'polygon\((?:\w+, *)?(.*)\)', c or '')
    if not m: return None
    try: return [tuple(float(re.match(r'-?[\d.]+', z)[0]) for z in p.split()) for p in m[1].split(',')]
    except Exception: return None
def wipe(tr):
    """reveal by clip-path, line drawing or growing from an edge -> (direction the picture comes from, start, end)"""
    a, b = tr[0], tr[-1]; chg = lambda f: (lambda ch: (ch[0], ch[-1]) if ch else None)([t2[0] if i else t1[0] for i, (t1, t2) in enumerate([(p, q) for p, q in zip(tr, tr[1:]) if f(p) != f(q)])])
    A, B = inset(a[7]), inset(b[7]) or ([0, 0, 0, 0] if b[7] == 'none' else None)
    if a[7] != b[7]:
        s = chg(lambda q: q[7])
        if A and B: d = [x - y for x, y in zip(A, B)]; k = max(range(4), key=lambda i: d[i]); return (('down', 'left', 'up', 'right')[k], *s) if d[k] > 30 else None
        p, q = poly(a[7]), poly(b[7])
        if p and q and len(p) == len(q): 
            xs = [x for x, _ in p]; ys = [y for _, y in p]
            if max(xs) - min(xs) < 5: return ('right' if xs[0] > 50 else 'left', *s)
            if max(ys) - min(ys) < 5: return ('down' if ys[0] > 50 else 'up', *s)
        return ('left', *s)
    if abs(a[8] - b[8]) > .5 and abs(b[8]) < abs(a[8]): return ('left', *chg(lambda q: round(q[8], 3)))
    for i, lo, hi, c in ((3, 'left', 'right', 1), (4, 'up', 'down', 2)):
        if a[i] < .12 and b[i] > .5 and abs(a[7 - i] - b[7 - i]) < .05: return (hi if a[c] > b[c] + 1 else lo if a[c] < b[c] - 1 else 'left', *chg(lambda q: round(q[i], 3)))
    return None
SW = 1920  # slide width in px, set by build.py
def analyse(tr, content, W=None):
    """trajectory -> dict(start, end, fade, keys, rot, drift, appear)"""
    W = W or SW
    fin = tr[-1]; end = fin[0]; tail = [q for q in tr if q[0] >= end - 2000]; amp = max([math.hypot(q[1] - fin[1], q[2] - fin[2]) for q in tail] or [0]); ramp = max([abs(q[5] - fin[5]) for q in tail] or [0]); drift = None
    if amp > 2:  # still travelling in a straight line: continue at the same speed
        a = tail[0]; dt = (fin[0] - a[0]) or 1; v = ((fin[1] - a[1]) / dt, (fin[2] - a[2]) / dt)
        off = max(math.hypot(q[1] - a[1] - v[0] * (q[0] - a[0]), q[2] - a[2] - v[1] * (q[0] - a[0])) for q in tail)
        if dt > 900 and math.hypot(*v) * 1000 > 1 and ramp < .05 and off < max(.8, amp * .12): drift = v
    tol = 1 if amp > 7 or drift else max(.8, amp * 1.25); rtol = max(.12, ramp * 1.25 if ramp < 3 else .12); fo = max(fin[6], .02)
    vis = [q for q in tr if q[6] > .02 * fo]; res = dict(end=end, drift=drift, op0=tr[0][6] / fo, fade=None, wipe=None); w = wipe(tr); res['wipe'] = w
    if not vis: return None
    if res['op0'] < .25:
        t0 = max([q[0] for q in tr if q[0] <= vis[0][0] and q[6] <= .02 * fo] or [0]); t1 = min([q[0] for q in tr if q[6] >= .97 * fo and q[0] >= t0] or [end]); res['fade'] = (t0, max(1, t1 - t0))
    st = tr[0] if not res['fade'] else min(tr, key=lambda q: abs(q[0] - res['fade'][0])); t0 = st[0]; P = [q for q in tr if q[0] >= t0]; sx0, sy0 = fin[3] or 1, fin[4] or 1
    if w and any(abs(q[3] - fin[3]) > .2 or abs(q[4] - fin[4]) > .2 for q in P): P = [(q[0], fin[1], fin[2], fin[3], fin[4], q[5], *q[6:]) for q in P]
    mv = [q for q in P if math.hypot(q[1] - fin[1], q[2] - fin[2]) > tol or abs(q[3] / sx0 - 1) > .006 or abs(q[4] / sy0 - 1) > .006]; rv = [q for q in P if abs(q[5] - fin[5]) > rtol]
    res['t0'] = t0; res['keys'] = None; res['rot'] = None
    if mv:
        idle = [q[0] for q in P if math.hypot(q[1] - P[0][1], q[2] - P[0][2]) < .4 and abs(q[3] - P[0][3]) < .003 and abs(q[5] - P[0][5]) < .1]; a = max([x for x in idle if x <= mv[-1][0]] or [t0]) if res['op0'] < .25 or not content else t0; a = max(t0, a if all(q[0] <= a or True for q in P[:1]) else t0); a = min(a, max(t0, a)); b = min([q[0] for q in P if q[0] > mv[-1][0]] or [end])
        res['keys'] = dict(a=a if not rv else t0, b=end if drift else b, P=[(q[0], q[1] - fin[1], q[2] - fin[2], q[3] / sx0, q[4] / sy0) for q in P])
    if rv: b = min([q[0] for q in P if q[0] > rv[-1][0]] or [end]); res['rot'] = [(q[0], q[5] - fin[5]) for q in P if q[0] <= b]; res['rot'][-1] = (b, 0)
    return res
EASE = ((0, 0), (0, 1.), (1., 0), (.5, .5), (.2, .8), (0, .5))
def ease(u, ac, de):
    u = max(0, min(1, u)); v = 1 / (1 - ac / 2 - de / 2)
    if ac and u < ac: return v * u * u / (2 * ac)
    if u <= 1 - de: return v * (u - ac / 2)
    return 1 - v * (1 - u) ** 2 / (2 * de)
def rot_segments(R):
    """rotation curve -> few eased pieces between its turning points: [(start, dur, by, accel, decel)]"""
    ex = [R[0]]
    for a, b, c in zip(R, R[1:], R[2:]):
        if (b[1] - a[1]) * (c[1] - b[1]) < 0 and abs(b[1] - ex[-1][1]) > .3: ex.append(b)
    if R[-1][0] > ex[-1][0]: ex.append(R[-1])
    # merge jitter
    out = []; ex = [ex[0]] + [b for a, b in zip(ex, ex[1:]) if abs(b[1] - a[1]) > .15 or b is ex[-1]]
    for a, b in zip(ex, ex[1:]):
        d, D = b[0] - a[0], b[1] - a[1]
        if d < 20 or abs(D) < .01: continue
        S = [q for q in R if a[0] <= q[0] <= b[0]]; best = min(EASE, key=lambda e: sum((a[1] + D * ease((q[0] - a[0]) / d, *e) - q[1]) ** 2 for q in S)); out.append((a[0], max(20, d - 20), D, *best))
    return out
def rot_at(segs, r0, t): return r0 + sum(by * ease((t - a) / d, ac, de) for a, d, by, ac, de in segs)
