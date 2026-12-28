#!/usr/bin/env python3
"""Structure check of the finished file, no Office needed:  check.py deck.pptx
Reports what is native and what is a picture, and fails on the faults that make PowerPoint offer a repair."""
import re, sys
from collections import Counter
from pptx import Presentation
for _f in (sys.stdout, sys.stderr):
    try: _f.reconfigure(encoding='utf-8', errors='replace')
    except Exception: pass
P = '{http://schemas.openxmlformats.org/presentationml/2006/main}'; bad = []; tot = Counter(); fx = Counter(); prs = Presentation(sys.argv[1]); W, H = prs.slide_width, prs.slide_height
CLS = {'entr': 'entrance', 'exit': 'exit', 'emph': 'emphasis', 'path': 'motion path', 'mediacall': 'media control'}
for n, s in enumerate(prs.slides, 1):
    el = s._element; ids = [x.get('id') for x in el.iter(P + 'cNvPr')]; dup = [i for i, c in Counter(ids).items() if c > 1]
    if dup: bad.append(f'slide {n}: shape ids used twice {dup}')
    tn = [x.get('id') for x in el.iter(P + 'cTn')]
    if len(tn) != len(set(tn)): bad.append(f'slide {n}: animation node ids used twice')
    for t in el.iter(P + 'spTgt'):
        if t.get('spid') not in ids: bad.append(f'slide {n}: animation points at missing shape {t.get("spid")}')
    grp = {(x.get('spid'), x.get('grpId')) for x in el.iter(P + 'bldP')}
    for c in el.iter(P + 'cTn'):
        if c.get('presetClass'):
            fx[CLS[c.get('presetClass')]] += 1; t = next(c.iter(P + 'spTgt'), None)
            if c.get('grpId') and t is not None and (t.get('spid'), c.get('grpId')) not in grp: bad.append(f'slide {n}: effect on shape {t.get("spid")} has no build entry')
    for v in el.iter(P + 'tavLst'):
        T = [int(x.get('tm')) for x in v]
        if T != sorted(T) or T[0] < 0 or T[-1] > 100000: bad.append(f'slide {n}: keyframe times out of order')
    k = [c.tag.rsplit('}', 1)[1] for c in el]; order = [x for x in ('cSld', 'clrMapOvr', 'AlternateContent', 'transition', 'timing') if x in k]
    if k[:len(order)] != order: bad.append(f'slide {n}: parts of the slide in the wrong order {k}')
    for sh in (x for x in s.shapes):
        t = 'video' if sh.shape_type == 16 else 'picture' if sh.shape_type == 13 else 'table' if getattr(sh, 'has_table', False) and sh.has_table else 'group' if sh.shape_type == 6 else 'text' if sh.has_text_frame and sh.text_frame.text.strip() else 'shape'
        if t == 'picture' and sh.width >= W * .98 and sh.height >= H * .98: t = 'full-slide picture'
        tot[t] += 1
    if not any(sh.has_text_frame and sh.text_frame.text.strip() or sh.shape_type == 6 or getattr(sh, 'has_table', False) for sh in s.shapes): print(f'  note: slide {n} has no editable text')
print(f'{len(prs.slides)} slides; objects: {dict(tot)}; effects: {dict(fx)}; click steps: { {n: c for n, s in enumerate(prs.slides, 1) if (c := sum(x.get("nodeType") == "clickEffect" for root in s._element.iter(P + "cTn") if root.get("nodeType") == "mainSeq" for x in root.iter(P + "cTn")))} or "none"}'); [print('  FAULT', b) for b in bad]; print('structure OK' if not bad else f'{len(bad)} faults'); sys.exit(bool(bad))
