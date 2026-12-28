"""Find the deck's fonts, cut static faces from them, wrap them for embedding in a .pptx."""
import os, re, struct, subprocess, sys, types, pathlib
def _brotli():
    try: import brotli  # noqa
    except ImportError:  # woff2 needs brotli; node ships it
        m = types.ModuleType('brotli'); m.error = Exception
        m.decompress = lambda d: subprocess.run(['node', '-e', "const z=require('zlib'),c=[];process.stdin.on('data',d=>c.push(d)).on('end',()=>process.stdout.write(z.brotliDecompressSync(Buffer.concat(c))))"], input=d, capture_output=True, check=True).stdout
        sys.modules['brotli'] = m
_brotli()
from fontTools.ttLib import TTFont
from fontTools.varLib import instancer
from fontTools import subset
norm = lambda s: re.sub(r'[\W_]+', '', s.lower())
FREE = re.compile(r'open font licen|\bOFL\b|scripts\.sil\.org|openfontlicense|apache licen|apache\.org|ubuntu font licen', re.I)
def scan(dirs):
    out = []
    for d in dirs:
        for f in pathlib.Path(d).rglob('*'):
            if f.suffix.lower() not in ('.ttf', '.otf', '.woff', '.woff2', '.bin'): continue
            try: t = TTFont(f, lazy=True)
            except Exception: continue
            n = t['name']; fam = {norm(str(n.getDebugName(i))) for i in (1, 16, 4) if n.getDebugName(i)}; m = re.match(r'css\d+__(.*)\.bin', f.name); 
            if m: fam.add(norm(m[1]))
            ax = {a.axisTag: (a.minValue, a.maxValue) for a in t['fvar'].axes} if 'fvar' in t else {}; o = t['OS/2']
            lic = ' '.join(str(n.getDebugName(i) or '') for i in (0, 13, 14)); near = any((f.parent / x).exists() for x in ('OFL.txt', 'LICENSE.txt'))
            out.append(dict(f=str(f), fam=fam, ax=ax, w=o.usWeightClass, wd={1: 50, 2: 62.5, 3: 75, 4: 87.5, 5: 100, 6: 112.5, 7: 125, 8: 150, 9: 200}.get(o.usWidthClass, 100), it=bool(o.fsSelection & 1), free=bool(FREE.search(lic)) or near, chars=set(t.getBestCmap() or {}), glyf='glyf' in t))
    return out
def eot(path, fam, sub):
    d = open(path, 'rb').read(); f = TTFont(path); o = f['OS/2']; U = lambda s: (lambda b: struct.pack('<H', len(b)) + b)(s.encode('utf-16le')); off = f.reader.tables['head'].offset; cs = struct.unpack('>I', d[off + 8:off + 12])[0]; p = o.panose
    pan = bytes(getattr(p, k) for k in ('bFamilyType', 'bSerifStyle', 'bWeight', 'bProportion', 'bContrast', 'bStrokeVariation', 'bArmStyle', 'bLetterForm', 'bMidline', 'bXHeight')); full = fam + ('' if sub == 'Regular' else ' ' + sub)
    b = struct.pack('<III', len(d), 0x00020001, 0) + pan + struct.pack('<BBIHH', 1, int('Italic' in sub), o.usWeightClass, 0, 0x504C) + struct.pack('<IIII', o.ulUnicodeRange1, o.ulUnicodeRange2, o.ulUnicodeRange3, o.ulUnicodeRange4) + struct.pack('<II', getattr(o, 'ulCodePageRange1', 0), getattr(o, 'ulCodePageRange2', 0)) + struct.pack('<I', cs) + b'\0' * 18
    b += U(fam) + b'\0\0' + U(sub) + b'\0\0' + U('Version 1.000') + b'\0\0' + U(full) + b'\0\0' + U(''); return struct.pack('<I', len(b) + 4 + len(d)) + b + d
def cut(src, fam, sub, wght, wdth, chars, dst):
    f = TTFont(src["f"], recalcTimestamp=False); f.flavor = None; o = subset.Options(); o.layout_features = ['*']; o.notdef_outline = True; o.glyph_names = False
    keep = set(range(0x20, 0x250)) | set(range(0x2010, 0x2040)) | {0x20AC, 0x2122, 0x2190, 0x2191, 0x2192, 0x2193, 0x2212, 0x2248, 0x2260, 0x2264, 0x2265} | set(chars); s = subset.Subsetter(o); s.populate(unicodes=keep); s.subset(f); tmp = str(dst) + '.tmp'; f.save(tmp); f = TTFont(tmp, recalcTimestamp=False)
    if src['ax']: loc = {k: {'wght': wght, 'wdth': wdth}.get(k) for k in src['ax']}; loc = {k: (None if v is None else min(max(v, src['ax'][k][0]), src['ax'][k][1])) for k, v in loc.items()}; f = instancer.instantiateVariableFont(f, loc)
    n = f['name']; n.names = [x for x in n.names if x.nameID in (0, 13, 14)]
    for i, v in {1: fam, 2: sub, 3: f'{fam} {sub}', 4: fam + ('' if sub == 'Regular' else ' ' + sub), 5: 'Version 1.000', 6: (fam + '-' + sub).replace(' ', '')}.items(): n.setName(v, i, 3, 1, 0x409); n.setName(v, i, 1, 0, 0)
    if 'STAT' in f: del f['STAT']
    u = f['head'].unitsPerEm; h, q = f['hhea'], f['OS/2']; asc, desc = round(.95 * u), round(.25 * u); h.ascent = q.sTypoAscender = q.usWinAscent = asc; h.descent = q.sTypoDescender = -desc; q.usWinDescent = desc; h.lineGap = q.sTypoLineGap = 0
    B = 'Bold' in sub; I = 'Italic' in sub; q.fsType = 0; q.usWeightClass = 700 if B else 400; q.usWidthClass = 5; q.fsSelection = (0x20 if B else 0) | (1 if I else 0) | (0x40 if not B and not I else 0) | 0x80; f['head'].macStyle = (1 if B else 0) | (2 if I else 0); f.save(dst); os.remove(tmp)
COVER = {}  # face name -> characters it can draw
ROUTED = lambda ch: ord(ch) >= 0x590 and not 0x1D00 <= ord(ch) <= 0x2E7F  # scripts PowerPoint takes from the East Asian or complex-script font
def plan(uses, dirs, out, alias={}, trusted=()):
    """uses: {(family, weight, stretch, italic): [chars...]} -> (map to (name, bold, italic, known), embed list, messages)"""
    out = pathlib.Path(out); out.mkdir(parents=True, exist_ok=True); lib = scan(dirs); M = {}; emb = {}; msg = []; groups = {}
    for (fam, w, st, it), ch in uses.items(): groups.setdefault((fam, round(st / 12) * 12), {}).setdefault((w >= 560, bool(it)), []).append((w, st, ch))
    for (fam, sb), styles in groups.items():
        cand = [c for c in lib if norm(alias.get(fam, fam)) in c['fam'] or norm(fam) in c['fam']]; need = {ord(x) for v in styles.values() for _, _, ch in v for x in ch if x.strip()}; able = set().union(*(c['chars'] for c in cand)); need = {n for n in need if not ROUTED(chr(n)) or n in able}
        multi = len({s for f, s in groups if f == fam}) > 1; name = fam + ' Deck' + ('' if not multi or abs(sb - 100) < 7 else f' W{sb}'); ok = [c for c in cand if (c['free'] or fam in trusted) and c['glyf']]; made = {}
        for (B, I), v in styles.items():
            w = max(v, key=lambda x: len(x[2]))[0]; st = sum(x[1] * len(x[2]) for x in v) / max(1, sum(len(x[2]) for x in v)); pick = sorted(ok, key=lambda c: (len(need - c['chars']) > 0, c['it'] != I, 0 if 'wght' in c['ax'] else abs(c['w'] - w), 0 if 'wdth' in c['ax'] else abs(c['wd'] - st)))
            if not pick or len(need - pick[0]['chars']) > max(2, len(need) * .05): continue
            sub = ' '.join(x for x, y in (('Bold', B), ('Italic', I)) if y) or 'Regular'; dst = out / f"{name.replace(' ', '')}-{sub.replace(' ', '')}.ttf"
            try: cut(pick[0], name, sub, w, st, need, dst); made[(B, I)] = (sub, str(dst)); COVER[name] = pick[0]['chars']
            except Exception as ex: msg.append(f'{fam} {sub}: could not cut a face ({ex})')
        if made and (False, False) not in made:  # a family needs a regular face
            k = next(iter(made)); src = made[k][1]; f = TTFont(src, recalcTimestamp=False); f['name'].setName('Regular', 2, 3, 1, 0x409); f['name'].setName(name, 4, 3, 1, 0x409); f['name'].setName(name.replace(' ', '') + '-Regular', 6, 3, 1, 0x409); f['name'].setName(f'{name} Regular', 3, 3, 1, 0x409); f['OS/2'].fsSelection = 0xC0; f['OS/2'].usWeightClass = 400; f['head'].macStyle = 0; d = out / f"{name.replace(' ', '')}-Regular.ttf"; f.save(d); made[(False, False)] = ('Regular', str(d))
        if made: emb[name] = [(s, p) for s, p in made.values()]
        else: why = 'not found' if not cand else 'the file names no free licence, so it was not cut or embedded (if you may embed it: --licensed "' + fam + '")' if not ok else 'the files seen lack some characters'; fam_ = alias.get(fam, fam); msg.append(f'{fam_}: {why}. PowerPoint will use "{fam_}" if installed, else a substitute. Give the full .ttf with --fonts DIR to fix this.')
        for (B, I), v in styles.items():
            for w, s_, ch in v: M[(fam, w, s_, I)] = (name if made else alias.get(fam, fam), B, I, bool(made))
    return M, emb, list(dict.fromkeys(msg))
