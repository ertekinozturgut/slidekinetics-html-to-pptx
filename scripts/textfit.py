"""Will a text take the same number of lines in the font that was written into the .pptx? Measured with the font file, without Office."""
import functools, os, pathlib, re, shutil, subprocess
from PIL import ImageFont
OFFICE = {x.lower() for x in ('Arial', 'Arial Black', 'Arial Narrow', 'Bahnschrift', 'Book Antiqua', 'Bookman Old Style', 'Calibri', 'Calibri Light', 'Cambria', 'Cambria Math', 'Candara', 'Century Gothic', 'Century Schoolbook', 'Comic Sans MS', 'Consolas', 'Constantia', 'Corbel', 'Courier New', 'Franklin Gothic Medium', 'Garamond', 'Georgia', 'Impact', 'Leelawadee UI', 'Lucida Console', 'Lucida Sans Unicode', 'Malgun Gothic', 'Microsoft JhengHei', 'Microsoft YaHei', 'MS Gothic', 'Nirmala UI', 'Palatino Linotype', 'Segoe UI', 'Segoe UI Light', 'Segoe UI Semibold', 'Segoe UI Symbol', 'Sylfaen', 'Symbol', 'Tahoma', 'Times New Roman', 'Trebuchet MS', 'Verdana', 'Webdings', 'Wingdings', 'Yu Gothic', 'Yu Gothic UI')}
SAME = {'arial': 'liberationsans', 'timesnewroman': 'liberationserif', 'couriernew': 'liberationmono', 'calibri': 'carlito', 'cambria': 'caladea'}  # drop-in fonts with the same widths
norm = lambda s: re.sub(r'[\W_]+', '', (s or '').lower())
CJK = re.compile('[\u2e80-\u9fff\uac00-\ud7ff\uf900-\ufaff\uff00-\uffef]')
class Fonts:
    def __init__(s, work): s.own = {}; [s.own.__setitem__(f.stem.lower(), str(f)) for f in (pathlib.Path(work) / 'fonts').glob('*.ttf')]; s.lib = None
    @functools.lru_cache(None)
    def file(s, face, b, i):
        """-> (path, exact). exact=False: another font stands in, so the result is only a hint"""
        st = ' '.join(x for x, y in (('Bold', b), ('Italic', i)) if y) or 'Regular'; k = (face.replace(' ', '') + '-' + st.replace(' ', '')).lower()
        if k in s.own: return s.own[k], True
        if shutil.which('fc-match'):
            r = subprocess.run(['fc-match', '-f', '%{file}|%{family}', f'{face}:weight={200 if b else 80}:slant={100 if i else 0}'], capture_output=True, text=True).stdout.split('|')
            if len(r) == 2: fam = [norm(x) for x in r[1].split(',')]; return r[0], norm(face) in fam or SAME.get(norm(face)) in fam or any(f.startswith(norm(face)) for f in fam)
        if s.lib is None:
            import fonts; dirs = [d for d in (r'C:\Windows\Fonts', os.path.expandvars(r'%LOCALAPPDATA%\Microsoft\Windows\Fonts'), '/Library/Fonts', '/System/Library/Fonts') if os.path.isdir(d)]; s.lib = fonts.scan(dirs)
        c = sorted((f for f in s.lib if norm(face) in f['fam']), key=lambda f: (f['it'] != bool(i), abs(f['w'] - (700 if b else 400)))); return (c[0]['f'], True) if c else (None, False)
    @functools.lru_cache(None)
    def font(s, face, b, i, w=400):
        p, ok = s.file(face, b, i)
        if not p: return None, False
        try:
            f = ImageFont.truetype(p, 200)
            try: ax = f.get_variation_axes(); f.set_variation_by_axes([max(a['minimum'], min(a['maximum'], (700 if b else 400) if (a['name'].decode() if isinstance(a['name'], bytes) else a['name']).lower().startswith('w') and a['maximum'] > 300 else a['default'])) for a in ax])
            except Exception: pass
            return f, ok
        except Exception: return None, False
    @functools.lru_cache(200000)
    def width(s, t, face, b, i): f, _ = s.font(face, b, i); return f.getlength(t) / 200 if f else 0
    @functools.lru_cache(None)
    def chars(s, face, b, i):
        from fontTools.ttLib import TTFont
        p, ok = s.file(face, b, i)
        if not p or not ok: return None
        try: return set(TTFont(p, lazy=True, fontNumber=0).getBestCmap() or {})
        except Exception: return None
    def layout(s, runs, box, ls=0, wrap=True, pre=False):
        """runs: [{t, face, b, it, fs} | {br} | {sp}] -> (lines, widest line in px, exact)"""
        L, x, best, exact = 1, 0, 0, True; s.starts = {}
        toks = []
        for r in runs:
            if r.get('br'): toks.append(('\n', 0, 0)); continue
            if r.get('sp'): toks.append(('g', r['sp'], 0)); continue
            toks.append(('@', id(r), 0)) if r.get('t') else None
            if not r.get('t'): continue
            _, ok = s.font(r['face'], bool(r['b']), bool(r['it'])); exact = exact and ok
            for w in ([r['t']] if pre else re.findall(r'\s+|[^\s]+', r['t'])):
                for c in (re.findall('[\u2e80-\u9fff\uac00-\ud7ff\uf900-\ufaff\uff00-\uffef]|[^\u2e80-\u9fff\uac00-\ud7ff\uf900-\ufaff\uff00-\uffef]+', w) if CJK.search(w) else [w]):
                    if CJK.search(c): exact = False
                    toks.append((' ' if not pre and c.isspace() else 'w', (s.width(' ' if c.isspace() and not pre else c, r['face'], bool(r['b']), bool(r['it'])) * r['fs'] + ls * len(c)) if not CJK.search(c) else r['fs'], r['fs']))
        words = []  # glue pieces without a space between them
        for k, w, fs in toks:
            if k == '@': words.append([k, w, fs, '']); continue
            if k in ('w', 'g') and words and words[-1][0] == 'w' and k == 'w' and words[-1][3] != 'cjk': words[-1][1] += w
            else: words.append([k, w, fs, ''])
        sp = 0
        for k, w, fs, _ in words:
            if k == '@': s.starts[w] = (L, x + sp); continue
            if k == '\n': best = max(best, x); L += 1; x = 0; sp = 0; continue
            if k == ' ': sp = w if x else 0; continue
            if wrap and x and x + sp + w - ls > box * 1.0005: best = max(best, x); L += 1; x = w
            else: x += sp + w
            sp = 0
        return L, max(best, x), exact
