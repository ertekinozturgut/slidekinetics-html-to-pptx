#!/usr/bin/env python3
"""Repeatable test of the conversion features, on the small decks in assets/. Measures results, not source code.

  acceptance.py [clicks video report size fonts theme all rerun] [-o folder]      no names: everything, about 6 minutes

clicks  what a viewer sees after every key press, read from the page itself, against the timeline in the .pptx (and LibreOffice frames if installed)
video   native MP4, byte identity, player triggers, damaged media and still fallback
report  a copy with four faults planted in it: one report must name all four with slide and object
size    4:3, 16:9 and 9:16 without --size, a manual size, 0.5 / 1 / 2 px lines in three kinds, and 0 px that must not appear
fonts   the same deck with a font that exists, one that does not, and one that is too wide
theme   two made-up company templates, colours / fonts / both, compared with no template
all     demo-tr.html, which uses everything at once
rerun   a shorter deck converted into the same work folder: nothing of the first one may be left in the report"""
import argparse, asyncio, hashlib, json, os, pathlib, re, shutil, subprocess, sys, tempfile, zipfile
HERE = pathlib.Path(__file__).resolve().parent; AS = HERE.parent / 'assets'; sys.path.insert(0, str(HERE)); import timeline as tl, make_test_template as mt
for f in (sys.stdout, sys.stderr):
    try: f.reconfigure(encoding='utf-8', errors='replace')
    except Exception: pass
ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter); ap.add_argument('what', nargs='*'); ap.add_argument('-o', '--out'); ARG = ap.parse_args(); ALL = ['clicks', 'video', 'report', 'size', 'fonts', 'theme', 'all', 'rerun']; WHAT = ARG.what or ALL
if set(WHAT) - set(ALL): sys.exit('unknown test: ' + ', '.join(set(WHAT) - set(ALL)))
TMP = None if ARG.out else tempfile.TemporaryDirectory(); O = pathlib.Path(ARG.out or TMP.name).resolve(); O.mkdir(parents=True, exist_ok=True); bad = []; RES = []; LO = bool(shutil.which('soffice') and shutil.which('Xvfb') and shutil.which('ffmpeg'))
def check(ok, what, got=''): print(('  ok    ' if ok else '  FAIL  ') + what + (f'  [{got}]' if got != '' else ''), flush=True); RES.append(dict(ok=bool(ok), what=what, measured=str(got))); ok or bad.append(what); return ok
def run(script, *a, ok=(0,)):
    env = {k: v for k, v in os.environ.items() if k != 'PYTHONUTF8'}; env.update(PYTHONIOENCODING='utf-8', PYTHONDONTWRITEBYTECODE='1'); r = subprocess.run([sys.executable, str(HERE / script), *map(str, a)], capture_output=True, env=env); t = (r.stdout + r.stderr).decode('utf-8', 'replace')
    if ok and r.returncode not in ok: check(False, f'{script} runs', t[-900:])
    return r.returncode, t
def convert(html, name, cap=(), build=(), only_build=False):
    w = O / name; p = O / f'{name}.pptx'
    if not only_build: run('capture.py', html, '-o', w, *cap)
    c, t = run('build.py', w, '-o', p, *build); return w, p, t
def report(p, html, w, *a): c, t = run('report.py', p, html, w, *a, ok=()); return c, json.load(open(w / 'report' / 'report.json', encoding='utf-8')), t
def variant(name, new, **rep):
    s = (AS / name).read_text(encoding='utf-8'); [s := re.sub(a, b, s) if a.startswith('/') else s.replace(a, b) for a, b in rep.items()] if rep else None; f = O / new; f.write_text(s, encoding='utf-8'); return f
def zones(p): z = zipfile.ZipFile(p); return {n: z.read(n) for n in z.namelist()}
async def watch(html, W, H, script, presses, wait=1100):
    """reads the page itself with a browser: independent of capture.py"""
    from capture import chrome; from playwright.async_api import async_playwright
    async with async_playwright() as P:
        e = chrome(); b = await P.chromium.launch(**({'executable_path': e} if e else {}), args=['--no-sandbox']); g = await b.new_page(viewport={'width': W, 'height': H}); await g.goto(pathlib.Path(html).resolve().as_uri()); await g.wait_for_timeout(wait); o = [await g.evaluate(script)]
        for _ in range(presses): await g.keyboard.press('ArrowRight'); await g.wait_for_timeout(wait); o.append(await g.evaluate(script))
        await b.close(); return o
def shown(s, k, kind='text'): return [(s.shapes[i], q) for i, q in s.at(k).items() if q['vis'] and s.shapes[i]['kind'] == kind]
# ------------------------------------------------------------------ clicks
def t_clicks():
    print('clicks: test-deck.html'); D = AS / 'test-deck.html'; w, p, _ = convert(D, 'clicks')
    see = asyncio.run(watch(D, 1920, 1080, """()=>{const q=s=>document.querySelector(s),r=q('.car').getBoundingClientRect();const a=[...document.querySelectorAll('.slide')].findIndex(s=>s.classList.contains('active'));return {slide:a+1,note:q('#n').textContent,car:[r.left+r.width/2,r.top+r.height/2],lamp:getComputedStyle(q('.lamp')).backgroundColor,hint:+getComputedStyle(q('.hint')).opacity>.02}}""", 4))
    check([x['note'] for x in see[:4]] == ['Step 0: received', 'Step 1: packed', 'Step 2: on the road', 'Step 3: delivered'], 'the page itself: step 0 to 3', ' / '.join(x['note'] for x in see[:4])); check([x['slide'] for x in see] == [1, 1, 1, 1, 2], 'the page itself: the 4th press opens slide 2')
    _, S = tl.load(p, 1920); s = S[0]; H = 1080; worst = 0; check(len(s.clicks) == 3 and not s.faults, 'three click groups, each with one clicked effect', f'{len(s.auto) + sum(map(len, s.clicks))} effects, {len(s.clicks)} clicks')
    for k in range(4):
        t = [q['text'] for q, _ in shown(s, k)]; st = [x for x in t if x.startswith('Step')]; check(st == [see[k]['note']], f'step {k}: only its own status text', ', '.join(st)); check(('Press to move it along' in t) == see[k]['hint'], f'step {k}: hint {"visible" if see[k]["hint"] else "hidden"} as in the page')
        car = next(q for i, q in s.at(k).items() if s.shapes[i]['kind'] == 'group'); e = max(abs(car['x'] - see[k]['car'][0]) / 1920, abs(car['y'] - see[k]['car'][1]) / H) * 100; worst = max(worst, e); check(e <= 1, f'step {k}: car within 1%', f'{e:.2f}% at {car["x"]:.0f},{car["y"]:.0f}')
        lamp = [q['fill'] for q, _ in shown(s, k, 'shape') if q['name'] == 'div.lamp']; want = '%02X%02X%02X' % tuple(int(v) for v in re.findall(r'\d+', see[k]['lamp'])[:3]); check(lamp == [want], f'step {k}: lamp #{want}', ' '.join(lamp))
    c, R, _ = report(p, D, w); C = {c['key']: c for c in R['checks']}; m = [m for m in R['motion'] if m['slide'] == 1]; check(all(len(x['samples']) >= 3 for x in m) and m, 'at least two samples on the way and the last one, per movement', f'{len(m)} movements, worst {max(x["max_error"] for x in m)}%, start off by {max(abs(x["delay_dev"]) for x in m)} ms, duration by {max(abs(x["duration_dev"]) for x in m)} ms'); check(max(x['max_error'] for x in m) <= 3, 'path within 3% on the way')
    if LO: check(C['lo_live']['state'] == 'passed', 'LibreOffice shows every step', C['lo_live']['detail'])
    print('clicks: test-counter.html'); D = AS / 'test-counter.html'; w, p, _ = convert(D, 'counter'); J = json.load(open(w / 'deck.json', encoding='utf-8')); check(J['source']['clicks'] == [1, 0, 1, 0], 'text change 1 click, running counter 0, counter beside a real click 1', J['source']['clicks']); _, S = tl.load(p, 1920)
    for n, k, yes, no in ((0, 0, 'Sipariş alındı', 'Sipariş paketlendi'), (0, 1, 'Sipariş paketlendi', 'Sipariş alındı'), (2, 0, 'Araç hazırlanıyor', 'Araç yola çıktı'), (2, 1, 'Araç yola çıktı', 'Araç hazırlanıyor')): t = [q['text'] for q, _ in shown(S[n], k)]; check(yes in t and no not in t and sum('Geçen süre' in x for x in t) == (n > 0), f'slide {n + 1}, step {k}: “{yes}”')
    c, R, _ = report(p, D, w, *([] if LO else ['--no-play'])); check(c == 0, 'report finds no fault', R['verdict'])
    s = variant('test-counter.html', 'endless.html', **{"if(k<N[i]){k++": "if(i===0){k++;a.textContent='Adım '+k;return}if(k<N[i]){k++"}); c, t = run('capture.py', s, '-o', O / 'endless', '--probe', '--probe-max-s', 25, ok=()); check('stopped after 60 click steps' in t or 'counting stopped after' in t, 'a slide that never ends stops at a limit and says so', next((x.strip() for x in t.splitlines() if 'stopped' in x), t[-200:]))
# ------------------------------------------------------------------ video
def t_video():
    print('video: two slides, four players, one MP4')
    D = AS / 'test-video.html'
    original = (AS / 'orbit.mp4').read_bytes()
    w, p, _ = convert(D, 'video')
    parts = zones(p)
    movies = [n for n in parts if n.startswith('ppt/media/') and n.endswith('.mp4')]
    check(len(movies) == 1 and parts[movies[0]] == original, 'one unmodified MP4 shared across slides', movies)
    _, slides = tl.load(p)
    check([len(s.clicks) for s in slides] == [0, 1], 'video triggers do not consume the slide advance')
    c, result, _ = report(p, D, w, '--no-play')
    actual = result['videos']
    check(c == 0 and len(actual) == 4 and all(v['poster'] and v['click'] and not v['mismatches'] for v in actual),
          'all videos have an embedded file, a poster and a dedicated click trigger')
    check([(v['autoplay'], v['loop'], v['muted']) for v in actual] ==
          [(True, True, True), (False, False, False), (True, False, True), (False, True, False)],
          'autoplay, loop and mute are independent per player')
    if movies:
        broken = O / 'video-altered.pptx'
        parts[movies[0]] = original[:-1] + bytes([original[-1] ^ 1])
        slide = 'ppt/slides/slide1.xml'
        parts[slide] = parts[slide].replace(b' repeatCount="indefinite"', b'')
        with zipfile.ZipFile(broken, 'w') as z:
            for name, data in parts.items():
                z.writestr(name, data)
        c, result, _ = report(broken, D, w, '--no-play')
        check(c == 1 and any('loop' in v['mismatches'] and 'sha256' in v['mismatches'] for v in result['videos']),
              'a changed byte and a missing loop are detected')
        report(p, D, w, '--no-play')
    missing = variant('test-video.html', 'missing.html', **{'orbit.mp4': 'unavailable-clip.mp4'})
    w, p, _ = convert(missing, 'video-still')
    c, result, _ = report(p, missing, w, '--no-play')
    check(not result['videos'] and len([i for i in result['issues'] if i['cat'] == 'video' and i['severity'] == 'warn']) == 4,
          'unavailable media produces explicit still-frame warnings')
# ------------------------------------------------------------------ report
def t_report():
    print('report: four faults planted in a copy'); from lxml import etree; from pptx import Presentation; D = AS / 'test-deck.html'; w, p, _ = convert(D, 'faults'); q = O / 'faults-broken.pptx'; prs = Presentation(str(p)); A, P = tl.A, tl.P; s1, s2 = prs.slides[0]._element, prs.slides[1]._element
    by = lambda el, name: next(x for x in el.iter(P + 'sp') if x.find('.//' + P + 'cNvPr').get('name').startswith(name)); idof = lambda x: x.find('.//' + P + 'cNvPr').get('id')
    x = by(s2, 'Status by region'); gone = int(idof(x)); x.getparent().remove(x)
    x = by(s1, 'Three clicks'); moved = int(idof(x)); o = x.find(f'.//{A}off'); o.set('x', str(int(o.get('x')) + 900000))
    x = by(s2, 'Most orders'); font = int(idof(x)); [l.set('typeface', 'Yok Boyle Font') for l in x.iter(A + 'latin')]
    x = by(s1, 'Step 1'); eff = int(idof(x)); e = next(c for c in s1.iter(P + 'cTn') if c.get('presetClass') == 'exit' and next(c.iter(P + 'spTgt')).get('spid') == str(eff)).getparent(); e.getparent().remove(e)
    for b in list(s1.iter(P + 'bldP')):
        if b.get('spid') == str(eff) and b.get('grpId') == '1': b.getparent().remove(b)
    prs.save(q); c, R, _ = report(q, D, w, '--no-play'); f = lambda cat, slide, obj: any(i['cat'] == cat and i['slide'] == slide and i['object'] == obj for i in R['issues']); check(c == 1, 'exit code 1', c)
    check(f('object', 2, gone), 'removed object named', f'slide 2, id {gone}'); check(f('position', 1, moved), 'moved text named', f'slide 1, id {moved}'); check(f('font', 2, font), 'replaced font named', f'slide 2, id {font}'); check(f('effect', 1, eff), 'removed effect named', f'slide 1, id {eff}'); check(any(i['cat'] == 'click' and i['step'] == 2 and i['object'] == eff for i in R['issues']), 'and the step where its text wrongly stays')
    c, R, _ = report(p, D, w, '--no-play'); check(c == 0 and not [i for i in R['issues'] if i['severity'] == 'fail'], 'the untouched file has none of them'); h = (w / 'report' / 'report.html').read_text(encoding='utf-8'); check('http://' not in h and 'https://' not in h, 'the page loads nothing from outside')
    x = variant('test-deck.html', 'kacis.html', **{'Three clicks, one car': '&lt;img src=x onerror=alert(1)&gt; &lt;script&gt;alert(2)&lt;/script&gt;'}); w, p, _ = convert(x, 'escape'); report(p, x, w, '--no-play'); h = (w / 'report' / 'report.html').read_text(encoding='utf-8'); check('<img src=x' not in h and h.count('<script') == 1 and '&lt;img src=x' in h, 'text of the deck is escaped, no script of the deck in the page'); os.remove(q)
# ------------------------------------------------------------------ size and lines
def t_size():
    SZ = {'4x3': ('width:1024px;height:768px', 1024, 768), '16x9': ('width:1920px;height:1080px', 1920, 1080), '9x16': ('height:100vh;aspect-ratio:9/16', 1080, 1920)}; src = (AS / 'test-lines.html').read_text(encoding='utf-8'); px = lambda n: 0.5 if '05' in n else float(re.search(r'\d', n)[0])
    for name, (css, W, H) in SZ.items():
        print(f'size: {name}, no --size'); D = O / f'lines-{name}.html'; D.write_text(re.sub(r'/\*SIZE\*/.*?/\*END\*/', css, src), encoding='utf-8'); w, p, _ = convert(D, f'lines-{name}'); prs, S = tl.load(p, W); err = abs(prs.slide_width / prs.slide_height / (W / H) - 1) * 100; check(err <= .1, f'ratio {W}:{H}', f'{prs.slide_width} x {prs.slide_height} EMU, {err:.4f}% off'); J = json.load(open(w / 'deck.json', encoding='utf-8')); check((J['w'], J['h']) == (W, H), 'size read from the deck', J['size']['source'] + ': ' + J['size']['reason'])
        c, R, _ = report(p, D, w, *([] if LO else ['--no-play'])); T = R['thin_lines']; dv = [t for t in T if t['element'].startswith('#')]; sv = [t for t in T if not t['element'].startswith('#')]; check({t['element'] for t in dv} == {f'#{a}{b}{c}' for a in 'db' for b in ('05', '1', '2') for c in 'hv'}, 'filled strips and CSS borders: 0.5, 1 and 2 px, both directions', len(dv)); check(sorted(t['source_px'] for t in sv) == [.5, .5, 1, 1, 2, 2], 'SVG lines: 0.5, 1 and 2 px, both directions', len(sv)); check(all(t['written_pt'] >= .499 for t in T), 'every line at least 0.5 pt in the file', f'thinnest {min(t["written_pt"] for t in T)} pt'); names = [q['name'] for q in S[0].shapes.values()]; check(not [n for n in names if re.match(r'#[db]0[hv]', n)], '0 px strips and borders made no object'); check(len([q for q in S[0].shapes.values() if q['name'] == 'line']) <= 6 and not any(t['source_px'] == 0 for t in T), 'the 0 px SVG line made no object')
        if LO: v = [t['contrast'].get('lo') for t in T]; check(all(x and x > 40 for x in v), 'every line visible in the picture', f'weakest contrast {min(x or 0 for x in v)} of 255')
        check(c == 0, 'report finds no fault', R['verdict'])
    print('size: manual size wins'); w, p, _ = convert(O / 'lines-4x3.html', 'manual', ['--size', '1280x720']); prs, _ = tl.load(p); check(abs(prs.slide_width / prs.slide_height - 16 / 9) < .001, '--size 1280x720 on a 4:3 deck gives 16:9'); print('size: mixed ratios'); D = O / 'mixed.html'; D.write_text(re.sub(r'/\*SIZE\*/.*?/\*END\*/', SZ['4x3'][0], src).replace('<section class="slide"><h2>Son', '<section class="slide"><h2>Orta</h2></section><section class="slide" style="height:576px"><h2>Son'), encoding='utf-8'); w, p, _ = convert(D, 'mixed'); J = json.load(open(w / 'deck.json', encoding='utf-8')); check((J['w'], J['h']) == (1024, 768) and [m['slide'] for m in J['size']['mixed']] == [3], 'one 16:9 slide among 4:3 slides is named, not stretched', J['size']['mixed'])
# ------------------------------------------------------------------ fonts
def t_fonts():
    print('fonts: a font that exists'); D = AS / 'test-fonts.html'; w, p, _ = convert(D, 'font-ok'); c, R, _ = report(p, D, w, '--no-play'); cat = lambda R, *c: [i for i in R['issues'] if i['cat'] in c]; noisy = cat(R, 'font', 'font-missing', 'fallback', 'glyph', 'lines', 'overflow'); check(not noisy, 'no needless alarm', '; '.join(f'{i["cat"]} {i["element"]}: {i["found"]}' for i in noisy)); check(c == 0, 'exit code 0', c)
    _, S = tl.load(p); t = ''.join(q['text'] for s in S for q in s.shapes.values()); miss = [x for x in ('İğdır, İzmir, Şişli, Çağrı', 'ıİğĞşŞçÇöÖüÜ', 'Türkçe başlık 中文标题', 'Çağrı alındı, ekip şu an yolda', 'gönder("Şişli");', 'HARF ARALIĞI AÇIK SATIR') if x not in t]; check(not miss, 'Turkish and Chinese text read back from the file', miss or 'all found'); mix = [q for s in S for q in s.shapes.values() if 'kalın yazı' in q['text']][0]['runs']; check(any(r['b'] for r in mix) and any(r['i'] for r in mix) and any(not r['b'] and not r['i'] for r in mix), 'bold, italic and regular runs in one line'); check(any(abs(q['rot'] - 348) < .1 for q in S[0].shapes.values()), 'rotated text stays rotated'); check(any(r['spc'] > 1.5 for q in S[0].shapes.values() for r in q['runs']), 'letter spacing kept')
    print('fonts: a font that does not exist'); D = variant('test-fonts.html', 'font-missing.html', **{'font-family:Arial,sans-serif': 'font-family:"Olmayan Yazı",Arial,sans-serif'}); w, p, _ = convert(D, 'font-missing'); c, R, _ = report(p, D, w, '--no-play'); C = {c['key']: c for c in R['checks']}; check(cat(R, 'fallback') and cat(R, 'font-missing'), 'the browser fallback and the missing font are two records', '; '.join(f'{i["cat"]}: {i["found"]}' for i in cat(R, 'fallback', 'font-missing'))); check(C['fit']['state'] == 'unverified' or cat(R, 'lines', 'overflow'), 'line check says that it could only estimate', C['fit']['state'])
    print('fonts: a font that is too wide'); D = AS / 'test-fonts.html'; w, p, _ = convert(D, 'font-ok', build=['--font-map', 'Arial=Courier New'], only_build=True); c, R, _ = report(p, D, w, '--no-play'); check(cat(R, 'lines'), 'changed line count recorded', '; '.join(f'{i["element"]}: {i["expected"]} -> {i["found"]}' for i in cat(R, 'lines')[:3])); check(cat(R, 'overflow'), 'overflow recorded separately', '; '.join(f'{i["element"]}: {i["found"]}' for i in cat(R, 'overflow')[:3])); check(any('hücre' in i['element'] for i in cat(R, 'lines')), 'table cells included'); check(any(i['step'] == 1 for i in cat(R, 'lines', 'overflow')), 'text that only appears with a click included')
# ------------------------------------------------------------------ theme
def t_theme():
    print('theme: two templates'); D = AS / 'test-deck.html'; ta, tb = mt.make(O / 'tema-a.pptx', mt.A), mt.make(O / 'tema-b.pptx', mt.B, mt.A); sha = lambda f: hashlib.sha256(open(f, 'rb').read()).hexdigest(); h0 = sha(ta), sha(tb); w, p0, _ = convert(D, 'theme'); base = zones(p0); _, S0 = tl.load(p0, 1920); info = lambda S: ([(q['kind'], tuple(round(v) for v in q['r'])) for s in S for q in s.shapes.values()], [f for s in S for q in s.shapes.values() for f in [r['face'] for r in q['runs'] if r.get('face') and r['t'] != '\u00a0']], [q['fill'] for s in S for q in s.shapes.values()], [r['c'] for s in S for q in s.shapes.values() for r in q['runs'] if r.get('c')]); g0, f0, c0, t0 = info(S0)
    for tpl, d in ((ta, mt.A), (tb, mt.B)):
        for mode in ('colors', 'fonts', 'both', None):
            n = f'{pathlib.Path(tpl).stem}-{mode or "default"}'; p = O / f'{n}.pptx'; run('build.py', w, '-o', p, '--template', tpl, *(['--theme-mode', mode] if mode else [])); prs, S = tl.load(p, 1920); g, f, c, t = info(S); co = tl.colors_of(prs); fo = tl.fonts_of(prs); z = zones(p); eff = mode or 'both'; ok = g == g0
            if eff in ('colors', 'both'): ok &= all(co[k] == v for k, v in d['colors'].items()) and c != c0
            else: ok &= c == c0 and t == t0
            if eff in ('fonts', 'both'): ok &= fo['+mj-lt'] == d['major'] and fo['+mn-lt'] == d['minor'] and set(f) == {d['major'], d['minor']}
            else: ok &= f == f0
            check(ok, f'{n}: ' + {'colors': 'template colours, fonts unchanged', 'fonts': 'template fonts, colours unchanged', 'both': 'template colours and fonts'}[eff] + ', objects in place', f'accent1 {co["accent1"]}, {fo["+mj-lt"]} / {fo["+mn-lt"]}')
            s = S[0]; L = [[q['fill'] for q, _ in shown(s, k, 'shape') if q['name'] == 'div.lamp'] for k in range(4)]; check(L == [['E0533D']] * 3 + [['2FAE66']] and len(s.clicks) == 3, f'{n}: lamp still red, red, red, green over three clicks'); check(not any(mt.SECRET.encode() in b or b'example.invalid' in b for b in z.values()), f'{n}: no text, note or link of the template in the file')
            if eff != 'fonts': check(b'schemeClr val="accent' in z['ppt/slides/slide1.xml'], f'{n}: accents are theme fields, not fixed colours')
    check((sha(ta), sha(tb)) == h0, 'template files unchanged (SHA-256)'); c, t = run('build.py', w, '-o', O / 'x.pptx', '--template', tb, '--template-master', '2'); check(tl.colors_of(tl.load(O / 'x.pptx')[0])['accent1'] == mt.A['colors']['accent1'], '--template-master 2 takes the second master'); B = json.load(open(w / 'build.json', encoding='utf-8'))['template']; check(len(B['masters']) == 2 and B['reason'], 'masters and the reason of the choice are recorded', B['reason'])
    run('build.py', w, '-o', O / 'm.pptx', '--template', ta, '--font-map', 'Montserrat=Arial'); check(set(info(tl.load(O / 'm.pptx', 1920)[1])[1]) == {'Arial'}, "the user's own --font-map wins over the template"); (O / 'bozuk.pptx').write_text('not a zip', encoding='utf-8'); c, t = run('build.py', w, '-o', O / 'y.pptx', '--template', O / 'bozuk.pptx', ok=()); check(c and 'ERROR' in t and 'Traceback' not in t, 'an unreadable template gives a clear error', t.strip().splitlines()[-1]); run('build.py', w, '-o', p0); check({k: v for k, v in zones(p0).items() if 'slides/slide' in k or 'theme' in k} == {k: v for k, v in base.items() if 'slides/slide' in k or 'theme' in k}, 'without a template the result is the same as before')
# ------------------------------------------------------------------ everything together, then a shorter deck in the same folder
def t_all(name='demo'):
    print('all: demo-tr.html with a template'); D = AS / 'demo-tr.html'; T = mt.make(O / 'tema-a.pptx', mt.A); w, p, t = convert(D, name, build=['--template', T]); c, R, _ = report(p, D, w, *([] if LO else ['--no-play'])); J = json.load(open(w / 'deck.json', encoding='utf-8')); check((J['w'], J['h']) == (1024, 768), '4:3 found'); check(J['source']['clicks'] == [0, 3, 0, 1, 0], 'clicks 0, 3, 0, 1, 0', J['source']['clicks']); check(c == 0, 'report finds no fault', R['verdict'] + ': ' + '; '.join(f'{x["key"]} {x["state"]}' for x in R['checks'] if x['state'] not in ('passed', 'na'))); _, S = tl.load(p, 1024); L = [[q['fill'] for q, _ in shown(S[1], k, 'shape') if q['name'] == 'div.traffic-lamp'] for k in range(4)]; check(L == [['D33F2F']] * 3 + [['2E9E5B']], 'lamp keeps its meaning'); check(any(t['raised'] for t in R['thin_lines']), '0.5 px line raised to a visible width'); check(R['template'] and R['summary']['lost'] == 0, 'template applied, nothing lost'); return w, p, R
def t_rerun():
    w, p, R1 = t_all('rerun') if not (O / 'demo' / 'report' / 'report.json').exists() else (O / 'demo', O / 'demo.pptx', None); print('rerun: a two-slide deck in the same work folder'); D = AS / 'test-deck.html'; run('capture.py', D, '-o', w); q = O / 'second.pptx'; run('build.py', w, '-o', q); c, R, _ = report(q, D, w, '--no-play'); h = (w / 'report' / 'report.html').read_text(encoding='utf-8'); check(R['summary']['output_slides'] == 2 and len({i['slide'] for i in R['steps']} or {1}) <= 2 and 'Iğdır' not in h and h.count('class="slide"') == 2, 'only the new deck in the report'); check(not list((w / 'img').glob('state5_*')) and not (w / 'check' / 'steps.json').exists(), 'no pictures or playback records of the first deck left')
    run('build.py', w, '-o', q, '--fade', '300'); c, R, _ = report(q, D, w, '--no-play'); check(next(x for x in R['checks'] if x['key'] == 'lo_live')['state'] == 'unverified', 'playback of an older file is not taken as evidence')
for n in WHAT: globals()['t_' + n]()
json.dump(dict(passed=not bad, tests=RES), open(O / 'acceptance.json', 'w', encoding='utf-8'), ensure_ascii=False, indent=1); print(f'{len(RES) - len(bad)} of {len(RES)} passed' + ('' if not bad else '; failed: ' + '; '.join(bad))); sys.exit(bool(bad))
