#!/usr/bin/env python3
"""One page that shows everything that differs between the web deck and the .pptx.

  report.py deck.pptx deck.html work [-o report] [--lang tr|en] [--no-play] [--powerpoint]

Writes report/report.html (opens offline, pictures inside) and report/report.json. Compares three things with each other: what a viewer sees
in the page, what capture.py kept of it, and what is really in the file. Live pictures come from LibreOffice (played here if it is installed)
and, with --powerpoint on Windows, from desktop PowerPoint. A test that could not run is listed as not verified, never as passed.
Exit code: 0 no failed test, 1 at least one mandatory test failed, 2 the inputs do not belong together."""
import argparse, base64, datetime, hashlib, html, io, json, math, os, pathlib, re, shutil, subprocess, sys, tempfile, unicodedata
from collections import Counter, OrderedDict
sys.path.insert(0, str(pathlib.Path(__file__).parent)); import motion as mo, timeline as tl, textfit as tf
from PIL import Image, ImageChops, ImageFilter, ImageStat
for _f in (sys.stdout, sys.stderr):
    try: _f.reconfigure(encoding='utf-8', errors='replace')
    except Exception: pass
ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter); ap.add_argument('pptx'); ap.add_argument('html'); ap.add_argument('work'); ap.add_argument('-o', '--out', help='folder for the report (default: work/report)')
ap.add_argument('--lang', choices=('tr', 'en'), default='tr'); ap.add_argument('--no-play', action='store_true', help='do not play the show in LibreOffice'); ap.add_argument('--powerpoint', action='store_true', help='Windows: play a copy in desktop PowerPoint first (same as powerpoint_test.py)'); ap.add_argument('--tolerance', type=float, default=1.0, help='allowed position error in %% of the slide per axis')
A = ap.parse_args(); W_ = pathlib.Path(A.work); OUT = pathlib.Path(A.out) if A.out else W_ / 'report'; CK = W_ / 'check'; TR = A.lang == 'tr'; L = lambda tr, en: tr if TR else en
def die(m): print('ERROR:', m); sys.exit(2)
try: J = json.load(open(W_ / 'deck.json', encoding='utf-8')); B = json.load(open(W_ / 'build.json', encoding='utf-8'))
except FileNotFoundError as x: die(f'{x.filename} is missing. Run capture.py and build.py with this work folder first')
if not J.get('run') or not J['slides'] or 'states' not in J['slides'][0]: die('deck.json was written by an older version. Run capture.py again')
if J['run']['id'] != B['run']: die('build.json belongs to another capture. Run build.py again')
if os.path.isfile(A.html) and J['run'].get('sha256') and hashlib.sha256(open(A.html, 'rb').read()).hexdigest() != J['run']['sha256']: die('this HTML file is not the one that was captured (its contents differ). Run capture.py again')
SHA = hashlib.sha256(open(A.pptx, 'rb').read()).hexdigest(); W, H, PAR = J['w'], J['h'], J['parents']; PT = 960 / W; TOL = A.tolerance / 100; prs, PS = tl.load(A.pptx, W); mo.SW = W
if B['sha256'] != SHA and len(PS) != len(J['slides']): die(f'the file has {len(PS)} slides, the work folder describes {len(J["slides"])}')
here = pathlib.Path(__file__).parent; ENV = dict(os.environ, PYTHONDONTWRITEBYTECODE='1'); CK.mkdir(parents=True, exist_ok=True)
I, CH = [], OrderedDict()  # issues, checks
def issue(cat, sev, slide, step, el, obj, exp, got, fix, **k): I.append(dict(cat=cat, severity=sev, slide=slide, step=step, element=el, object=obj, expected=exp, found=got, fix=fix, **k))
def check(key, title, state, detail, layer, mandatory=True): CH[key] = dict(title=title, state=state, detail=detail, layer=layer, mandatory=mandatory)
def n1(s): return ''.join(c for c in unicodedata.normalize('NFKD', re.sub(r'\s+', '', (s or '').replace('İ', 'i').replace('I', 'i').replace('ı', 'i')).lower()) if not unicodedata.combining(c) and c != '\u00a0')
def chain(c):
    o = []; p = c
    while p is not None: o.append(p); p = PAR.get(str(p))
    return o
RL = set(J.get('source', {}).get('restless', [])); txt = lambda i: re.sub(r'\d+', '#', n1(''.join(i['lines']))) if i['cid'] in RL else n1(''.join(i['lines']))  # digits of a running clock do not count
short = lambda s, n=60: (s[:n - 1] + '…') if s and len(s) > n else (s or '')
name = lambda it: (it.get('nm') or it.get('el') or it['k']) + (f' “{short(" ".join(it.get("lines") or []), 40)}”' if it.get('lines') else '')
kindname = {'video': 'MP4', 'text': L('metin', 'text'), 'box': L('kutu', 'box'), 'edge': L('kenar çizgisi', 'edge'), 'table': L('tablo', 'table'), 'img': L('resim', 'picture'), 'raster': L('resme çevrilen öğe', 'element turned into a picture'), 'shape': L('çizim', 'drawing'), 'rule': L('ince çizgi', 'thin line'), 'line': L('çizgi', 'line'), 'border': L('kenarlık', 'border')}
SAY = [(r'the only master', 'dosyadaki tek master'), (r'chosen with --template-master', '--template-master ile seçildi'), (r'most slides of the template use it \((\d+)\)', r'şablondaki slaytların çoğu bunu kullanıyor (\1)'), (r'the first master.*', 'ilk master (şablonda hangisinin kullanıldığını gösteren slayt yok)'), (r'kept with --theme-map', '--theme-map ile korundu'), (r'(\w+) next to .*: reads as a status or data colour', 'kırmızı ve yeşil birlikte: durum ya da veri rengi sayıldı'), (r'no second dark or light.*', 'şablonda benzer parlaklıkta ikinci bir koyu ya da açık renk yok'), (r'a third dark or light tone', 'üçüncü bir koyu ya da açık ton'), (r'a neutral grey.*', 'nötr gri, her temayla uyumlu'), (r'more than six accent.*', 'altıdan fazla vurgu rengi var'), (r'part of a logo or brand mark', 'logo ya da marka öğesi'), (r'its colour changes during.*', 'sunum sırasında renk değiştiriyor, durum bildiriyor'), (r'named as a status element', 'adı durum öğesi olduğunu söylüyor'), (r'asked for with (--\w+)', r'\1 ile istendi'), (r'content is cut off by a scroll box', 'içerik kaydırma kutusunda kesiliyor'), (r'text is cut off by its scroll box', 'metin kaydırma kutusunda kesiliyor'), (r'gradient text', 'renk geçişli yazı'), (r'background image', 'arka plan resmi'), (r'vertical text', 'dikey yazı'), (r'blend mode', 'karıştırma modu'), (r'complex svg', 'karmaşık SVG'), (r'mask', 'maske'), (r'clip-path over text', 'yazı üzerinde kırpma'), (r'image did not load, left out (.*)', r'resim yüklenmedi \1'), (r'no native equivalent', 'PowerPoint’te karşılığı yok'), (r'filter', 'filtre')]
def say(t):
    for a, b in SAY if TR else []:
        if re.fullmatch(a, t or ''): return re.sub(a, b, t)
    return t
# ---------------------------------------------------------------- 1 file structure
r = subprocess.run([sys.executable, str(here / 'check.py'), A.pptx], capture_output=True, env=dict(ENV, PYTHONIOENCODING='utf-8')); tx = r.stdout.decode('utf-8', 'replace'); faults = [x.split('FAULT', 1)[1].strip() for x in tx.splitlines() if 'FAULT' in x] + [f'slide {n}: {f}' for n, s in enumerate(PS, 1) for f in s.faults]
for f in faults: m = re.match(r'slide (\d+): (.*)', f); issue('structure', 'fail', int(m[1]) if m else None, None, '', None, L('geçerli yapı', 'valid structure'), m[2] if m else f, L('build.py’yi yeniden çalıştırın; dosyayı elle düzeltmeyin', 'Run build.py again; do not repair the file by hand'))
check('xml', L('Dosya yapısı ve animasyon ağacı', 'File structure and animation tree'), 'failed' if faults or r.returncode else 'passed', L(f'{len(faults)} hata', f'{len(faults)} faults') if faults else L('hedef nesneler, tıklama grupları ve kimlikler tutarlı', 'targets, click groups and ids are consistent'), 'xml')
# ---------------------------------------------------------------- 2 slides and ratio
src = J.get('source', {}); reached = src.get('reached', []); missing = [k for k in range(1, src.get('slides', 0) + 1) if k not in reached]; part = src.get('only')
for k in missing: issue('slides', 'fail', None, None, L(f'kaynak slayt {k}', f'source slide {k}'), None, L('tuşla ulaşılabilmesi', 'reachable with the key'), L(f'{src.get("key")} tuşu bu slayta gelmedi', f'{src.get("key")} never got there'), L('--key ile sunumun kullandığı tuşu verin ya da --slides seçicisini düzeltin', 'Give the key the deck uses with --key, or correct --slides'))
ok = len(PS) == len(J['slides'])
if not ok: issue('slides', 'fail', None, None, '', None, str(len(J['slides'])), str(len(PS)), L('build.py’yi yeniden çalıştırın', 'Run build.py again'))
check('slides', L('Slayt sayısı', 'Slide count'), 'failed' if missing or not ok else 'partial' if part or src.get('late') else 'passed', L(f'kaynakta {src.get("slides")}, ulaşılan {len(reached)}, dosyada {len(PS)}', f'{src.get("slides")} in the source, {len(reached)} reached, {len(PS)} in the file') + (L(f'; yalnızca {part} istendi', f'; only {part} was asked for') if part else '') + (L('; sayım süre sınırında durdu', '; counting stopped at the time limit') if src.get('late') else ''), 'xml')
err = abs(prs.slide_width / prs.slide_height / (W / H) - 1) * 100; sz = J.get('size', {})
WHY = {'--size': L('komut satırında verildi', 'given on the command line'), 'engine': L('sunum motorunun ayarı', 'setting of the slide engine'), 'fixed slides': L('sabit slayt ölçüsü', 'fixed slide size'), 'aspect ratio': L('slaytların CSS oranı', 'CSS ratio of the slides'), 'svg viewBox': L('slaydın tamamını kaplayan SVG', 'SVG that fills the whole slide'), 'stage': L('sabit ölçülü ana kapsayıcı', 'stage of fixed size'), 'stage ratio': L('ana kapsayıcının CSS oranı', 'CSS ratio of the stage'), 'default': L('akışkan düzen, sunum oran belirtmiyor; varsayılan kullanıldı', 'fluid layout, the deck names no ratio; default used')}
if err > .1: issue('ratio', 'fail', None, None, '', None, f'{W}:{H}', f'{prs.slide_width}:{prs.slide_height}', L('build.py’yi yeniden çalıştırın', 'Run build.py again'))
for m in sz.get('mixed', []): issue('ratio', 'info', m['slide'], None, L('slayt', 'slide'), None, f'{m["w"]}×{m["h"]}', f'{W}×{H}', L('PowerPoint’te tek sayfa boyutu olur. Slayt bütün olarak küçültülüp ortalandı; esnetilmedi, kırpılmadı', 'PowerPoint has one page size. The slide was scaled down whole and centred; not stretched, not cropped'))
check('ratio', L('Slayt oranı', 'Slide ratio'), 'failed' if err > .1 else 'passed', f'{W}×{H}, {WHY.get(sz.get("source"), sz.get("source", ""))}; ' + L(f'oran hatası %{err:.3f}', f'ratio error {err:.3f}%') + (L(f'; {len(sz["mixed"])} slaytın oranı farklı, boşluk bırakılarak ortalandı', f'; {len(sz["mixed"])} slides have another ratio and were centred') if sz.get('mixed') else ''), 'xml')
# ---------------------------------------------------------------- 3 page -> capture
cen = Counter(); lostc = 0; shown = {}
for d in J['slides']:
    warn = {w.split(':')[0].split(' ')[0]: w for w in d.get('warn', [])}; seen = {}
    for st in d['states']:
        its = st['items']; by = {}; [by.setdefault(i['cid'], []).append(i) for i in its]; svgs = {i.get('svg') for i in its if i.get('svg') is not None}; root = d.get('root')
        for c in st['census']:
            key = (c['cid'], c['kind'], c.get('side'), tuple(c.get('parts', [])))
            if c['why']: cen['skipped'] += key not in seen; seen.setdefault(key, 'skip'); continue
            ch = chain(c['cid']); up = [i for a in ch for i in by.get(a, [])]; pic = next((i for i in up if i['k'] in ('raster', 'img')), None); ok = False
            dg = (lambda x: re.sub(r'\d+', '#', x)) if c['cid'] in RL else (lambda x: x)
            if c['kind'] == 'text': ok = all(any(dg(n1(p)) in dg(n1(i.get('text') or ' '.join(i['lines']))) for i in up if i['k'] in ('text', 'table')) for p in c['parts'])
            elif c['kind'] == 'svg': ok = c['cid'] in svgs or any(c['cid'] in chain(i['cid']) for i in its if i['k'] in ('shape', 'text'))
            elif c['kind'] in ('box', 'rule', 'border'): ok = any(i['k'] in ('box', 'edge', 'table', 'raster', 'img') for i in by.get(c['cid'], [])) or any(i['k'] == 'table' for i in up) or (c['r'][2] >= W * .98 and c['r'][3] >= H * .98 and (c.get('c') in (None, root) or any(i['full'] for i in its if i['k'] in ('box', 'raster'))))
            elif c['kind'] == 'table': ok = any(i['k'] == 'table' for i in by.get(c['cid'], [])) or any(c['cid'] in chain(i['cid']) for i in its)
            else: ok = bool(by.get(c['cid']))
            res = 'ok' if ok else 'picture' if pic else 'lost'; old = seen.get(key)
            if old in ('ok', 'picture', 'lost'): continue
            seen[key] = res; cen[res] += 1; cen[(c['kind'] if c['kind'] != 'border' else 'rule', res)] += 1
            if res == 'lost': 
                lostc += 1; w = next((v for k, v in warn.items() if k == c['nm']), ''); thin = c['kind'] in ('rule', 'border', 'line'); issue('line' if thin else 'capture', 'fail', d['n'], st['step'], c['nm'] + (f' “{short(c["text"], 40)}”' if c.get('text') else ''), None, L(f'görünen {kindname.get(c["kind"], c["kind"])}', f'visible {kindname.get(c["kind"], c["kind"])}') + (f', {c["w"]:g} px' if thin else ''), L('yakalamada kayboldu', 'lost during capture') + (f' ({say(w.split(": ", 1)[-1])})' if w else ''), L('Öğeyi --raster ile resim olarak alın ya da HTML’de sadeleştirip yeniden yakalayın', 'Take it as a picture with --raster, or simplify it in the HTML and capture again'), cid=c['cid'])
tot = cen['ok'] + cen['picture'] + cen['lost']
check('capture', L('Sayfada görünen → yakalanan', 'Seen in the page → captured'), 'failed' if lostc else 'passed' if tot else 'unverified', L(f'{tot} görünür öğe; {cen["ok"]} nesne, {cen["picture"]} resim içinde, {cen["lost"]} kayıp; {cen["skipped"]} öğe bilerek dışarıda (tarayıcı düğmesi, not, kırpılan alan)', f'{tot} visible elements; {cen["ok"]} as objects, {cen["picture"]} inside pictures, {cen["lost"]} lost; {cen["skipped"]} left out on purpose (browser controls, notes, clipped parts)'), 'dom')
# ---------------------------------------------------------------- 4 capture -> file, state by state
CM = {c['hex']: [c['result']] for c in (B.get('template') or {}).get('colors', [])}; colerr = lostb = 0; poserr = 0; viserr = 0; states = []; steps_ok = Counter(); cnt = Counter(); maxerr = 0; changed = B['sha256'] != SHA
def anchor(q, r):  # the point of a text that must not move: its aligned side, vertical middle
    x0, x1 = q['ink'][0], q['ink'][2]; m = (q['ink'][1] + q['ink'][3]) / 2; al = q.get('al') or 'left'; return ({'center': (x0 + x1) / 2, 'right': x1}.get(al, x0), m, al)
for d, b, s in zip(J['slides'], B['slides'], PS):
    n = d['n']; objs = b['objs']; gone = set(); bg = set(b['covered']) | {b['back']}
    for o in b['objs']:
        q = s.shapes.get(o['id'])
        if not q:
            gone.add(o['id']); lostb += 1; issue('object', 'fail', n, (o['born'] or 0), name(o), o['id'], L(f'{kindname.get(o["k"], o["k"])} nesnesi', f'{kindname.get(o["k"], o["k"])} object') + (L(' (renk değişmeden önceki hali)', ' (as it looks before its colour changes)') if o['stand_in'] else ''), L('dosyada yok', 'not in the file'), L('build.py’yi yeniden çalıştırın; dosya elle düzenlendiyse nesneyi geri ekleyin', 'Run build.py again; if the file was edited, put the object back')); continue
        if o['k'] == 'text':
            want = ''.join('\n' if z['br'] else z['t'] for z in o['runs']); have = q['text']
            if n1(want.replace('\n', '')) != n1(have.replace('\n', '')) and n1(''.join(o['lines'])) != n1(have.replace('\n', '')): issue('text', 'fail', n, o['born'] or 0, name(o), o['id'], short(want), short(have), L('Metni kaynakla karşılaştırın, sonra yeniden üretin', 'Compare the text with the source, then build again')); viserr += 1
    # effects that were written but are not there any more
    have = Counter((g, f['id'], f['cls']) for g, G in enumerate([s.auto, *s.clicks]) for f in G); stp = sorted({f['step'] for f in b['fx'] if f['step']}); CLS = dict(play='mediacall', move='entr', fade='entr', appear='entr', wipe='entr', vanish='exit', path='path', spin='emph', grow='emph', blink='emph'); lostfx = 0
    if len(s.clicks) != b['clicks']: issue('click', 'fail', n, None, L('tıklama sayısı', 'number of clicks'), None, str(b['clicks']), str(len(s.clicks)), L('build.py’yi yeniden çalıştırın', 'Run build.py again'))
    for k_, c in Counter((f['step'], f['i'], CLS[f['kind']]) for f in b['fx']).items():
        g = k_[0]; m = c - have.get((g, k_[1], k_[2]), 0)
        if m > 0 and k_[1] not in gone:
            o = next((o for o in b['objs'] if o['id'] == k_[1] or o['grp'] == k_[1]), None); lostfx += m; issue('effect', 'fail', n, g, name(o) if o else f'#{k_[1]}', k_[1], L(f'{c} efekt ({dict(mediacall="video", entr="giriş", exit="çıkış", path="hareket yolu", emph="vurgu")[k_[2]]})', f'{c} effect(s) ({dict(mediacall="media", entr="entrance", exit="exit", path="motion path", emph="emphasis")[k_[2]]})'), L(f'{c - m} efekt', f'{c - m} effect(s)'), L('Animasyon silinmiş. build.py ile yeniden üretin', 'The animation was removed. Build again'))
    for k, st in enumerate(d['states']):
        t = (d['entry'] if k == 0 else d['steps'][k - 1])['end']; z = s.at(k, max(0, t - (b['base'] if k == 0 else 0)) + b.get('lead', 0) + 400); bad = 0; used = set()
        for i in st['items']:
            if i['cid'] in bg and i['full'] or i['cid'] in RL and i['k'] != 'text': continue  # the backdrop; things that drift all the time
            c = [o for o in objs if o['k'] == i['k'] and i['cid'] in o['cids'] and (i['k'] != 'text' or txt(o) == txt(i))]; alive = [o for o in c if o['id'] not in gone and z.get(o['id'], {}).get('vis')]; used |= {o['id'] for o in c}
            if not c:
                if i['k'] == 'shape' or i['r'][2] < .05 or i['r'][3] < .05: continue
                issue('object', 'warn', n, k, name(i), None, L('dosyada karşılığı olması', 'a counterpart in the file'), L('karşılığı kaydedilmemiş', 'no counterpart recorded'), L('Görüntülerden kontrol edin', 'Check in the pictures')); continue
            if not alive:
                if all(o['id'] in gone for o in c): bad += 1; continue
                bad += 1; viserr += 1; issue('click', 'fail', n, k, name(i), c[0]['id'], L('bu adımda görünmesi', 'visible at this step'), L('gizli', 'hidden'), L('Bu nesnenin animasyonu eksik ya da yanlış adımda. Yeniden üretin', 'The animation of this object is missing or on the wrong step. Build again')); continue
            best = None
            for o in alive:
                q = z[o['id']]; P = s.shapes[o['id']]
                if i['k'] == 'text' and i.get('ink') and abs(i.get('rot') or 0) < .1:
                    ax, ay, al = anchor(i, i['r']); w = q['w']; ox = {'center': q['x'], 'right': q['x'] + w / 2}.get(al, q['x'] - w / 2); fs = max([r_['fs'] for r_ in o['runs'] if r_.get('fs')] or [0]); ind = fs * 1.1 if P['xml'].find('.//' + tl.A + 'buChar') is not None or P['xml'].find('.//' + tl.A + 'buAutoNum') is not None else 0; ox += ind if al == 'left' else -ind if al == 'right' else 0; lh = i.get('lh') or q['h']; known = any(r_.get('known') for r_ in o['runs']); ey = q['y'] - q['h'] / 2 + (1.8 * lh - (.25 if known else .22) * i['fs']) / 2 - i['base'] if i.get('base') and i.get('fs') and i.get('tag') != 'svgtext' else q['y'] - ay  # baseline of the first line
                    e = (abs(ox - ax) / W, abs(ey) / H, ox - ax, ey)
                else:
                    cx, cy = i['r'][0] + i['r'][2] / 2, i['r'][1] + i['r'][3] / 2
                    if i['k'] == 'edge': a_ = math.radians(i.get('rot') or 0); cx += math.sin(a_) * i['r'][3] / 2; cy -= math.cos(a_) * i['r'][3] / 2  # only the top border
                    e = (abs(q['x'] - cx) / W, abs(q['y'] - cy) / H, q['x'] - cx, q['y'] - cy)
                if best is None or max(e[:2]) < max(best[0][:2]): best = (e, o)
            e, o = best
            if i['k'] == 'shape' and len(o['cids']) > 1 or i['k'] == 'shape' and any(f['i'] in (o['id'], o['grp']) and f['loop'] for f in b['fx']): continue  # several drawings in one shape, or a dot on an endless path
            maxerr = max(maxerr, *e[:2]); want = i.get('c')
            if want and i['k'] in ('text', 'box', 'shape'):
                got = [next((r_['c'] for r_ in s.shapes[a['id']]['runs'] if r_.get('c') and r_['t'].strip()), None) if i['k'] == 'text' else s.shapes[a['id']]['fill'] for a in alive]; got = [g for g in got if g]; okc = [want, *CM.get(want, [])]; far = lambda p, q: max(abs(int(p[j:j + 2], 16) - int(q[j:j + 2], 16)) for j in (0, 2, 4))
                if got and min(far(g, w) for g in got for w in okc) > 24: bad += 1; colerr += 1; issue('color', 'fail', n, k, name(i), o['id'], '#' + okc[-1], '#' + got[0], L('Rengi geri alın ya da yeniden üretin', 'Set the colour back or build again'))
            if max(e[:2]) > TOL: bad += 1; poserr += 1; issue('position', 'fail', n, k, name(i), o['id'], L(f'konum ±%{A.tolerance:g}', f'position within {A.tolerance:g}%'), L(f'yatay {e[2]:+.0f} px (%{e[0] * 100:.1f}), dikey {e[3]:+.0f} px (%{e[1] * 100:.1f})', f'{e[2]:+.0f} px ({e[0] * 100:.1f}%) across, {e[3]:+.0f} px ({e[1] * 100:.1f}%) down'), L('Nesneyi kaynak konumuna alın ya da yeniden üretin', 'Move the object back or build again'))
        for o in objs:
            if o['id'] in gone or o['id'] in used or o['k'] != 'text' or not z.get(o['id'], {}).get('vis'): continue
            if any(txt(o) == txt(i) for i in st['items'] if i['k'] == 'text'): continue
            bad += 1; viserr += 1; issue('click', 'fail', n, k, name(o), o['id'], L('bu adımda gizli olması', 'hidden at this step'), L('görünüyor', 'visible'), L('Çıkış efekti eksik. Yeniden üretin', 'Its exit effect is missing. Build again'))
        states.append(dict(slide=n, step=k, bad=bad)); 
        if k: steps_ok['all'] += 1; steps_ok['ok'] += not bad and k <= len(s.clicks)
objs_n = sum(not o['stand_in'] for b in B['slides'] for o in b['objs'])
check('objects', L('Yakalanan → dosyadaki nesneler', 'Captured → objects in the file'), 'failed' if lostb or any(i['cat'] == 'text' for i in I) else 'passed', L(f'{objs_n} nesne beklendi, {lostb} eksik', f'{objs_n} objects expected, {lostb} missing') + (L('; dosya üretildikten sonra değiştirilmiş', '; the file was changed after it was built') if changed else ''), 'xml')
unl = [L('kaynak sürekli değişiyor: ', 'keeps changing by itself: ') + ', '.join(src['unstable'])] if src.get('unstable') else []
for k in src.get('limit', []): issue('click', 'warn', k, None, L('tıklama sayımı', 'click count'), None, L('bütün adımlar', 'all steps'), L('60 adımda duruldu', 'stopped after 60 steps'), L('Bu slaytta her tuş bir şeyi değiştiriyor; sonrası kontrol edilmedi', 'Every key press changes something here; the rest was not checked'))
anyc = steps_ok['all']; cf = viserr or poserr or colerr or any(i['cat'] in ('click', 'effect') and i['severity'] == 'fail' for i in I)
check('states', L('Her adımda görünen nesne, metin, renk ve konum', 'Objects, texts, colours and positions at every step'), 'failed' if cf else 'partial' if src.get('limit') else 'passed', L(f'{len(states)} görünüm, {anyc} tıklama; {steps_ok["ok"]} tıklama kaynakla aynı; en büyük konum farkı %{maxerr * 100:.2f}', f'{len(states)} states, {anyc} clicks; {steps_ok["ok"]} clicks match the source; largest position error {maxerr * 100:.2f}%') + ('; ' + '; '.join(unl) if unl else ''), 'xml')
# ---------------------------------------------------------------- 5 on the way: positions between start and end, delay, duration
MOT = []
for d, b, s in zip(J['slides'], B['slides'], PS):
    for k, cap in enumerate([d['entry'], *d['steps']]):
        done = set()
        for o in b['objs']:
            if o['stand_in'] or o['cid'] in RL or o['cid'] in done or o['id'] not in s.shapes or not o['cid'] or str(o['cid']) not in cap['rec']: continue
            tr = mo.traj(cap, o['cid'], PAR, d['slide'], not o['sc']); done.add(o['cid']); f = tr[-1]; rng = max(max(abs(q[1] - f[1]) / W, abs(q[2] - f[2]) / H) for q in tr)
            if rng < .01 or not f[1] or any(x['i'] in (o['id'], o['grp']) and (x['loop'] or x['kind'] == 'wipe') for x in b['fx']): continue  # a growing bar is wiped in, its middle does not travel
            lead = b.get('lead', 0) if k == 0 else 0; base = b['base'] if k == 0 else 0; mv = [q for q in tr if max(abs(q[1] - f[1]) / W, abs(q[2] - f[2]) / H) > rng * .02]; st = [q for q in tr if max(abs(q[1] - tr[0][1]) / W, abs(q[2] - tr[0][2]) / H) > rng * .02]
            if not st: continue
            seen = next((j for j, q in enumerate(tr) if q[6] > .02), 0); t0, t1 = max(st[0][0], tr[max(0, seen - 1)][0]), mv[-1][0]  # moves made while hidden do not count
            if t1 - t0 < 60: continue  # a jump, not a movement
            F = lambda t: s.at(k, t - base + lead).get(o['id']); z1 = F(t1 + 30000)
            if z1 and not z1['vis']: z1 = next((q for q in (F(t) for t in range(int(cap['end']) + 1200, int(t1), -20)) if q and q['vis']), None)  # a turning object is swapped for a clean copy at the end
            if not z1 or not z1['vis']: continue
            g = lambda q, r: max(abs(q['x'] - r['x']) / W, abs(q['y'] - r['y']) / H); path = [(t, F(t)) for t in range(0, int(cap['end']) + 1200, 20)]; p0 = path[0][1]; m0 = next((t for t, q in path if g(q, p0) > rng * .02), None); m1 = next((t for t, q in reversed(path) if g(q, z1) > rng * .02), None); v0 = next((t for t, q in path if q['vis']), 0); m0 = max(m0, v0 - 20) if m0 is not None and v0 > 20 else m0
            if m0 is None: sm = [dict(t=round(t0), dx=round(rng * 100, 2), dy=round(rng * 100, 2))]  # it does not move at all in the file
            else:
                sm = []; vis = lambda t: next((q[6] for q in reversed(tr) if q[0] <= t), tr[0][6])
                for u in (.25, .5, .75, 1):  # the path itself, measured from the start of the movement; a late start is reported as delay
                    t = t0 + (t1 - t0) * u; q = F(m0 + t - t0); a = next((x for x in zip(tr, tr[1:]) if x[1][0] >= t), (tr[-1], tr[-1])); v = 0 if a[1][0] == a[0][0] else (t - a[0][0]) / (a[1][0] - a[0][0]); hx, hy = (a[0][j] + (a[1][j] - a[0][j]) * v - f[j] for j in (1, 2))
                    if vis(t) > .25: sm.append(dict(t=round(t), dx=round(abs(q['x'] - z1['x'] - hx) / W * 100, 2), dy=round(abs(q['y'] - z1['y'] - hy) / H * 100, 2)))
            e = max([max(x['dx'], x['dy']) for x in sm] or [0])
            MOT.append(dict(slide=d['n'], step=k, element=o['el'], object=o['id'], samples=sm, max_error=e, delay_dev=None if m0 is None else round(m0 - t0), duration_dev=None if m0 is None or m1 is None else round((m1 - m0) - (t1 - t0))))
            if e > max(A.tolerance, 1) * 2.5: issue('motion', 'warn', d['n'], k, o['el'], o['id'], L('kaynakla aynı yol', 'same path as the source'), L(f'yolda en çok %{e:.1f} sapma', f'up to {e:.1f}% off on the way'), L('play.py ile bu slaydı filme alıp bakın', 'Film this slide with play.py and look at it'))
if MOT:
    e = max(m['max_error'] for m in MOT); dl = [abs(m['delay_dev']) for m in MOT if m['delay_dev'] is not None]; du = [abs(m['duration_dev']) for m in MOT if m['duration_dev'] is not None]; few = sum(len(m['samples']) < 3 for m in MOT)
    check('motion', L('Hareket sırasındaki konum, gecikme, süre', 'Position on the way, delay, duration'), 'passed' if e <= max(A.tolerance, 1) * 2.5 else 'partial', L(f'{len(MOT)} hareket; yolda en büyük fark %{e:.2f}; başlama farkı en çok {max(dl or [0])} ms (slayt girişinde hareket, geçiş bitince başlar), süre farkı en çok {max(du or [0])} ms', f'{len(MOT)} movements; up to {e:.2f}% off on the way; start off by at most {max(dl or [0])} ms (on entering a slide, motion waits for the transition), duration by at most {max(du or [0])} ms') + (L(f'; {few} harekette ara örnek üçten az (öğe o sırada görünmüyor)', f'; fewer than three samples in {few} (not visible yet)') if few else ''), 'xml', False)
else: check('motion', L('Hareket sırasındaki konum, gecikme, süre', 'Position on the way, delay, duration'), 'na', L('konum değiştiren hareket yok', 'nothing changes its position'), 'xml', False)
# ---------------------------------------------------------------- 6 play it: LibreOffice here, PowerPoint on Windows. Only pictures made from exactly this file count
def evidence(f):
    try: x = json.load(open(CK / f, encoding='utf-8-sig'))
    except Exception: return None, ''
    return (x, '') if x.get('sha256') == SHA else (None, L('eski bir dosyaya ait kayıt vardı, kullanılmadı', 'a record of another file was found and not used'))
if A.powerpoint: subprocess.run([sys.executable, str(here / 'powerpoint_test.py'), A.pptx, A.work], env=ENV)
PP, ppold = evidence('powerpoint.json'); LO, loold = evidence('steps.json'); nolo = ''
if not LO and not A.no_play:
    r = subprocess.run([sys.executable, str(here / 'play.py'), A.pptx, A.html, A.work, '--steps'], capture_output=True, env=dict(ENV, PYTHONIOENCODING='utf-8')); LO, _ = evidence('steps.json'); o = (r.stderr or r.stdout).decode('utf-8', 'replace').strip()
    if not LO: nolo = short(o.splitlines()[-1] if o else '', 200)
STILL = {}; BIG = {}; tmp = tempfile.TemporaryDirectory()
if shutil.which('soffice') and shutil.which('pdftoppm') and not A.no_play:
    t = pathlib.Path(tmp.name); fd = pathlib.Path(os.path.expanduser('~/.fonts')); added = []; fd.mkdir(exist_ok=True)
    for f in (W_ / 'fonts').glob('*.ttf'):
        if not (fd / f.name).exists(): shutil.copy(f, fd); added.append(fd / f.name)
    shutil.copy(A.pptx, t / 'd.pptx'); subprocess.run(['soffice', '-env:UserInstallation=file:///tmp/lo_h2p', '--headless', '--convert-to', 'pdf', '--outdir', str(t), str(t / 'd.pptx')], capture_output=True, timeout=600)
    if (t / 'd.pdf').exists(): subprocess.run(['pdftoppm', '-jpeg', '-jpegopt', 'quality=92', '-scale-to-x', '1920' if W >= H else str(round(1920 * W / H)), '-scale-to-y', '-1', str(t / 'd.pdf'), str(t / 'p')]); STILL = {n: f for n, f in enumerate(sorted(t.glob('p-*.jpg')), 1)}
    [f.unlink(missing_ok=True) for f in added]  # fonts of the deck are not left behind on the system
TW, TH = (480, round(480 * H / W)) if W >= H else (round(480 * W / H), 480)
def load(p, trim=False):
    im = Image.open(p).convert('RGB')
    if trim and abs(im.width / im.height / (W / H) - 1) > .012:  # black bars of a show window
        g = im.convert('L').point(lambda v: 255 if v > 14 else 0).filter(ImageFilter.MinFilter(3)); im = im.crop(g.getbbox() or (0, 0, *im.size))
        if abs(im.width / im.height / (W / H) - 1) > .012: k = min(im.width / W, im.height / H); w, h = W * k, H * k; im = im.crop((round((im.width - w) / 2), round((im.height - h) / 2), round((im.width + w) / 2), round((im.height + h) / 2)))
    return im
def small(im): return im.resize((TW, TH), Image.BILINEAR).filter(ImageFilter.GaussianBlur(1.2))
def relief(im): g = im.convert('L'); return ImageChops.difference(g, g.filter(ImageFilter.GaussianBlur(9))).convert('RGB')  # shapes and letters without their colours
RCOL = bool(B.get('template')) and B['template']['mode'] != 'fonts'
def diff(a, b, mask=None): return ImageStat.Stat(ImageChops.difference(a, b).convert('L'), mask).mean[0]
SRC = {(d['n'], st['step']): W_ / 'img' / st['file'] for d in J['slides'] for st in d['states']}; pos = {d['n']: i for i, d in enumerate(J['slides'], 1)}
def quiet(im, n, k):  # clocks and counters show another number in every picture
    for i in J['slides'][pos[n] - 1]['states'][k]['items']:
        if i['cid'] in RL and i.get('ink'): x0, y0, x1, y1 = i['ink']; im.paste(0, tuple(int(v) for v in (max(0, x0 / W * TW - 6), max(0, y0 / H * TH - 6), min(TW, x1 / W * TW + 14), min(TH, y1 / H * TH + 6))))
    return im
SM = {k: small(load(p)) for k, p in SRC.items() if p.exists()}; PIX = {}; STEP = {}
def live(E, tag, title):
    """does the player show the right slide and the right step? Every picture is held against all steps of the source slide, where they differ"""
    if not E or not E.get('states'): return
    want = [(d['n'], k) for d in J['slides'] for k in range(len(d['steps']) + 1)]; inv = {i: n for n, i in pos.items()}; got = {(inv.get(x['slide']), x['step']): x for x in E['states']}; good = miss = wrong = mids = 0
    for n, k in want:
        x = got.get((n, k)); fr = [f for f in (x or {}).get('frames', []) if f.get('file') and (CK / f['file']).exists()]; end = next((f for f in fr if f.get('rest')), None)
        if not x or not end or len(fr) < len(x['frames']): miss += 1; STEP[(tag, n, k)] = 'unverified'; continue
        mids += len(fr) - 1; im = small(load(CK / end['file'], True)); PIX[(tag, n, k)] = CK / end['file']; K = len(J['slides'][pos[n] - 1]['steps']); bad = None
        if x.get('shown_slide') not in (0, None) and x['shown_slide'] != pos[n]: bad = L(f'{x["shown_slide"]}. slayt gösteriliyordu', f'slide {x["shown_slide"]} was shown')
        elif x.get('click_index') not in (None, -1) and x['click_index'] != k: bad = L(f'PowerPoint {x["click_index"]}. tıklamada', f'PowerPoint is at click {x["click_index"]}')
        elif K and (n, k) in SM:
            for j in range(K + 1):
                if j == k or (n, j) not in SM: continue
                m = ImageChops.difference(SM[(n, j)], SM[(n, k)]).convert('L').point(lambda v: 255 if v > 22 else 0); quiet(m, n, k)
                if m.getbbox() and diff(im, SM[(n, k)], m) > diff(im, SM[(n, j)], m) and not (RCOL and diff(relief(im), relief(SM[(n, k)]), m) < diff(relief(im), relief(SM[(n, j)]), m)): bad = L(f'görüntü {j}. adıma daha çok benziyor', f'the picture looks more like step {j}'); break
        for q in ((n, k, -1), (n, k, 1)):  # and it must look more like this slide than like its neighbours
            o = pos[n] - 1 + q[2]
            if bad or (n, k) not in SM or not 0 <= o < len(J['slides']): continue
            z = J['slides'][o]; z = (z['n'], len(z['steps']) if q[2] < 0 else 0); a_, b_ = (relief(im), relief(SM[(n, k)])) if RCOL else (im, SM[(n, k)]); c_ = relief(SM[z]) if RCOL else SM[z]
            if diff(a_, c_) < diff(a_, b_) * .8: bad = L(f'görüntü {z[0]}. slayta daha çok benziyor', f'the picture looks more like slide {z[0]}')
        if bad: wrong += 1; STEP[(tag, n, k)] = 'failed'; issue('click', 'fail', n, k, title, None, L(f'{n}. slayt, {k}. adım', f'slide {n}, step {k}'), bad, L('Bu adımı oynatıcıda elle izleyin', 'Watch this step in the player yourself'))
        else: good += 1; STEP[(tag, n, k)] = 'passed'
    check(tag + '_live', title, 'failed' if wrong else 'unverified' if not good else 'partial' if miss else 'passed', f'{E.get("version", "") if E.get("player", "") in E.get("version", "") else E.get("player", "") + " " + E.get("version", "")}: ' + L(f'{len(want)} görünümden {good} doğru, {wrong} yanlış, {miss} eksik; hareket sırasında {mids} ara kare', f'{good} of {len(want)} states right, {wrong} wrong, {miss} missing; {mids} frames on the way') + (f'; {E["note"]}' if E.get('note') else ''), tag + '_live')
again = L('Windows’ta: python scripts\\powerpoint_test.py deck.pptx work, ardından report.py', 'On Windows: python scripts\\powerpoint_test.py deck.pptx work, then report.py')
tl_, tp_ = L('LibreOffice’te canlı oynatma', 'Live playback in LibreOffice'), L('Masaüstü PowerPoint’te canlı oynatma', 'Live playback in desktop PowerPoint'); live(LO, 'lo', tl_)
if 'lo_live' not in CH: check('lo_live', tl_, 'unverified', nolo or loold or L('çalıştırılmadı', 'not run'), 'lo_live')
live(PP, 'pp', tp_)
if 'pp_live' not in CH: check('pp_live', tp_, 'unverified', (ppold + '. ' if ppold else '') + ('; '.join(PP['errors']) + '. ' if PP and PP.get('errors') else '') + again, 'pp_live')
for s in (PP or {}).get('slides', []):
    e = J['slides'][s['slide'] - 1]; c = next((x['click_count'] for x in PP['states'] if x['slide'] == s['slide'] and (x.get('click_count') or -1) >= 0), None)
    if c is not None and c != len(e['steps']): issue('click', 'fail', e['n'], None, L('PowerPoint tıklama sayısı', 'PowerPoint click count'), None, str(len(e['steps'])), str(c), L('Bu dosyayı ve powerpoint.json kaydını saklayıp bildirin', 'Keep this file and powerpoint.json and report it'))
def stills(P, title, key, none):
    v = {}
    for d in J['slides']:
        if not d['steps'] and pos[d['n']] in P: v[d['n']] = round(diff(small(load(P[pos[d['n']]])), SM[(d['n'], 0)]), 1)  # with clicks a still shows every step at once
    if not P: return check(key, title, 'unverified', none, key, False)
    if RCOL: return check(key, title, 'na', L('renkler şablondan geldiği için kaynakla renk farkı beklenir; şekil ve konumlar yukarıda ölçüldü', 'the colours come from the template, so they differ from the source; shapes and positions are measured above'), key, False)
    hi = {n: x for n, x in v.items() if x > 15}
    for n, x in hi.items(): issue('picture', 'warn', n, 0, L('slayt görüntüsü', 'slide picture'), None, L('ortalama fark ≤ 15', 'mean difference ≤ 15'), str(x), L('İki görüntüyü yan yana açıp farkın nerede olduğuna bakın', 'Open both pictures side by side and look where they differ'))
    check(key, title, 'partial' if hi else 'passed' if v else 'na', L(f'tıklamasız {len(v)} slayt karşılaştırıldı, en büyük ortalama fark {max(v.values())} / 255', f'{len(v)} slides without clicks compared, largest mean difference {max(v.values())} / 255') if v else L('tıklamalı slaytta sabit görüntü bütün adımları üst üste gösterir; canlı oynatmaya bakın', 'a still shows all click steps at once; see live playback'), key, False)
stills(STILL, L('LibreOffice sabit görüntü', 'LibreOffice still picture'), 'lo_still', L('--no-play ile kapatıldı', 'switched off with --no-play') if A.no_play else L('LibreOffice ya da poppler yok', 'LibreOffice or poppler is missing'))
PS_ = {s['slide']: CK / s['still'] for s in (PP or {}).get('slides', []) if s.get('still') and (CK / s['still']).exists()}; stills(PS_, L('PowerPoint sabit görüntü', 'PowerPoint still picture'), 'pp_still', again)
# ---------------------------------------------------------------- 7 fonts: asked for, drawn by the browser, written, embedded
import fonts as ff
FT = tf.Fonts(W_); rows = OrderedDict(); REN = J.get('rendered', {}); PPT = {(s['slide'], t['id'], t.get('row'), t.get('col')): t for s in (PP or {}).get('slides', []) for t in s.get('texts', [])}; ppf = {f['name']: f for f in (PP or {}).get('fonts', [])}; swapped = unv = part_ = 0; GEN = {'serif', 'sans-serif', 'monospace', 'system-ui', 'ui-sans-serif', 'ui-serif', 'ui-monospace', 'cursive', 'fantasy', '-apple-system', 'blinkmacsystemfont'}
def same(a, b): a, b = tf.norm(a), tf.norm(b); return bool(a and b) and (a.startswith(b) or b.startswith(a) or tf.SAME.get(b) == a or tf.SAME.get(a) == b)
real_ = lambda q: [z for z in q['runs'] if z.get('face') and z['t'] != '\u00a0']
for d, b, s in zip(J['slides'], B['slides'], PS):
    for o in b['objs']:
        q = s.shapes.get(o['id']); runs = [z for z in o['runs'] if z['t']] or [z for r_ in (o['cells'] or []) for c in r_ for z in c['runs']]
        if not runs or not q: continue
        have = real_(q)
        for j, z in enumerate(runs):
            f = have[j] if len(have) == len(runs) else have[0] if have and len(runs) == 1 else None; face = f['face'] if f else z['face']
            if f and tf.norm(face) != tf.norm(z['face']): swapped += 1; issue('font', 'fail', d['n'], o['born'] or 0, name(o), o['id'], z['face'], face, L('Metnin fontunu geri alın ya da build.py’yi yeniden çalıştırın', 'Set the font back or run build.py again'))
            req = z['req'].split(',')[0].strip(' "\''); used = Counter()
            for x in REN.get(str(z.get('p'))) or []: used[x['f']] += x['n']
            R = rows.setdefault((req, z['w'], z['it'], face), dict(requested=req, stack=z['req'], weight=z['w'], italic=z['it'], browser=Counter(), written=face, embedded=z['embedded'], theme=z['theme'], chars=0, missing=set(), slides=set(), first=(d['n'], o['born'] or 0, name(o), o['id'])))
            R['browser'].update(used); R['chars'] += len(z['t']); R['slides'].add(d['n']); cs = FT.chars(face, bool(z['b']), z['it'])
            if cs is not None:
                m = {c for c in z['t'] if ord(c) > 32 and ord(c) not in cs and c not in '\u00a0\u200b\u200d\ufe0f' and not ff.ROUTED(c)}; R['missing'] |= m
                if m: issue('glyph', 'warn', d['n'], o['born'] or 0, name(o), o['id'], L('fontta bu karakterler', 'these characters in the font'), f'{face}: {" ".join(sorted(m)[:12])}', L('Tam karakter setli fontu --fonts ile verin', 'Give the full font with --fonts'))
told = set()
for (req, w, it, face), R in rows.items():
    top = R['browser'].most_common(1)[0][0] if R['browser'] else None; n, k, el, oid = R['first']; R['browser_ok'] = None if top is None else req.lower() in GEN or same(top, req) or same(top, B.get('font_map', {}).get(req, '')); R['ppt'] = ('embedded' if ppf[face]['embedded'] else 'named') if face in ppf else None
    R['state'] = 'embedded' if R['embedded'] and '_' not in face else 'template' if R['theme'] and face.lower() not in tf.OFFICE else 'office' if face.lower() in tf.OFFICE else 'missing'; alt = next((x.strip(' "\'') for x in R['stack'].split(',')[1:] if x.strip(' "\'').lower() not in GEN), 'Arial')
    if R['browser_ok'] is False: part_ += 1
    if R['browser_ok'] is False and ('b', req) not in told: told.add(('b', req)); issue('fallback', 'warn', n, k, el, oid, req, L(f'tarayıcı {top} ile çizdi', f'the browser drew it with {top}'), L(f'Fontu bilgisayara kurup yeniden yakalayın ya da --font-map "{req}={alt}" verin', f'Install the font and capture again, or pass --font-map "{req}={alt}"'))
    if R['state'] == 'missing': unv += 1
    if R['state'] == 'missing' and face not in told: told.add(face); issue('font-missing', 'warn', n, k, el, oid, L(f'{face}: gömülü ya da Office ile gelen font', f'{face}: embedded, or a font that comes with Office'), L('ne gömülü ne Office fontu; yüklü olmayan bilgisayarda değişir', 'neither; it changes on a computer without it'), L(f'.ttf dosyasını --fonts KLASÖR ile verin (lisansı izin veriyorsa) ya da --font-map "{req}={alt}" kullanın', f'Give the .ttf with --fonts DIR (if its licence allows), or use --font-map "{req}={alt}"'), slides=sorted({x for r_ in rows.values() if r_['written'] == face for x in r_['slides']}))
    unv += R['state'] == 'template'
cs_ = Counter(r['state'] for r in rows.values())
check('fonts', L('Font eşleşmesi', 'Font match'), 'na' if not rows else 'failed' if swapped else 'partial' if part_ or any(i['cat'] == 'glyph' for i in I) else 'unverified' if unv else 'passed', L(f'{len(rows)} font kullanımı: {cs_["embedded"]} gömülü, {cs_["office"]} Office fontu, {cs_["template"]} şablon fontu, {cs_["missing"]} hedef bilgisayarda bulunmayabilir', f'{len(rows)} font uses: {cs_["embedded"]} embedded, {cs_["office"]} from Office, {cs_["template"]} from the template, {cs_["missing"]} may be missing on the target') + (L(f'; {swapped} yerde yazılandan farklı font', f'; {swapped} places with another font than written') if swapped else '') + ('' if REN and 'error' not in REN else L('; tarayıcının kullandığı font ölçülemedi', '; the font the browser used could not be measured')), 'dom', bool(swapped))
# ---------------------------------------------------------------- 8 lines and overflow
nl = est = ppm = hint = 0; FIT = []; MT = {'powerpoint': L('PowerPoint ölçümü', 'measured in PowerPoint'), 'font': L('font dosyasıyla ölçüldü', 'measured with the font file'), 'hint': L('tahmin; font bu bilgisayarda yok, yerine geçen fontla ölçüldü', 'estimate; the font is not on this computer, its substitute was measured')}
def boxof(st, i):  # the closest box around a text
    x0, y0, x1, y1 = i['ink']; c = [q['r'] for q in st['items'] if q['k'] == 'box' and q['r'][0] <= x0 + 2 and q['r'][1] <= y0 + 2 and q['r'][0] + q['r'][2] >= x1 - 2 and q['r'][1] + q['r'][3] >= y1 - 2 and q['r'][2] > 8 and q['r'][3] > 8]; return min(c, key=lambda r: r[2] * r[3]) if c else [0, 0, W, H]
def tally(how):
    global ppm, est, hint, nl
    nl += 1; ppm += how == 'powerpoint'; est += how == 'font'; hint += how == 'hint'
for d, b, s in zip(J['slides'], B['slides'], PS):
    ink = {}
    for st in d['states']:
        for i in st['items']:
            if i['k'] == 'text' and i.get('ink'): ink.setdefault((i['cid'], txt(i)), (st, i))
    for o in b['objs']:
        q = s.shapes.get(o['id'])
        if not q or o['stand_in']: continue
        have = real_(q)
        if o['k'] == 'text' and o['lines']:
            tx_ = [z for z in o['runs'] if z['t']]; nw = {id(z): (have[j]['face'] if len(have) == len(tx_) else have[0]['face'] if have else z['face']) for j, z in enumerate(tx_)}; nh = len(o['lines']); pp = PPT.get((pos[d['n']], o['id'], None, None)); fs = max(z['fs'] for z in tx_); bul = any(q['xml'].find('.//' + tl.A + x) is not None for x in ('buChar', 'buAutoNum'))
            rs = [dict(z, face=nw.get(id(z))) for z in o['runs']]
            if len(tx_) == 1 and nh > 1 and sum(z['t'] == '\n' for z in q['runs']) == nh - 1 and not any(z['br'] for z in o['runs']): rs = [x for j, t_ in enumerate(o['lines']) for x in ([dict(br=1)] if j else []) + [dict(tx_[0], t=t_, face=nw[id(tx_[0])])]]
            n_, w_, exact = FT.layout(rs, q['r'][2] - (fs * 1.1 if bul else 0), o['ls'], o['wrap'] == 'square', o['code']); how = 'powerpoint' if pp else 'font' if exact else 'hint'; tally(how)
            if pp: n_ = pp['lines']; w_ = pp['w'] / PT
            st, i = ink.get((o['cid'], txt(o)), (None, None)); over = None
            if i and abs(o.get('rot') or 0) < .1:
                R_ = boxof(st, i); x0, y0, x1, y1 = i['ink']; al = o['al'] or 'left'; a0, a1 = {'left': (x0, x0 + w_), 'right': (x1 - w_, x1)}.get(al, ((x0 + x1 - w_) / 2, (x0 + x1 + w_) / 2)); out_ = max(a1 - max(x1, R_[0] + R_[2]), min(x0, R_[0]) - a0); low_ = y0 + n_ * (o['lh'] or fs * 1.2) - max(y1, R_[1] + R_[3])
                if out_ > max(2, fs * .06): over = L(f'kutusundan {out_:.0f} px yana taşıyor', f'{out_:.0f} px wider than its box')
                elif n_ > nh and low_ > fs * .4: over = L(f'kutusundan {low_:.0f} px aşağı taşıyor', f'{low_:.0f} px below its box')
            FIT.append(dict(slide=d['n'], object=o['id'], element=o['el'], text=short(' '.join(o['lines'])), lines_html=nh, lines_ppt=n_, width_html=round(i['ink'][2] - i['ink'][0], 1) if i else None, width_ppt=round(w_, 1), method=how, overflow=over)); sv = 'fail' if pp else 'warn'
            for z in rs:  # words inside a coloured tag: the tag keeps its place, so a wider font in front pushes its words out of it
                pill = next((q['r'] for q in (st or {}).get('items', []) if q['k'] == 'box' and q['cid'] == z.get('p') != o['cid']), None) if i and z.get('t') and len(tx_) > 1 and not pp else None; at = FT.starts.get(id(z))
                if pill and at and at[0] == 1 and (o['al'] or 'left') == 'left' and pill[1] < i['ink'][1] + (o['lh'] or fs * 1.2):
                    a0 = i['ink'][0] + at[1]; a1 = a0 + FT.width(z['t'].strip(), z['face'], bool(z['b']), bool(z['it'])) * z['fs']; off_ = abs((a0 + a1) / 2 - pill[0] - pill[2] / 2)
                    if off_ > fs * .18: over = over or L(f'“{short(z["t"].strip(), 24)}” renkli etiketinden {off_:.0f} px kayıyor', f'“{short(z["t"].strip(), 24)}” sits {off_:.0f} px off its coloured tag'); issue('overflow', sv, d['n'], o['born'] or 0, name(o), o['id'], L('etiketinin içinde', 'inside its tag'), f'{over} ({MT[how]})', L('Şablon fontu daha geniş. --font-map ile kaynak fontu koruyun ya da HTML’de etiketi satır sonuna alın', 'The new font is wider. Keep the original with --font-map, or move the tag in the HTML')); over = None
            if n_ != nh: issue('lines', sv, d['n'], o['born'] or 0, name(o), o['id'], L(f'{nh} satır', f'{nh} line(s)'), L(f'{n_} satır ({MT[how]})', f'{n_} line(s) ({MT[how]})'), L('Doğru fontu --fonts ile verin ya da HTML’de kutuyu genişletin. Metin kısaltılmadı, küçültülmedi', 'Give the right font with --fonts or widen the box in the HTML. Nothing was shortened or shrunk'))
            if over: issue('overflow', sv, d['n'], o['born'] or 0, name(o), o['id'], L('kutusunun içinde', 'inside its box'), f'{over} ({MT[how]})', L('Doğru fontu --fonts ile verin ya da HTML’de kutuyu büyütün', 'Give the right font with --fonts or make the box larger in the HTML'))
        elif o['k'] == 'table':
            j = 0; allr = sum(len(c['runs']) for r_ in o['cells'] for c in r_)
            for r_, R_ in enumerate(o['cells'], 1):
                for c_, c in enumerate(R_, 1):
                    if not c['runs']: continue
                    rs = [dict(z, face=have[j + m]['face'] if len(have) == allr else z['face']) for m, z in enumerate(c['runs'])]; j += len(c['runs']); pp = PPT.get((pos[d['n']], o['id'], r_, c_)); n_, w_, exact = FT.layout(rs, c['w'] * 1.002, c['ls'], True); how = 'powerpoint' if pp else 'font' if exact else 'hint'; tally(how); nh = c['n'] or 1; n_ = pp['lines'] if pp else n_
                    FIT.append(dict(slide=d['n'], object=o['id'], element=f'{o["el"]} [{r_},{c_}]', text=short(''.join(z['t'] for z in c['runs'])), lines_html=nh, lines_ppt=n_, width_html=round(c['w'], 1), width_ppt=round(w_, 1), method=how, overflow=None))
                    if n_ != nh: issue('lines', 'fail' if pp else 'warn', d['n'], 0, L(f'tablo hücresi {r_},{c_}', f'table cell {r_},{c_}') + f' “{short("".join(z["t"] for z in c["runs"]), 40)}”', o['id'], L(f'{nh} satır', f'{nh} line(s)'), L(f'{n_} satır, satır yüksekliği değişir ({MT[how]})', f'{n_} line(s), the row height changes ({MT[how]})'), L('Doğru fontu --fonts ile verin ya da sütunu genişletin', 'Give the right font with --fonts or widen the column'))
nb = sum(i['cat'] in ('lines', 'overflow') for i in I)
check('fit', L('Satır sayısı ve taşma', 'Line count and overflow'), 'na' if not nl else 'failed' if any(i['cat'] in ('lines', 'overflow') and i['severity'] == 'fail' for i in I) else 'partial' if nb else 'unverified' if hint else 'passed', L(f'{nl} metin: {ppm} PowerPoint ölçümü, {est} font dosyasıyla ölçüm, {hint} yalnızca tahmin; {nb} risk', f'{nl} texts: {ppm} measured in PowerPoint, {est} with the font file, {hint} only estimated; {nb} risks'), 'dom', False)
# ---------------------------------------------------------------- 9 thin lines
def seen_line(im, r):
    """how much the line stands out from both its sides (0-255) in a picture"""
    k = im.width / W; hor = r[2] >= r[3]; c = ((r[1] + r[3] / 2) if hor else (r[0] + r[2] / 2)) * k; a, z = ((r[0], r[0] + r[2]) if hor else (r[1], r[1] + r[3])); m = (z - a) * .12 * k; a, z = int(a * k + m), int(z * k - m); half = int(max(1, min(r[2:]) * k / 2)); band = 7 + half; c = int(c)
    if z - a < 3 or c - band < 0 or c + band >= (im.height if hor else im.width) or a < 0 or z > (im.width if hor else im.height): return None
    q = im.crop((a, c - band, z, c + band + 1) if hor else (c - band, a, c + band + 1, z)).resize((1, 2 * band + 1) if hor else (2 * band + 1, 1), Image.BOX); v = [q.getpixel((0, j) if hor else (j, 0)) for j in range(2 * band + 1)]; return max(min(max(abs(p[x] - e[x]) for x in range(3)) for e in (v[0], v[1], v[-1], v[-2])) for p in v[band - half - 1:band + half + 2])
TLN = []; tv = Counter(); unseen = 0
for d, b, s in zip(J['slides'], B['slides'], PS):
    z = s.at(len(d['steps']))
    for t in b['thin']:
        q = s.shapes.get(t['id']); o = z.get(t['id']); sc = {}
        if not q or not o: continue
        r = [o['x'] - o['w'] / 2, o['y'] - o['h'] / 2, o['w'], o['h']]
        if o['vis'] and q['kind'] == 'shape' and min(r[2:]) * PT <= 2.6 and max(r[2:]) > 24:
            for tag, P in (('lo', STILL), ('pp', PS_)):
                f = P.get(pos[d['n']])
                if f: BIG[(tag, d['n'])] = BIG.get((tag, d['n'])) or load(f); sc[tag] = seen_line(BIG[(tag, d['n'])], r)
        TLN.append(dict(slide=d['n'], object=t['id'], element=t['el'], source_px=t['px'], source_pt=t['pt'], written_pt=t['written_pt'], raised=t['raised'], contrast=sc))
        for tag, v in sc.items():
            tv[tag] += v is not None
            if v is not None and v < 5: unseen += 1; issue('line', 'warn', d['n'], len(d['steps']), t['el'], t['id'], L(f'{t["px"]:g} px çizgi görünür', f'{t["px"]:g} px line visible'), L('görüntüde seçilmiyor: ', 'not visible in the picture: ') + dict(lo='LibreOffice', pp='PowerPoint')[tag], L('--min-line değerini büyütün (örneğin 0.75)', 'Raise --min-line (for example 0.75)'))
lt = [i for i in I if i['cat'] == 'line' and i['severity'] == 'fail']; up = sum(t['raised'] for t in TLN)
check('lines', L('İnce çizgiler (2 pt ve altı)', 'Thin lines (up to 2 pt)'), 'failed' if lt else 'na' if not TLN else 'partial' if unseen else 'passed', L(f'{len(TLN)} çizgi dosyada, {len(lt)} kayıp; {up} çizgi görünür en küçük kalınlığa ({B["min_line_pt"]:g} pt) çıkarıldı; görüntüde kontrol edilen: ', f'{len(TLN)} lines in the file, {len(lt)} lost; {up} raised to the smallest visible width ({B["min_line_pt"]:g} pt); checked in pictures: ') + (', '.join(f'{dict(lo="LibreOffice", pp="PowerPoint")[k]} {v}' for k, v in tv.items() if v) or L('yok', 'none')) if TLN or lt else L('çizgi yok', 'no lines'), 'xml', bool(lt))
# ---------------------------------------------------------------- 10 template, pictures instead of objects
T_ = B.get('template')
if T_:
    for l in B['low_contrast']: issue('theme', 'warn', l['slide'], 0, l['el'], l['id'], L(f'karşıtlık {l["before"]}', f'contrast {l["before"]}'), L(f'şablon renkleriyle {l["after"]}', f'{l["after"]} with the template colours'), L('--theme-map "HEX=keep" ile bu rengi koruyun ya da başka alana eşleyin', 'Keep this colour with --theme-map "HEX=keep" or map it elsewhere'))
    check('theme', L('Şirket şablonu', 'Company template'), 'partial' if B['low_contrast'] else 'passed', L(f'{os.path.basename(T_["file"])}, {T_["chosen"]}. master “{T_["name"]}” ({dict(colors="renkler", fonts="fontlar", both="renkler ve fontlar")[T_["mode"]]}); {len(T_["colors"])} renk eşlendi, {len(T_["kept"])} nötr ya da belirsiz renk ve {len(T_["protected"])} durum/logo rengi korundu. Yerleşimler ve logolar alınmaz', f'{os.path.basename(T_["file"])}, master {T_["chosen"]} “{T_["name"]}” ({T_["mode"]}); {len(T_["colors"])} colours mapped, {len(T_["kept"])} neutral or unclear and {len(T_["protected"])} status or logo colours kept. Layouts and logos are not taken over'), 'xml', False)
else: check('theme', L('Şirket şablonu', 'Company template'), 'na', L('--template verilmedi', '--template was not given'), 'xml', False)
RS = []
for d, b in zip(J['slides'], B['slides']):
    why = {w.split(':')[0]: w.split(': ', 1)[-1].replace(' -> picture', '') for w in d.get('warn', []) if '-> picture' in w}
    for o in b['objs']:
        if o['k'] == 'raster' and not o['stand_in']: RS.append(dict(slide=d['n'], object=o['id'], element=o['el'], reason=o['why'] or why.get(o['el'], ''), asked=o['asked']))
# Check the saved media, not just the poster or the build log.
import video
videos = []
for slide, d, b in zip(prs.slides, J['slides'], B['slides']):
    for sid, cfg in b.get('videos', {}).items():
        expected = {k: cfg[k] for k in ('sha256', 'autoplay', 'loop', 'muted', 'volume')}
        expected.update(click=True, poster=True)
        actual = video.inspect_player(slide, sid)
        mismatches = [k for k, value in expected.items() if actual.get(k) != value]
        videos.append(dict(slide=d['n'], object=int(sid), step=cfg['step'], **actual, mismatches=mismatches))
        if mismatches:
            fields = lambda obj: ', '.join(f'{k}={obj.get(k)}' for k in mismatches)
            issue('video', 'fail', d['n'], cfg['step'], 'MP4', int(sid), fields(expected), fields(actual),
                  L('Videoyu kaynaktan yeniden gömün ve oynatmayı kontrol edin.', 'Embed the source again and check playback.'))
stills = [r for r in RS if r['reason'].startswith('unavailable or unsupported MP4')]
for r in stills:
    issue('video', 'warn', r['slide'], None, r['element'], r['object'], 'MP4',
          L('Sabit kare', 'Still frame'), L('Doğrudan erişilebilen bir MP4 kullanın.', 'Provide a directly accessible MP4.'))
if videos or stills:
    good = sum(not v['mismatches'] for v in videos)
    check('video', L('Gömülü MP4 ve oynatma ayarları', 'Embedded MP4 and playback settings'),
          'failed' if good < len(videos) else 'partial' if stills else 'passed',
          L(f'{good}/{len(videos)} video doğrulandı. Sabit kareye dönüşen video sayısı {len(stills)}. Oynatmayı PowerPoint’te sınayın.',
            f'{good}/{len(videos)} videos verified. {len(stills)} still fallbacks. Test playback in PowerPoint.'), 'xml')
# ---------------------------------------------------------------- report.json
ORD = dict(failed=0, partial=1, unverified=2, passed=3, na=4); mand = [c for c in CH.values() if c['mandatory']]; fails = [i for i in I if i['severity'] == 'fail']; code = 1 if any(c['state'] == 'failed' for c in CH.values()) or fails else 0
verdict = 'failed' if code else 'partial' if any(c['state'] == 'partial' for c in CH.values()) else 'unverified' if any(c['state'] == 'unverified' for c in mand) else 'passed'
num = Counter(); src_text = dom_text = 0
for d, b, s in zip(J['slides'], B['slides'], PS):
    for i, q in s.shapes.items(): num[q['kind']] += 1
    num['source_picture'] += sum(o['k'] == 'img' and o['id'] in s.shapes for o in b['objs']); num['scene'] += 2 * bool(b['plates'])
    t = {(c['cid'], n1(c['text'])): c for st in d['states'] for c in st['census'] if c['kind'] == 'text' and not c['why']}; dom_text += len(t); cov = [i for st in d['states'] for i in st['items'] if i['k'] in ('text', 'table')]
    for (cid_, _), c in t.items(): ch = set(chain(cid_)); src_text += any(i['cid'] in ch and all(n1(re.sub(r'\d+', '', p) if cid_ in RL else p) in n1(re.sub(r'\d+', '', i.get('text') or '') if cid_ in RL else i.get('text') or ' '.join(i['lines'])) for p in c['parts']) for i in cov)
xc = sum(len(d['steps']) for d in J['slides']); okx = steps_ok['ok']; vis_ = lambda tag: sum(STEP.get((tag, d['n'], k)) == 'passed' for d in J['slides'] for k in range(1, len(d['steps']) + 1))
SUM = dict(source_slides=src.get('slides'), output_slides=len(PS), unreachable_slides=missing, texts_in_source=dom_text, texts_editable=src_text, objects=dict(text=num['text'], table=num['table'], shape=num['shape'], picture=num['picture'], video=num['video'], group=num['group']), pictures=dict(from_source=num['source_picture'], converted=sum(not r_['asked'] for r_ in RS), requested=sum(bool(r_['asked']) for r_ in RS), carried_scene=num['scene']), clicks=dict(expected=xc, file=okx, libreoffice=vis_('lo') if LO else None, powerpoint=vis_('pp') if PP and PP.get('states') else None), lost=lostc + lostb, font_problems=len({i['expected'] for i in I if i['cat'] in ('font', 'fallback', 'font-missing')}), failed=len(fails), warnings=sum(i['severity'] == 'warn' for i in I))
OUT.mkdir(parents=True, exist_ok=True)
for f in ('report.html', 'report.json'): (OUT / f).unlink(missing_ok=True)
fj = [dict(R, browser=dict(R['browser']), missing=sorted(R['missing']), slides=sorted(R['slides']), first=None) for R in rows.values()]; [f.pop('first') for f in fj]
now = datetime.datetime.now().astimezone().strftime('%Y-%m-%d %H:%M'); DECK = os.path.basename(A.pptx)
json.dump(dict(schema=1, tool='slidekinetics report', created=now, deck=DECK, source=os.path.basename(J['run']['deck']), sha256=SHA, run=J['run']['id'], verdict=verdict, exit_code=code, size=dict(w=W, h=H, source=sz.get('source'), reason=sz.get('reason'), mixed=sz.get('mixed', [])), summary=SUM, checks=[dict(key=k, **c) for k, c in CH.items()], issues=I, motion=MOT, fonts=fj, fit=FIT, thin_lines=TLN, pictures=RS, videos=videos, template=T_, steps=[dict(slide=n, step=k, player={'lo': 'LibreOffice', 'pp': 'PowerPoint'}[t], state=v) for (t, n, k), v in STEP.items()]), open(OUT / 'report.json', 'w', encoding='utf-8'), ensure_ascii=False, indent=1)
# ---------------------------------------------------------------- report.html: one file, pictures inside, nothing loaded, no script of the source deck
E = lambda s: html.escape(str(s if s is not None else ''), quote=True)
def pic(p, trim=False, w=880):
    try: im = load(p, trim)
    except Exception: return ''
    k = min(1, w / max(im.size)); im = im.resize((max(1, round(im.width * k)), max(1, round(im.height * k))), Image.LANCZOS) if k < 1 else im; b = io.BytesIO(); im.save(b, 'JPEG', quality=80); return 'data:image/jpeg;base64,' + base64.b64encode(b.getvalue()).decode()
SN = dict(passed=L('geçti', 'passed'), partial=L('kısmi', 'partial'), failed=L('başarısız', 'failed'), unverified=L('doğrulanamadı', 'not verified'), na=L('uygulanamaz', 'not applicable')); badge = lambda s: f'<span class="b {s}">{SN[s]}</span>'
LAY = OrderedDict(dom=L('Sayfa ve ölçüm', 'Page and measurements'), xml=L('Dosyanın kendisi (XML)', 'The file itself (XML)'), lo_still=L('LibreOffice sabit görüntü', 'LibreOffice still'), lo_live=L('LibreOffice canlı oynatma', 'LibreOffice live'), pp_still=L('PowerPoint sabit görüntü', 'PowerPoint still'), pp_live=L('PowerPoint canlı oynatma', 'PowerPoint live'))
CAT = dict(structure=L('Dosya yapısı', 'File structure'), slides=L('Slayt', 'Slide'), ratio=L('Oran', 'Ratio'), capture=L('Kayıp öğe', 'Lost element'), line=L('İnce çizgi', 'Thin line'), object=L('Eksik nesne', 'Missing object'), text=L('Metin', 'Text'), effect=L('Eksik efekt', 'Missing effect'), click=L('Tıklama adımı', 'Click step'), position=L('Konum', 'Position'), color=L('Renk', 'Colour'), motion=L('Hareket', 'Motion'), picture=L('Görüntü farkı', 'Picture difference'), font=L('Font değişmiş', 'Font changed'), glyph=L('Eksik karakter', 'Missing characters'), fallback=L('Tarayıcı yedek font kullandı', 'Browser used a fallback font'), theme=L('Tema', 'Theme'), lines=L('Satır sayısı', 'Line count'), overflow=L('Taşma', 'Overflow')); CAT['font-missing'] = L('Font bulunamayabilir', 'Font may be missing')
sevs = dict(fail=L('hata', 'error'), warn=L('uyarı', 'warning'), info=L('bilgi', 'note'))
def itable(l, slide=True): return '<div class="tw"><table class="iss"><thead><tr>' + ''.join(f'<th>{h}</th>' for h in ([L('Slayt', 'Slide')] if slide else []) + [L('Adım', 'Step'), L('Tür', 'Kind'), L('Kaynak öğe', 'Source element'), L('PPTX nesnesi', 'PPTX object'), L('Beklenen', 'Expected'), L('Bulunan', 'Found'), L('Öneri', 'Suggested fix')]) + '</tr></thead><tbody>' + ''.join(f'<tr class="{i["severity"]}">' + (f'<td class="n">{E(i["slide"] or "–")}</td>' if slide else '') + f'<td class="n">{"–" if i["step"] is None else i["step"]}</td><td><b>{E(CAT.get(i["cat"], i["cat"]))}</b><small>{sevs[i["severity"]]}</small></td><td>{E(i["element"])}</td><td class="n">{"id " + E(i["object"]) if i["object"] else "–"}</td><td>{E(i["expected"])}</td><td>{E(i["found"])}</td><td>{E(i["fix"])}</td></tr>' for i in l) + '</tbody></table></div>'
def stat(v, t, sub=''): return f'<div class="st"><b>{E(v)}</b><span>{E(t)}</span>{f"<small>{E(sub)}</small>" if sub else ""}</div>'
c_ = SUM['clicks']; o_ = SUM['objects']; p_ = SUM['pictures']; live_ = ', '.join(x for x in (f'LibreOffice {c_["libreoffice"]}' if c_['libreoffice'] is not None else '', f'PowerPoint {c_["powerpoint"]}' if c_['powerpoint'] is not None else L('PowerPoint denenmedi', 'PowerPoint not tried')) if x)
TOP = stat(f'{SUM["source_slides"]} → {SUM["output_slides"]}', L('slayt, kaynak → dosya', 'slides, source → file'), L('ulaşılamayan: ', 'not reachable: ') + (', '.join(map(str, missing)) or L('yok', 'none'))) + stat(f'{src_text} / {dom_text}' if dom_text else '–', L('metin düzenlenebilir', 'texts are editable'), L('payda: sayfada görünen metin öğeleri', 'out of all text elements seen in the page')) + stat(f'{okx} / {xc}' if xc else '0', L('tıklama dosyada doğru', 'clicks right in the file'), (L('izlenerek doğrulanan: ', 'verified by playing: ') + live_) if xc else '') + stat(SUM['lost'], L('kayıp öğe', 'lost elements')) + stat(SUM['font_problems'], L('font sorunu', 'font problems')) + stat(f'{o_["text"]} · {o_["table"]} · {o_["shape"]} · {o_["picture"]}', L('metin kutusu · tablo · şekil · resim', 'text boxes · tables · shapes · pictures'), L(f'resimlerin {p_["from_source"]} tanesi kaynakta da resim, {p_["converted"]} zorunlu dönüşüm, {p_["requested"]} sizin isteğiniz', f'{p_["from_source"]} pictures are pictures in the source too, {p_["converted"]} had to be converted, {p_["requested"]} you asked for'))
ENVS = [f'Chrome {W}×{H}', (LO or {}).get('version') or L('LibreOffice oynatımı yok', 'no LibreOffice playback'), 'PowerPoint ' + PP['version'] if PP and PP.get('version') else L('masaüstü PowerPoint denenmedi', 'desktop PowerPoint not tried')]
SL = ''
for d, b in zip(J['slides'], B['slides']):
    n = d['n']; l = [i for i in I if i['slide'] == n]; f_ = [i for i in l if i['severity'] == 'fail']; w_ = [i for i in l if i['severity'] == 'warn']; K = len(d['steps']); st_ = 'failed' if f_ else 'partial' if w_ else 'passed'; tabs = panes = ''
    for k in range(K + 1):
        cols = [('HTML', pic(SRC[(n, k)]) if SRC[(n, k)].exists() else '', '')]
        for tag, nm_ in (('pp', 'PowerPoint'), ('lo', 'LibreOffice')):
            if (tag, n, k) in PIX: cols.append((nm_ + L(', oynatılırken', ', while playing'), pic(PIX[(tag, n, k)], True), STEP.get((tag, n, k), '')))
        if len(cols) == 1:
            f = PS_.get(pos[n]) or STILL.get(pos[n]); cols.append(((L('PowerPoint', 'PowerPoint') if pos[n] in PS_ else 'LibreOffice') + L(', sabit görüntü', ', still'), pic(f), '') if f and not K else (L('Çıktı', 'Output'), '', 'unverified'))
        ib = [i for i in l if i['step'] in (k, None)]; mk = 'failed' if any(i['severity'] == 'fail' for i in ib) else ''
        tabs += f'<button type="button" role="tab" aria-selected="{str(k == 0).lower()}" data-k="{k}" class="{mk}">{L("Başlangıç", "Start") if k == 0 else L(f"{k}. tıklama", f"Click {k}")}</button>'; panes += f'<div class="pane" data-k="{k}"{" hidden" if k else ""}>' + ''.join(f'<figure><figcaption>{E(t)} {badge(s_) if s_ else ""}</figcaption>' + (f'<img alt="{E(t)}, {L("slayt", "slide")} {n}, {L("adım", "step")} {k}" src="{im}" loading="lazy">' if im else f'<div class="noimg">{L("Bu adımın görüntüsü yok. Doğrulanmadı.", "No picture of this step. Not verified.")}</div>') + '</figure>' for t, im, s_ in cols) + '</div>'
    ra = [r_ for r_ in RS if r_['slide'] == n]; rq = [r_ for r_ in ra if r_['asked']]; ra = [r_ for r_ in ra if not r_['asked']]
    SL += f'<section class="slide" data-bad="{int(bool(f_ or w_))}" data-fail="{int(bool(f_))}" data-click="{int(K > 0)}" data-pic="{int(bool(ra or rq))}" id="s{n}"><header><h3>{L("Slayt", "Slide")} {n}</h3>{badge(st_)}<span class="meta">{E(short(next((" ".join(o["lines"]) for o in b["objs"] if o["title"]), ""), 70))}</span><span class="meta r">{L(f"{K} tıklama", f"{K} clicks") if K else ""}</span></header>' + (f'<div class="tabs" role="tablist">{tabs}</div>' if K else '') + panes + (itable(l, False) if l else '') + ''.join(f'<p class="pics"><b>{t}</b> {"; ".join(E(r_["element"]) + " (id " + str(r_["object"]) + (", " + E(say(r_["reason"])) if r_["reason"] else "") + ")" for r_ in q)}</p>' for t, q in ((L('Resme çevrilenler:', 'Turned into pictures:'), ra), (L('Sizin isteğinizle resim:', 'Pictures you asked for:'), rq)) if q) + '</section>'
gen = [i for i in I if not i['slide']]
CK_ = ''.join(f'<tr><th colspan="3" class="lay">{E(t)}</th></tr>' + ''.join(f'<tr><td>{E(c["title"])}</td><td>{badge(c["state"])}</td><td>{E(c["detail"])}</td></tr>' for c in l) for t, l in ((t, [c for c in CH.values() if c['layer'] == y]) for y, t in LAY.items()) if l)
FS = dict(embedded=L('gömülü', 'embedded'), office=L('Windows/Office ile gelir', 'comes with Windows/Office'), template=L('şablonun fontu, bilgisayarda yüklü olmalı', 'font of the template, must be installed'), missing=L('bulunmayabilir', 'may be missing')); PF = dict(embedded=L('PowerPoint gömülü font olarak gördü', 'PowerPoint sees it as embedded'), named=L('PowerPoint adını gördü; yüklü olduğunu kanıtlamaz', 'PowerPoint sees the name; that does not prove it is installed'))
FT_ = '<div class="tw"><table><thead><tr>' + ''.join(f'<th>{h}</th>' for h in (L('CSS’te istenen', 'Asked for in CSS'), L('Kalınlık', 'Weight'), L('Tarayıcının kullandığı', 'Used by the browser'), L('Dosyaya yazılan', 'Written to the file'), L('Durum', 'State'), 'PowerPoint', L('Eksik karakter', 'Missing characters'), L('Slayt', 'Slides'))) + '</tr></thead><tbody>' + ''.join(f'<tr><td>{E(R["requested"])}</td><td class="n">{R["weight"]}{L(" italik", " italic") if R["italic"] else ""}</td><td>{E(", ".join(R["browser"]) or L("ölçülemedi", "not measured"))}</td><td>{E(R["written"])}</td><td>{FS[R["state"]]}</td><td>{PF.get(R["ppt"], L("doğrulanamadı", "not verified"))}</td><td>{E(" ".join(sorted(R["missing"]))) or "–"}</td><td class="n">{", ".join(map(str, sorted(R["slides"])[:12]))}</td></tr>' for R in rows.values()) + '</tbody></table></div>'
TM = ''
if T_:
    sw = lambda h: f'<i class="sw" style="background:#{h}"></i>#{h}'
    TM = f'<section class="card"><h2>{L("Şablon eşlemesi", "Template mapping")}</h2><p>{E(CH["theme"]["detail"])}. {L("Master seçimi", "Choice of master")}: {E(say(T_["reason"]))}' + (f'; {L("dosyadakiler", "in the file")}: {E(", ".join(str(m["index"]) + " " + m["name"] for m in T_["masters"]))}' if len(T_['masters']) > 1 else '') + f'. {L("Fontlar", "Fonts")}: {E(T_["major"] or "–")} / {E(T_["minor"] or "–")}</p><div class="tw"><table><thead><tr><th>{L("Sunumdaki renk", "Deck colour")}</th><th>{L("Tema alanı", "Theme field")}</th><th>{L("Yeni renk ya da korunma nedeni", "New colour, or why it stays")}</th></tr></thead><tbody>' + ''.join(f'<tr><td>{sw(c["hex"])}</td><td>{c["slot"]}</td><td>{sw(c["result"])}</td></tr>' for c in T_['colors']) + ''.join(f'<tr><td>{sw(c["hex"])}</td><td>{L("korundu", "kept")}</td><td>{E(say(c["reason"]))}</td></tr>' for c in [*T_['kept'], *T_['protected']]) + '</tbody></table></div></section>'
CSS = ''':root{--bg:#f4f5f3;--card:#fff;--ink:#1d2421;--mut:#5d6863;--line:#d9deda;--ok:#1e6b45;--okb:#dcefe4;--par:#7a5200;--parb:#fbecc8;--bad:#a3261b;--badb:#fbdedb;--unv:#3f4e86;--unvb:#e2e6f7;--na:#5d6863;--nab:#e8ebe9;--foc:#1f5fbf}
@media (prefers-color-scheme:dark){:root{--bg:#151a18;--card:#1e2522;--ink:#e8edea;--mut:#a3b0aa;--line:#35403b;--ok:#9fe0bd;--okb:#1d4231;--par:#f3cf86;--parb:#4a3a12;--bad:#ffb4ab;--badb:#5a211c;--unv:#c0cbff;--unvb:#2c3560;--na:#b3beb9;--nab:#323b37;--foc:#8ab8ff}}
*{box-sizing:border-box}body{margin:0;background:var(--bg);color:var(--ink);font:15px/1.5 system-ui,"Segoe UI",Roboto,Arial,sans-serif}main{max-width:1240px;margin:0 auto;padding:28px 20px 80px}h1{font-size:26px;line-height:1.2;margin:0 0 6px;text-wrap:balance}h2{font-size:18px;margin:0 0 12px}h3{font-size:17px;margin:0}p{margin:0 0 10px;max-width:80ch}.sub{color:var(--mut)}
.b{display:inline-block;padding:1px 9px;border-radius:99px;font-size:13px;font-weight:600;white-space:nowrap}.passed{color:var(--ok);background:var(--okb)}.partial{color:var(--par);background:var(--parb)}.b.failed{color:var(--bad);background:var(--badb)}.unverified{color:var(--unv);background:var(--unvb)}.na{color:var(--na);background:var(--nab)}
.stats{display:grid;grid-template-columns:repeat(auto-fit,minmax(180px,1fr));gap:1px;background:var(--line);border:1px solid var(--line);border-radius:10px;overflow:hidden;margin:20px 0}.st{background:var(--card);padding:14px 16px}.st b{display:block;font-size:24px;line-height:1.2;font-variant-numeric:tabular-nums}.st span{display:block}.st small{display:block;color:var(--mut);font-size:13px;margin-top:4px}
.card,.slide{background:var(--card);border:1px solid var(--line);border-radius:10px;padding:18px;margin:0 0 18px}.tw{overflow-x:auto}table{border-collapse:collapse;width:100%;font-size:14px}th,td{text-align:left;vertical-align:top;padding:8px 10px;border-top:1px solid var(--line)}thead th{border-top:0;color:var(--mut);font-weight:600;white-space:nowrap}.lay{color:var(--mut);font-weight:600;padding-top:16px;border-top:0}.n{font-variant-numeric:tabular-nums;white-space:nowrap}td small{display:block;color:var(--mut)}tr.fail td b{color:var(--bad)}tr.warn td b{color:var(--par)}
.bar{position:sticky;top:0;z-index:2;background:var(--bg);padding:12px 0;display:flex;flex-wrap:wrap;gap:8px;align-items:center}button{font:inherit;color:var(--ink);background:var(--card);border:1px solid var(--line);border-radius:8px;padding:7px 14px;min-height:38px;cursor:pointer}button[aria-pressed=true],button[aria-selected=true]{background:var(--ink);color:var(--bg);border-color:var(--ink)}button.failed:not([aria-selected=true]){border-color:var(--bad);color:var(--bad)}button:focus-visible,a:focus-visible{outline:3px solid var(--foc);outline-offset:2px}
.slide header{display:flex;flex-wrap:wrap;gap:10px;align-items:center;margin-bottom:12px}.meta{color:var(--mut)}.r{margin-left:auto}.tabs{display:flex;flex-wrap:wrap;gap:6px;margin-bottom:12px}.pane{display:grid;grid-template-columns:repeat(auto-fit,minmax(min(100%,320px),1fr));gap:14px;margin-bottom:12px}.pane[hidden]{display:none}figure{margin:0}figcaption{color:var(--mut);font-size:14px;margin-bottom:6px;min-height:24px}img{display:block;width:100%;height:auto;border:1px solid var(--line)}.noimg{display:grid;place-items:center;aspect-ratio:var(--ar);border:1px dashed var(--mut);color:var(--mut);padding:16px;text-align:center}.pics{margin:12px 0 0;color:var(--mut);max-width:none;font-size:14px}.sw{display:inline-block;width:14px;height:14px;border:1px solid var(--mut);border-radius:3px;margin-right:6px;vertical-align:-2px}#none{padding:30px 0;color:var(--mut)}'''
JS = '''const Q=(s,r=document)=>[...r.querySelectorAll(s)],S=Q('.slide'),F=Q('.bar button');function show(f){F.forEach(b=>b.setAttribute('aria-pressed',b.dataset.f===f));let n=0;S.forEach(s=>{const on=f==='all'||s.dataset[f]==='1';s.hidden=!on;n+=on});document.getElementById('none').hidden=n>0}
F.forEach(b=>b.addEventListener('click',()=>show(b.dataset.f)));S.forEach(s=>Q('.tabs button',s).forEach(b=>b.addEventListener('click',()=>{Q('.tabs button',s).forEach(x=>x.setAttribute('aria-selected',x===b));Q('.pane',s).forEach(p=>p.hidden=p.dataset.k!==b.dataset.k)})));show(S.some(s=>s.dataset.bad==='1')?'bad':'all')'''
cntf = lambda k: sum(f'data-{k}="1"' in x for x in SL.split('<section class="slide"')[1:]); VT = dict(failed=L('Düzeltilmesi gereken yerler var', 'Some things need fixing'), partial=L('Çalışıyor, bakılması gereken yerler var', 'Works, with points to look at'), unverified=L('Hata bulunmadı, bazı testler çalıştırılamadı', 'No faults found, some tests could not run'), passed=L('Zorunlu testlerin hepsi geçti', 'All mandatory tests passed'))[verdict]
nonce = hashlib.sha256((SHA + now).encode()).hexdigest()[:20]
fbtn = lambda f, t, c: f'<button type="button" data-f="{f}" aria-pressed="false">{t} ({c})</button>'
doc = f'''<!doctype html><html lang="{A.lang}"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1"><meta http-equiv="Content-Security-Policy" content="default-src 'none'; img-src data:; style-src 'unsafe-inline'; script-src 'nonce-{nonce}'"><title>{L("Kalite raporu", "Quality report")}: {E(DECK)}</title><style>{CSS}:root{{--ar:{W}/{H}}}</style></head><body><main>
<h1>{VT}</h1><p class="sub">{E(DECK)}, {L("kaynak", "source")}: {E(os.path.basename(J["run"]["deck"]))}. {E(now)}. {L("Ortam", "Environment")}: {E("; ".join(ENVS))}.</p><div class="stats">{TOP}</div>
<section class="card"><h2>{L("Kontroller ve kanıtları", "Checks and their evidence")}</h2><div class="tw"><table><thead><tr><th>{L("Kontrol", "Check")}</th><th>{L("Durum", "State")}</th><th>{L("Ölçüm", "Measured")}</th></tr></thead><tbody>{CK_}</tbody></table></div></section>
{f'<section class="card"><h2>{L("Sunumun geneli", "The deck as a whole")}</h2>{itable(gen, False)}</section>' if gen else ''}
<div class="bar" role="group" aria-label="{L("Slayt filtresi", "Slide filter")}">{fbtn("bad", L("Sorunlu slaytlar", "Slides with findings"), cntf("bad"))}{fbtn("fail", L("Yalnız hatalar", "Errors only"), cntf("fail"))}{fbtn("click", L("Tıklamalı slaytlar", "Slides with clicks"), cntf("click"))}{fbtn("pic", L("Resme çevrilen öğeler", "Converted to pictures"), cntf("pic"))}{fbtn("all", L("Bütün slaytlar", "All slides"), len(J["slides"]))}</div>
{SL}<p id="none" hidden>{L("Bu filtreye uyan slayt yok.", "No slide matches this filter.")}</p>
<section class="card"><h2>{L("Fontlar", "Fonts")}</h2>{FT_}</section>{TM}</main><script nonce="{nonce}">{JS}</script></body></html>'''
(OUT / 'report.html').write_text(doc, encoding='utf-8')
print(L(f'Sonuç: {VT}. {len(fails)} hata, {SUM["warnings"]} uyarı.', f'Result: {VT}. {len(fails)} errors, {SUM["warnings"]} warnings.')); [print(f'  {SN[c["state"]]:14} {c["title"]}: {c["detail"]}') for c in CH.values()]
for i in fails[:40]: print(f'  {sevs["fail"].upper()} {L("slayt", "slide")} {i["slide"] or "–"}, {L("adım", "step")} {"–" if i["step"] is None else i["step"]}: {CAT.get(i["cat"], i["cat"])}, {i["element"]}' + (f' (id {i["object"]})' if i['object'] else '') + f': {i["found"]}')
print('wrote', OUT / 'report.html', 'and', OUT / 'report.json'); sys.exit(code)
