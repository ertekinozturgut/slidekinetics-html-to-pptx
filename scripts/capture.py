#!/usr/bin/env python3
"""Play an HTML deck in Chrome, record how every element moves, save deck.json + pictures.

  capture.py deck.html -o work [--slides SEL] [--ignore SEL] [--raster SEL] [--gif 'SEL=PERIOD_MS']
             [--key ArrowRight] [--size auto|1920x1080] [--max-ms 9000] [--notes notes.json|old.pptx] [--only 1-5]
"""
import argparse, asyncio, base64, hashlib, io, json, os, pathlib, re, shutil, sys, time, urllib.parse, urllib.request
from playwright.async_api import async_playwright
from PIL import Image
import video
HERE = pathlib.Path(__file__).parent

def args():
    p = argparse.ArgumentParser(); a = p.add_argument
    a('deck'); a('-o', '--out', default='work'); a('--slides'); a('--ignore', default=''); a('--raster', default=''); a('--gif', action='append', default=[])
    a('--key', default='ArrowRight'); a('--size', default='auto', help='WIDTHxHEIGHT in CSS px; auto (default) reads it from the deck, 1920x1080 if the deck does not say'); a('--max-ms', type=int, default=9000); a('--quiet-ms', type=int, default=1100); a('--probe-max-s', type=int, default=900, help='time limit for counting slides and clicks'); a('--notes'); a('--only'); a('--probe', action='store_true', help='only report slides and click steps')
    return p.parse_args()

def chrome():
    env = os.environ.get('CHROME', '').strip('"\' ')
    if env and not os.path.exists(env): sys.exit(f'CHROME points to a file that does not exist: {env}')
    win = [os.path.join(os.environ[v], *p) for v in ('PROGRAMFILES', 'PROGRAMFILES(X86)', 'LOCALAPPDATA') if os.environ.get(v) for p in (('Google', 'Chrome', 'Application', 'chrome.exe'), ('Chromium', 'Application', 'chrome.exe'), ('Microsoft', 'Edge', 'Application', 'msedge.exe'))]
    for c in (env, shutil.which('google-chrome'), shutil.which('chromium'), shutil.which('chromium-browser'), '/Applications/Google Chrome.app/Contents/MacOS/Google Chrome', *win):
        if c and os.path.exists(c): return c

def utf8():  # a console with a legacy code page (cp1254, cp932 ...) must not stop the run
    for f in (sys.stdout, sys.stderr):
        try: f.reconfigure(encoding='utf-8', errors='replace')
        except Exception: pass

def across(states, final, restless=()):
    """objects that a click removes or rewrites are missing from the last state: put them back, marked with the click that ends them"""
    if not states: return final
    # a clock or counter shows other digits in every state: that is no click, so the object is not split up for it
    words = lambda i: re.sub(r'\d+', '#', '|'.join(i.get('lines', []))) if i['cid'] in restless else '|'.join(i.get('lines', []))
    key = lambda i: (i['cid'], i['k'], i.get('tag', ''), words(i), i.get('how', ''), i.get('video', {}).get('sha256'), tuple(r.get('a', 1) > .02 for r in i.get('runs', []))); every = [x['items'] for x in states] + [final]; out = list(final); have = [{key(i) for i in l} for l in every]
    for j in range(len(states) - 1, -1, -1):
        at = 0
        for it in every[j]:
            k = key(it); hit = next((n for n, x in enumerate(out) if key(x) == k), None)
            if hit is not None: at = hit + 1; continue
            it['gone'] = j + 1; out.insert(at, it); at += 1
    for it in out:
        first = next(n for n, h in enumerate(have) if key(it) in h)
        if first: it['born'] = first
    return out

def slide_size(a, b):
    """slide size from two measurements in windows of different shape: what stays the same was meant by the author"""
    vr = [a['vw'] / a['vh'], b['vw'] / b['vh']]; big = lambda w, h: w >= 320 and h >= 180
    def same(p, q): return big(*p[:2]) and abs(p[0] - q[0]) < 1 and abs(p[1] - q[1]) < 1
    def ratio(p, q):
        if not (big(*p[:2]) and big(*q[:2])): return None
        x, y = p[0] / p[1], q[0] / q[1]; css = [*(v for v in a['ar'] if v), 16 / 9, 4 / 3, 16 / 10, 3 / 2, 1, 21 / 9, 9 / 16, 3 / 4, 10 / 16, 2 / 3, 2 ** .5, .5 ** .5]; near = next((v for v in css if abs(x / v - 1) < .003), x)  # the measured box is rounded to whole pixels
        return near if abs(x / y - 1) < .004 and abs(x / vr[0] - 1) > .01 and abs(y / vr[1] - 1) > .01 or abs(x / y - 1) < .004 and abs(vr[0] / vr[1] - 1) > .01 else None
    def done(w, h, src, why, mixed=()):
        w, h = float(w), float(h); k = 1 if max(w, h) >= 900 else 1920 / max(w, h) if w >= h else 1920 / h; return dict(w=round(w * k), h=round(h * k), source=src, reason=why, mixed=list(mixed))
    e = a['eng']
    if e and big(e['w'], e['h']): return done(e['w'], e['h'], 'engine', f"{e['name']} is configured for {e['w']:g}x{e['h']:g}")
    P = [(i + 1, p, q) for i, (p, q) in enumerate(zip(a['slides'], b['slides'])) if big(*p) and big(*q)]
    fx = [(i, round(p[0]), round(p[1])) for i, p, q in P if same(p, q)]
    if fx and len(fx) >= len(P) * .6:
        n = {}
        for _, w, h in fx: n[round(w / h, 2)] = n.get(round(w / h, 2), 0) + 1
        top = max(n, key=lambda k: (n[k], -list(n).index(k)))
        if n[top] >= len(fx) * .5:  # else: heights follow the content, they say nothing
            w, h = next((w, h) for _, w, h in fx if round(w / h, 2) == top); mixed = [dict(slide=i, w=x, h=y) for i, x, y in fx if abs(x / y / (w / h) - 1) > .01]
            return done(w, h, 'fixed slides', f'the slides are {w}x{h} px in every window size' + (f'; {n[top]} of {len(fx)} slides have this ratio' if mixed else ''), mixed)
    rs = [x for _, p, q in P if (x := ratio(p, q))]
    if rs and len(rs) >= len(P) * .6 and max(rs) / min(rs) < 1.01:
        x = rs[0]; return done(1920 if x >= 1 else 1920 * x, 1920 / x if x >= 1 else 1920, 'aspect ratio', f'the slides keep {x:.4f}:1 in every window size')
    sv = [x for x in a['svg'] if x]
    if sv and len(sv) == len(a['svg']) and max(x[0] / x[1] for x in sv) / min(x[0] / x[1] for x in sv) < 1.01: x = sv[0][0] / sv[0][1]; return done(1920 if x >= 1 else 1920 * x, 1920 / x if x >= 1 else 1920, 'svg viewBox', f'every slide is one drawing with viewBox {sv[0][0]:g}x{sv[0][1]:g}')
    for p, q in zip(a['chain'], b['chain']):
        if same(p, q): return done(p[0], p[1], 'stage', f'the slides sit in {p[2]}, {p[0]:g}x{p[1]:g} px in every window size')
        if x := ratio(p, q): return done(1920 if x >= 1 else 1920 * x, 1920 / x if x >= 1 else 1920, 'stage ratio', f'{p[2]} keeps {x:.4f}:1 in every window size')
    return dict(w=1920, h=1080, source='default', reason='the layout is fluid and fills any window, so the deck names no ratio' + (' (reveal.js runs with its default size)' if a['reveal'] else ''), mixed=[])

async def main():
    A = args(); out = pathlib.Path(A.out); img = out / 'img'; img.mkdir(parents=True, exist_ok=True)
    for old in [*img.iterdir(), *out.glob('*.json'), *(out / 'fonts_seen').glob('*'), *(out / 'fonts').glob('*'), *(out / 'check').glob('*')]:  # nothing from an earlier run may look like new evidence
        if old.is_file(): old.unlink()
    m = re.fullmatch(r'(\d+)\s*[xX*]\s*(\d+)', A.size); W, H = (int(m[1]), int(m[2])) if m else (1920, 1080); run = dict(id=time.strftime('%Y%m%dT%H%M%S'), deck=str(A.deck), sha256='' if re.match(r'https?:', A.deck) else hashlib.sha256(pathlib.Path(A.deck).read_bytes()).hexdigest())
    if not m and A.size != 'auto': sys.exit('--size needs WIDTHxHEIGHT, for example 1024x768, or auto')
    url = A.deck if re.match(r'https?:', A.deck) else pathlib.Path(A.deck).resolve().as_uri()
    gifs = [dict(zip(('sel', 'ms'), (g.rsplit('=', 1)[0], int(g.rsplit('=', 1)[1])))) for g in A.gif]
    cfg = dict(slides=A.slides, ignore=A.ignore, raster=A.raster, gif=gifs); js = (HERE / 'capture.js').read_text(encoding='utf-8'); fonts = []; warns = {}
    async with async_playwright() as p:
        exe = chrome(); b = await p.chromium.launch(**({'executable_path': exe} if exe else {}), args=['--no-sandbox', '--font-render-hinting=none', '--autoplay-policy=no-user-gesture-required'])
        size = dict(w=W, h=H, source='--size', reason='given on the command line', mixed=[])
        if not m:
            c = await b.new_context(viewport={'width': 1920, 'height': 1080}); pg = await c.new_page(); await pg.add_init_script(js + "\ndocument.addEventListener('DOMContentLoaded',()=>{window.__info=__cap.init(%s)});" % json.dumps(cfg)); await pg.goto(url, wait_until='load'); await pg.wait_for_timeout(350)
            m1 = await pg.evaluate('__cap.size()'); await pg.set_viewport_size({'width': 1300, 'height': 1000}); await pg.wait_for_timeout(350); m2 = await pg.evaluate('__cap.size()'); await c.close(); size = slide_size(m1, m2); W, H = size['w'], size['h']
        print(f"slide size {W}x{H} ({size['source']}: {size['reason']})", flush=True)
        for x in size['mixed']: print(f"  note, slide {x['slide']}: {x['w']}x{x['h']} has another ratio; it is scaled down whole and centred on the {W}x{H} page")
        async def page(auto):
            c = await b.new_context(viewport={'width': W, 'height': H}, device_scale_factor=2 if auto else 1); pg = await c.new_page()
            pg.on('response', lambda r: fonts.append(r) if r.request.resource_type == 'font' else None)
            await pg.add_init_script(js + ("\ndocument.addEventListener('DOMContentLoaded',()=>{const i=__cap.init(%s);window.__info=i;__cap.fit(innerWidth,innerHeight);if(%s&&i.n)__cap.start(0,%s)});" % (json.dumps(cfg), 'true' if auto else 'false', json.dumps(opt))))
            await pg.goto(url, wait_until='load'); await pg.evaluate('document.fonts.ready.then(()=>1)'); return pg
        opt = dict(min=900, quiet=A.quiet_ms, max=A.max_ms)
        # pass 0: how many slides, how many click steps on each
        pg = await page(False); info = await pg.evaluate('__info'); 
        if not info['n']: sys.exit('No slides found. Pass --slides with the CSS selector that matches one element per slide.')
        async def settle():  # wait until nothing changes by itself; what never stops is not a click
            for _ in range(30):
                await pg.wait_for_timeout(110); l = await pg.evaluate('__cap.drift()')
                if not l:
                    await pg.wait_for_timeout(110); l = await pg.evaluate('__cap.drift()')
                    if not l: return
            await pg.evaluate('l=>__cap.hush(l)', l)
        await pg.wait_for_timeout(700); order = [await pg.evaluate('__cap.active()')]; steps = [0]; late = False
        t_end = time.time() + A.probe_max_s
        while len(order) <= info['n'] * 2:
            if time.time() > t_end: late = True; break
            await settle(); await pg.evaluate('__cap.mark()'); await pg.keyboard.press(A.key)
            for _ in range(14):
                await pg.wait_for_timeout(90)
                if await pg.evaluate('__cap.active()') != order[-1]: break
            same = 0; prev = None
            for _ in range(40):  # mid-transition no slide, or the wrong one, may be on top: wait until the answer holds
                await pg.wait_for_timeout(60); i = await pg.evaluate('__cap.active()'); same = same + 1 if i == prev and i >= 0 else 0; prev = i
                if same >= 3: break
            if i < 0: break
            if i != order[-1]:
                if i in order: break
                order.append(i); steps.append(0); continue
            if not await pg.evaluate('__cap.delta()') or steps[-1] >= 60: break
            await settle(); await pg.evaluate('__cap.drift()'); await pg.wait_for_timeout(1300); await pg.evaluate('l=>__cap.hush(l)', await pg.evaluate('__cap.drift()'))  # a clock ticks again without a key
            if not await pg.evaluate('__cap.delta()'): break
            steps[-1] += 1
        unstable = await pg.evaluate('__cap.hushed()'); restless = {c for c, _ in unstable}; unstable = [x for _, x in unstable]; limit = [k + 1 for k, v in enumerate(steps) if v >= 60]
        for x in unstable: print(f'  note: {x} keeps changing by itself; only new words in it count as a click')
        for x in limit: print(f'  note, slide {x}: stopped after 60 click steps; whether there are more was not checked')
        await pg.context.close(); print(f"{info['n']} slide elements ({info['sel']}); {len(order)} reached with {A.key}; click steps: { {k+1: v for k, v in enumerate(steps) if v} or 'none'}", flush=True)
        if len(order) < info['n']: print(f"WARNING: only {len(order)} of {info['n']} slides reached. Check --key / --slides, or whether the deck stops early.")
        if late: print(f'WARNING: counting stopped after {A.probe_max_s} s (--probe-max-s); slides or clicks after this point were not checked')
        if A.probe: await b.close(); return
        want = set(range(len(order)))
        if A.only: want = {x for q in A.only.split(',') for x in range(int(q.split('-')[0]) - 1, int(q.split('-')[-1]))}
        # pass 1: record motion, read layout
        pg = await page(True); parents = await pg.evaluate('__cap.parents()'); sid = await pg.evaluate('__cap.slideIds()'); D = []; seen = {}
        video_cache = {}
        async def shot(it, path, n):
            how = it['how']; await pg.evaluate('([a,h])=>__cap.iso(a,null,h)', [[it['cid']], how]); x, y, w, h = it['r']; pad = 0 if how in ('box', 'video') else 6; cl = [max(0, x - pad), max(0, y - pad), min(W, x + w + pad), min(H, y + h + pad)]
            if cl[2] - cl[0] < 1 or cl[3] - cl[1] < 1: await pg.evaluate('__cap.iso(null)'); return False
            box = dict(x=cl[0], y=cl[1], width=cl[2] - cl[0], height=cl[3] - cl[1])
            if how == 'gif':
                ms = it['gif']['ms']; N = max(8, min(48, round(ms / 40))); fr = []
                for k in range(N):
                    await pg.evaluate('([p,k])=>new Promise(r=>{(function f(){const q=performance.now()%p;Math.abs(q-k)<9?r(1):requestAnimationFrame(f)})()})', [ms, ms * k / N]); fr.append(Image.open(io.BytesIO(await pg.screenshot(clip=box, omit_background=True, scale='css'))).convert('RGBA'))
                bgc = it.get('bg') or (255, 255, 255); fl = [Image.alpha_composite(Image.new('RGBA', f.size, (*bgc, 255)), f).convert('RGB').quantize(64, dither=0) for f in fr]; fl[0].save(path, save_all=True, append_images=fl[1:], duration=round(ms / N), loop=0)
            else: await pg.screenshot(path=path, clip=box, omit_background=True, scale='css' if box['width'] * box['height'] > 9e5 else 'device')
            it['r'] = [cl[0], cl[1], cl[2] - cl[0], cl[3] - cl[1]]; it['file'] = os.path.basename(path); await pg.evaluate('__cap.iso(null)'); return True
        cdp = await pg.context.new_cdp_session(pg); await cdp.send('DOM.enable'); await cdp.send('CSS.enable'); used = {}
        async def rendered(items):  # the font Chrome really used, per element
            try:
                doc = (await cdp.send('DOM.getDocument', {'depth': 0}))['root']['nodeId']
                for p in {r['p'] for i in items for r in i.get('runs', []) if r.get('t') and 'p' in r}:
                    if p in used: continue
                    nid = (await cdp.send('DOM.querySelector', {'nodeId': doc, 'selector': f'[data-cid="{p}"]'}))['nodeId']
                    if nid: used[p] = [dict(f=x['familyName'], own=x['isCustomFont'], n=x['glyphCount']) for x in (await cdp.send('CSS.getPlatformFontsForNode', {'nodeId': nid}))['fonts']]
            except Exception as ex: used.setdefault('error', str(ex)[:200])
        async def state(n, k, L):  # what a viewer sees before the next click: the reference every later check is held against
            await pg.evaluate('__cap.veil(true)'); f = f'state{n+1}_{k}.jpg'; await pg.screenshot(path=img / f, type='jpeg', quality=90, scale='css'); await pg.evaluate('__cap.veil(false)')
            return dict(step=k, file=f, census=L.pop('census'), items=[dict(cid=i['cid'], k=i['k'], nm=i.get('nm', ''), r=[round(v, 2) for v in i.get('r') or i['bb']], rot=round(i.get('rot', 0), 2), sc=bool(i.get('sc')), svg=i.get('svg'), full=bool((i.get('r') or i['bb'])[2] >= W * .98 and (i.get('r') or i['bb'])[3] >= H * .98), tag=i.get('tag', ''), al=i.get('al'), ink=i.get('ink'), lh=i.get('lh'), fs=i.get('fs'), base=i.get('base'), why=i.get('why', ''), asked=i.get('asked', 0), lines=i.get('lines', []), text=''.join(r.get('t') or ' ' for r in i.get('runs', [])), c=(i.get('c') or i.get('fill') or {}).get('h') or next((r['c'] for r in i.get('runs', []) if r.get('t')), None)) for i in L['items']])
        async def layout(n, k=0):
            L = await pg.evaluate('(()=>{const L=__cap.extract();L.census=__cap.census();return L})()'); keep = []; tag = f'{n+1}' + (f'k{k}' if k else '')
            for q, it in enumerate(L['items']):
                if it['k'] == 'video':
                    embedded = await video.capture(pg, it, img, video_cache)
                    if not embedded:
                        L['warn'].append(f"{it['nm']}: {it['why']} -> picture")
                    if not await shot(it, img / f's{tag}_{q}.png', n):
                        continue
                elif it['k'] == 'img':
                    src = it.pop('src'); it['file'] = seen.get(src)
                    if not it['file']:
                        try:
                            if src.startswith('data:'): h, d = src.split(',', 1); raw = base64.b64decode(d) if 'base64' in h else urllib.parse.unquote_to_bytes(d)
                            elif src.startswith('file:'): raw = pathlib.Path(urllib.request.url2pathname(urllib.parse.urlparse(src).path)).read_bytes()
                            else: raw = await (await pg.context.request.get(src)).body()
                            im = Image.open(io.BytesIO(raw)); f = f'pic{len(seen)+1}'
                            if getattr(im, 'is_animated', False) and im.format == 'GIF': f += '.gif'; (img / f).write_bytes(raw)
                            elif im.mode in ('RGBA', 'LA', 'P') and im.convert('RGBA').getextrema()[3][0] < 255: f += '.png'; im.convert('RGBA').save(img / f)
                            else:
                                f += '.jpg'; im = im.convert('RGB'); im.thumbnail((2600, 2600)); im.save(img / f, quality=92)
                            seen[src] = it['file'] = f
                        except Exception as ex:  # SVG or unreadable: photograph it
                            it.update(k='raster', how='tree')
                            if not await shot(it, img / f's{tag}_{q}.png', n): continue
                elif it['k'] == 'raster':
                    if it['how'] == 'gif': it['bg'] = tuple(int(L['root'][i:i + 2], 16) for i in (0, 2, 4))
                    if not await shot(it, img / (f's{tag}_{q}.' + ('gif' if it['how'] == 'gif' else 'png')), n): continue
                    if it['how'] != 'gif' and Image.open(img / it['file']).convert('RGBA').getextrema()[3][1] == 0: continue
                keep.append(it)
            L['items'] = keep; await rendered(keep); return L
        for n in range(len(order)):
            if n > 0: await pg.evaluate('([t,o])=>{__cap.start(t,o)}', [order[n], opt]); await pg.keyboard.press(A.key)
            entry = await pg.evaluate('__cap.wait()'); st = []
            states = []; seenst = []; on = n in want or n + 1 in want
            for k in range(steps[n]):
                if on: states.append(await layout(n, k + 1)); seenst.append(await state(n, k, states[-1]))
                await pg.evaluate('([t,o])=>{__cap.start(t,o)}', [order[n], opt]); await pg.keyboard.press(A.key); st.append(await pg.evaluate('__cap.wait()'))
            if not on: D.append(None); continue
            L = await layout(n); seenst.append(await state(n, steps[n], L)); keep = across(states, L['items'], restless)
            L['items'] = keep; await pg.screenshot(path=img / f'final{n+1}.jpg', type='jpeg', quality=88, scale='css'); D.append(dict(n=n + 1, el=order[n] + 1, entry=entry, steps=st, states=seenst, **L)); warns[n + 1] = L['warn'] + (['motion was still running at --max-ms'] if entry['timeout'] else [])
            print(f"slide {n+1}: {len(keep)} objects, {len(entry['rec'])} moving, {entry['end']/1000:.1f}s" + (f", {len(st)} click steps" if st else ''), flush=True)
        fdir = out / 'fonts_seen'; fdir.mkdir(exist_ok=True)
        for r in fonts:
            try: (fdir / (re.sub(r'\W+', '_', r.url)[-60:] + '.bin')).write_bytes(await r.body())
            except Exception: pass
        css = await pg.evaluate("""()=>{const o=[];for(const s of document.styleSheets){let r;try{r=s.cssRules}catch(e){continue}for(const f of r||[])if(f.type===5)o.push([f.style.getPropertyValue('font-family').replace(/["']/g,''),f.style.getPropertyValue('src').slice(0,8e6)])}return o}""")
        for k, (fam, src) in enumerate(css):
            m = re.search(r'url\(["\']?(data:[^"\')]+)', src)
            if m: (fdir / f'css{k}__{re.sub(chr(92)+"W+", "_", fam)}.bin').write_bytes(base64.b64decode(m[1].split(',', 1)[1]))
        parents = {**parents, **await pg.evaluate('__cap.parents()')}
        json.dump(dict(lang=await pg.evaluate("document.documentElement.lang||''")), open(out / 'meta.json', 'w', encoding='utf-8')); await pg.context.close()
        json.dump(dict(w=W, h=H, size=size, run=run, source=dict(slides=info['n'], selector=info['sel'], key=A.key, reached=[x + 1 for x in order], clicks=steps, unstable=unstable, restless=sorted(restless), limit=limit, late=late, only=A.only or ''), rendered=used, parents=parents, slideIds=sid, slides=[d for d in D if d]), open(out / 'deck.json', 'w', encoding='utf-8'), ensure_ascii=False)
        # pass 2: "plates": the previous scene as pictures, for decks whose background keeps living between slides
        import motion
        need = {n: motion.scene_plan(D, n, parents, W, H) for n in range(1, len(order)) if D[n] and D[n - 1]}; need = {n: v for n, v in need.items() if v}
        if need:
            pg = await page(True); await pg.evaluate('__cap.wait()')
            for n in range(len(order)):
                if n > 0:
                    await pg.keyboard.press(A.key); await pg.wait_for_timeout(min(A.max_ms, D[n]['entry']['settled'] if D[n] else 1500))
                    for s in (D[n]['steps'] if D[n] else []): await pg.keyboard.press(A.key); await pg.wait_for_timeout(s['settled'])
                if n + 1 in need:
                    await pg.evaluate('__cap.hideSlides(true)'); await pg.wait_for_timeout(60)
                    for tag, hid in (('a', need[n + 1]['still']), ('b', need[n + 1]['still'] + need[n + 1]['live'])):
                        await pg.evaluate('([h])=>__cap.iso(null,h)', [hid + need[n + 1]['skip']]); await pg.screenshot(path=img / f'plate{n+2}{tag}.jpg', type='jpeg', quality=93, scale='css')
                    await pg.evaluate('__cap.iso(null)'); await pg.evaluate('__cap.hideSlides(false)'); D[n + 1]['plates'] = True; D[n + 1]['live'] = need[n + 1]['live']
            await pg.context.close(); print(f'{len(need)} slides continue the previous scene')
        await b.close()
    notes = {}
    if A.notes and A.notes.endswith('.pptx'):
        from pptx import Presentation
        notes = {i: s.notes_slide.notes_text_frame.text for i, s in enumerate(Presentation(A.notes).slides) if s.has_notes_slide}
    elif A.notes: v = json.load(open(A.notes, encoding='utf-8-sig')); notes = {i: x if isinstance(x, str) else '\n'.join(x) for i, x in enumerate(v)} if isinstance(v, list) else {int(k) - 1: x for k, x in v.items()}
    for i, d in enumerate(D):
        if d and notes.get(i): d['notes'] = notes[i]
    D = [d for i, d in enumerate(D) if d and i in want]; json.dump(dict(w=W, h=H, size=size, run=run, source=dict(slides=info['n'], selector=info['sel'], key=A.key, reached=[x + 1 for x in order], clicks=steps, unstable=unstable, restless=sorted(restless), limit=limit, late=late, only=A.only or ''), rendered=used, parents=parents, slideIds=sid, slides=D), open(out / 'deck.json', 'w', encoding='utf-8'), ensure_ascii=False)
    for n, w in warns.items():
        for x in w: print(f'  note, slide {n}: {x}')
    fam = {}
    for d in D:
        for it in d['items']:
            for r in it.get('runs', []):
                if r.get('t'): fam.setdefault(r['fam'].split(',')[0].strip(' "\''), set()).add((r['w'], r['st'], r['it']))
    print('fonts used:', {k: sorted(v) for k, v in fam.items()}); print('wrote', out / 'deck.json')
if __name__ == '__main__': utf8(); sys.path.insert(0, str(HERE)); asyncio.run(main())
