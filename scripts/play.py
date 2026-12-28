#!/usr/bin/env python3
"""Really play the .pptx (LibreOffice, hidden screen), film it, and lay it next to the web deck.

  play.py deck.pptx deck.html work --slides 2,5,8.1 [--key ArrowRight]      (8.1 = first click on slide 8)
Writes work/check/motion_N.jpg: top row = web, bottom row = PowerPoint file, at the same moments after the click.

  play.py deck.pptx deck.html work --steps [--slides 1,2]
Plays the whole show once, click by click, and keeps two frames on the way and one at rest for every step, with the slide number the
player reports. Writes work/check/steps.json, which report.py uses.
Needs soffice, Xvfb, ffmpeg and the system python's `uno`.
"""
import argparse, asyncio, hashlib, json, os, pathlib, re, shutil, subprocess, sys, time
T = [.15, .4, .7, 1.0, 1.5, 2.2, 3.2, 4.5]; DISP = ':83'; PORT = 2183
def film():  # runs under a python that has uno
    import uno
    pptx, first, waits, out = sys.argv[2], int(sys.argv[3]), json.loads(sys.argv[4]), sys.argv[5]; clicks = '--clicks' in sys.argv; plan = json.loads(sys.argv[sys.argv.index('--plan') + 1]) if '--plan' in sys.argv else None; gw, gh = map(int, sys.argv[sys.argv.index('--px') + 1].split('x')); env = dict(os.environ, DISPLAY=DISP, SAL_USE_VCLPLUGIN='gen'); X = subprocess.Popen(['Xvfb', DISP, '-screen', '0', f'{gw}x{gh}x24'], stderr=subprocess.DEVNULL); time.sleep(1)
    O = subprocess.Popen(['soffice', '-env:UserInstallation=file:///tmp/lo_h2p_play', '--norestore', '--nologo', '--nofirststartwizard', f'--accept=socket,host=127.0.0.1,port={PORT};urp;'], env=env, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL); ctx = None
    for _ in range(90):
        try: ctx = uno.getComponentContext().ServiceManager.createInstance('com.sun.star.bridge.UnoUrlResolver').resolve(f'uno:socket,host=127.0.0.1,port={PORT};urp;StarOffice.ComponentContext'); break
        except Exception: time.sleep(1)
    log = []
    try:
        doc = ctx.ServiceManager.createInstanceWithContext('com.sun.star.frame.Desktop', ctx).loadComponentFromURL(pathlib.Path(pptx).resolve().as_uri(), '_blank', 0, ()); time.sleep(2); P = doc.Presentation; P.IsFullScreen = True; P.FirstPage = doc.DrawPages.getByIndex(first - 1).Name
        F = subprocess.Popen(['ffmpeg', '-y', '-loglevel', 'error', '-f', 'x11grab', '-draw_mouse', '0', '-framerate', '25', '-video_size', f'{gw}x{gh}', '-i', DISP, '-c:v', 'libx264', '-preset', 'ultrafast', '-crf', '18', out], stdin=subprocess.PIPE); time.sleep(.7); t0 = time.time(); P.start(); C = None
        while C is None: time.sleep(.05); C = P.getController()
        for i, (sl, st, w) in enumerate(plan or []):
            if i:
                was = C.getCurrentSlideIndex(); C.gotoNextEffect()
                for _ in range(6):  # while something still moves, LibreOffice spends an advance on ending it: press again until the slide changes
                    if st: break
                    time.sleep(.25)
                    if C.getCurrentSlideIndex() != was: break
                    C.gotoNextEffect()
            t = time.time(); time.sleep(w); log.append(dict(slide=sl, step=st, t=t, wait=w, shown=C.getCurrentSlideIndex() + 1 if C.getCurrentSlideIndex() >= 0 else 0))
        for i, w in enumerate(waits if not plan else []):
            log.append(time.time()); time.sleep(w)
            if i < len(waits) - 1: C.gotoNextEffect() if clicks else C.gotoNextSlide()
        if plan: time.sleep(1.2)
        F.stdin.write(b'q'); F.stdin.close(); te = time.time(); F.wait()
        # when did the film really start? Its end is known, so count back its length (under load the recorder starts late)
        r = subprocess.run(['ffmpeg', '-i', out, '-f', 'null', '-'], capture_output=True, text=True); m = re.findall(r'time=(\d+):(\d+):([\d.]+)', r.stderr); ln = int(m[-1][0]) * 3600 + int(m[-1][1]) * 60 + float(m[-1][2]) if m else te - t0 + .7; z = te - ln
        log = [dict(x, t=round(x['t'] - z, 2)) if isinstance(x, dict) else round(x - z, 2) for x in log]
    finally: O.terminate(); X.terminate(); subprocess.run(['pkill', '-f', 'lo_h2p_play'])
    print(json.dumps(log))
async def web(html, slides, d, key):
    sys.path.insert(0, str(pathlib.Path(__file__).parent)); from capture import chrome; from playwright.async_api import async_playwright
    async with async_playwright() as p:
        exe = chrome(); b = await p.chromium.launch(**({'executable_path': exe} if exe else {}), args=['--no-sandbox']); meta = json.load(open(d.parent / 'deck.json', encoding='utf-8')); st = {s['n']: len(s['steps']) for s in meta['slides']}
        pg = await b.new_page(viewport={'width': meta['w'], 'height': meta['h']}); await pg.goto(pathlib.Path(html).resolve().as_uri()); await pg.wait_for_timeout(1200); cur = 1
        for n, c in slides:
            if n == 1 and not c: continue
            if c:
                pg2 = pg; pg = await b.new_page(viewport={'width': meta['w'], 'height': meta['h']}); await pg.goto(pathlib.Path(html).resolve().as_uri()); await pg.wait_for_timeout(1200)
                for m in range(1, n):
                    for _ in range(st.get(m, 0) + 1): await pg.keyboard.press(key); await pg.wait_for_timeout(350)
                await pg.wait_for_timeout(3000)
                for q in range(c): await pg.keyboard.press(key); t0 = time.time(); await pg.wait_for_timeout(2500 if q < c - 1 else 0)
                for k, t in enumerate(T): await pg.wait_for_timeout(max(0, (t - (time.time() - t0)) * 1000)); await pg.screenshot(path=d / f'w{n}.{c}_{k}.jpg', type='jpeg', quality=70)
                await pg.close(); pg = pg2; continue
            while cur < n:
                for _ in range(st.get(cur, 0)): await pg.keyboard.press(key); await pg.wait_for_timeout(150)
                if cur == n - 1: await pg.wait_for_timeout(3500)
                await pg.keyboard.press(key); t0 = time.time(); cur += 1
                if cur < n: await pg.wait_for_timeout(350)
            for k, t in enumerate(T): await pg.wait_for_timeout(max(0, (t - (time.time() - t0)) * 1000)); await pg.screenshot(path=d / f'w{n}_{k}.jpg', type='jpeg', quality=70)
        await b.close()
def px(deck):  # screen of the same shape as the slides
    J = json.load(open(deck, encoding='utf-8')); w, h = J['w'], J['h']; k = 1280 / w if w >= h else 960 / h; return int(round(w * k / 2)) * 2, int(round(h * k / 2)) * 2
def steps(A, py, d):
    J = json.load(open(pathlib.Path(A.work) / 'deck.json', encoding='utf-8')); gw, gh = px(pathlib.Path(A.work) / 'deck.json'); only = {int(x.split('.')[0]) for x in A.slides.split(',')} if A.slides else None; plan = []
    for q, s in enumerate(J['slides'], 1):
        if only and max(only) < q: break
        for k, c in enumerate([s['entry'], *s['steps']]): plan.append([q, k, round((min(c['end'], 9000) / 1000 + (1.9 if k == 0 else 1.0)) if not only or q in only else .8, 2)])
    v = d / 'steps.mp4'; r = subprocess.run([py, __file__, '--film', A.pptx, '1', '[]', str(v), '--plan', json.dumps(plan), '--px', f'{gw}x{gh}'], capture_output=True, text=True); out = []
    try: log = json.loads(r.stdout.strip().splitlines()[-1])
    except Exception: sys.exit('LibreOffice did not play the show: ' + (r.stderr or r.stdout)[-600:])
    for x in log:
        s = J['slides'][x['slide'] - 1]
        if only and x['slide'] not in only: continue
        c = ([s['entry'], *s['steps']])[x['step']]; m = max(300, min(c['end'], 9000) - 1000); fr = []
        for j, dt in enumerate([m * .3 / 1000 + .2, m * .65 / 1000 + .2, x['wait'] - .15]):
            f = f"lo{x['slide']}_{x['step']}_{j}.jpg"; subprocess.run(['ffmpeg', '-y', '-loglevel', 'error', '-ss', f"{x['t'] + dt:.2f}", '-i', str(v), '-frames:v', '1', '-q:v', '3', str(d / f)]); fr.append(dict(t=round(dt * 1000), file=f if (d / f).exists() else None, rest=j == 2))
        out.append(dict(slide=x['slide'], step=x['step'], shown_slide=x['shown'], frames=fr))
    ver = subprocess.run(['soffice', '--version'], capture_output=True, text=True).stdout.strip(); v.unlink(missing_ok=True)
    json.dump(dict(player='LibreOffice', version=ver, sha256=hashlib.sha256(open(A.pptx, 'rb').read()).hexdigest(), states=out), open(d / 'steps.json', 'w', encoding='utf-8'), ensure_ascii=False, indent=1); print(f'played {len(out)} steps, wrote', d / 'steps.json')
def main():
    a = argparse.ArgumentParser(); a.add_argument('pptx'); a.add_argument('html'); a.add_argument('work'); a.add_argument('--slides'); a.add_argument('--steps', action='store_true', help='play every click once and keep the frames for report.py'); a.add_argument('--key', default='ArrowRight'); A = a.parse_args(); from PIL import Image
    miss = [x for x in ('soffice', 'Xvfb', 'ffmpeg') if not shutil.which(x)]; py = next((p for p in (sys.executable, '/usr/bin/python3') if os.path.exists(p) and subprocess.run([p, '-c', 'import uno'], capture_output=True).returncode == 0), None)
    if miss or not py: sys.exit(f'Cannot play here (missing: {miss or "python uno"}). Use render.sh for stills and ask the user to watch the show once.')
    d = pathlib.Path(A.work) / 'check'; d.mkdir(parents=True, exist_ok=True); fd = os.path.expanduser('~/.fonts'); os.makedirs(fd, exist_ok=True)
    for f in (pathlib.Path(A.work) / 'fonts').glob('*.ttf'): shutil.copy(f, fd)
    subprocess.run(['fc-cache', '-f'], capture_output=True); 
    if A.steps: return steps(A, py, d)
    gw, gh = px(pathlib.Path(A.work) / 'deck.json'); tw, tht = (400, round(400 * gh / gw)) if gw >= gh else (round(400 * gw / gh), 400); A.slides = A.slides or '2,3'; S = sorted((int(x.split('.')[0]), int(x.split('.')[1]) if '.' in x else 0) for x in A.slides.split(',')); S = [x for x in S if x != (1, 0)]; asyncio.run(web(A.html, S, d, A.key))
    for n, c in S:
        first = n if c else n - 1; w = [5] + [2.5] * (c - 1) + [5.6]; n = f'{n}.{c}' if c else n; v = d / f'm{n}.mp4'; r = subprocess.run([py, __file__, '--film', A.pptx, str(first), json.dumps(w), str(v), '--px', f'{gw}x{gh}', *(['--clicks'] if c else [])], capture_output=True, text=True); t = json.loads(r.stdout.strip().splitlines()[-1])[-1]; im = Image.new('RGB', ((tw + 4) * len(T), 2 * tht + 8), 'white')
        for k, x in enumerate(T):
            g = d / f'p{n}_{k}.jpg'; subprocess.run(['ffmpeg', '-y', '-loglevel', 'error', '-ss', f'{t + x:.2f}', '-i', str(v), '-frames:v', '1', str(g)])
            for q, f in ((0, d / f'w{n}_{k}.jpg'), (tht + 4, g)):
                if f.exists(): im.paste(Image.open(f).convert('RGB').resize((tw, tht)), ((tw + 4) * k, q))
        im.save(d / f'motion_{n}.jpg', quality=85); print('wrote', d / f'motion_{n}.jpg', flush=True)
if __name__ == '__main__': film() if len(sys.argv) > 1 and sys.argv[1] == '--film' else main()
