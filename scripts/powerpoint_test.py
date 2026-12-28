#!/usr/bin/env python3
"""One command that plays the finished file in the desktop PowerPoint of this Windows computer and records every click:

  python scripts\\powerpoint_test.py deck.pptx work

Works on a copy, in a windowed show. It never touches presentations that are already open and closes only its own.
Writes work/check/powerpoint.json and pictures (pp1_0_2.jpg = slide 1, before the first click, third frame), which report.py picks up.
Exit code: 0 recorded, 1 failed, 3 PowerPoint is not available here (then nothing about live playback is proven)."""
import argparse, hashlib, json, os, pathlib, shutil, subprocess, sys, tempfile
for _f in (sys.stdout, sys.stderr):
    try: _f.reconfigure(encoding='utf-8', errors='replace')
    except Exception: pass
def main():
    a = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter); a.add_argument('pptx'); a.add_argument('work'); a.add_argument('--timeout', type=int, default=0, help='seconds for the whole test (default: length of the show + 180)'); A = a.parse_args()
    W = pathlib.Path(A.work).resolve(); d = W / 'check'; d.mkdir(parents=True, exist_ok=True); out = d / 'powerpoint.json'
    for f in [*d.glob('pp[0-9]*_*.jpg'), *d.glob('pp_still*.png'), out]: f.unlink(missing_ok=True)  # old pictures are no evidence for this file
    J = json.load(open(W / 'deck.json', encoding='utf-8')); sha = hashlib.sha256(open(A.pptx, 'rb').read()).hexdigest(); w, h = J['w'], J['h']; k = 1600 / max(w, h); steps = []
    for n, s in enumerate(J['slides'], 1):
        for c, r in enumerate([s['entry'], *s['steps']]): m = max(300, min(r['end'], 9000) - 1000); steps.append(dict(slide=n, step=c, times=[int(m * .3), int(m * .65), int(min(r['end'], 9000) + (900 if c == 0 else 400))]))
    def fail(code, status, why):
        json.dump(dict(player='PowerPoint', status=status, version='', sha256=sha, slides=[], states=[], errors=[why]), open(out, 'w', encoding='utf-8'), ensure_ascii=False, indent=1); print(why); sys.exit(code)
    if os.name != 'nt': fail(3, 'unavailable', 'This is not Windows, so desktop PowerPoint cannot be tested here. Run on a Windows computer with PowerPoint:  python scripts\\powerpoint_test.py deck.pptx work')
    ps = shutil.which('powershell.exe') or r'C:\Windows\System32\WindowsPowerShell\v1.0\powershell.exe'
    with tempfile.TemporaryDirectory(prefix='slidekinetics-', ignore_cleanup_errors=True) as t:
        cp = pathlib.Path(t) / 'slidekinetics-test-copy.pptx'; shutil.copyfile(A.pptx, cp); pl = pathlib.Path(t) / 'plan.json'
        json.dump(dict(deck=os.path.basename(A.pptx), copy=str(cp), dir=str(d), sha256=sha, w=int(w * k), h=int(h * k), winW=int(720 * min(1, w / h)) + 12, winH=int(720 * min(1, h / w)) + 40, steps=steps), open(pl, 'w', encoding='utf-8'))
        lim = A.timeout or int(sum(s['times'][-1] for s in steps) / 1000 * 1.5 + 180)
        try: r = subprocess.run([ps, '-NoProfile', '-ExecutionPolicy', 'Bypass', '-File', str(pathlib.Path(__file__).with_name('powerpoint_test.ps1')), '-Plan', str(pl), '-Out', str(out)], timeout=lim, capture_output=True)
        except subprocess.TimeoutExpired: fail(1, 'failed', f'PowerPoint did not finish within {lim} s. A dialog may be waiting (repair, sensitivity label, sign-in). Close it, then run the same command again')
        except OSError as x: fail(3, 'unavailable', f'Windows PowerShell could not be started: {x}')
    if not out.exists(): fail(1, 'failed', 'The PowerShell part stopped: ' + (r.stderr or r.stdout).decode('utf-8', 'replace')[-800:])
    P = json.load(open(out, encoding='utf-8-sig')); print(f"PowerPoint {P.get('version', '')}: {P['status']}, {len(P['states'])} of {len(steps)} steps recorded"); [print('  ', e) for e in P['errors']]
    for s in P['slides']:
        t = [e['trigger'] for e in s['effects']]; c = next((x['click_count'] for x in P['states'] if x['slide'] == s['slide']), None)
        if t: print(f"  slide {s['slide']}: {len(t)} effects, {t.count(1)} marked on click, PowerPoint counts {c} clicks, expected {len(J['slides'][s['slide'] - 1]['steps'])}")
    sys.exit(r.returncode if r.returncode in (0, 1, 3) else 1)
if __name__ == '__main__': main()
