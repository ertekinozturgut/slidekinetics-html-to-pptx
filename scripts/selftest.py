#!/usr/bin/env python3
"""Converts the three decks in assets/ and checks the results. About a minute. Run it after installing. After changing a script, run acceptance.py as well.

Child processes run with UTF-8 mode off and a cp1254 console, so a missing encoding= shows up on any system."""
import os, pathlib, re, subprocess, sys, tempfile
from pptx import Presentation
for f in (sys.stdout, sys.stderr):
    try: f.reconfigure(encoding='utf-8', errors='replace')
    except Exception: pass
HERE = pathlib.Path(__file__).resolve().parent; ROOT = HERE.parent; bad = []
def check(ok, what): print(('  ok    ' if ok else '  FAIL  ') + what); ok or bad.append(what)
def run(*a):
    env = {k: v for k, v in os.environ.items() if k != 'PYTHONUTF8'}; env.update(PYTHONIOENCODING='cp1254', PYTHONCOERCECLOCALE='0', PYTHONDONTWRITEBYTECODE='1')
    if os.name != 'nt': env['LC_ALL'] = 'C'
    r = subprocess.run([sys.executable, '-X', 'utf8=0', *map(str, a)], capture_output=True, env=env); return r.returncode, (r.stdout + r.stderr).decode('utf-8', 'replace')
DECKS = {  # deck: (slides, clicks per slide, text that must be in the file)
    'test-deck.html': (2, {1: 3}, ['Step 0: received', 'Step 3: delivered', 'Press to move it along']),
    'test-text-clicks.html': (3, {1: 3, 2: 2}, ['Step 0: received', 'Step 1: packed', 'Step 2: on the road', 'Step 3: delivered', 'Draft version', 'Final version']),
    'test-languages.html': (4, {}, ['İSTANBUL ILIK BİR AKŞAM', 'العرض التقديمي', '発表資料の変換', '발표 자료 변환', '保留动画', 'Größe']),
}
print('SKILL.md'); head = (ROOT / 'SKILL.md').read_text(encoding='utf-8').split('---')[1]
check(set(re.findall(r'^([\w-]+):', head, re.M)) == {'name', 'description'}, 'only name and description in the header'); check(len(re.search(r'description: "(.*)"', head)[1]) <= 1024, 'description fits 1024 characters')
with tempfile.TemporaryDirectory() as tmp:
    for name, (n, clicks, words) in DECKS.items():
        print(name); w = pathlib.Path(tmp) / f'{name}-ığş'; out = w / 'deck.pptx'
        code, log = run(HERE / 'capture.py', ROOT / 'assets' / name, '-o', w)
        if code: check(False, 'capture\n' + log[-1500:]); continue
        code, log = run(HERE / 'build.py', w, '-o', out)
        if code: check(False, 'build\n' + log[-1500:]); continue
        code, log = run(HERE / 'check.py', out); check(code == 0, 'file structure'); P = Presentation(str(out)); xml = [s._element for s in P.slides]; q = '{http://schemas.openxmlformats.org/presentationml/2006/main}cTn'
        got = {i: c for i, x in enumerate(xml, 1) if (c := sum(t.get('nodeType') == 'clickEffect' for t in x.iter(q)))}; check(len(xml) == n, f'{n} slides (found {len(xml)})'); check(got == clicks, f'click steps {clicks} (found {got})')
        text = '\n'.join(sh.text_frame.text for s in P.slides for sh in s.shapes if sh.has_text_frame); miss = [x for x in words if x not in text]; check(not miss, 'all text present' + (f', missing: {miss}' if miss else ''))
        if 'languages' in name: check(any(p.get('rtl') == '1' for p in xml[1].iter('{http://schemas.openxmlformats.org/drawingml/2006/main}pPr')), 'Arabic runs from right to left')
print('all passed' if not bad else f'{len(bad)} failed'); sys.exit(bool(bad))
