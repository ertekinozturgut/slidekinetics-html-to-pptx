#!/bin/bash
# Still pictures of every slide next to the web original:  render.sh deck.pptx work [first last]
set -e; P=$(realpath "$1"); W=$(realpath "$2"); mkdir -p "$W/check" ~/.fonts; cp -n "$W"/fonts/*.ttf ~/.fonts/ 2>/dev/null || true; fc-cache -f 2>/dev/null || true
cd "$W/check"; rm -f p-*.jpg; timeout 280 soffice "-env:UserInstallation=file:///tmp/lo_h2p" --headless --convert-to pdf --outdir . "$P" >/dev/null 2>&1; pdftoppm -jpeg -r 72 "$(basename "${P%.*}").pdf" p
python3 - "$W" <<'P'
import sys,glob,os
from PIL import Image,ImageChops,ImageStat
import json
w=sys.argv[1]; J=json.load(open(w+'/deck.json',encoding='utf-8')); ps=sorted(glob.glob('p-*.jpg')); S=[]; r=J['w']/J['h']; TW,TH=(640,round(640/r)) if r>=1 else (round(480*r),480)
for d,p in zip(J['slides'],ps):
    a=Image.open(f"{w}/img/final{d['n']}.jpg").convert('RGB').resize((TW,TH)); b=Image.open(p).convert('RGB').resize((TW,TH)); m=ImageStat.Stat(ImageChops.difference(a,b).convert('L')).mean[0]; S.append((d['n'],a,b,m))
for k in range(0,len(S),10):
    im=Image.new('RGB',((TW*2+8)*2,(TH+4)*5),'white')
    for j,(n,a,b,m) in enumerate(S[k:k+10]): x=(j%2)*(TW*2+16); y=(j//2)*(TH+4); im.paste(a,(x,y)); im.paste(b,(x+TW+4,y))
    im.save(f'stills{k//10+1}.jpg',quality=84)
print('left = web, right = PowerPoint file. mean difference per slide (0-255):',{n:round(m,1) for n,_,_,m in S})
P
