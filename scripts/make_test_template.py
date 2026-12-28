"""Two small made-up company templates for the tests:  make_test_template.py folder  -> tema-a.pptx (light, one master), tema-b.pptx (two masters)"""
import pathlib, re, sys, zipfile
from pptx import Presentation
SECRET = 'MUSTERI-GIZLI-7391'
A = dict(name='Kuzey', colors=dict(dk1='1B1B3A', lt1='FFFFFF', dk2='3D348B', lt2='F1F0FA', accent1='7678ED', accent2='F18701', accent3='F35B04', accent4='5C7AEA', accent5='8D99AE', accent6='B5179E', hlink='3D348B', folHlink='7678ED'), major='Cambria', minor='Calibri')
B = dict(name='Kara Liman', colors=dict(dk1='101418', lt1='F7F3E9', dk2='5B2333', lt2='E8DCC4', accent1='A4343A', accent2='C08B2C', accent3='4A5759', accent4='7D4F50', accent5='B0C4B1', accent6='564D65', hlink='A4343A', folHlink='7D4F50'), major='Palatino Linotype', minor='Verdana')
def paint(t, d):
    for k, v in d['colors'].items(): t = re.sub(rf'<a:{k}>.*?</a:{k}>', f'<a:{k}><a:srgbClr val="{v}"/></a:{k}>', t, flags=re.S)
    t = re.sub(r'(<a:theme [^>]*?name=")[^"]*', lambda m: m[1] + d['name'], t, count=1); t = re.sub(r'(<a:majorFont>\s*<a:latin typeface=")[^"]*', lambda m: m[1] + d['major'], t); return re.sub(r'(<a:minorFont>\s*<a:latin typeface=")[^"]*', lambda m: m[1] + d['minor'], t)
def make(path, first, second=None):
    p = Presentation()
    for k in range(2):  # content that must never reach a converted deck
        s = p.slides.add_slide(p.slide_layouts[1]); s.shapes.title.text = f'{SECRET} teklif {k}'; s.placeholders[1].text = f'{SECRET} fiyat listesi'; s.notes_slide.notes_text_frame.text = f'{SECRET} konuşma notu'; r = s.placeholders[1].text_frame.paragraphs[0].runs[0]; r.hyperlink.address = f'https://example.invalid/{SECRET}'
    p.save(path); z = zipfile.ZipFile(path); parts = {n: z.read(n) for n in z.namelist()}; z.close(); T = 'ppt/theme/theme1.xml'; rel = parts['ppt/slideMasters/_rels/slideMaster1.xml.rels'].decode(); T = 'ppt/theme/' + re.search(r'theme/(theme\d+\.xml)', rel)[1]; raw = parts[T].decode(); parts[T] = paint(raw, first).encode()
    if second:  # a second master with one layout and its own theme; no slide uses it
        parts['ppt/theme/theme9.xml'] = paint(raw, second).encode(); m = parts['ppt/slideMasters/slideMaster1.xml'].decode(); L = 'ppt/slideLayouts/slideLayout7.xml'; parts['ppt/slideLayouts/slideLayout90.xml'] = parts[L]; parts['ppt/slideLayouts/_rels/slideLayout90.xml.rels'] = parts['ppt/slideLayouts/_rels/slideLayout7.xml.rels'].replace(b'slideMaster1.xml', b'slideMaster9.xml')
        parts['ppt/slideMasters/slideMaster9.xml'] = re.sub(r'<p:sldLayoutIdLst>.*?</p:sldLayoutIdLst>', '<p:sldLayoutIdLst><p:sldLayoutId id="2147483901" r:id="rId1"/></p:sldLayoutIdLst>', m, flags=re.S).encode(); R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
        parts['ppt/slideMasters/_rels/slideMaster9.xml.rels'] = f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="{R}/slideLayout" Target="../slideLayouts/slideLayout90.xml"/><Relationship Id="rId2" Type="{R}/theme" Target="../theme/theme9.xml"/></Relationships>'.encode()
        parts['ppt/_rels/presentation.xml.rels'] = parts['ppt/_rels/presentation.xml.rels'].replace(b'</Relationships>', f'<Relationship Id="rId900" Type="{R}/slideMaster" Target="slideMasters/slideMaster9.xml"/></Relationships>'.encode()); parts['ppt/presentation.xml'] = parts['ppt/presentation.xml'].replace(b'</p:sldMasterIdLst>', b'<p:sldMasterId id="2147483900" r:id="rId900"/></p:sldMasterIdLst>')
        ct = 'application/vnd.openxmlformats-officedocument.'; parts['[Content_Types].xml'] = parts['[Content_Types].xml'].replace(b'</Types>', f'<Override PartName="/ppt/slideMasters/slideMaster9.xml" ContentType="{ct}presentationml.slideMaster+xml"/><Override PartName="/ppt/slideLayouts/slideLayout90.xml" ContentType="{ct}presentationml.slideLayout+xml"/><Override PartName="/ppt/theme/theme9.xml" ContentType="{ct}theme+xml"/></Types>'.encode())
    with zipfile.ZipFile(path, 'w', zipfile.ZIP_DEFLATED) as o: [o.writestr(n, b) for n, b in parts.items()]
    return str(path)
if __name__ == '__main__':
    d = pathlib.Path(sys.argv[1] if len(sys.argv) > 1 else '.'); d.mkdir(parents=True, exist_ok=True); print(make(d / 'tema-a.pptx', A)); print(make(d / 'tema-b.pptx', B, A))
