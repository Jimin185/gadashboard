"""한/영 혼합 run을 문자 종류별로 분리하고 lang·글꼴(latin/ea/cs)을 명시 → PowerPoint 글꼴 대체(깨짐) 방지
usage: python3 fix_lang.py a.pptx [b.pptx ...]  (제자리 수정)"""
import sys, copy, re
from pptx import Presentation
from pptx.oxml.ns import qn
from lxml import etree
HAN = re.compile(r'[\u1100-\u11ff\u3130-\u318f\uac00-\ud7a3]')
def cls(ch):
    if HAN.match(ch): return 'ko'
    if ch.isspace(): return None
    return 'en'
def segs(t):
    out = []; cur = None; buf = ''
    for ch in t:
        c = cls(ch)
        if c is None or c == cur or cur is None:
            buf += ch; cur = cur or c
        else:
            out.append((cur, buf)); buf = ch; cur = c
    if buf: out.append((cur or 'en', buf))
    return out
def fix_rpr(rpr, lang):
    rpr.set('lang', 'ko-KR' if lang == 'ko' else 'en-US')
    if lang == 'ko': rpr.set('altLang', 'en-US')
    elif 'altLang' in rpr.attrib: del rpr.attrib['altLang']
    lat = rpr.find(qn('a:latin'))
    face = lat.get('typeface') if lat is not None else None
    if not face: return
    for tag in ('a:ea', 'a:cs'):
        e = rpr.find(qn(tag))
        if e is None:
            e = etree.SubElement(rpr, qn(tag))
        e.set('typeface', face)
    # schema order: ... latin, ea, cs, sym, hlink...
    for tag in ('a:latin', 'a:ea', 'a:cs'):
        e = rpr.find(qn(tag)); rpr.remove(e)
    anchor = None
    for tag in ('a:sym', 'a:hlinkClick', 'a:hlinkMouseOver', 'a:rtl', 'a:extLst'):
        anchor = rpr.find(qn(tag))
        if anchor is not None: break
    for tag in ('a:latin', 'a:ea', 'a:cs'):
        e = etree.Element(qn(tag)); e.set('typeface', face)
        if anchor is not None: anchor.addprevious(e)
        else: rpr.append(e)
n = 0
for f in sys.argv[1:]:
    prs = Presentation(f)
    parts = list(prs.slides) + list(prs.slide_layouts) + list(prs.slide_masters)
    for sl in parts:
        for r in list(sl._element.iter(qn('a:r'))):
            t = r.find(qn('a:t')); txt = t.text or ''
            rpr = r.find(qn('a:rPr'))
            if rpr is None:
                rpr = etree.Element(qn('a:rPr')); r.insert(0, rpr)
            sg = segs(txt)
            if len(sg) <= 1:
                fix_rpr(rpr, sg[0][0] if sg else 'en'); continue
            for lang, part in sg:
                nr = copy.deepcopy(r); nr.find(qn('a:t')).text = part
                fix_rpr(nr.find(qn('a:rPr')), lang)
                r.addprevious(nr)
            r.getparent().remove(r); n += 1
    prs.save(f)
    print('fixed', f)
print('split runs:', n)
