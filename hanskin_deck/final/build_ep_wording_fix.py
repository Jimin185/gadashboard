import sys
from pptx import Presentation
src,dst=sys.argv[1],sys.argv[2]
p=Presentation(src)
def runs(si,sid,pi=0): return [sh for sh in p.slides[si-1].shapes if sh.shape_id==sid][0].text_frame.paragraphs[pi].runs
def setr(si,sid,idx,txt,pi=0):
    r=runs(si,sid,pi); r[idx].text=txt
# p.60 구글 오버뷰(기존): 상품 피드 연동 → 활성화
assert runs(17,5)[4].text=='상품 피드 연동 '; setr(17,5,4,'상품 피드 활성화 ')
# p.62 GMC
r=runs(19,21); assert ''.join(x.text for x in r).startswith('GMC 연동을')
new=['GMC ','연동 현황 점검 및 상품 피드 기반','','','','','','','',None,None,None,None,None,None,' ','확대']
for x,t in zip(r,new):
    if t is not None: x.text=t
assert runs(19,22)[6].text=='등록'; setr(19,22,6,'등록 · 연동 현황 점검')
assert runs(19,139)[3].text=='연동'; setr(19,139,3,'상품 피드')
# p.63 상품 피드 결합
assert runs(20,84)[3].text=='연동'; setr(20,84,3,'피드 점검')
p.save(dst)
