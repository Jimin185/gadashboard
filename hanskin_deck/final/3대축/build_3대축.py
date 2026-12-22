import sys, copy
from pptx import Presentation
from pptx.util import Emu
src,dst,img=sys.argv[1:4]
p=Presentation(src); s=p.slides[2]
S={sh.shape_id:sh for sh in s.shapes}
def R(sid,pi=0): return S[sid].text_frame.paragraphs[pi].runs
def put(sid,texts,pi=0):
    rs=R(sid,pi)
    for r,t in zip(rs,texts+['']*(len(rs)-len(texts))): r.text=t
put(2,['PERFORMANCE MEDIA · 01 ','미디어 전략 ','· ','3대 축'])
rs=R(3); assert len(rs)==21
new=['2027 한스킨 퍼포먼스 마케팅의 3대 축','','','','','','','','',', ','콘텐츠','·','상품 데이터','','','·','고객',' ','행동',' ','데이터']
for r,t in zip(rs,new): r.text=t
put(4,['콘텐츠로 구매 관심을 형성하고, 상품 데이터를 통해 판매 접점을 확대하며, 고객 행동에 기반해 구매 및 재구매 유도'])
put(12,['PRODUCT DATA']); put(13,['상품 데이터 기반 판매 접점 확대']); put(14,['자사몰 상품 정보를 주요 매체의 광고 지면과 연결'])
put(23,['메타·카카오 카탈로그'],0); put(23,['Google GMC·네이버 쇼핑검색'],1)
put(26,['콘텐츠 경쟁력과 상품·고객 데이터를 결합해 한스킨 공식몰 매출 확대'])
put(27,['※ ','광고 사용권은 계약 범위 내 활용',', ','상품 데이터 연동 및 광고 활용은 기존 계정 현황과 플랫폼별 권한 확인 후 적용'])
old=S[16]; new_=s.shapes.add_picture(img,old.left,old.top,old.width,old.height)
old._element.addprevious(new_._element); old._element.getparent().remove(old._element)
p.save(dst)
