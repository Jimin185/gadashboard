exec(open('../cx/mk.py').read().split("# ───── Slide 1")[0])
import copy
from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE, MSO_CONNECTOR
from pptx.opc.constants import RELATIONSHIP_TYPE as RT
EMU=914400
prs=Presentation('../fin/out4.pptx')
S15,S16=prs.slides[14],prs.slides[15]
s=prs.slides.add_slide(S15.slide_layout)
for ph in list(s.placeholders): ph._element.getparent().remove(ph._element)
BK2="28232A"; SUBC="6B6B6B"; BD="E4E0E3"; DK="2B2628"; GB="F4F3F4"
def clone(src,ids,x0,y0,X0,Y0,k):
    tree=s.shapes._spTree
    for sh in src.shapes:
        if sh.shape_id not in ids: continue
        el=copy.deepcopy(sh._element)
        for blip in el.iter(qn('a:blip')):
            rid=blip.get(qn('r:embed'))
            if rid:
                part=src.part.related_part(rid); blip.set(qn('r:embed'),s.part.relate_to(part,RT.IMAGE))
        for xf in el.iter(qn('a:xfrm')):
            off=xf.find(qn('a:off')); ext=xf.find(qn('a:ext'))
            off.set('x',str(int((X0+(int(off.get('x'))/EMU-x0)*k)*EMU))); off.set('y',str(int((Y0+(int(off.get('y'))/EMU-y0)*k)*EMU)))
            ext.set('cx',str(int(int(ext.get('cx'))*k))); ext.set('cy',str(int(int(ext.get('cy'))*k)))
            break
        for tag in ('a:rPr','a:endParaRPr','a:defRPr'):
            for r in el.iter(qn(tag)):
                if r.get('sz'): r.set('sz',str(max(500,int(round(int(r.get('sz'))*k/50)*50))))
        for bp in el.iter(qn('a:bodyPr')):
            for a in ('lIns','rIns','tIns','bIns'):
                if bp.get(a): bp.set(a,str(int(int(bp.get(a))*k)))
            if not bp.get('lIns'):
                for a,v in (('lIns',91440),('rIns',91440),('tIns',45720),('bIns',45720)): bp.set(a,str(int(v*k)))
        for ln in el.iter(qn('a:ln')):
            if ln.get('w'): ln.set('w',str(int(int(ln.get('w'))*max(k,0.8))))
        tree.append(el)
def line(x1,y1,x2,y2,col="C9C2C7",w=1.0):
    c=s.shapes.add_connector(MSO_CONNECTOR.STRAIGHT,I(x1),I(y1),I(x2),I(y2));c.line.color.rgb=RGBColor.from_string(col);c.line.width=Pt(w); return c
def sec(x,y,w,no,t):
    T(s,x,y,w,0.3,[(no+"  ",FB,P1),(t,FB,BK)],13)
    line(x,y+0.36,x+w,y+0.36,BK,1.25)
# 헤더
T(s,0.5,0.41,9,0.18,[("PERFORMANCE MEDIA · 04 카카오 · 통합 운영",FB,P1)],9)
T(s,0.5,0.62,12.33,0.52,[("카카오톡 구매 단계별 메시지와 ",FB,BK2),("상품 리타겟팅",FB,P1),("으로 구매 전환 확대",FB,BK2)],24,anchor=MSO_ANCHOR.MIDDLE)
T(s,0.5,1.17,12.33,0.3,[("비즈보드는 고객별 소구점을 차별화하고, 상품 카탈로그는 관심 상품을 다시 노출해 공식몰 구매로 연결",FR,SUBC)],12)
bt="고려·방문·구매"; bw=max(0.5,0.3+0.1*len(bt)); R(s,12.85-bw,0.38,bw,0.21,P1,adj=0.5,text=bt,size=7)
T(s,0.5,7.08,6,0.2,[("HANSKIN · PERFORMANCE MEDIA PROPOSAL 2027",FR,LG)],7)
T(s,11.85,7.08,1,0.2,[("58",FR,LG)],7,PP_ALIGN.RIGHT)
LW=6.0; RX=6.83; RW=12.83-RX
sec(0.5,1.66,LW,"01","비즈보드 : 구매 단계별 메시지 차별화")
sec(RX,1.66,RW,"02","카탈로그 : 관심 상품 재접촉")
# 01 비즈보드 (p.58 요소 축소 재사용)
ids15=[74,106,107,83,113,115,116,33,34,36,40,38,42,199,200,201,193,194,195,196,197,198,155,189,190,191,184,185,186,187,188,157,179,180,181,173,174,175,176,177,178,159,169,170,171,164,165,168,161,8,166]
k=0.72; clone(S15,ids15,0.31,2.1,0.6,2.2,k)
# 02 카탈로그 (p.59 폰 · 카드 · 관리자 화면)
ids16=[111,44,110,41,47,50,54,60,62,64,119,122,124,125,55,58]
k2=0.6; clone(S16,ids16,1.43,1.72,RX+0.05,2.2,k2)
px=RX+0.05+(5.29-1.43)*k2+0.25; pw=12.83-px
T(s,px,2.2,pw,0.32,[("공식몰 상품 카탈로그 연동",FB,P1)],13)
k3=pw/(12.34-6.39); clone(S16,[61,66],6.39,3.02,px,2.62,k3)
sh_h=3.31*k3
R(s,px-0.03,2.59,pw+0.06,sh_h+0.06,line="F4D3E0",adj=0.03)
R(s,px,2.62+sh_h+0.15,pw,0.66,P3,adj=0.1)
T(s,px+0.18,2.62+sh_h+0.15,pw-0.3,0.66,[[("상품 DB와 상품 단위 행동 데이터 매칭",FB,BK)],[("관심 상품 기반 광고 노출",FB,BK)]],10.5,anchor=MSO_ANCHOR.MIDDLE,ls=1.2)
T(s,px,2.62+sh_h+0.9,pw,0.3,[("→ 상품별 상세 페이지로 연결",FB,P1)],12,PP_ALIGN.CENTER)
line(RX-0.18,1.95+0.3,RX-0.18,5.65,BD,0.75)
# 하단 시기별
BY=5.86
R(s,0.5,BY,12.33,0.32,DK,shape=MSO_SHAPE.RECTANGLE)
T(s,0.5,BY,12.33,0.32,[("시기별 카카오 운영 전략",FB,"FFFFFF")],11,PP_ALIGN.CENTER,MSO_ANCHOR.MIDDLE)
cw=(12.33-0.12)/2
for j,(lab,head,desc,fill) in enumerate([("프로모션","비즈보드 집중","신규 유입 · 할인 소구 · 디스플레이 리타겟 병행",P3),("상시","카탈로그 · 디스플레이 집중","상품 관심 · 미구매 고객 전환 유도 · 비즈보드 선별 운영",GB)]):
    x=0.5+j*(cw+0.12)
    R(s,x,BY+0.38,cw,0.6,fill,shape=MSO_SHAPE.RECTANGLE)
    T(s,x+0.2,BY+0.38,1.0,0.6,[(lab,FB,P1)],12,anchor=MSO_ANCHOR.MIDDLE)
    T(s,x+1.25,BY+0.38,cw-1.4,0.6,[[(head,FB,BK)],[(desc,FR,GRAY)]],10.5,anchor=MSO_ANCHOR.MIDDLE,ls=1.15)
T(s,6.0,7.08,5.7,0.2,[("* 소재 시안의 할인율 · 효능 수치 · 후기 문구는 예시 · 카탈로그 연동 및 활용 대상은 계정 확인 후 확정",FR,LG)],7,PP_ALIGN.RIGHT)
for e in s._element.iter(qn('a:effectRef')): e.set('idx','0')
for p_ in s._element.iter(qn('a:p')):
    for e in p_.findall(qn('a:endParaRPr')): p_.remove(e); p_.append(e)
sl=prs.slides._sldIdLst; n=len(sl)
for i,sid in reversed(list(enumerate(list(sl)))):
    if i!=n-1: prs.part.drop_rel(sid.get(qn('r:id'))); sl.remove(sid)
prs.save('카카오_통합운영.pptx')
