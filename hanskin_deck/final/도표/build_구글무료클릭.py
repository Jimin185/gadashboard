exec(open('../cx/mk.py').read().split("# ───── Slide 1")[0])
s=prs.slides.add_slide(prs.slide_layouts[6])
X,Y,W,H=0.5,0.5,5.4,2.75
R(s,X,Y,W,H,"FFFFFF",line="E4E0E3",adj=0.05)
T(s,X+0.22,Y+0.18,3,0.2,[("GOOGLE 무료 상품 노출 · 28일",FB,P1)],8)
T(s,X+0.22,Y+0.38,2.4,0.5,[("16,700",FB,BK),("건",FB,BK)],28)
T(s,X+0.22,Y+0.88,2.6,0.22,[("광고비 0원으로 확보한 온라인 상점 클릭",FR,GRAY)],9)
# 막대 2개 (가로)
bx=X+0.22; bw=W-0.44; lab=1.05; full=bw-lab-0.75
rows=[("GA 전체 유입",1.0,"E9E6E8","약 17.0만",GRAY),("무료 클릭",0.098,P1,"1.67만 · 9.8%",P1)]
for k,(n,r,c,v,vc) in enumerate(rows):
    y=Y+1.28+k*0.38
    T(s,bx,y,lab,0.26,[(n,FB if k else FR,BK if k else GRAY)],9,anchor=MSO_ANCHOR.MIDDLE)
    R(s,bx+lab,y+0.03,full*r,0.2,c,adj=0.5)
    T(s,bx+lab+full*r+0.08,y,1.4,0.26,[(v,FB,vc)],9,anchor=MSO_ANCHOR.MIDDLE)
# 하단 지표 2칸
cw=(bw-0.12)/2
for k,(a,b) in enumerate([("일평균 무료 클릭","약 596건"),("광고비 환산 가치","약 835만 원")]):
    x=bx+k*(cw+0.12); y=Y+2.08
    R(s,x,y,cw,0.5,P3 if k else GR,adj=0.15)
    T(s,x+0.15,y,cw-0.3,0.5,[(a,FR,GRAY)],8.5,anchor=MSO_ANCHOR.MIDDLE)
    T(s,x+0.15,y,cw-0.3,0.5,[(b,FB,P1 if k else BK)],12,PP_ALIGN.RIGHT,MSO_ANCHOR.MIDDLE)
T(s,X,Y+H+0.06,W,0.2,[("* CPC 500원 기준 환산 · GA 전체 유입은 무료 클릭 비중 9.8%로 역산한 값",FR,LG)],7)
from pptx.oxml.ns import qn
for e in s._element.iter(qn('a:effectRef')): e.set('idx','0')
# group all
shapes=list(s.shapes); grp=s.shapes.add_group_shape(shapes); grp.name="무료클릭_도표"
prs.save("도표_구글무료클릭_28일.pptx")
