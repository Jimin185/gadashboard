exec(open('../cx/mk.py').read().split("# ───── Slide 1")[0])
from pptx.enum.shapes import MSO_SHAPE, MSO_CONNECTOR
BK2="28232A"; SUBC="6B6B6B"; BD="E4E0E3"; DK="2B2628"
def line(s,x1,y1,x2,y2,col="C9C2C7",w=1.0,arrow=False):
    c=s.shapes.add_connector(MSO_CONNECTOR.STRAIGHT,I(x1),I(y1),I(x2),I(y2));c.line.color.rgb=RGBColor.from_string(col);c.line.width=Pt(w)
    if arrow:
        ln=c.line._get_or_add_ln(); te=etree.SubElement(ln,qn('a:tailEnd')); te.set('type','triangle')
    return c
s=prs.slides.add_slide(prs.slide_layouts[6])
T(s,0.5,0.41,9,0.18,[("PERFORMANCE MEDIA · 05 구글 · OVERVIEW",FB,P1)],9)
T(s,0.5,0.62,12.33,0.52,[("구글 ",FB,BK2),("상품 데이터 연동",FB,P1),("을 기반으로 한스킨 공식몰 판매 접점 확대",FB,BK2)],24,anchor=MSO_ANCHOR.MIDDLE)
T(s,0.5,1.17,12.33,0.3,[("브랜드 · 크리에이터 콘텐츠와 GMC 상품 피드를 활용하고, 고객 여정별 캠페인 운영을 통해 공식몰 구매 전환 확대",FR,SUBC)],12)
bt="전체 퍼널"; bw=max(0.5,0.3+0.1*len(bt)); R(s,12.85-bw,0.38,bw,0.21,P1,adj=0.5,text=bt,size=7)
T(s,0.5,7.08,6,0.2,[("HANSKIN · PERFORMANCE MEDIA PROPOSAL 2027",FR,LG)],7)
T(s,11.85,7.08,1,0.2,[("60",FR,LG)],7,PP_ALIGN.RIGHT)

LX=0.5; LW=8.0
# ── 공통 콘텐츠 자산
AY=1.68
R(s,LX,AY,LW,0.62,"F4F3F4",adj=0.15)
T(s,LX+0.2,AY,1.6,0.62,[[("CONTENT ASSET",FB,P1)],[("공통 콘텐츠 자산",FB,BK)]],9,anchor=MSO_ANCHOR.MIDDLE,ls=1.1)
assets=["브랜드 캠페인 영상","크리에이터 PPL","메타 검증 우수 소재"]
ax0=LX+1.95; aw=(LW-1.95-0.15-2*0.12)/3
for k,a in enumerate(assets):
    R(s,ax0+k*(aw+0.12),AY+0.12,aw,0.38,"FFFFFF",line="D9D4D8",adj=0.5,text=a,size=10,col=BK)
# 분배선 (순차 아님: 자산 → 각 캠페인 병렬)
LBL=0.78; CX0=LX+LBL; cg=0.12; cw=(LW-LBL-3*cg)/4
CY=2.62
busy=AY+0.62+0.14
line(s,LX+LW/2,AY+0.62,LX+LW/2,busy,"9E969B",1.25)
line(s,CX0+cw/2,busy,CX0+3*(cw+cg)+cw/2,busy,"9E969B",1.25)
for k in range(4):
    xc=CX0+k*(cw+cg)+cw/2
    line(s,xc,busy,xc,CY-0.02,"9E969B",1.25,arrow=True)
# ── 캠페인 4열
camps=[("YouTube","브랜드 · 상품 인지","PPL · 시즌 KV","CPV · 조회율",False),
       ("Demand Gen","신규 구매 수요 발굴","영상 · 이미지 · 상품 피드","CPA · ROAS",True),
       ("PMax","상품 판매 확대","제품군별 에셋 그룹 · 상품 피드","ROAS",True),
       ("검색광고","검색 수요 확보","브랜드 · 카테고리 키워드","CPA · ROAS",False)]
HH=0.5; r1=0.58; r2=0.66; r3=0.48; CH=HH+r1+r2+r3+0.1
rows_y=[CY+HH+0.05, CY+HH+0.05+r1, CY+HH+0.05+r1+r2]
for j,(lab,h) in enumerate(zip(["역할","활용 방식","KPI"],[r1,r2,r3])):
    T(s,LX,rows_y[j],LBL-0.1,h,[(lab,FB,GRAY)],9,anchor=MSO_ANCHOR.MIDDLE)
for k,(n,role,use,kpi,feed) in enumerate(camps):
    x=CX0+k*(cw+cg)
    R(s,x,CY,cw,CH,"FFFFFF",line=P1 if feed else "D9D4D8",adj=0.06)
    R(s,x+0.08,CY+0.08,cw-0.16,HH-0.08,DK,adj=0.15,text=n,size=12.5)
    T(s,x+0.1,rows_y[0],cw-0.2,r1,[(role,FB,P1 if feed else BK)],11,PP_ALIGN.CENTER,MSO_ANCHOR.MIDDLE)
    line(s,x+0.2,rows_y[1],x+cw-0.2,rows_y[1],BD,0.75)
    T(s,x+0.1,rows_y[1],cw-0.2,r2,[(use,FR,BK)],9.5,PP_ALIGN.CENTER,MSO_ANCHOR.MIDDLE)
    line(s,x+0.2,rows_y[2],x+cw-0.2,rows_y[2],BD,0.75)
    T(s,x+0.1,rows_y[2],cw-0.2,r3,[(kpi,FB,BK)],10.5,PP_ALIGN.CENTER,MSO_ANCHOR.MIDDLE)
# ── GMC 공통 기반 (Demand Gen · PMax)
gx=CX0+(cw+cg); gw=2*cw+cg; gy=CY+CH+0.28
R(s,gx,gy,gw,0.8,P1,adj=0.12)
T(s,gx,gy+0.08,gw,0.2,[("COMMON BASE",FB,"FFD3E3")],8,PP_ALIGN.CENTER)
T(s,gx,gy+0.25,gw,0.3,[("GMC 상품 데이터 연동",FB,"FFFFFF")],14,PP_ALIGN.CENTER)
T(s,gx,gy+0.54,gw,0.22,[("상품명 · 이미지 · 가격 · 재고 · 상품 ID",FR,"FFFFFF")],9,PP_ALIGN.CENTER)
for k in (1,2):
    xc=CX0+k*(cw+cg)+cw/2
    line(s,xc,gy-0.02,xc,CY+CH+0.03,P1,2.25,arrow=True)
# ── 우측 핵심 운영 전략
RX=LX+LW+0.3; RW=12.83-RX
T(s,RX,1.68,RW,0.26,[("핵심 운영 전략",FB,BK)],12)
line(s,RX,2.0,RX+RW,2.0,BK,1)
strat=[("콘텐츠 자산의 광고 활용 확대","크리에이터 PPL 및 메타 검증 우수 소재를 YouTube · Demand Gen · PMax에 확장 활용",False),
       ("GMC 기반 커머스 광고 활성화","공식몰 상품 DB 연동으로 무료 상품 노출 기회를 확보하고 상품 피드 기반 광고 확대",True),
       ("구매 데이터 통합 학습 및 상품별 확장","초기 PMax 통합 운영, 제품군별 에셋 그룹 구성 및 구매 가치 데이터 축적 후 단계적 확장",False),
       ("검색 수요 별도 관리","브랜드 · 카테고리 검색광고를 분리 운영하고 PMax와의 검색 수요 중복 점검",False)]
sy=2.12; sh_=0.98
for k,(h,d,hl) in enumerate(strat):
    y=sy+k*sh_
    if hl: R(s,RX,y,RW,sh_-0.08,P3,adj=0.08)
    T(s,RX+0.12,y+0.1,0.45,0.3,[(f"0{k+1}",FB,P1)],14)
    T(s,RX+0.6,y+0.12,RW-0.7,0.26,[(h,FB,BK)],11)
    T(s,RX+0.6,y+0.4,RW-0.7,0.48,[(d,FR,GRAY)],9,ls=1.15)
    if k<3 and not hl and not strat[k+1][2]: line(s,RX,y+sh_-0.04,RX+RW,y+sh_-0.04,BD,0.75)
# ── 하단 메시지
MY=6.52
R(s,0.5,MY,12.33,0.44,BK,adj=0.2)
T(s,0.75,MY,11.9,0.44,[("콘텐츠 경쟁력",FB,"FFFFFF"),("과 ",FB,"FFFFFF"),("상품 데이터",FB,P1),("를 결합해 구글 내 한스킨 공식몰의 직접 판매 기회 확대",FB,"FFFFFF")],12,PP_ALIGN.CENTER,MSO_ANCHOR.MIDDLE)
for e in s._element.iter(qn('a:effectRef')): e.set('idx','0')
for p_ in s._element.iter(qn('a:p')):
    for e in p_.findall(qn('a:endParaRPr')): p_.remove(e); p_.append(e)
prs.save('구글_오버뷰.pptx')
