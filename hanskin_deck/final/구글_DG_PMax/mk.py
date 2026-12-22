exec(open('../cx/mk.py').read().split("# ───── Slide 1")[0])
from pptx.enum.shapes import MSO_SHAPE, MSO_CONNECTOR
BK2="28232A"; SUBC="6B6B6B"; BD="E4E0E3"; DK="2B2628"; GB="F4F3F4"
def line(s,x1,y1,x2,y2,col="C9C2C7",w=1.0,arrow=False):
    c=s.shapes.add_connector(MSO_CONNECTOR.STRAIGHT,I(x1),I(y1),I(x2),I(y2));c.line.color.rgb=RGBColor.from_string(col);c.line.width=Pt(w)
    if arrow:
        ln=c.line._get_or_add_ln(); te=etree.SubElement(ln,qn('a:tailEnd')); te.set('type','triangle')
    return c
def pic(s,fn,x,y,sz): s.shapes.add_picture('img/'+fn,I(x),I(y),I(sz),I(sz))
def head(s,eye,title,sub,badge):
    T(s,0.5,0.41,9,0.18,[(eye,FB,P1)],9)
    T(s,0.5,0.62,12.33,0.52,title,24,anchor=MSO_ANCHOR.MIDDLE)
    T(s,0.5,1.17,12.33,0.3,[(sub,FR,SUBC)],12)
    bw=max(0.5,0.3+0.1*len(badge)); R(s,12.85-bw,0.38,bw,0.21,P1,adj=0.5,text=badge,size=7)
    T(s,0.5,7.08,6,0.2,[("HANSKIN · PERFORMANCE MEDIA PROPOSAL 2027",FR,LG)],7)
def sec(s,x,y,w,no,t):
    T(s,x,y,w,0.26,[(no+"  ",FB,P1),(t,FB,BK)],11.5)
    line(s,x,y+0.3,x+w,y+0.3,BK,1)
def finish(s):
    for e in s._element.iter(qn('a:effectRef')): e.set('idx','0')
    for p_ in s._element.iter(qn('a:p')):
        for e in p_.findall(qn('a:endParaRPr')): p_.remove(e); p_.append(e)

# ═════ Slide A · Demand Gen
s=prs.slides.add_slide(prs.slide_layouts[6])
head(s,"PERFORMANCE MEDIA · 05 구글 · DEMAND GEN CAMPAIGN STRATEGY",
     [("고객의 ",FB,BK2),("관심 신호",FB,P1),("와 콘텐츠 · 상품 피드 결합을 통한 신규 구매 수요 확대",FB,BK2)],
     "구매 의도별 오디언스 구성과 콘텐츠 · 상품 매칭 테스트를 통한 우수 구매 소구점 확장","운영 예시")
LX=0.5; LW=7.75
sec(s,LX,1.68,LW,"01","구매 의도별 오디언스 × 크리에이티브 × 연계 상품")
cws=[2.95,2.55,LW-2.95-2.55]; cx=[LX,LX+cws[0],LX+cws[0]+cws[1]]
HY=2.12; HH=0.36
R(s,LX,HY,LW,HH,DK,shape=MSO_SHAPE.RECTANGLE)
for k,h in enumerate(["고객 탐색 방향","크리에이티브","연계 상품"]):
    T(s,cx[k]+0.18,HY,cws[k]-0.2,HH,[(h,FB,"FFFFFF")],10,anchor=MSO_ANCHOR.MIDDLE)
rows=[("카테고리 탐색","PDRN · 수분광채 · 제품 관련 검색 기반 맞춤 세그먼트","c_usp.jpg","제품 USP · 제형 콘텐츠",["pdrn.png"],"PDRN 광채세럼"),
      ("신규 고객 확장","기존 구매 고객 기반 유사 세그먼트","c_review.jpg","사용 후기 · 뷰티 루틴",["bb.png","oil.png"],"콘텐츠 연관 상품군"),
      ("관심 고객 재접촉","영상 시청 · 상품 조회 고객","c_offer.jpg","상품 · 혜택 콘텐츠",["pdrn.png","bb.png","oil.png"],"단독 기획세트")]
RH=1.12; ry=HY+HH
for i,(a,asub,cimg,ctxt,pimgs,ptxt) in enumerate(rows):
    y=ry+i*RH
    if i==0: R(s,LX,y,LW,RH,"FFF7FA",shape=MSO_SHAPE.RECTANGLE)
    T(s,cx[0]+0.18,y+0.24,cws[0]-0.35,0.28,[(a,FB,P1)],12.5)
    T(s,cx[0]+0.18,y+0.55,cws[0]-0.35,0.45,[(asub,FR,GRAY)],9,ls=1.15)
    photo(s,cimg,cx[1]+0.12,y+0.14,0.84,0.84,0.5,0.4); R(s,cx[1]+0.12,y+0.14,0.84,0.84,line=BD,adj=0.06)
    T(s,cx[1]+1.08,y,cws[1]-1.15,RH,[(ctxt,FB,BK)],10.5,anchor=MSO_ANCHOR.MIDDLE)
    n=len(pimgs); ps=0.62 if n==1 else (0.5 if n==2 else 0.42)
    for j,f in enumerate(pimgs):
        px=cx[2]+0.12+j*(ps+0.04)
        R(s,px,y+(RH-ps)/2,ps,ps,"FFFFFF",line=BD,shape=MSO_SHAPE.OVAL); pic(s,f,px+ps*0.1,y+(RH-ps)/2+ps*0.1,ps*0.8)
    tx=cx[2]+0.18+n*(ps+0.04)
    T(s,tx,y,cx[2]+cws[2]-tx,RH,[(ptxt,FB,BK)],10.5,anchor=MSO_ANCHOR.MIDDLE)
    for k in (1,2):
        line(s,cx[k]-0.12,y+RH/2,cx[k]+0.06,y+RH/2,P1 if i==0 else "B9B1B6",1.25,arrow=True)
    line(s,LX,y+RH,LX+LW,y+RH,BD,0.75)
# 우측 A/B
RX=LX+LW+0.35; RW=12.83-RX
sec(s,RX,1.68,RW,"02","크리에이티브 A/B TEST")
cw=(RW-0.3)/2; cy=2.12; ch=2.45
for k in range(2):
    x=RX+k*(cw+0.3); hl=k==1
    R(s,x,cy,cw,ch,"FFFFFF" if hl else GB,line=P1 if hl else None,adj=0.06)
    R(s,x+0.1,cy+0.1,cw-0.2,0.34,P1 if hl else DK,adj=0.2,text=["A. 일반 콘텐츠","B. 상품 연동 콘텐츠"][k],size=9.5)
    if not hl:
        photo(s,"c_usp.jpg",x+0.18,cy+0.56,cw-0.36,1.36,0.5,0.4)
    else:
        photo(s,"c_usp.jpg",x+0.18,cy+0.56,cw-0.36,0.92,0.5,0.35)
        tw=(cw-0.36-0.1)/3
        for j,f in enumerate(["pdrn.png","bb.png","oil.png"]):
            tx=x+0.18+j*(tw+0.05); R(s,tx,cy+1.52,tw,0.4,"FFFFFF",line="F4D3E0",adj=0.12)
            pic(s,f,tx+tw/2-0.17,cy+1.55,0.34)
    T(s,x,cy+1.98,cw,0.4,[[(["영상 · 이미지 광고","영상 · 이미지"][k],FB,BK)],[("" if k==0 else "+ GMC 상품 피드",FB,P1)]],9.5,PP_ALIGN.CENTER,ls=1.1)
vs=R(s,RX+cw-0.03,cy+ch/2-0.18,0.36,0.36,"FFFFFF",line=BD,shape=MSO_SHAPE.OVAL,text="VS",size=7,col=BK); vs.text_frame.word_wrap=False; vs.text_frame.margin_left=vs.text_frame.margin_right=0
T(s,RX,cy+ch+0.1,RW,0.25,[("동일 조건에서 ",FR,BK),("상품 피드 유무",FB,P1),("에 따른 구매 성과 비교",FR,BK)],10,PP_ALIGN.CENTER)
line(s,RX+RW/2,cy+ch+0.4,RX+RW/2,cy+ch+0.6,P1,1.5,arrow=True)
by=cy+ch+0.66
R(s,RX,by,RW,ry+3*RH-by,P1,adj=0.12)
T(s,RX,by+0.07,RW,0.2,[("확대 판단 기준",FB,"FFD3E3")],8.5,PP_ALIGN.CENTER)
T(s,RX,by+0.27,RW,0.3,[("구매 CPA · ROAS · 첫 구매 고객 성과",FB,"FFFFFF")],12,PP_ALIGN.CENTER)
# 하단 원칙
SY=ry+3*RH+0.18
R(s,0.5,SY,12.33,0.46,BK,adj=0.2)
R(s,0.68,SY+0.1,1.45,0.26,P1,adj=0.5,text="광고그룹 구분 원칙",size=8.5)
T(s,2.3,SY,10.4,0.46,[("메시지와 탐색 전략이 실제로 다를 때만 분리",FB,"FFFFFF"),("  ·  모수가 적은 세그먼트는 과도하게 나누지 않고 통합 운영",FR,"D9D4D8")],11,anchor=MSO_ANCHOR.MIDDLE)
T(s,0.5,SY+0.52,12.33,0.2,[("* 고객군 · 소재 · 연계 상품 매칭은 운영 예시이며, 한스킨 실데이터 기반으로 확정",FR,LG)],8)
finish(s)

# ═════ Slide B · PMax
s=prs.slides.add_slide(prs.slide_layouts[6])
head(s,"PERFORMANCE MEDIA · 05 구글 · PERFORMANCE MAX STRATEGY",
     [("PMax ",FB,BK2),("에셋 그룹 최적화",FB,P1),(" 및 ",FB,BK2),("검색 수요 분리",FB,P1),("를 통한 상품 매출 확대",FB,BK2)],
     "제품군별 소재 · 상품 피드 구성, 구매 데이터 통합 학습 및 검색광고 카니발라이제이션 관리","운영 예시")
LX=0.5; LW=7.3
sec(s,LX,1.68,LW,"01","캠페인 · 에셋 그룹 구조")
R(s,LX,2.1,LW,0.5,DK,adj=0.15)
T(s,LX+0.25,2.1,2.4,0.5,[("PMax 통합 캠페인",FB,"FFFFFF")],13,anchor=MSO_ANCHOR.MIDDLE)
T(s,LX+2.5,2.1,LW-2.7,0.5,[("공통 구매 목표 · 전환 가치 최적화 · ",FR,"D9D4D8"),("캠페인 단위 예산",FB,P1)],10,PP_ALIGN.RIGHT,MSO_ANCHOR.MIDDLE)
ag=[("oil.png","클렌징","세정력 · 사용 후기 · 제형","클렌징오일 · 클렌저"),
    ("bb.png","베이스 메이크업","커버력 · 밀착 · 피부 표현","비비크림 · 컨실러"),
    ("pdrn.png","스킨케어","수분광채 · 성분 · 사용 후기","세럼 · 크림 · 마스크")]
g=0.15; aw=(LW-2*g)/3; ay=2.86; ah=1.78
by_=2.73
line(s,LX+LW/2,2.6,LX+LW/2,by_,"9E969B",1.25); line(s,LX+aw/2,by_,LX+LW-aw/2,by_,"9E969B",1.25)
for k,(im,n,cr,pg) in enumerate(ag):
    x=LX+k*(aw+g)
    line(s,x+aw/2,by_,x+aw/2,ay-0.01,"9E969B",1.25,arrow=True)
    R(s,x,ay,aw,ah,"FFFFFF",line=BD,adj=0.06)
    R(s,x+0.12,ay+0.14,0.78,0.78,GB,shape=MSO_SHAPE.OVAL); pic(s,im,x+0.18,ay+0.2,0.66)
    T(s,x+1.0,ay+0.26,aw-1.05,0.2,[(f"ASSET GROUP 0{k+1}",FB,GRAY)],8)
    T(s,x+1.0,ay+0.46,aw-1.05,0.32,[(n,FB,P1)],13)
    line(s,x+0.15,ay+1.04,x+aw-0.15,ay+1.04,BD,0.75)
    T(s,x+0.15,ay+1.1,aw-0.3,0.3,[("광고 소재  ",FB,BK),(cr,FR,GRAY)],8.5,anchor=MSO_ANCHOR.MIDDLE)
    T(s,x+0.15,ay+1.4,aw-0.3,0.3,[("상품 그룹  ",FB,BK),(pg,FR,GRAY)],8.5,anchor=MSO_ANCHOR.MIDDLE)
T(s,LX,ay+ah+0.06,LW,0.24,[("제품군별 이미지 · 영상 · 텍스트 에셋과 ",FR,BK),("GMC 리스팅 그룹",FB,P1),("을 일치시켜 운영 (예산은 캠페인 단위 공유)",FR,BK)],9.5,PP_ALIGN.CENTER)
sec(s,LX,5.1,LW,"02","SKU별 투자 우선순위 · GMC 맞춤 라벨")
sk=[("HERO","매출 극대화","검증된 주력 상품",P1,"FFFFFF","FFD3E3"),
    ("GROWTH","성장 가능성 검증","전략 육성 상품",P3,P1,P1),
    ("PROMOTION","객단가 확대","시즌 · 기획세트",GB,BK,GRAY)]
sy=5.52; sw=(LW-2*g)/3
for k,(t,a,b,f,c1,c2) in enumerate(sk):
    x=LX+k*(sw+g)
    R(s,x,sy,sw,0.66,f,adj=0.12)
    T(s,x+0.18,sy,1.25,0.66,[(t,FB,c1)],12.5,anchor=MSO_ANCHOR.MIDDLE)
    T(s,x+1.35,sy+0.1,sw-1.4,0.46,[[(a,FB,c1)],[(b,FR,c2)]],9,anchor=MSO_ANCHOR.MIDDLE,ls=1.15)
T(s,LX,sy+0.72,LW,0.24,[("GMC 맞춤 라벨로 상품 분류",FB,BK),("  →  충분한 전환 확보 후, 예산 분리가 필요한 상품군만 캠페인 독립",FR,BK)],9.5,PP_ALIGN.CENTER)
# 우측 SA × PMax
RX=LX+LW+0.4; RW=12.83-RX
sec(s,RX,1.68,RW,"03","SA × PMax 검색 수요 중복 관리")
cw=(RW-0.15)/2; cy=2.1; ch=2.45
cards=[("검색광고 SA",DK,"검증된 검색 수요 확보","브랜드 · 제품명 · 핵심 카테고리 키워드 별도 관리","정확일치 키워드 및 입찰 · 예산 관리"),
       ("Performance Max",P1,"추가 상품 판매 기회 확보","쇼핑 및 구글의 다양한 지면 활용","브랜드 제외 설정 · 검색어 모니터링")]
for k,(n,hc,role,d,ctl) in enumerate(cards):
    x=RX+k*(cw+0.15)
    R(s,x,cy,cw,ch,"FFFFFF",line=BD if k==0 else P1,adj=0.06)
    R(s,x+0.08,cy+0.08,cw-0.16,0.4,hc,adj=0.15,text=n,size=11)
    T(s,x+0.15,cy+0.6,cw-0.3,0.28,[(role,FB,P1 if k else BK)],10.5)
    T(s,x+0.15,cy+0.92,cw-0.3,0.6,[(d,FR,GRAY)],9,ls=1.15)
    line(s,x+0.15,cy+1.62,x+cw-0.15,cy+1.62,BD,0.75)
    T(s,x+0.15,cy+1.66,cw-0.3,0.18,[("운영 관리",FB,GRAY)],7.5)
    T(s,x+0.15,cy+1.86,cw-0.3,0.5,[(ctl,FB,BK)],9.5,ls=1.15)
ky=cy+ch+0.15
R(s,RX,ky,RW,1.42,P3,line="F4D3E0",adj=0.08)
T(s,RX+0.2,ky+0.14,RW-0.4,0.3,[("카니발라이제이션 최소화",FB,P1)],12.5)
T(s,RX+0.2,ky+0.5,RW-0.4,0.85,[[("PMax ",FR,BK),("브랜드 텍스트 검색 노출은 제한",FB,BK),("하되,",FR,BK)],[("브랜드 상품의 ",FR,BK),("쇼핑 노출은 유지",FB,P1),("하는 방향으로 테스트",FR,BK)],[("동일 검색어는 SA 정확일치 키워드가 우선되도록 관리",FR,GRAY)]],9.5,ls=1.3)
jy=ky+1.55
R(s,RX,jy,RW,0.66,DK,adj=0.15)
T(s,RX,jy+0.07,RW,0.2,[("성과 판단",FB,"B9B1B6")],8,PP_ALIGN.CENTER)
T(s,RX,jy+0.27,RW,0.3,[("SA + PMax 통합 매출 · 신규 고객 획득",FB,"FFFFFF")],11.5,PP_ALIGN.CENTER)
T(s,0.5,6.68,12.33,0.2,[("* 제품군 · SKU 분류는 운영 예시이며, 한스킨 판매 데이터 기반으로 확정",FR,LG)],8)
finish(s)
prs.save('구글_DG_PMax_운영전략.pptx')
