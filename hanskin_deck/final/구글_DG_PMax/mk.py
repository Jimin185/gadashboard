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
def rnd(p,adj=8000):
    g=p._element.spPr.find(qn('a:prstGeom')); g.set('prst','roundRect')
    av=g.find(qn('a:avLst'))
    if av is None: av=etree.SubElement(g,qn('a:avLst'))
    gd=etree.SubElement(av,qn('a:gd')); gd.set('name','adj'); gd.set('fmla',f'val {adj}')
    return p
s=prs.slides.add_slide(prs.slide_layouts[6])
head(s,"PERFORMANCE MEDIA · 05 구글 · DEMAND GEN CAMPAIGN STRATEGY",
     [("고객 ",FB,BK2),("관심 신호",FB,P1),("와 콘텐츠 · 상품 피드 결합을 통한 ",FB,BK2),("구매 전환 확대",FB,P1)],
     "구매 의도별 오디언스 구성과 콘텐츠 · 상품 매칭 테스트를 통한 우수 구매 소구점 확장","운영 예시")
LX=0.5; LW=7.9
cws=[2.45,3.35,LW-2.45-3.35]; cx=[LX,LX+cws[0],LX+cws[0]+cws[1]]
T(s,LX,1.66,LW,0.26,[("고객 탐색 방향별 오디언스 × 크리에이티브 × 연계 상품",FB,P1)],10.5)
HY=1.96; HH=0.4
for k,h in enumerate(["고객 탐색 방향","크리에이티브","연계 상품"]):
    T(s,cx[k]+0.1,HY,cws[k]-0.1,HH,[(h,FB,BK)],11.5,anchor=MSO_ANCHOR.MIDDLE)
line(s,LX,HY+HH,LX+LW,HY+HH,BK,1.25)
rows=[("카테고리 탐색","PDRN · 수분광채 · 제품 관련 검색 기반 맞춤 세그먼트","s_usp.jpg",("제품 USP형","수분광채 · PDRN 성분 · 제형"),0,["pdrn.png"],"PDRN 광채세럼",P1),
      ("신규 고객 확장","기존 구매 고객 기반 유사 세그먼트","s_review.jpg",("사용 후기형","실사용 모델 · 뷰티 루틴"),0,["pdrn.png","@p_skin.jpg"],"광채세럼 · 연관 스킨케어",P1),
      ("관심 고객 재접촉","영상 시청 · 상품 조회 고객","s_offer.jpg",("상품 · 혜택형","단독 기획세트 · 기간 한정 혜택"),0,["@p_set.jpg"],"단독 기획세트",BK)]
ry=HY+HH; RH=1.36
for i,(a_,asub,cimg,ctxt,_z,pimgs,ptxt,tc) in enumerate(rows):
    y=ry+i*RH
    T(s,cx[0]+0.1,y+0.2,cws[0]-0.3,0.3,[(a_,FB,tc)],13.5)
    T(s,cx[0]+0.1,y+0.55,cws[0]-0.4,0.6,[(asub,FR,GRAY)],9.5,ls=1.2)
    th=1.05; ty=y+(RH-th)/2
    pic(s,cimg,cx[1]+0.1,ty,th); R(s,cx[1]+0.1,ty,th,th,line=BD,adj=0.0,shape=MSO_SHAPE.RECTANGLE)
    T(s,cx[1]+0.1+th+0.18,y,cws[1]-th-0.4,RH,[[(ctxt[0],FB,BK)],[(ctxt[1],FR,GRAY)]],10.5,anchor=MSO_ANCHOR.MIDDLE,ls=1.3)
    ts=0.95; tx=cx[2]+0.1
    R(s,tx,y+0.13,ts,ts,"FCE4EE",adj=0.1)
    n=len(pimgs); ps=[0.8,0.46,0.3][n-1]
    for j,f in enumerate(pimgs):
        px=tx+(ts-n*ps-(n-1)*0.02)/2+j*(ps+0.02)
        if f[0]=='@': rnd(photo(s,f[1:],px if n>1 else tx,y+0.13+((ts-ps)/2 if n>1 else 0),ps if n>1 else ts,ps if n>1 else ts,0.5,0.5),10000)
        else: pic(s,f,px,y+0.13+(ts-ps)/2,ps)
    T(s,tx+ts+0.12,y+0.13,cws[2]-ts-0.25,ts,[(ptxt,FB,BK)],10.5,anchor=MSO_ANCHOR.MIDDLE)
    line(s,LX,y+RH,LX+LW,y+RH,BD,0.75)
# 우측
RX=LX+LW+0.35; RW=12.83-RX
AY=1.66; AH=3.3
R(s,RX,AY,RW,AH,"FCE4EE",adj=0.05)
T(s,RX+0.25,AY+0.15,RW-0.5,0.3,[("크리에이티브 A/B TEST",FB,BK)],13)
cw=(RW-0.5-0.15)/2; cy=AY+0.55; ch=2.2
for k in range(2):
    x=RX+0.25+k*(cw+0.15); hl=k==1
    R(s,x,cy,cw,ch,"FFFFFF",line=P1 if hl else None,adj=0.06)
    T(s,x+0.12,cy+0.1,cw-0.24,0.26,[(["A. 일반 콘텐츠","B. 상품 연동 콘텐츠"][k],FB,P1 if hl else BK)],11)
    T(s,x+0.12,cy+0.37,cw-0.24,0.22,[("영상 · 이미지 광고",FR,GRAY)] if not hl else [("영상 · 이미지 ",FR,GRAY),("+ 상품 피드",FB,P1)],8.5)
    iw=cw-0.24
    if not hl:
        q=1.42; pic(s,"s_usp.jpg",x+0.12+(iw-q)/2,cy+0.66,q); R(s,x+0.12+(iw-q)/2,cy+0.66,q,q,line=BD,shape=MSO_SHAPE.RECTANGLE)
    else:
        q=0.86; pic(s,"s_usp.jpg",x+0.12+(iw-q)/2,cy+0.66,q); R(s,x+0.12+(iw-q)/2,cy+0.66,q,q,line=BD,shape=MSO_SHAPE.RECTANGLE)
        tw=(iw-0.1)/3
        for j,(f,lab) in enumerate([("@pdrn","본품"),("p_set.jpg","기획세트"),("p_skin.jpg","스킨케어")]):
            tx=x+0.12+j*(tw+0.05); ty=cy+1.58
            if f[0]=='@':
                R(s,tx,ty,tw,0.36,"FFF2F6",line="F4D3E0",adj=0.12); pic(s,"pdrn.png",tx+tw/2-0.16,ty+0.02,0.32)
            else:
                rnd(photo(s,f,tx,ty,tw,0.36,0.5,0.5),12000)
            T(s,tx-0.05,ty+0.38,tw+0.1,0.18,[(lab,FB,P1)],7,PP_ALIGN.CENTER)
T(s,RX+0.2,cy+ch+0.06,RW-0.4,0.42,[("동일 조건에서 ",FR,BK),("상품 피드 유무",FB,P1),("에 따른 구매 성과 비교",FR,BK)],10,PP_ALIGN.CENTER,MSO_ANCHOR.MIDDLE)
BY=AY+AH+0.12
R(s,RX,BY,RW,0.72,DK,adj=0.12)
T(s,RX+0.25,BY,RW-0.5,0.72,[[("구매 CPA · ROAS · 첫 구매 고객 성과",FB,"FFFFFF")],[("기반 확대",FB,P1)]],12,anchor=MSO_ANCHOR.MIDDLE,ls=1.1)
GY=BY+0.84
R(s,RX,GY,RW,ry+3*RH-GY,GB,adj=0.1)
T(s,RX+0.25,GY,RW-0.5,ry+3*RH-GY,[[("광고그룹 구분 원칙",FB,BK)],[("메시지 · 탐색 전략이 다를 때만 분리, 소규모 모수는 통합",FR,GRAY)]],9,anchor=MSO_ANCHOR.MIDDLE,ls=1.2)
T(s,0.5,ry+3*RH+0.1,12.33,0.2,[("* 고객군 · 소재 · 연계 상품 매칭은 운영 예시이며, 한스킨 실데이터 기반으로 확정",FR,LG)],8)
finish(s)

# ═════ Slide B · PMax
s=prs.slides.add_slide(prs.slide_layouts[6])
head(s,"PERFORMANCE MEDIA · 05 구글 · PERFORMANCE MAX STRATEGY",
     [("PMax ",FB,BK2),("에셋 그룹 최적화",FB,P1),(" 및 ",FB,BK2),("검색 수요 분리",FB,P1),("를 통한 상품 매출 확대",FB,BK2)],
     "제품군별 소재 · 상품 피드 구성, 구매 데이터 통합 학습 및 검색광고 카니발라이제이션 관리","운영 예시")
LX=0.5; LW=7.3
sec(s,LX,1.68,LW,"01","캠페인 · 에셋 그룹 구조")
R(s,LX,2.08,LW,0.42,DK,adj=0.15)
T(s,LX+0.25,2.08,2.4,0.42,[("PMax 통합 캠페인",FB,"FFFFFF")],12.5,anchor=MSO_ANCHOR.MIDDLE)
T(s,LX+2.5,2.08,LW-2.7,0.42,[("공통 구매 목표 · 전환 가치 최적화 · ",FR,"D9D4D8"),("캠페인 단위 예산",FB,P1)],9.5,PP_ALIGN.RIGHT,MSO_ANCHOR.MIDDLE)
ag=[("oil.png","클렌징",["세정력 · 제형","클렌징오일 · 클렌저","모공 · 각질 관심","클렌징오일 · 블랙헤드"]),
    ("bb.png","베이스 메이크업",["커버력 · 밀착","비비크림 · 컨실러","베이스 메이크업 관심","비비크림 · 커버력"]),
    ("pdrn.png","스킨케어",["수분광채 · 성분","세럼 · 크림 · 마스크","PDRN · 광채 관심","PDRN 세럼 · 광채세럼"])]
labs=["광고 소재","상품 그룹","오디언스 신호","검색 테마"]
g=0.15; aw=(LW-2*g)/3; ay=2.72; rh=0.3; r0=ay+0.78; ah=0.78+4*rh+0.1
by_=2.61
line(s,LX+LW/2,2.5,LX+LW/2,by_,"9E969B",1.25); line(s,LX+aw/2,by_,LX+LW-aw/2,by_,"9E969B",1.25)
for k,(im,n,vals) in enumerate(ag):
    x=LX+k*(aw+g)
    line(s,x+aw/2,by_,x+aw/2,ay-0.01,"9E969B",1.25,arrow=True)
    R(s,x,ay,aw,ah,"FFFFFF",line=BD,adj=0.05)
    R(s,x+0.12,ay+0.1,0.58,0.58,GB,shape=MSO_SHAPE.OVAL); pic(s,im,x+0.16,ay+0.14,0.5)
    T(s,x+0.8,ay+0.14,aw-0.85,0.2,[(f"ASSET GROUP 0{k+1}",FB,GRAY)],7.5)
    T(s,x+0.8,ay+0.32,aw-0.85,0.3,[(n,FB,P1)],12.5)
    R(s,x+0.06,r0+2*rh,aw-0.12,2*rh,"FFF2F6",adj=0.12)
    line(s,x+0.12,r0-0.03,x+aw-0.12,r0-0.03,BD,0.75)
    for j,(lb,v) in enumerate(zip(labs,vals)):
        yy=r0+j*rh; ai=j>=2
        T(s,x+0.14,yy,0.82,rh,[(lb,FB,P1 if ai else BK)],8,anchor=MSO_ANCHOR.MIDDLE)
        T(s,x+0.95,yy,aw-1.0,rh,[(v,FR,BK if ai else GRAY)],8.5,anchor=MSO_ANCHOR.MIDDLE)
    line(s,x+aw/2,ay+ah+0.18,x+aw/2,ay+ah+0.02,P1,1.5,arrow=True)
# 공통 1st Party Data
dy=ay+ah+0.18
R(s,LX,dy,LW,0.56,DK,adj=0.15)
T(s,LX+0.22,dy,3.6,0.56,[[("공통 1st Party Data",FB,"FFFFFF")],[("구매 고객 · 회원 · 사이트 방문자 · 고객 매칭 리스트",FR,"B9B1B6")]],10,anchor=MSO_ANCHOR.MIDDLE,ls=1.1)
pl=R(s,LX+LW-3.3,dy+0.13,3.1,0.3,P1,adj=0.5,text="오디언스 신호 · 검색 테마 = AI 탐색 방향 제공",size=8.5)
T(s,LX,dy+0.6,LW,0.2,[("* 오디언스 신호 · 검색 테마는 타겟 제한이 아닌, AI가 구매 가능 고객을 먼저 탐색하도록 돕는 힌트",FR,GRAY)],8)
# SKU
sec(s,LX,5.86,LW,"02","SKU별 투자 우선순위 · GMC 맞춤 라벨")
T(s,LX+3.6,5.86,LW-3.6,0.26,[("전환 확보 후 예산 분리 필요 상품군만 캠페인 독립",FR,GRAY)],8.5,PP_ALIGN.RIGHT)
sk=[("HERO","매출 극대화 · 주력 상품",P1,"FFFFFF","FFE3EE"),
    ("GROWTH","성장 검증 · 육성 상품",P3,P1,P1),
    ("PROMOTION","객단가 확대 · 기획세트",GB,BK,GRAY)]
sy=6.24; sw=(LW-2*g)/3
for k,(t,d,f,c1,c2) in enumerate(sk):
    x=LX+k*(sw+g)
    R(s,x,sy,sw,0.44,f,adj=0.15)
    T(s,x+0.15,sy,1.1,0.44,[(t,FB,c1)],11,anchor=MSO_ANCHOR.MIDDLE)
    T(s,x+1.15,sy,sw-1.2,0.44,[(d,FR,c2)],8.5,anchor=MSO_ANCHOR.MIDDLE)
# 우측 SA × PMax
RX=LX+LW+0.4; RW=12.83-RX
sec(s,RX,1.68,RW,"03","SA × PMax 검색 수요 중복 관리")
cw=(RW-0.15)/2; cy=2.08; ch=2.2
cards=[("검색광고 SA",DK,"검증된 검색 수요","브랜드 · 제품명 · 핵심 키워드","정확일치 · 입찰 · 예산"),
       ("Performance Max",P1,"추가 판매 기회","쇼핑 · 구글 전 지면","브랜드 제외 · 검색어 점검")]
for k,(n,hc,role,d,ctl) in enumerate(cards):
    x=RX+k*(cw+0.15)
    R(s,x,cy,cw,ch,"FFFFFF",line=BD if k==0 else P1,adj=0.06)
    R(s,x+0.08,cy+0.08,cw-0.16,0.4,hc,adj=0.15,text=n,size=11)
    T(s,x+0.15,cy+0.62,cw-0.3,0.28,[(role,FB,P1 if k else BK)],11)
    T(s,x+0.15,cy+0.92,cw-0.3,0.3,[(d,FR,GRAY)],9)
    line(s,x+0.15,cy+1.38,x+cw-0.15,cy+1.38,BD,0.75)
    T(s,x+0.15,cy+1.46,cw-0.3,0.18,[("운영 관리",FB,GRAY)],7.5)
    T(s,x+0.15,cy+1.66,cw-0.3,0.3,[(ctl,FB,BK)],9.5)
ky=cy+ch+0.15
R(s,RX,ky,RW,1.4,P3,line="F4D3E0",adj=0.08)
T(s,RX+0.2,ky+0.14,RW-0.4,0.3,[("카니발라이제이션 최소화",FB,P1)],12.5)
T(s,RX+0.2,ky+0.5,RW-0.4,0.85,[[("· PMax ",FR,BK),("브랜드 텍스트 검색 노출 제한",FB,BK)],[("· 브랜드 상품 ",FR,BK),("쇼핑 노출은 유지",FB,P1)],[("· 동일 검색어는 노출 자격 충족 SA 정확일치 우선",FR,GRAY)]],9.5,ls=1.3)
jy=ky+1.55
R(s,RX,jy,RW,0.7,DK,adj=0.15)
T(s,RX,jy+0.08,RW,0.2,[("성과 판단",FB,"B9B1B6")],8,PP_ALIGN.CENTER)
T(s,RX,jy+0.29,RW,0.3,[("SA · PMax 통합 광고비 대비 ",FB,"FFFFFF"),("공식몰 실매출",FB,P1),(" · 신규 고객",FB,"FFFFFF")],10.5,PP_ALIGN.CENTER)
T(s,0.5,6.76,12.33,0.2,[("* 제품군 · 오디언스 · 검색 테마 · SKU 분류는 운영 예시이며, 한스킨 판매 데이터 기반으로 확정",FR,LG)],8)
finish(s)
prs.save('구글_DG_PMax_운영전략.pptx')
