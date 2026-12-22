exec(open('../cx/mk.py').read().split("# ───── Slide 1")[0])
import copy
from pptx.enum.shapes import MSO_SHAPE, MSO_CONNECTOR
from pptx.text.text import _Run
BK2="28232A"; SUBC="6B6B6B"; BD="E4E0E3"
prs=Presentation('../fin/out.pptx')
sl=prs.slides._sldIdLst; KEEP=24
for i,sid in reversed(list(enumerate(list(sl)))):
    if i!=KEEP: prs.part.drop_rel(sid.get(qn('r:id'))); sl.remove(sid)
src=prs.slides[0]
def byname(s,n): return [sh for sh in s.shapes if sh.name==n][0]
def setruns(sh,segs):
    p=sh.text_frame.paragraphs[0]; proto=copy.deepcopy(p.runs[0]._r)
    for r in list(p.runs): p._p.remove(r._r)
    for t,c in segs:
        nr=copy.deepcopy(proto); p._p.append(nr); rr=_Run(nr,p); rr.text=t
        if c: rr.font.color.rgb=RGBColor.from_string(c)
HDR=['Title','Subtitle','TextBox 41','TextBox 43','Rounded Rectangle 126','TextBox 5']
def newslide(eb,title,sub,page):
    s=prs.slides.add_slide(src.slide_layout)
    for n in HDR:
        el=copy.deepcopy(byname(src,n)._element); s.shapes._spTree.append(el)
    setruns(byname(s,'TextBox 41'),[(eb,None)])
    setruns(byname(s,'Title'),[(t,P1 if pk else BK2) for t,pk in title])
    setruns(byname(s,'Subtitle'),[(sub,SUBC)])
    setruns(byname(s,'TextBox 5'),[(str(page),None)])
    return s
def line(s,x1,y1,x2,y2,col="C9C2C7",w=1.0,arrow=False):
    c=s.shapes.add_connector(MSO_CONNECTOR.STRAIGHT,I(x1),I(y1),I(x2),I(y2));c.line.color.rgb=RGBColor.from_string(col);c.line.width=Pt(w)
    if arrow:
        ln=c.line._get_or_add_ln(); te=etree.SubElement(ln,qn('a:tailEnd')); te.set('type','triangle'); te.set('w','med'); te.set('len','med')
    return c
def table(s,x,y,cw,rh,data,styler):
    n=len(data); m=len(cw)
    tb=s.shapes.add_table(n,m,I(x),I(y),I(sum(cw)),I(sum(rh))).table
    tp=tb._tbl.find(qn('a:tblPr'))
    for a in ('firstRow','bandRow'): tp.set(a,'0')
    sd=tp.find(qn('a:tableStyleId'))
    if sd is not None: tp.remove(sd)
    for j,w in enumerate(cw): tb.columns[j].width=I(w)
    for i,h in enumerate(rh): tb.rows[i].height=I(h)
    for i,row in enumerate(data):
        for j,txt in enumerate(row):
            font,size,col,fill,bottom,align=styler(i,j)
            ce=tb.cell(i,j); ce.text=""; ce.vertical_anchor=MSO_ANCHOR.MIDDLE
            ce.margin_left=I(0.12); ce.margin_right=I(0.08); ce.margin_top=ce.margin_bottom=0
            for k,ln in enumerate(str(txt).split('\n')):
                p=ce.text_frame.paragraphs[0] if k==0 else ce.text_frame.add_paragraph(); p.alignment=align
                segs=ln if isinstance(ln,list) else [(ln,font,col)]
                rr=p.add_run(); rr.text=ln; rr.font.name=font; rr.font.size=Pt(size if k==0 else size-1); rr.font.color.rgb=RGBColor.from_string(col if k==0 else (col if col!=BK else GRAY))
                etree.SubElement(rr._r.get_or_add_rPr(),qn('a:ea')).set('typeface',font)
            tcPr=ce._tc.get_or_add_tcPr()
            for tag in ('a:lnL','a:lnR','a:lnT','a:lnB'):
                l=etree.SubElement(tcPr,qn(tag))
                if tag=='a:lnB' and bottom:
                    l.set('w','6350'); sf=etree.SubElement(l,qn('a:solidFill')); etree.SubElement(sf,qn('a:srgbClr')).set('val',bottom)
                else: l.set('w','0'); etree.SubElement(l,qn('a:noFill'))
            if fill: sf=etree.SubElement(tcPr,qn('a:solidFill')); etree.SubElement(sf,qn('a:srgbClr')).set('val',fill)
            else: etree.SubElement(tcPr,qn('a:noFill'))
    return tb
def chip(s,x,y,w,txt,fill=P2,col=P1,h=0.26,size=8.5):
    return R(s,x,y,w,h,fill,adj=0.5,text=txt,size=size,col=col)
def strip(s,label,msg,y=6.42):
    R(s,0.5,y,12.33,0.42,BK,adj=0.2)
    T(s,0.75,y,1.5,0.42,[(label,FB,P1)],10.5,anchor=MSO_ANCHOR.MIDDLE)
    T(s,2.05,y,10.6,0.42,[(msg,FB,"FFFFFF")],11.5,anchor=MSO_ANCHOR.MIDDLE)

# ═════ 1. Overview
def grad(sh,c1,c2,ang=90):
    sh.fill.gradient(); sh.fill.gradient_angle=ang; st=sh.fill.gradient_stops
    st[0].color.rgb=RGBColor.from_string(c1); st[0].position=0; st[1].color.rgb=RGBColor.from_string(c2); st[1].position=1.0
s1=newslide("PERFORMANCE MEDIA · 06 네이버 검색 · OVERVIEW",
   [("상품광고 중심의 매출 확대",1),("와 ",0),("정교한 키워드 발굴",1),("을 통한 구매 수요 확보",0)],
   "기존 상품 DB를 활용한 쇼핑검색 · ADVoost로 자사몰 매출을 확대하고, 키워드별 구매 수요까지 확보",65)
# 좌측 포트폴리오
LX=0.5; LW=3.85
T(s1,LX,1.78,LW,0.32,[("쇼핑검색 중심의 광고 포트폴리오",FB,BK)],14)
T(s1,LX,2.14,LW,0.22,[("네이버 판매자들이 가장 많이 활용하는 기본 조합",FR,GRAY)],9.5)
line(s1,LX,2.48,LX+LW,2.48,P1,1.25)
T(s1,LX,2.66,LW,0.24,[("쇼핑검색 단독 대비 거래액",FB,BK)],10.5)
for k,(lab,v,col,ratio) in enumerate([("쇼핑검색 + ADVoost","+33.9%",P1,1.0),("쇼핑검색 + 파워링크","+29.5%","B9B1B6",29.5/33.9)]):
    y=3.02+k*0.72
    T(s1,LX,y,2.6,0.22,[(lab,FB,P1 if k==0 else BK)],10)
    bw=2.75
    R(s1,LX,y+0.3,bw,0.13,"F3E6EC",adj=0.5)
    R(s1,LX,y+0.3,bw*ratio,0.13,col,adj=0.5)
    T(s1,LX+bw+0.1,y+0.15,LW-bw-0.1,0.38,[(v,FB,P1 if k==0 else BK)],17,PP_ALIGN.RIGHT,MSO_ANCHOR.MIDDLE)
line(s1,LX,4.6,LX+LW,4.6,"E4E0E3",0.75)
T(s1,LX,4.75,LW,0.62,[[("쇼핑검색을 기반으로",FB,BK)],[("광고 상품별 성장 기회를 확보",FB,P1)]],14,ls=1.15)
T(s1,LX,5.5,LW,0.42,[[("패션 · 식품 중심 스마트스토어 분석 결과",FR,GRAY)],[("뷰티 업종만의 비교 수치가 아님",FR,GRAY)]],8.5,ls=1.2)
# 우측 파워링크 (뒤)
RX=9.0; RW=3.83; ry=2.05; rh=3.95
b=R(s1,RX,ry,RW,rh,"FFF6F9",line="F4D3E0",adj=0.05)
T(s1,RX+0.85,ry+0.3,RW-1.0,0.22,[("키워드 기반 수동형",FB,P1)],9,PP_ALIGN.CENTER)
T(s1,RX+0.85,ry+0.55,RW-1.0,0.4,[("파워링크",FB,BK)],19,PP_ALIGN.CENTER)
line(s1,RX+1.2,ry+1.15,RX+RW-0.35,ry+1.15,"F0C9D8",0.75)
T(s1,RX+0.85,ry+1.38,RW-1.0,0.3,[("정교한 키워드 발굴",FB,BK)],13,PP_ALIGN.CENTER)
T(s1,RX+0.85,ry+1.78,RW-1.0,0.45,[[("성분 · 고민 · 사용 목적별",FR,GRAY)],[("구체적인 검색 수요 확보",FR,GRAY)]],9.5,PP_ALIGN.CENTER,ls=1.2)
line(s1,RX+1.2,ry+2.45,RX+RW-0.35,ry+2.45,"F0C9D8",0.75)
T(s1,RX+0.85,ry+2.68,RW-1.0,0.25,[("상품광고가 확보하지 못한",FB,BK)],9.5,PP_ALIGN.CENTER)
T(s1,RX+0.85,ry+2.98,RW-1.0,0.32,[("추가 구매 수요 확보",FB,P1)],13,PP_ALIGN.CENTER)
# 중앙 상품광고 (앞)
CX=4.75; CW=4.95; cy=1.78; chh=4.6
bk=R(s1,CX+0.1,cy+0.1,CW,chh,"F6C4D7",adj=0.04)
c=R(s1,CX,cy,CW,chh,P1,adj=0.04); grad(c,"E0306D","F0679A",90)
T(s1,CX,cy+0.28,CW,0.22,[("상품 DB 활용형",FB,"FFE1EC")],9.5,PP_ALIGN.CENTER)
T(s1,CX,cy+0.52,CW,0.5,[("상품광고",FB,"FFFFFF")],26,PP_ALIGN.CENTER)
T(s1,CX,cy+1.1,CW,0.28,[("한스킨의 매출 성장 중심축",FB,"FFFFFF")],12,PP_ALIGN.CENTER)
for k,(a_,b_) in enumerate([("쇼핑검색","주력 상품 매출 극대화"),("ADVoost 쇼핑","새로운 매출 상품 발굴")]):
    y=cy+1.6+k*1.08
    R(s1,CX+0.3,y,CW-0.6,0.92,"FFFFFF",adj=0.08)
    T(s1,CX+0.55,y+0.14,CW-1.1,0.24,[(a_,FB,P1)],10.5)
    T(s1,CX+0.55,y+0.43,CW-1.1,0.36,[(b_,FB,BK)],15)
line(s1,CX+0.3,cy+3.9,CX+CW-0.3,cy+3.9,"F59ABB",0.75)
T(s1,CX,cy+4.0,CW,0.42,[("상품별 역할 분리로 중복 운영 최소화",FB,"FFFFFF")],11.5,PP_ALIGN.CENTER,MSO_ANCHOR.MIDDLE)
T(s1,LX,6.62,12.33,0.2,[("출처: 네이버 광고로 인한 스마트스토어 판매 성과 분석 (2025), p.15 · 쇼핑검색 단독 집행 대비 거래액 비교",FR,LG)],7.5)

# ═════ 2. 쇼핑검색 & ADVoost
s2=newslide("PERFORMANCE MEDIA · 06 네이버 검색 · 상품광고",
   [("쇼핑검색과 ADVoost의 ",0),("상품별 이원화",1),("로 주력 상품 매출 극대화 및 신규 매출원 발굴",0)],
   "주력 상품은 쇼핑검색에서 검색 의도별로 집중 운영하고, 그 외 상품은 ADVoost에서 판매 가능성을 검증해 주력으로 편입",66)
W=6.04; XL=0.5; XR=XL+W+0.25
for x,fill,name,role in [(XL,P1,"쇼핑검색","주력 상품 매출 극대화"),(XR,BK,"ADVoost","새로운 매출 상품 발굴")]:
    R(s2,x,1.7,W,0.62,fill,adj=0.12)
    T(s2,x+0.25,1.7,W-0.5,0.62,[(name,FB,"FFFFFF"),("    "+role,FB,"FFFFFF")],15,anchor=MSO_ANCHOR.MIDDLE)
# 좌: 하나의 제품, 다양한 검색 수요
T(s2,XL,2.48,W,0.28,[("하나의 제품, ",FB,BK),("다양한 검색 수요",FB,P1)],12.5)
s2.shapes.add_picture('img/pdrn.png',I(XL+0.05),I(2.95),I(1.95),I(1.95))
T(s2,XL,4.92,2.05,0.2,[("PDRN 광채 세럼 (전략 상품 예시)",FR,GRAY)],7.5,PP_ALIGN.CENTER)
grp=[("브랜드형","한스킨 세럼"),("성분형","PDRN 세럼"),("기능형","수분 · 광채 세럼"),
     ("피부고민형","속건조 세럼"),("사용상황형","화잘먹 세럼"),("혜택형","세럼 1+1")]
gx=XL+2.55; gy=2.9; gh=0.36; gg=0.07
hubx=XL+2.05; huby=3.92
for k,(a_,b_) in enumerate(grp):
    y=gy+k*(gh+gg)
    line(s2,hubx,huby,gx,y+gh/2,"E9B5C9",1)
    R(s2,gx,y,W-2.55,gh,P3 if k%2==0 else "FFFFFF",line="F4D3E0",adj=0.3)
    T(s2,gx+0.18,y,1.1,gh,[(a_,FB,P1)],9.5,anchor=MSO_ANCHOR.MIDDLE)
    T(s2,gx+1.3,y,W-2.55-1.4,gh,[(b_,FB,BK)],11,anchor=MSO_ANCHOR.MIDDLE)
R(s2,hubx-0.06,huby-0.06,0.12,0.12,P1,shape=MSO_SHAPE.OVAL)
T(s2,gx,5.5-0.0,W-2.55,0.2,[("의도 그룹별 노출 상품명 · 확장소재 · 입찰가 차등 운영",FB,GRAY)],8.5)
# 우: 판매 검증 프로세스
T(s2,XR,2.48,W,0.28,[("비주력 · 저노출 · 신제품",FB,BK),("  판매 가능성 검증",FB,GRAY)],12.5)
steps=[("AI 기반 상품별 판매 테스트","FFFFFF",BK,"D9D4D8"),("고효율 상품 발굴",P2,P1,None),("쇼핑검색 집중 운영군 편입","FFFFFF",P1,P1)]
bx=XR+0.6; bw=W-1.2; bh=0.56
for k,(t,f,c,l) in enumerate(steps):
    y=2.95+k*0.9
    R(s2,bx,y,bw,bh,f,line=l,adj=0.2)
    T(s2,bx,y,bw,bh,[(t,FB,c)],12,PP_ALIGN.CENTER,MSO_ANCHOR.MIDDLE)
    if k<2: line(s2,bx+bw/2,y+bh+0.04,bx+bw/2,y+0.86,P1,1.5,arrow=True)
# 순환 화살표 (편입 → 다시 신규 상품 테스트)
lx=bx-0.3
line(s2,bx,2.95+1.8+bh/2,lx,2.95+1.8+bh/2,"C9C2C7",1)
line(s2,lx,2.95+1.8+bh/2,lx,2.95+bh/2,"C9C2C7",1)
line(s2,lx,2.95+bh/2,bx-0.02,2.95+bh/2,"C9C2C7",1,arrow=True)
T(s2,bx+bw+0.08,3.1,0.55,1.2,[[("광고비",FR,GRAY)],[("편중 ·",FR,GRAY)],[("중복",FR,GRAY)],[("최소화",FB,P1)]],8,ls=1.15)
T(s2,XR,5.5,W,0.2,[("검증된 상품은 쇼핑검색으로, 신규 · 비주력 상품은 다시 ADVoost 테스트로 순환",FB,GRAY)],8.5,PP_ALIGN.CENTER)
# 하단 사례
cy=5.82
R(s2,XL,cy,12.33,0.5,GR,adj=0.15)
chip(s2,XL+0.15,cy+0.13,0.95,"참고 사례",BK,"FFFFFF",0.24,8)
T(s2,XL+1.2,cy,3.6,0.5,[("분리 운영 · 네이버 담당자 세미나",FB,BK),("  가구 · 인테리어 업종",FR,GRAY)],9.5,anchor=MSO_ANCHOR.MIDDLE)
bx0=XL+4.75
R(s2,bx0,cy+0.07,3.0,0.36,P2,adj=0.2)
T(s2,bx0+0.15,cy+0.07,2.8,0.36,[("10개",FB,P1),("   주력 상품 → 쇼핑검색",FB,BK)],11,anchor=MSO_ANCHOR.MIDDLE)
R(s2,bx0+3.1,cy+0.07,12.83-0.12-bx0-3.1,0.36,"FFFFFF",line="D9D4D8",adj=0.2)
T(s2,bx0+3.25,cy+0.07,4,0.36,[("80개",FB,BK),("   그 외 상품 → ADVoost",FB,GRAY)],11,anchor=MSO_ANCHOR.MIDDLE)
T(s2,XL,6.36,12.33,0.2,[("* 쇼핑검색은 키워드 등록 방식이 아니므로 검색어는 매칭 목표 검색어 · 사례 출처: home.ampm.co.kr/ae-kijkangh/insight/61170 (성과 수치 미기재)",FR,LG)],7)
strip(s2,"핵심","특정 주력 상품에 편중된 광고 운영을 넘어, 한스킨의 전체 매출을 견인하는 상품군 확대",6.58)
# ═════ 3. 파워링크 (기존 장표 유지 + 반영)
s3=prs.slides[0]
setruns(byname(s3,'Subtitle'),[("메타 검증 소구점과 쇼핑검색 전환 검색어로 키워드를 상시 발굴하고, 검색 의도 6단계별 매체 · 입찰 · 랜딩 분리",SUBC)])
setruns(byname(s3,'Title'),[("검색 의도별 키워드 세분화",P1),("와 상시 발굴로 구매 가능성 높은 수요 확보",BK2)])
setruns(byname(s3,'TextBox 5'),[("67",None)])
ren={'Chevron 03':"03  성분",'Chevron 05':"05  사용 상황",'Chevron 06':"06  트렌드 신규"}
for n,t in ren.items(): setruns(byname(s3,n),[(t,None)])
tb=[sh for sh in s3.shapes if sh.has_table][0].table
def setcell(r,c,txt):
    ce=tb.cell(r,c); ps=ce.text_frame.paragraphs; r0=copy.deepcopy(ps[0].runs[0]._r)
    for p in ps[1:]: p._p.getparent().remove(p._p)
    p=ps[0]
    for r_ in list(p.runs): p._p.remove(r_._r)
    for k,ln in enumerate(txt.split('\n')):
        if k: 
            np_=copy.deepcopy(p._p); 
            for r_ in np_.findall(qn('a:r')): np_.remove(r_)
            p._p.getparent().append(np_); pp=ce.text_frame.paragraphs[-1]
        else: pp=p
        nr=copy.deepcopy(r0); pp._p.insert(len(pp._p.findall(qn('a:pPr'))),nr); _Run(nr,pp).text=ln
setcell(0,2,"PDRN 세럼 ·\n수분 광채 세럼"); setcell(3,2,"→ 성분 · 제형 상세")
setcell(0,4,"화잘먹 세럼 ·\n출근 메이크업 · 선물 세트")
setcell(0,5,"트렌드 신규어 ·\n검색어 보고서 발굴어")
# 하단 키워드 발굴 루프 (각주 위치 이동)
fn=byname(s3,'Footnote'); fn.top=I(6.6)
for p in fn.text_frame.paragraphs:
    for r_ in p.runs: r_.font.size=Pt(7)
y=5.84
R(s3,0.92,y,1.18,0.66,P1,adj=0.12,text="키워드\n발굴",size=10)
src3=[("메타 검증 구매 소구점","소구점별 CTR · CVR 상위 문구 → 키워드 · 광고 문구"),
      ("쇼핑검색 실제 전환 검색어","구매가 일어난 검색어 → 파워링크 그룹 추가"),
      ("뷰티 트렌드 · 신규 검색 수요","트렌드 성분 · 신규 검색어 모니터링 → 선제 확보")]
cw3=(9.64-2*0.12)/3
for k,(a,b) in enumerate(src3):
    x=2.21+k*(cw3+0.12)
    R(s3,x,y,cw3,0.66,P3 if k<2 else GR,adj=0.1)
    T(s3,x+0.15,y+0.1,cw3-0.3,0.24,[(a,FB,P1 if k<2 else BK)],10)
    T(s3,x+0.15,y+0.37,cw3-0.3,0.24,[(b,FR,GRAY)],8.5)
T(s3,11.9,y+0.18,1.0,0.36,[[("↑ 6단계",FB,P1)],[("POOL 반영",FR,GRAY)]],8,ls=1.1)
# 순서: 1,2 앞으로
ids=list(sl); first=ids[0]; sl.remove(first); sl.append(first)
for sl_ in prs.slides:
    for e in sl_._element.iter(qn('a:effectRef')): e.set('idx','0')
    for p_ in sl_._element.iter(qn('a:p')):
        for e in p_.findall(qn('a:endParaRPr')): p_.remove(e); p_.append(e)
prs.save('한스킨_네이버운영전략_3장.pptx')
