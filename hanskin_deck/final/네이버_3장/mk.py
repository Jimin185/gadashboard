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
    R(s,0.5,y,12.33,0.46,BK,adj=0.2)
    T(s,0.75,y,1.5,0.46,[(label,FB,P1)],10.5,anchor=MSO_ANCHOR.MIDDLE)
    T(s,2.05,y,10.6,0.46,[(msg,FB,"FFFFFF")],11.5,anchor=MSO_ANCHOR.MIDDLE)

# ═════ 1. Overview
s1=newslide("PERFORMANCE MEDIA · 06 네이버 검색 · OVERVIEW",
   [("상품광고 중심의 매출 확대",1),(" 및 ",0),("정교한 키워드 발굴",1),("을 통한 구매 수요 확보",0)],
   "상품 비교와 구매가 활발한 네이버, 상품광고로 매출 규모를 키우고 파워링크로 구매 가능성이 높은 검색 수요를 선별",65)
LX=0.5; LW=1.55; CW=(12.33-LW-0.2)/2; X1=LX+LW+0.1; X2=X1+CW+0.1
# 상단 역할 카드
for k,(x,fill,tag,name,prods,role) in enumerate([
    (X1,P1,"상품광고","쇼핑검색 · ADVoost",["쇼핑검색","ADVoost"],"주력 상품 매출 극대화 · 매출 견인 상품군 확대"),
    (X2,BK,"검색광고","파워링크",["파워링크"],"구매 가능성이 높은 세분화된 검색 수요 확보")]):
    R(s1,x,1.72,CW,1.25,fill,adj=0.08)
    T(s1,x+0.25,1.86,3,0.22,[(tag,FB,"FFD3E3" if k==0 else "F7A6C4")],9.5)
    T(s1,x+0.25,2.1,CW-0.5,0.36,[(name,FB,"FFFFFF")],17)
    T(s1,x+0.25,2.55,CW-0.5,0.3,[(role,FB,"FFFFFF")],11.5)
T(s1,LX,1.95,LW,0.6,[[("역할",FB,BK)],[("ROLE",FB,P1)]],11,ls=1.1)
# 비교표
rows=[("공략 수요","상품을 비교 · 탐색하는 구매 직전 수요","고민 · 성분 · 상황 등 의도가 구체적인 검색 수요"),
      ("운영 단위","상품 · 상품 그룹 (주력 / 비주력 이원화)","키워드 · 검색 의도 그룹"),
      ("핵심 관리 요소","노출 상품명 · 대표 이미지 · 가격 · 리뷰","의도별 키워드 · 광고 문구 · 랜딩페이지"),
      ("성과 판단","상품별 매출 · ROAS","키워드 그룹별 전환 · CPA"),
      ("확장 방식","ADVoost 판매 검증 상품 → 쇼핑검색 편입","전환 검색어 · 메타 소구점 기반 키워드 추가")]
def st1(i,j):
    if j==0: return (FB,10,P1,None,BD,PP_ALIGN.LEFT)
    return (FR,10.5,BK,None,BD,PP_ALIGN.LEFT)
table(s1,LX,3.12,[LW+0.1,CW+0.1,CW],[0.6]*len(rows),rows,st1)
# 통합 연결
T(s1,X1+CW-0.6,6.15-3.1+3.12-0.02,1.4,0.2,[("",FR,GRAY)],1)
strip(s1,"통합 운영","메타 검증 소구점 → 상품명 · 키워드 반영  ·  쇼핑검색 전환 검색어 → 파워링크 키워드 확장  ·  브랜드 관심 증가분은 상품광고로 수확",6.35)

# ═════ 2. 쇼핑검색 & ADVoost
s2=newslide("PERFORMANCE MEDIA · 06 네이버 검색 · 상품광고",
   [("쇼핑검색과 ADVoost의 ",0),("상품별 이원화 운영",1),("으로 주력 상품 매출 극대화 및 신규 매출원 발굴",0)],
   "주력 상품은 쇼핑검색에서 검색 의도별로 정교하게, 그 외 상품은 ADVoost에서 판매 잠재력을 검증한 뒤 주력으로 편입",66)
W=6.04; XL=0.5; XR=XL+W+0.25
for x,num,name,role in [(XL,"01","쇼핑검색","소비자의 구매 목적에 따른 검색 수요 세분화"),(XR,"02","ADVoost","쇼핑검색 미운영 상품의 판매 잠재력 발굴")]:
    R(s2,x,1.69,0.38,0.38,P1 if num=="01" else BK,shape=MSO_SHAPE.OVAL,text=num,size=8)
    T(s2,x+0.45,1.68,W-0.5,0.38,[(name,FB,BK),("   "+role,FB,P1 if num=="01" else GRAY)],13,anchor=MSO_ANCHOR.MIDDLE)
    line(s2,x,2.14,x+W,2.14,"C9C2C7",0.75)
# 좌: 그룹핑 구조
T(s2,XL,2.26,1.4,0.22,[("운영 대상",FB,GRAY)],9)
chip(s2,XL+1.0,2.24,1.25,"주력 상품 집중")
T(s2,XL+2.4,2.26,3.7,0.22,[("전체 상품군 = 카테고리별 · 전략 상품 = 검색 의도별 그룹핑",FR,BK)],9.5)
# 트리: 전략 상품 → 6그룹
R(s2,XL,2.62,1.3,2.95,BK,adj=0.06)
T(s2,XL,2.75,1.3,0.2,[("전략 상품 예시",FR,"F7A6C4")],8,PP_ALIGN.CENTER)
T(s2,XL,3.55,1.3,0.8,[[("PDRN",FB,"FFFFFF")],[("광채 세럼",FB,"FFFFFF")]],13,PP_ALIGN.CENTER,ls=1.1)
T(s2,XL+0.1,4.95,1.1,0.5,[[("검색 의도별",FR,"C9C2C7")],[("6개 그룹",FB,P1)]],9,PP_ALIGN.CENTER,ls=1.15)
grp=[("브랜드형","한스킨 세럼","브랜드명 선노출","방어"),
     ("성분형","PDRN 세럼","PDRN 함유 · 핑크 앰플","집중"),
     ("기능형","수분 · 광채 세럼","수분 광채 · 윤광","집중"),
     ("피부고민형","속건조 세럼","속건조 · 피부결 개선","확대"),
     ("사용상황형","화잘먹 세럼","메이크업 전 · 밀착","테스트"),
     ("혜택형","세럼 1+1","1+1 · 기획세트 · 공식몰 단독","행사 상향")]
data=[("검색 의도","매칭 목표 검색어","노출 상품명 · 확장소재","입찰")]+grp
def st2(i,j):
    if i==0: return (FB,8.5,"FFFFFF",BK,None,PP_ALIGN.LEFT)
    if j==0: return (FB,9.5,P1,None,BD,PP_ALIGN.LEFT)
    if j==1: return (FB,9.5,BK,P3,BD,PP_ALIGN.LEFT)
    return (FR,9,BK if j==2 else GRAY,None,BD,PP_ALIGN.LEFT)
tx=XL+1.42
table(s2,tx,2.62,[1.0,1.3,1.68,W-1.42-3.98],[0.31]+[0.44]*6,data,st2)
# 브래킷 연결선
for k in range(6):
    yy=2.62+0.31+0.44*k+0.22
    line(s2,XL+1.3,yy,tx,yy,"C9C2C7",0.75)
T(s2,XL,5.66,W,0.4,[[("* 쇼핑검색은 키워드 직접 등록 방식이 아니므로 검색어는 매칭 목표 검색어로 표기 (상품명 · 카테고리 · 속성 정보로 노출 유도)",FR,LG)],
                   [("* 그룹별 노출용 상품명 · 확장소재 · 입찰가 차등 운영, 입찰 강도는 운영 방향 예시",FR,LG)]],7.5,ls=1.2)
# 우: ADVoost
T(s2,XR,2.26,1.4,0.22,[("운영 대상",FB,GRAY)],9)
for k,t in enumerate(["비주력 상품","저노출 상품","신제품"]):
    chip(s2,XR+1.0+k*1.12,2.24,1.04,t,GR,BK)
pts=["쇼핑검색 집중 운영 상품과 분리 → 광고 상품 간 중복 · 주력 상품 광고비 편중 최소화",
     "AI 기반 자동 최적화로 판매 가능성이 있는 신규 매출 상품 발굴"]
for k,t in enumerate(pts):
    R(s2,XR+0.05,2.73+k*0.32,0.08,0.08,P1,shape=MSO_SHAPE.OVAL)
    T(s2,XR+0.22,2.65+k*0.32,W-0.25,0.25,[(t,FR,BK)],9.5)
# 순환 구조
cy=3.42; bw=1.78; gap=(W-3*bw)/2
loop=[("ADVoost 운영","비주력 · 신제품 판매 테스트",GR,BK),("판매 성과 검증","매출 · ROAS 기준 충족 상품 선별",P2,P1),("쇼핑검색 편입","검색 의도별 집중 운영 대상",P1,"FFFFFF")]
for k,(a,b,f,c) in enumerate(loop):
    x=XR+k*(bw+gap)
    R(s2,x,cy,bw,0.78,f,adj=0.12)
    T(s2,x+0.1,cy+0.12,bw-0.2,0.26,[(a,FB,c)],10.5,PP_ALIGN.CENTER)
    T(s2,x+0.1,cy+0.42,bw-0.2,0.26,[(b,FR,c if k==2 else GRAY)],8,PP_ALIGN.CENTER)
    if k<2: line(s2,x+bw+0.03,cy+0.39,x+bw+gap-0.03,cy+0.39,P1,1.5,arrow=True)
# 되돌림 화살표 (판매 둔화 시 ADVoost 복귀는 넣지 않음, 순환: 편입 후 신규 상품 다시 ADVoost)
line(s2,XR+bw/2,cy+0.78,XR+bw/2,cy+0.98,"C9C2C7",1)
line(s2,XR+bw/2,cy+0.98,XR+W-bw/2,cy+0.98,"C9C2C7",1)
line(s2,XR+W-bw/2,cy+0.98,XR+W-bw/2,cy+0.78,"C9C2C7",1)
T(s2,XR,cy+1.02,W,0.2,[("신규 · 비주력 상품은 계속 ADVoost로 투입 → 검증 상품만 쇼핑검색으로 순환",FR,GRAY)],8,PP_ALIGN.CENTER)
# 공개 사례
by=4.72
R(s2,XR,by,W,1.32,"FFFFFF",line=BD,adj=0.06)
chip(s2,XR+0.18,by+0.15,1.1,"공개 사례",BK,"FFFFFF",0.24,8)
T(s2,XR+1.38,by+0.15,W-1.5,0.24,[("네이버 담당자 세미나 · 가구 · 인테리어 업종",FB,BK)],9.5,anchor=MSO_ANCHOR.MIDDLE)
# 점 그리드: 10 pink + 80 gray
gx=XR+0.2; gy=by+0.55; d=0.085; g=0.035
for k in range(90):
    r_,c_=divmod(k,30)
    R(s2,gx+c_*(d+g),gy+r_*(d+g),d,d,P1 if k<10 else "D9D4D8",shape=MSO_SHAPE.OVAL)
T(s2,gx,by+0.97,1.9,0.2,[("주력 약 10개 → ",FB,P1),("쇼핑검색",FB,BK)],8.5)
T(s2,gx+1.95,by+0.97,2.4,0.2,[("그 외 약 80개 → ",FB,GRAY),("ADVoost",FB,BK)],8.5)
T(s2,XR+3.95,by+0.5,W-4.1,0.7,[[("주력과 그 외 상품을",FR,GRAY)],[("상품 단위로 분리 운영",FB,BK)]],9,ls=1.2)
T(s2,XR,by+1.36,W,0.2,[("출처: home.ampm.co.kr/ae-kijkangh/insight/61170 · 성과 수치는 공개 사례에 없어 미기재",FR,LG)],7)
strip(s2,"핵심","특정 주력 상품에 편중된 광고 운영을 넘어, 한스킨의 전체 매출을 견인하는 상품군 확대",6.38)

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
prs.save('한스킨_네이버운영전략_3장.pptx')
