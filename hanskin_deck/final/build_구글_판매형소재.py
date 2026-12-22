exec(open('../cx/mk.py').read().split("# ───── Slide 1")[0])
from pptx.enum.shapes import MSO_SHAPE
import copy
SRC='../fin/out.pptx'
prs=Presentation(SRC)
keep=17
sl=prs.slides._sldIdLst
for i,sid in reversed(list(enumerate(list(sl)))):
    if i!=keep:
        prs.part.drop_rel(sid.get(qn('r:id'))); sl.remove(sid)
s=prs.slides[0]
E=914400
def set_text(sh,segs):
    p=sh.text_frame.paragraphs[0]; r0=p.runs[0]
    proto=copy.deepcopy(r0._r)
    for r in list(p.runs): p._p.remove(r._r)
    for t,col in segs:
        nr=copy.deepcopy(proto); p._p.append(nr)
        from pptx.text.text import _Run
        rr=_Run(nr,p); rr.text=t
        if col: rr.font.color.rgb=RGBColor.from_string(col)
    for extra in sh.text_frame.paragraphs[1:]: extra._p.getparent().remove(extra._p)
byid={}
for sh in s.shapes: byid.setdefault(sh.shape_id,[]).append(sh)
# 오른쪽 · 하단 기존 요소 삭제
for sid in list(range(52,93)):
    for sh in byid.get(sid,[]): sh._element.getparent().remove(sh._element)
for sh in list(s.shapes):
    if sh.has_text_frame and (sh.text_frame.text.strip()=="61" or sh.text_frame.text.startswith("* 소재 시안")):
        sh._element.getparent().remove(sh._element)
# 헤더
set_text(byid[2][0],[("PERFORMANCE MEDIA · 05 구글 · 판매형 소재",None)])
t=byid[4][0]; tr=t.text_frame.paragraphs[0].runs
pink=[r for r in tr if r.font.color and r.font.color.type is not None and str(r.font.color.rgb)=="EE3D7A"]
blk=[r for r in tr if r not in pink]
p=t.text_frame.paragraphs[0]
pb=copy.deepcopy(blk[0]._r); pp=copy.deepcopy(pink[0]._r)
for r in list(p.runs): p._p.remove(r._r)
from pptx.text.text import _Run
for txt,proto in [("검증된 콘텐츠 소구점을 활용한 ",pb),("Google 판매형 소재",pp),(" 확장",pb)]:
    nr=copy.deepcopy(proto); p._p.append(nr); _Run(nr,p).text=txt
set_text(byid[5][0],[("콘텐츠와 상품 피드를 연계해 신규 구매 수요를 발굴하고, 상품군별 판매 확대로 연결",None)])
# 칩 하위 문구
for sid,txt in [(20,"공감 · 신뢰"),(35,"성분 · 제형"),(50,"가격 · 구성")]: set_text(byid[sid][0],[(txt,None)])
# 좌측 소제목
T(s,0.56,1.66,6.4,0.3,[("Demand Gen 상품 피드 연동 예시",FB,BK)],12)
T(s,0.56,6.37,6.4,0.18,[("* 제안용 노출 예시로 실제 광고 형식은 지면 및 설정에 따라 상이",FR,LG)],7)
# 우측 표
X=7.16; W=5.69
T(s,X,1.66,W,0.3,[("캠페인별 운영 전략",FB,BK)],12)
cw=[1.25,(W-1.25)/2,(W-1.25)/2]
rows=[("운영 목적","신규 구매 수요 발굴","상품군별 판매 확대"),
      ("활용 방식","콘텐츠 + 상품 피드\n광고별 소구점 테스트","제품군별 에셋 그룹\n+ 상품 피드 연계"),
      ("성과 판단","광고 · 캠페인 단위\nCPA · ROAS","에셋 그룹 · 캠페인 단위\nCPA · ROAS"),
      ("확장 방향","우수 소구점 중심\n소재 변주 및 확장","효율 우수 캠페인\n예산 확대")]
rows.append(("공통 자산","인플루언서 콘텐츠 · 메타 우수 소재 · GMC 상품 피드",""))
hh=0.36; rh=0.83
n=len(rows)+1
tbl=s.shapes.add_table(n,3,I(X),I(2.05),I(W),I(hh+rh*len(rows))).table
tp=tbl._tbl.find(qn('a:tblPr'))
for a_ in ('firstRow','bandRow'): tp.set(a_,'0')
sid_=tp.find(qn('a:tableStyleId'))
if sid_ is not None: tp.remove(sid_)
for j,w in enumerate(cw): tbl.columns[j].width=I(w)
def cell(r,c,txt,font,size,col,fill=None,bottom="E4E0E3"):
    ce=tbl.cell(r,c); ce.text=""; ce.vertical_anchor=MSO_ANCHOR.MIDDLE
    ce.margin_left=I(0.14); ce.margin_right=I(0.06); ce.margin_top=ce.margin_bottom=0
    for k,ln in enumerate(txt.split('\n')):
        p=ce.text_frame.paragraphs[0] if k==0 else ce.text_frame.add_paragraph(); p.alignment=PP_ALIGN.LEFT
        rr=p.add_run(); rr.text=ln; rr.font.name=font; rr.font.size=Pt(size); rr.font.color.rgb=RGBColor.from_string(col)
        etree.SubElement(rr._r.get_or_add_rPr(),qn('a:ea')).set('typeface',font)
    tcPr=ce._tc.get_or_add_tcPr()
    for tag in ('a:lnL','a:lnR','a:lnT','a:lnB'):
        ln=etree.SubElement(tcPr,qn(tag))
        if tag=='a:lnB' and bottom:
            ln.set('w','6350'); sf=etree.SubElement(ln,qn('a:solidFill')); etree.SubElement(sf,qn('a:srgbClr')).set('val',bottom)
        else: ln.set('w','0'); etree.SubElement(ln,qn('a:noFill'))
    if fill: sf=etree.SubElement(tcPr,qn('a:solidFill')); etree.SubElement(sf,qn('a:srgbClr')).set('val',fill)
    else: etree.SubElement(tcPr,qn('a:noFill'))
for j,h in enumerate(["구분","Demand Gen","PMax"]): cell(0,j,h,FB,9.5,"FFFFFF",BK,None)
for i,(a_,b_,c_) in enumerate(rows,1):
    last=i==len(rows)
    f=P2 if last else None
    cell(i,0,a_,FB,10,P1,f,None if last else "E4E0E3")
    cell(i,1,b_,FB if last else FR,10,BK if last else BK,f,None if last else "E4E0E3")
    cell(i,2,c_,FR,10,BK,f,None if last else "E4E0E3")
tbl.cell(len(rows),1).merge(tbl.cell(len(rows),2))
tbl.rows[0].height=I(hh)
for i in range(1,n): tbl.rows[i].height=I(rh)
tbl.rows[n-1].height=I(0.55)
# 하단 소재 운영 흐름
R(s,0.5,6.58,12.33,0.44,GR,adj=0.2)
T(s,0.7,6.58,1.1,0.44,[("소재 운영",FB,P1)],11,anchor=MSO_ANCHOR.MIDDLE)
steps=["우수 콘텐츠 선별 · 사용권 확보","Google 규격 맞춤 편집","캠페인별 구매 성과 검증","우수 소재 · 캠페인 확대"]
x0=1.85; sw=(12.7-x0-3*0.1)/4
for k,st in enumerate(steps):
    last=k==3
    R(s,x0+k*(sw+0.1),6.64,sw,0.32,P1 if last else "FFFFFF",shape=MSO_SHAPE.CHEVRON if k else MSO_SHAPE.PENTAGON,adj=0.25,
      text=st,size=9.5,col="FFFFFF" if last else BK,font=FB)
for sh in s.shapes:
    if sh.shape_type==1 and sh.auto_shape_type in (MSO_SHAPE.CHEVRON,MSO_SHAPE.PENTAGON): sh.adjustments[0]=0.25
for e in s._element.iter(qn('a:effectRef')): e.set('idx','0')
for p_ in s._element.iter(qn('a:p')):
    for e in p_.findall(qn('a:endParaRPr')): p_.remove(e); p_.append(e)
prs.save('구글_판매형소재_확장.pptx')
