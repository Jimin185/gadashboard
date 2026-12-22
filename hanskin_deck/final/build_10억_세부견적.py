exec(open('../cx/mk.py').read().split("# ───── Slide 1")[0])
from pptx.oxml.ns import qn
from lxml import etree
FEE=1.15
#  구분, 매체, 운영 내용, 백만원, CPM, CTR, CVR, 비고
ROWS=[("검색","네이버 검색","브랜드검색 · 쇼핑검색 · 파워링크",150,12000,.03,.05,""),
      ("검색","네이버 애드부스트","검증 SKU 쇼핑 노출 확장",60,4000,.008,.025,""),
      ("검색 · 쇼핑","구글 검색 · P-MAX","검색 · GMC 쇼핑 · P-MAX",90,8000,.02,.03,""),
      ("디스플레이","네이버 NOSP","런칭 · 시즌 핵심 2회 집중",100,4000,.004,None,"시즌 집중 · 구매 산정 제외"),
      ("디스플레이","네이버 GFA","NOSP 전후 모수 확보 · 리타겟팅",50,3000,.006,.018,""),
      ("소셜","메타 파트너십 광고","크리에이터 콘텐츠 기반 신규 고객 확보",280,6000,.013,.03,"2차 활용 라이선스 별도"),
      ("소셜","메타 어드밴티지+","카탈로그 · 행동 데이터 기반 전환",100,8000,.015,.04,""),
      ("동영상","유튜브","PPL 게재위치 · 인스트림",80,6000,.003,None,"구매 산정 제외"),
      ("동영상","구글 디맨드젠 · 쇼츠","메타 검증 소재 변주 테스트",50,4000,.008,.015,""),
      ("메시지 · DA","카카오","비즈보드 · 카탈로그 리타겟팅",40,3000,.006,.02,"비즈보드 행사일 위주")]
data=[];TI=TC=TB=0
for g,m,d,b,cpm,ctr,cvr,n in ROWS:
    med=b*1e6/FEE; imp=med/cpm*1000; clk=imp*ctr; buy=clk*cvr if cvr else 0
    TI+=imp;TC+=clk;TB+=buy; data.append((g,m,d,b,imp,clk,buy,n))
tot=sum(r[3] for r in ROWS); assert tot==1000
print(TI,TC,TB)
s=prs.slides.add_slide(prs.slide_layouts[6])
T(s,0.5,0.36,9,0.2,[("OPTION 2 · 세부 견적 ③",FB,P1)],8)
T(s,0.5,0.62,8,0.6,[("국내 퍼포먼스 ",FB,BK),("10억",FB,P1)],28)
T(s,0.5,1.2,12.33,0.3,[("미디어 믹스 · 예상 성과 (기준 시나리오) · 노출 1.5억 · 유입 168만 · 구매 5.1만 건",FR,GRAY)],11)
T(s,6.83,1.42,6.0,0.2,[("단위: 백만 원 · VAT 별도 · 대행 수수료 15% 포함",FR,GRAY)],8,PP_ALIGN.RIGHT)
hdr=["구분","매체","운영 내용","금액","비중","예상 노출","예상 유입","예상 구매","비고"]
cw=[1.2,1.75,3.0,0.85,0.7,1.05,1.0,0.95,1.83]
rh=0.36; n=len(data)+2
tbl=s.shapes.add_table(n,len(hdr),I(0.5),I(1.68),I(sum(cw)),I(rh*n)).table
tp=tbl._tbl.find(qn('a:tblPr'))
for a in ('firstRow','bandRow'): tp.set(a,'0')
sid=tp.find(qn('a:tableStyleId'))
if sid is not None: tp.remove(sid)
for j,w in enumerate(cw): tbl.columns[j].width=I(w)
def cell(r,c,txt,font=FR,size=9.5,col=BK,fill=None,align=PP_ALIGN.LEFT,bottom="E4E0E3"):
    ce=tbl.cell(r,c); ce.text=""; tf=ce.text_frame
    ce.margin_left=I(0.12 if c==0 else 0.06); ce.margin_right=I(0.12 if c in (3,4,5,6,7) else 0.06); ce.margin_top=ce.margin_bottom=0
    ce.vertical_anchor=MSO_ANCHOR.MIDDLE
    p=tf.paragraphs[0]; p.alignment=align; r_=p.add_run(); r_.text=txt
    r_.font.size=Pt(size); r_.font.name=font; r_.font.color.rgb=RGBColor.from_string(col)
    etree.SubElement(r_._r.get_or_add_rPr(),qn('a:ea')).set('typeface',font)
    if fill: ce.fill.solid(); ce.fill.fore_color.rgb=RGBColor.from_string(fill)
    else: ce.fill.background()
    tcPr=ce._tc.get_or_add_tcPr()
    for tag in ('a:lnL','a:lnR','a:lnT','a:lnB'):
        ln=etree.SubElement(tcPr,qn(tag))
        if tag=='a:lnB' and bottom:
            ln.set('w','6350'); sf=etree.SubElement(ln,qn('a:solidFill')); etree.SubElement(sf,qn('a:srgbClr')).set('val',bottom)
        else:
            ln.set('w','0'); etree.SubElement(ln,qn('a:noFill'))
    # schema order: lnL lnR lnT lnB ... solidFill must come after borders
    fl=tcPr.find(qn("a:solidFill")); fl=fl if fl is not None else tcPr.find(qn("a:noFill"))
    if fl is not None: tcPr.remove(fl); tcPr.append(fl)
RA=PP_ALIGN.RIGHT
for j,h in enumerate(hdr):
    cell(0,j,h,FB,9,"FFFFFF",BK,RA if j in (3,4,5,6,7) else PP_ALIGN.LEFT,None)
fm=lambda v: f"{v/1e4:,.0f}만"
for i,(g,m,d,b,imp,clk,buy,nt) in enumerate(data,1):
    prev=data[i-2][0] if i>1 else None
    cell(i,0,g if g!=prev else "",FB,9.5,P1)
    cell(i,1,m,FR,9.5,BK); cell(i,2,d,FR,9,GRAY)
    cell(i,3,f"{b:,}",FB,11,BK,align=RA); cell(i,4,f"{b/10:.0f}%",FR,9,GRAY,align=RA)
    cell(i,5,fm(imp),FR,9.5,BK,align=RA); cell(i,6,f"{clk/1e4:.1f}만",FR,9.5,BK,align=RA)
    cell(i,7,f"{buy:,.0f}" if buy else "-",FB if buy else FR,9.5,BK if buy else LG,align=RA)
    cell(i,8,nt,FR,8,GRAY)
t=n-1
vals=["합계","","",f"{tot:,}","100%",f"{TI/1e8:.2f}억",f"{TC/1e4:,.0f}만",f"{TB:,.0f}",""]
for j,v in enumerate(vals):
    cell(t,j,v,FB,11 if j==3 else 9.5,P1,P2,RA if j in (3,4,5,6,7) else PP_ALIGN.LEFT,None)
for r in range(n): tbl.rows[r].height=I(rh)
T(s,0.5,6.2,12.33,0.5,[[("* 금액 = 청구액 기준. 예상 성과는 매체비 (청구액 ÷ 1.15) 에 매체별 CPM · CTR · CVR 벤치마크 가정을 적용한 기준 시나리오이며, 인지 매체 (NOSP · 유튜브) 는 구매 산정에서 제외",FR,LG)],
                         [("* 매출 환산 시 객단가 3.8만 원 기준 약 19.5억 원 · 판매 목적 매체비 기준 ROAS 약 274%  /  세부 가정은 한스킨_2027_10억_미디어믹스.xlsx 참조",FR,LG)]],7.5,ls=1.25)
T(s,0.5,7.08,6,0.2,[("HANSKIN · PERFORMANCE MEDIA PROPOSAL 2027",FR,LG)],7)
for e in s._element.iter(qn('a:effectRef')): e.set('idx','0')
prs.save("국내퍼포먼스_10억_세부견적.pptx")
