exec(open('../cx/mk.py').read().split("# ───── Slide 1")[0])
from pptx.enum.shapes import MSO_SHAPE, MSO_CONNECTOR
BK2="28232A"; SUBC="6B6B6B"; BD="E4E0E3"
def line(s,x1,y1,x2,y2,col="C9C2C7",w=1.0,arrow=False):
    c=s.shapes.add_connector(MSO_CONNECTOR.STRAIGHT,I(x1),I(y1),I(x2),I(y2));c.line.color.rgb=RGBColor.from_string(col);c.line.width=Pt(w)
    if arrow:
        ln=c.line._get_or_add_ln(); te=etree.SubElement(ln,qn('a:tailEnd')); te.set('type','triangle')
    return c
s=prs.slides.add_slide(prs.slide_layouts[6])
T(s,0.5,0.41,9,0.18,[("PERFORMANCE MEDIA · 03 메타 · 신규 수요 발굴",FB,P1)],9)
T(s,0.5,0.62,12.33,0.52,[("제품 중심의 기존 구매 수요를 넘어, ",FB,BK2),("피부 고민 · 사용 상황 기반 신규 구매 수요",FB,P1),(" 발굴",FB,BK2)],24,anchor=MSO_ANCHOR.MIDDLE)
T(s,0.5,1.17,12.33,0.3,[("고객의 잠재 니즈를 소재별 구매 소구점으로 구체화하고, Broad 타겟 운영을 통해 신규 고객 획득 가능성 검증",FR,SUBC)],12)
bt="고려·방문"; bw=max(0.5,0.3+0.1*len(bt))
R(s,12.85-bw,0.38,bw,0.21,P1,adj=0.5,text=bt,size=7)
T(s,0.5,7.08,6,0.2,[("HANSKIN · PERFORMANCE MEDIA PROPOSAL 2027",FR,LG)],7)

# ── 상단: 기존 수요 vs 신규 수요 (PDRN 광채세럼 기준)
Y=1.72
T(s,0.5,Y,7.3,0.28,[("한스킨 PDRN 광채세럼 기준",FB,BK),("   같은 제품, 다른 구매 이유",FR,GRAY)],12)
by=2.15; bh=2.95
def demand(x,w,hl,head,rows,res):
    R(s,x,by,w,bh,P3 if hl else GR,line=P1 if hl else None,adj=0.05)
    R(s,x+0.2,by+0.2,w-0.4,0.34,P1 if hl else "FFFFFF",line=None if hl else "D9D4D8",adj=0.5,text=head,size=10.5,col="FFFFFF" if hl else BK)
    for k,t in enumerate(rows):
        y=by+0.7+k*0.5
        R(s,x+0.2,y,w-0.4,0.42,"FFFFFF",line="F4D3E0" if hl else BD,adj=0.2)
        T(s,x+0.2,y,w-0.4,0.42,[(t,FB if hl else FR,BK)],10.5,PP_ALIGN.CENTER,MSO_ANCHOR.MIDDLE)
    line(s,x+0.35,by+2.32,x+w-0.35,by+2.32,P1 if hl else "C9C2C7",0.75)
    T(s,x+0.2,by+2.4,w-0.4,0.45,[(res,FB,P1 if hl else GRAY)],10,PP_ALIGN.CENTER,MSO_ANCHOR.MIDDLE)
demand(0.5,2.65,False,"기존 상품 수요",["한스킨 선호 고객","PDRN 세럼 탐색 고객","광채세럼 구매 관심 고객"],"이미 형성된 구매 수요 확보")
s.shapes.add_picture('img/pdrn.png',I(3.25),I(2.75),I(1.75),I(1.75))
T(s,3.15,4.5,1.95,0.2,[("PDRN 광채세럼",FB,BK)],9,PP_ALIGN.CENTER)
T(s,3.15,2.3,1.95,0.4,[[("검색 · 탐색 중심",FR,GRAY)],[("→ 구매 이유 확장",FB,P1)]],8.5,PP_ALIGN.CENTER,ls=1.15)
demand(5.15,2.65,True,"신규 구매 수요",["화장이 잘 뜨는 고객","속건조가 고민인 고객","자연스러운 피부 표현 선호 고객"],"피부 고민 · 사용 상황에서 구매 이유 발굴")
line(s,7.82,by+bh/2,8.06,by+bh/2,P1,1.5,arrow=True)
# 우측: 신규 수요 → 구매 소구점 → 소재 (가설)
RX=8.1; RW=12.83-RX
T(s,RX,Y,RW,0.28,[("구매 이유 가설",FB,BK),("   소구점 → 크리에이티브",FR,GRAY)],12)
hdr=["신규 고객","구매 소구점","소재 방향"]
rows=[("화장이 잘 뜨는","메이크업 밀착 · 화잘먹","메이크업 전 사용 장면 · 비포/애프터"),
      ("속건조 고민","속건조 · 수분 충전","세안 후 당김 → 수분 광채 루틴"),
      ("자연스러운 피부 표현","윤광 · 생기","노메이크업 피부 표현 · 크리에이터 리뷰")]
cw=[1.35,1.4,RW-2.75]
tb=s.shapes.add_table(4,3,I(RX),I(by),I(RW),I(0.36+3*0.86)).table
tp=tb._tbl.find(qn('a:tblPr'))
for a in ('firstRow','bandRow'): tp.set(a,'0')
sd=tp.find(qn('a:tableStyleId'))
if sd is not None: tp.remove(sd)
for j,w in enumerate(cw): tb.columns[j].width=I(w)
tb.rows[0].height=I(0.36)
for i in range(1,4): tb.rows[i].height=I(0.86)
def cell(r,c,txt,font,size,col,fill=None,bottom=BD):
    ce=tb.cell(r,c); ce.text=""; ce.vertical_anchor=MSO_ANCHOR.MIDDLE
    ce.margin_left=I(0.12); ce.margin_right=I(0.06); ce.margin_top=ce.margin_bottom=0
    p=ce.text_frame.paragraphs[0]; rr=p.add_run(); rr.text=txt; rr.font.name=font; rr.font.size=Pt(size); rr.font.color.rgb=RGBColor.from_string(col)
    etree.SubElement(rr._r.get_or_add_rPr(),qn('a:ea')).set('typeface',font)
    tcPr=ce._tc.get_or_add_tcPr()
    for tag in ('a:lnL','a:lnR','a:lnT','a:lnB'):
        l=etree.SubElement(tcPr,qn(tag))
        if tag=='a:lnB' and bottom:
            l.set('w','6350'); sf=etree.SubElement(l,qn('a:solidFill')); etree.SubElement(sf,qn('a:srgbClr')).set('val',bottom)
        else: l.set('w','0'); etree.SubElement(l,qn('a:noFill'))
    if fill: sf=etree.SubElement(tcPr,qn('a:solidFill')); etree.SubElement(sf,qn('a:srgbClr')).set('val',fill)
    else: etree.SubElement(tcPr,qn('a:noFill'))
for j,h in enumerate(hdr): cell(0,j,h,FB,9,"FFFFFF",BK,None)
for i,(a,b,c) in enumerate(rows,1):
    cell(i,0,a,FB,10,P1); cell(i,1,b,FB,10,BK,P3); cell(i,2,c,FR,9.5,BK)
T(s,RX,by+bh+0.06,RW,0.2,[("* 소구점 · 소재 방향은 테스트 가설 예시",FR,LG)],7.5)

# ── 하단: 검증 구조
VY=5.42
T(s,0.5,VY-0.02,1.6,0.5,[[("검증 구조",FB,P1)],[("가설 → 테스트 → 확장",FR,GRAY)]],10,ls=1.15)
steps=[("신규 소구점별 크리에이티브 테스트 × Broad 운영","FFFFFF",BK),
       ("소재 반응으로 잠재 고객의 구매 가능성 확인","FFFFFF",BK),
       ("신규 고객 획득이 우수한 소구점 발굴 · 확장",P1,"FFFFFF")]
x0=2.15; sw=2.55; g=0.08
for k,(t,f,c) in enumerate(steps):
    sh=R(s,x0+k*(sw+g),VY,sw,0.6,f,line=None if k==2 else "D9D4D8",shape=MSO_SHAPE.PENTAGON if k==0 else MSO_SHAPE.CHEVRON,adj=0.2,text=t,size=9.5,col=c)
    sh.adjustments[0]=0.18; sh.text_frame.margin_left=I(0.25 if k else 0.12); sh.text_frame.margin_right=I(0.2)
KX=x0+3*(sw+g)+0.12; KW=12.83-KX
R(s,KX,VY-0.12,KW,0.84,BK,adj=0.1)
T(s,KX+0.2,VY-0.04,KW-0.4,0.22,[("판단 KPI",FB,P1)],9)
T(s,KX+0.2,VY+0.2,KW-0.4,0.45,[[("첫 구매 고객 수 · 신규 고객 CPA",FB,"FFFFFF")],[("신규 고객 매출",FB,"FFFFFF")]],10,ls=1.15)
# 하단 메시지
R(s,0.5,6.5,12.33,0.42,P2,adj=0.2)
T(s,0.75,6.5,11.9,0.42,[("콘텐츠를 기존 고객의 구매 전환 수단을 넘어 ",FB,BK),("새로운 구매 수요를 발굴하는 수단",FB,P1),("으로 활용, 타겟팅은 메타 AI에 맡기되 어떤 수요를 찾을지는 가설로 설계",FB,BK)],10.5,anchor=MSO_ANCHOR.MIDDLE)
for e in s._element.iter(qn('a:effectRef')): e.set('idx','0')
for p_ in s._element.iter(qn('a:p')):
    for e in p_.findall(qn('a:endParaRPr')): p_.remove(e); p_.append(e)
prs.save('메타_신규수요발굴.pptx')
