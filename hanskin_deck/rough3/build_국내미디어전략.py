exec(open('../cx/mk.py').read().split("# ───── Slide 1")[0])
IMG="img/"
from pptx.chart.data import CategoryChartData
from pptx.enum.chart import XL_CHART_TYPE, XL_LEGEND_POSITION, XL_MARKER_STYLE
# 월별 브랜드 검색량 (참조 차트에서 판독 후 기간 합계 58,390 / 66,800에 맞춰 보정한 근사치)
raw25=[5558,5986,5986,5024,4810,4917,4917,4543,4650,4970,4970,3046]
raw26=[4650,4222,4489,4329,4008,4008,3795,9353,7108,6414,11598,3902]
v25=[round(v*58390/sum(raw25)) for v in raw25]; v26=[round(v*66800/sum(raw26)) for v in raw26]
s=prs.slides.add_slide(prs.slide_layouts[6])
T(s,0.5,0.36,9,0.2,[("PERFORMANCE MEDIA · 01 국내 미디어 전략",FB,P1)],8)
T(s,0.5,0.62,12.33,0.45,[("반등하는 ",FB,BK),("브랜드 관심도",FB,P1),(", 실질적인 ",FB,BK),("상품 구매 수요",FB,P1),(" 확대로 연결",FB,BK)],24)
T(s,0.5,1.17,12.33,0.3,[("브랜드 검색량 전년 대비 +14.4%, 하반기 관심도 반등 · 주요 상품 키워드의 커머스 채널 노출은 확대 여지",FR,GRAY)],11)
R(s,11.35,0.33,1.5,0.26,P1,adj=0.5,text="국내 퍼포먼스",size=8)
T(s,0.5,7.08,6,0.2,[("HANSKIN · PERFORMANCE MEDIA PROPOSAL 2027",FR,LG)],7)

TOP,H=1.68,4.0
# ── 01 브랜드 검색 수요 반등
LX,LW=0.5,6.95
R(s,LX,TOP,LW,H,"FFFFFF",line="E4E0E3",adj=0.04)
T(s,LX+0.25,TOP+0.2,4,0.25,[("01",FB,P1),("   브랜드 검색 수요 반등",FB,BK)],12)
kx=LX+0.25
T(s,kx,TOP+0.62,2.0,0.5,[("+14.4%",FB,P1)],30)
T(s,kx,TOP+1.15,2.0,0.2,[("YoY · 동일 기간 검색량",FR,GRAY)],8.5)
for k,(yr,val,c) in enumerate([("2025년","58,390",GRAY),("2026년","66,800",BK)]):
    y=TOP+1.55+k*0.68
    T(s,kx,y,2,0.2,[(yr,FR,GRAY)],8.5)
    T(s,kx,y+0.2,2,0.35,[(val,FB,c)],17)
T(s,kx+0.15,TOP+2.02,0.3,0.2,[("↓",FB,LG)],9)
R(s,kx,TOP+3.05,1.85,0.62,P3,adj=0.15)
T(s,kx+0.12,TOP+3.1,1.65,0.55,[[("하반기 관심도 회복",FB,P1)],[("8월 · 11월 검색량 급증",FR,GRAY)]],9,anchor=MSO_ANCHOR.MIDDLE,ls=1.1)
# 차트
cx,cw=LX+2.3,LW-2.5
# 하반기 강조 영역
R(s,cx+0.55+(cw-0.65)*7/12,TOP+0.25,(cw-0.65)*5/12,3.05,P3,adj=0.04)
T(s,cx+0.55+(cw-0.65)*7/12,TOP+0.3,(cw-0.65)*5/12,0.2,[("하반기 반등",FB,P1)],8,PP_ALIGN.CENTER)
cd=CategoryChartData(); cd.categories=[f"{m}월" for m in range(1,12)]+["12월"]
cd.add_series("2025년",v25); cd.add_series("2026년",v26)
gf=s.shapes.add_chart(XL_CHART_TYPE.LINE_MARKERS,I(cx),I(TOP+0.2),I(cw),I(3.6),cd); ch=gf.chart
ch.has_legend=True; ch.legend.position=XL_LEGEND_POSITION.BOTTOM; ch.legend.include_in_layout=False
ch.legend.font.size=Pt(8); ch.legend.font.name=FR
va=ch.value_axis; va.minimum_scale=0; va.maximum_scale=14000; va.major_unit=3500
va.has_major_gridlines=True; va.major_gridlines.format.line.color.rgb=RGBColor.from_string("EEEEEE")
va.tick_labels.font.size=Pt(8); va.tick_labels.font.color.rgb=RGBColor.from_string(LG); va.tick_labels.number_format='#,##0'; va.tick_labels.number_format_is_linked=False
va.format.line.fill.background()
ca=ch.category_axis; ca.tick_labels.font.size=Pt(8); ca.tick_labels.font.color.rgb=RGBColor.from_string(GRAY); ca.format.line.color.rgb=RGBColor.from_string("DDDDDD")
for ser,col,w in zip(ch.plots[0].series,["BDB6BB",P1],[1.5,2.25]):
    ser.format.line.color.rgb=RGBColor.from_string(col); ser.format.line.width=Pt(w); ser.smooth=False
    ser.marker.style=XL_MARKER_STYLE.CIRCLE; ser.marker.size=5
    ser.marker.format.fill.solid(); ser.marker.format.fill.fore_color.rgb=RGBColor.from_string(col); ser.marker.format.line.color.rgb=RGBColor.from_string(col)

# ── 02 주요 상품 키워드 검색 노출
RX=LX+LW+0.18; RW=12.83-RX
R(s,RX,TOP,RW,H,"FFFFFF",line="E4E0E3",adj=0.04)
T(s,RX+0.25,TOP+0.2,4,0.25,[("02",FB,P1),("   주요 상품 키워드 검색 노출",FB,BK)],12)
T(s,RX+0.25,TOP+0.58,2.6,0.5,[("20~40위권",FB,BK)],26)
T(s,RX+2.75,TOP+0.72,RW-2.95,0.4,[("일부 주요 비브랜드 상품 키워드 기준",FR,GRAY)],8.5,anchor=MSO_ANCHOR.MIDDLE)
pw=(RW-0.5-2*0.12)/3
for k,(fn,lab,fx,fy) in enumerate([("oil.png","클렌징오일",0.5,0.5),("bb.png","비비크림",0.5,0.45),("pdrn.png","PDRN 세럼",0.5,0.5)]):
    x=RX+0.25+k*(pw+0.12)
    photo(s,fn,x,TOP+1.18,pw,1.02,fx,fy); R(s,x,TOP+1.18,pw,1.02,line="E4E0E3",adj=0.06)
    T(s,x,TOP+2.24,pw,0.2,[(lab,FB,BK)],9,PP_ALIGN.CENTER)
rows=[("N","03C75A","네이버 쇼핑","상위 노출 확대 여지",P1),("O","9BC53D","올리브영","상위 노출 확대 여지",P1),("G","4285F4","Google","조사 범위 내 미노출",GRAY)]
for k,(ic,c,nm,st,sc) in enumerate(rows):
    y=TOP+2.55+k*0.33
    R(s,RX+0.25,y+0.03,0.22,0.22,c,shape=MSO_SHAPE.OVAL,text=ic,size=7.5)
    T(s,RX+0.58,y,2,0.28,[(nm,FB,BK)],10,anchor=MSO_ANCHOR.MIDDLE)
    T(s,RX+2.5,y,RW-2.75,0.28,[(st,FB,sc)],9.5,PP_ALIGN.RIGHT,anchor=MSO_ANCHOR.MIDDLE)
    if k<2: s.shapes.add_connector(1,I(RX+0.25),I(y+0.31),I(RX+RW-0.25),I(y+0.31)).line.color.rgb=RGBColor.from_string("F0ECEE")
R(s,RX+0.25,TOP+3.55,RW-0.5,0.34,BK,adj=0.25,text="카테고리 내 신규 구매 고객 확보 필요",size=10)

# ── 하단 : 2027 국내 디지털 미디어의 역할
BY=5.88
T(s,0.5,BY,1.9,0.7,[[("2027",FB,P1)],[("국내 디지털 미디어의 역할",FB,BK)]],10,anchor=MSO_ANCHOR.MIDDLE,ls=1.1)
bw=(12.83-2.45-2*0.42)/3
box=[("BRANDING & CONTENTS","브랜드 · 상품 관심 확대",GR,GRAY,BK),("PERFORMANCE","실질적인 상품 구매 확대",P1,"FFFFFF","FFFFFF"),("EXPECTED IMPACT","시장 내 상품 경쟁력 강화",P3,P1,P1)]
for k,(en,ko,f,c1,c2) in enumerate(box):
    x=2.45+k*(bw+0.42)
    R(s,x,BY,bw,0.7,f,line=P2 if k==2 else None,adj=0.15)
    T(s,x,BY+0.1,bw,0.2,[(en,FB,c1)],8,PP_ALIGN.CENTER)
    T(s,x,BY+0.32,bw,0.3,[(ko,FB,c2)],12.5,PP_ALIGN.CENTER)
    if k<2:
        t=R(s,x+bw+0.14,BY+0.25,0.14,0.2,P1 if k==0 else P2,shape=MSO_SHAPE.ISOSCELES_TRIANGLE); t.rotation=90
T(s,0.5,6.7,12.33,0.3,[[("출처: 키워드사운드, 2025·2026년 1.1~12.20 동일 기간 브랜드 검색량 합계 · 월별 추이는 참고용 근사치, 12월은 20일까지 / 2026.12.21 주요 상품 키워드 검색 결과 표본",FR,LG)]],7.5)
for e in s.shapes._spTree.iter(qn("a:effectRef")): e.set("idx","0")
prs.save("국내미디어전략_브랜드관심도_상품구매.pptx")
