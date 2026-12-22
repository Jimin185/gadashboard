exec(open('../cx/mk.py').read().split("# ───── Slide 1")[0])
from pptx.chart.data import CategoryChartData
from pptx.enum.chart import XL_CHART_TYPE, XL_LEGEND_POSITION, XL_LABEL_POSITION
s=prs.slides.add_slide(prs.slide_layouts[6])
T(s,0.5,0.36,9,0.2,[("PERFORMANCE MEDIA · GOOGLE · 무료 상품 노출 성과",FB,P1)],8)
T(s,0.5,0.62,12.33,0.5,[("28일간 광고비 없이 온라인 상점 클릭 ",FB,BK),("16,700건",FB,P1),(" 확보",FB,BK)],26)
T(s,0.5,1.2,12.33,0.3,[("GA 전체 유입 대비 약 9.8% · 일평균 약 596건 · CPC 500원 기준 광고비 환산 약 835만 원",FR,GRAY)],11)
R(s,11.85,0.33,1.0,0.26,P1,adj=0.5,text="구글",size=8)
# 누적 막대 (100% = GA 전체 유입)
cd=CategoryChartData(); cd.categories=["GA 전체 유입"]
cd.add_series("무료 클릭 (온라인 상점)",(0.098,))
cd.add_series("기타 유입",(0.902,))
gf=s.shapes.add_chart(XL_CHART_TYPE.BAR_STACKED_100,I(0.5),I(2.1),I(12.33),I(1.9),cd); ch=gf.chart
ch.has_legend=True; ch.legend.position=XL_LEGEND_POSITION.BOTTOM; ch.legend.include_in_layout=False
ch.legend.font.size=Pt(10); ch.legend.font.name=FR
ca=ch.category_axis; ca.visible=False
va=ch.value_axis; va.visible=False; va.has_major_gridlines=False
pl=ch.plots[0]; pl.gap_width=40; pl.overlap=100
for ser,col,lab,fc in zip(pl.series,[P1,"E4E0E3"],["9.8%","90.2%"],["FFFFFF","776E76"]):
    ser.format.fill.solid(); ser.format.fill.fore_color.rgb=RGBColor.from_string(col)
    pt=ser.points[0]; dl=pt.data_label; dl.has_text_frame=True; dl.text_frame.text=lab
    dl.position=XL_LABEL_POSITION.CENTER
    r=dl.text_frame.paragraphs[0].runs[0]; r.font.size=Pt(12); r.font.bold=True; r.font.name=FB; r.font.color.rgb=RGBColor.from_string(fc)
T(s,0.75,1.85,6,0.3,[("▼ 무료 클릭 16,700건",FB,P1)],12)
T(s,0.5,6.82,12.33,0.2,[("* GA 전체 유입 = 100% 기준, 같은 28일 · 광고비 환산 = 무료 클릭 16,700건 × CPC 500원",FR,LG)],7.5)
T(s,0.5,7.08,6,0.2,[("HANSKIN · PERFORMANCE MEDIA PROPOSAL 2027",FR,LG)],7)
for e in s._element.iter(qn('a:effectRef')): e.set('idx','0')
prs.save('도표_구글무료클릭_28일.pptx')
