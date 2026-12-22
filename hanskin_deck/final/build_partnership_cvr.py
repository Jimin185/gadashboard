import sys, copy
from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.dml.color import RGBColor
from pptx.util import Pt
from pptx.oxml.ns import qn
src,dst=sys.argv[1],sys.argv[2]
p=Presentation(src); s=p.slides[9]
ch=[sh for sh in s.shapes if sh.shape_id==60 and sh.has_chart][0].chart
cd=CategoryChartData(number_format='0.00"%"'); cd.categories=['일반 게재','파트너십']; cd.add_series('CVR',(1.49,2.81))
ch.replace_data(cd)
pl=ch.plots[0]; ser=pl.series[0]
for i,col in enumerate(["D9D4D8","EE3D7A"]):
    pt=ser.points[i]; pt.format.fill.solid(); pt.format.fill.fore_color.rgb=RGBColor.from_string(col)
dl=pl.data_labels; dl.number_format='0.00"%"'; dl.number_format_is_linked=False
for sh in s.shapes:
    if sh.shape_id==64:
        p0=sh.text_frame.paragraphs[0]; r=p0.runs
        r[0].text='타브랜드 사례 · CVR'
        for x in r[1:]: x.text=''
p.save(dst)
p=Presentation(dst); s=p.slides[9]
ch=[sh for sh in s.shapes if sh.shape_id==60 and sh.has_chart][0].chart
cs=ch._chartSpace
for nf in cs.iter(qn('c:numFmt')):
    if nf.getparent().tag==qn('c:dLbls'): nf.set('formatCode','0.00"%"'); nf.set('sourceLinked','0')
for mx in cs.iter(qn('c:max')): mx.set('val','3.7')
p.save(dst)
