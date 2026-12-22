import openpyxl
from pptx import Presentation
from pptx.util import Inches as I, Pt
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE, MSO_CONNECTOR
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.oxml.ns import qn
from lxml import etree
PINK,P2,P3,GR,BK,GRAY="EE3D7A","FDE8F0","FFF2F6","F1F1F1","161616","776E76"
FB,FR="Paperlogy 7 Bold","Paperlogy 4 Regular"
prs=Presentation(); prs.slide_width=I(13.333); prs.slide_height=I(7.5)
s=prs.slides.add_slide(prs.slide_layouts[6])
def tb(x,y,w,h,segs,size,align=PP_ALIGN.LEFT,anchor=MSO_ANCHOR.TOP):
    b=s.shapes.add_textbox(I(x),I(y),I(w),I(h));tf=b.text_frame;tf.word_wrap=True
    tf.margin_left=tf.margin_right=tf.margin_top=tf.margin_bottom=0;tf.vertical_anchor=anchor
    p=tf.paragraphs[0];p.alignment=align
    for t,f,c in segs:
        r=p.add_run();r.text=t;r.font.size=Pt(size);r.font.name=f;r.font.color.rgb=RGBColor.from_string(c)
        etree.SubElement(r._r.get_or_add_rPr(),qn('a:ea')).set('typeface',f)
    return b
def box(x,y,w,h,fill,adj=0.12,shape=MSO_SHAPE.ROUNDED_RECTANGLE):
    b=s.shapes.add_shape(shape,I(x),I(y),I(w),I(h))
    if shape==MSO_SHAPE.ROUNDED_RECTANGLE: b.adjustments[0]=adj
    b.fill.solid();b.fill.fore_color.rgb=RGBColor.from_string(fill);b.line.fill.background();b.shadow.inherit=False
    return b
tb(0.5,0.36,9,0.2,[("PERFORMANCE MEDIA · GOOGLE · 무료 상품 노출 성과",FB,PINK)],8)
tb(0.5,0.62,12.33,0.5,[("28일간 광고비 없이 온라인 상점 클릭 ",FB,BK),("16,700건",FB,PINK),(" 확보",FB,BK)],26)
tb(0.5,1.2,12.33,0.3,[("Google 무료 상품 노출(온라인 상점) 클릭 · 실제 광고비 0원 vs CPC 500원 기준 광고비 환산 가치",FR,GRAY)],11)
b=box(11.85,0.33,1.0,0.26,PINK,adj=0.5);tf=b.text_frame;tf.margin_top=tf.margin_bottom=0
p=tf.paragraphs[0];p.alignment=PP_ALIGN.CENTER;r=p.add_run();r.text="구글";r.font.size=Pt(8);r.font.name=FB;r.font.color.rgb=RGBColor(255,255,255)
# bars
BASEY=6.05; MAXH=3.55; BW=1.9
xs=[1.75,5.0]
before,after=0,8350000
hs=[0.06, MAXH]
for k,(x,h,v,lab,col) in enumerate(zip(xs,hs,["0원","835만 원"],["실제 광고비","광고비 환산 가치"],["D9D4D8",PINK])):
    box(x,BASEY-h,BW,h,col,adj=0.1 if k else 0.5)
    tb(x-0.3,BASEY-h-0.55,BW+0.6,0.45,[(v,FB,BK if k==0 else PINK)],24,PP_ALIGN.CENTER)
    tb(x-0.3,BASEY+0.15,BW+0.6,0.35,[(lab,FB,GRAY if k==0 else BK)],14,PP_ALIGN.CENTER)
s.shapes.add_connector(MSO_CONNECTOR.STRAIGHT,I(1.25),I(BASEY),I(7.4),I(BASEY)).line.color.rgb=RGBColor.from_string("CCCCCC")
# swoosh arrow (아이콘형: 가늘게 시작해 굵어지며 휘어 올라가는 화살표)
import math
P=[(1.75,4.55),(3.0,4.5),(4.0,3.65),(4.55,2.85)]
def bz(t):
    return tuple((1-t)**3*P[0][i]+3*(1-t)**2*t*P[1][i]+3*(1-t)*t**2*P[2][i]+t**3*P[3][i] for i in range(2))
def tan(t):
    d=[3*(1-t)**2*(P[1][i]-P[0][i])+6*(1-t)*t*(P[2][i]-P[1][i])+3*t**2*(P[3][i]-P[2][i]) for i in range(2)]
    L=math.hypot(*d);return d[0]/L,d[1]/L
N=40;up=[];dn=[]
for k in range(N+1):
    t=k/N;x,y=bz(t);tx,ty=tan(t);nx,ny=-ty,tx
    w=0.05+0.17*t**0.8
    up.append((x+nx*w/2,y+ny*w/2));dn.append((x-nx*w/2,y-ny*w/2))
x,y=bz(1);tx,ty=tan(1);nx,ny=-ty,tx
HW,HL=0.5,0.48
head=[(x+nx*HW/2,y+ny*HW/2),(x+tx*HL,y+ty*HL),(x-nx*HW/2,y-ny*HW/2)]
poly=up+[up[-1]]+[head[0],head[1],head[2]]+dn[::-1]
# up/dn 순서: up 끝 → 머리 한쪽 → 끝점 → 머리 다른쪽 → dn 역순
if (head[0][0]-up[-1][0])**2+(head[0][1]-up[-1][1])**2 > (head[2][0]-up[-1][0])**2+(head[2][1]-up[-1][1])**2:
    poly=up+[head[2],head[1],head[0]]+dn[::-1]
else:
    poly=up+[head[0],head[1],head[2]]+dn[::-1]
ff=s.shapes.build_freeform(I(poly[0][0]),I(poly[0][1]),scale=1.0)
ff.add_line_segments([(I(a),I(b)) for a,b in poly[1:]],close=True)
arr=ff.convert_to_shape()
arr.fill.solid();arr.fill.fore_color.rgb=RGBColor.from_string(BK);arr.line.fill.background();arr.shadow.inherit=False
# lift badge
bd=box(1.6,2.75,2.3,0.55,PINK,adj=0.5)
tf=bd.text_frame;tf.margin_top=tf.margin_bottom=0;tf.vertical_anchor=MSO_ANCHOR.MIDDLE
p=tf.paragraphs[0];p.alignment=PP_ALIGN.CENTER;r=p.add_run();r.text="무료 클릭 16,700건";r.font.size=Pt(16);r.font.name=FB;r.font.color.rgb=RGBColor(255,255,255)
etree.SubElement(r._r.get_or_add_rPr(),qn('a:ea')).set('typeface',FB)
# right stat cards
for k,(lab,val,sub,hl) in enumerate([("28일 누적 무료 클릭","16,700건","광고비 0원으로 확보한 온라인 상점 클릭",True),
                                     ("GA 전체 유입 대비","약 9.8%","전체 유입 10건 중 1건 수준",False),
                                     ("일평균 무료 클릭","약 596건","16,700건 ÷ 28일",False)]):
    y=1.95+k*1.42; x=8.15; w=4.68
    c=box(x,y,w,1.24,P3 if hl else GR,adj=0.1)
    tb(x+0.3,y+0.2,w-0.6,0.25,[(lab,FB,PINK if hl else GRAY)],10)
    tb(x+0.3,y+0.47,w-0.6,0.5,[(val,FB,PINK if hl else BK)],26)
    tb(x+0.3,y+0.2,w-0.6,0.85,[(sub,FR,GRAY)],9.5,PP_ALIGN.RIGHT,MSO_ANCHOR.BOTTOM)
tb(0.5,6.82,12.33,0.2,[("* 광고비 환산 가치 = 무료 클릭 16,700건 × CPC 500원 · GA 전체 유입 대비 비중은 같은 28일 기준",FR,"A8A8A8")],7.5)
tb(0.5,7.08,6,0.2,[("HANSKIN · PERFORMANCE MEDIA PROPOSAL 2027",FR,"A8A8A8")],7)
for e in s._element.iter(qn('a:effectRef')): e.set('idx','0')
prs.save('도표_구글무료클릭_28일.pptx')
