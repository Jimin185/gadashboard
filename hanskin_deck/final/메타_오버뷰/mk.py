exec(open('../cx/mk.py').read().split("# ───── Slide 1")[0])
from pptx.enum.shapes import MSO_SHAPE, MSO_CONNECTOR
BK2="28232A"; SUBC="6B6B6B"; BD="E4E0E3"; DK="2B2628"
def line(s,x1,y1,x2,y2,col="C9C2C7",w=1.0,arrow=False):
    c=s.shapes.add_connector(MSO_CONNECTOR.STRAIGHT,I(x1),I(y1),I(x2),I(y2));c.line.color.rgb=RGBColor.from_string(col);c.line.width=Pt(w)
    if arrow:
        ln=c.line._get_or_add_ln(); te=etree.SubElement(ln,qn('a:tailEnd')); te.set('type','triangle')
    return c
s=prs.slides.add_slide(prs.slide_layouts[6])
T(s,0.5,0.41,9,0.18,[("PERFORMANCE MEDIA · 03 메타 · OVERVIEW",FB,P1)],9)
T(s,0.5,0.62,12.33,0.52,[("신규 고객 발굴은 ",FB,BK2),("넓게",FB,P1),(", 구매 전환과 고객 관리는 ",FB,BK2),("정교하게",FB,P1)],24,anchor=MSO_ANCHOR.MIDDLE)
T(s,0.5,1.17,12.33,0.3,[("콘텐츠로 신규 고객을 넓게 찾고, 상품 · 행동 · 구매 데이터로 전환과 재구매를 정교하게 설계하는 3단계 운영 구조",FR,SUBC)],12)
bt="전체 퍼널"; bw=max(0.5,0.3+0.1*len(bt)); R(s,12.85-bw,0.38,bw,0.21,P1,adj=0.5,text=bt,size=7)
T(s,0.5,7.08,6,0.2,[("HANSKIN · PERFORMANCE MEDIA PROPOSAL 2027",FR,LG)],7)
T(s,11.85,7.08,1,0.2,[("52",FR,LG)],7,PP_ALIGN.RIGHT)

cols=[("EXPANSION","신규 고객 발굴",True,"INPUT","후기 · USP · 혜택 소재",None,"META AI × Broad","구매 가능 고객 탐색","신규 구매 고객 확보","신규 고객 수 · 신규 고객 CPA"),
      ("CONVERSION","구매 전환 정교화",False,"DATA","상품별 행동 데이터","조회 · 장바구니 · 미구매","맞춤 상품 · 소재","카탈로그 · 리타겟팅","관심 고객 구매 전환","ROAS · CPA"),
      ("RETENTION","고객 가치 확대",False,"DATA","고객 구매 데이터","구매 상품 · 구매 시점","구매 주기 기반 광고","재구매 · 교차 구매","고객 생애가치 확대","재구매율 · 고객 가치")]
G=0.42; CW=(12.33-2*G)/3; Y0=1.68; CH=4.64
def icon_bars(x,y,col):
    R(s,x,y,0.46,0.46,"FFFFFF",line=col,shape=MSO_SHAPE.OVAL)
    for j,h in enumerate([0.1,0.17,0.24]):
        R(s,x+0.11+j*0.09,y+0.34-h,0.06,h,col,shape=MSO_SHAPE.RECTANGLE)
def icon_person(x,y,col):
    R(s,x,y,0.46,0.46,"FFFFFF",line=col,shape=MSO_SHAPE.OVAL)
    R(s,x+0.17,y+0.08,0.12,0.12,col,shape=MSO_SHAPE.OVAL)
    R(s,x+0.11,y+0.23,0.24,0.14,col,adj=0.5)
LBL=[]
for k,(en,ko,hl,itag,inp,isub,mech,msub,out,kpi) in enumerate(cols):
    x=0.5+k*(CW+G)
    R(s,x,Y0,CW,CH,P3 if hl else "F4F3F4",adj=0.05)
    R(s,x+0.15,Y0+0.15,CW-0.3,0.72,P1 if hl else DK,adj=0.12)
    T(s,x+0.35,Y0+0.22,CW-0.6,0.2,[(en,FB,"FFD3E3" if hl else "B9B1B6")],8.5)
    T(s,x+0.35,Y0+0.43,CW-0.6,0.36,[(ko,FB,"FFFFFF")],15)
    iy=Y0+1.0; ih=1.42
    if hl:
        cw_=(CW-0.3-2*0.08)/3; chh=1.08
        for j,(fn,lab) in enumerate([("c_review.jpg","사용 후기형"),("c_usp.jpg","제품 USP형"),("c_offer.jpg","상품 · 혜택형")]):
            cx=x+0.15+j*(cw_+0.08)
            photo(s,fn,cx,iy,cw_,chh,0.5,0.4)
            R(s,cx,iy,cw_,chh,line="F4D3E0",adj=0.04)
            R(s,cx+0.08,iy+chh+0.07,cw_-0.16,0.24,"FFFFFF",line="F4D3E0",adj=0.5,text=lab,size=8.5,col=P1)
    else:
        R(s,x+0.35,iy,CW-0.7,ih,"FFFFFF",adj=0.08)
        (icon_bars if k==1 else icon_person)(x+CW/2-0.23,iy+0.17,DK)
        T(s,x+0.35,iy+0.72,CW-0.7,0.32,[(inp,FB,BK)],13.5,PP_ALIGN.CENTER)
        T(s,x+0.35,iy+1.04,CW-0.7,0.24,[(isub,FR,GRAY)],9.5,PP_ALIGN.CENTER)
    ay=iy+ih+0.04
    line(s,x+CW/2,ay,x+CW/2,ay+0.2,P1 if hl else "9E969B",1.25,arrow=True)
    my=ay+0.24
    R(s,x+0.35,my,CW-0.7,0.66,"FFFFFF",line=P1 if hl else None,adj=0.12)
    T(s,x+0.35,my+0.08,CW-0.7,0.3,[(mech,FB,BK)],13,PP_ALIGN.CENTER)
    T(s,x+0.35,my+0.39,CW-0.7,0.22,[(msub,FR,GRAY)],9,PP_ALIGN.CENTER)
    line(s,x+CW/2,my+0.7,x+CW/2,my+0.9,P1 if hl else "9E969B",1.25,arrow=True)
    oy=my+0.94
    T(s,x+0.2,oy,CW-0.4,0.34,[(out,FB,P1 if hl else BK)],14,PP_ALIGN.CENTER,MSO_ANCHOR.MIDDLE)
    line(s,x+0.4,oy+0.42,x+CW-0.4,oy+0.42,"E9B5C9" if hl else "D9D4D8",0.75)
    T(s,x+0.2,oy+0.49,CW-0.4,0.2,[("KPI",FB,P1 if hl else GRAY)],8.5,PP_ALIGN.CENTER)
    T(s,x+0.2,oy+0.68,CW-0.4,0.32,[(kpi,FB,P1 if hl else BK)],13,PP_ALIGN.CENTER)
    if k<2:
        aw=(G-0.1)*0.7; ah=0.42*0.7; gc=x+CW+G/2; ac=my+0.33
        ar=s.shapes.add_shape(MSO_SHAPE.RIGHT_ARROW,I(gc-aw/2),I(ac-ah/2+0.1),I(aw),I(ah))
        LBL.append((gc,ac,k))
        ar.fill.solid(); ar.fill.fore_color.rgb=RGBColor.from_string(P1 if k==0 else "6E666B"); ar.line.fill.background()
for gc,ac,k in LBL:
    b=T(s,gc-0.7,ac-0.32,1.4,0.22,[(["반응 · 미구매 고객","구매 고객"][k],FB,P1 if k==0 else "6E666B")],7.5,PP_ALIGN.CENTER)
    b.text_frame.word_wrap=False
# DATA LOOP: RETENTION → 루프 → EXPANSION (오른쪽 → 왼쪽)
LY=6.44; LH=0.48; BW_=6.3; BX=(13.333-BW_)/2; mid=LY+LH/2
xr=0.5+2*(CW+G)+CW/2; xl=0.5+CW/2
PK=P1
line(s,xr,Y0+CH,xr,mid,PK,2.25)
line(s,xr,mid,BX+BW_,mid,PK,2.25)
R(s,BX,LY,BW_,LH,"FFFFFF",line=P1,adj=0.5)
R(s,BX+0.15,LY+0.12,1.15,0.26,P1,adj=0.5,text="DATA LOOP",size=8.5)
T(s,BX+1.42,LY,BW_-1.55,LH,[("구매 고객 데이터와 우수 소구점을 다시 ",FB,BK),("신규 고객 발굴",FB,P1),("에 활용",FB,BK)],11.5,anchor=MSO_ANCHOR.MIDDLE)
line(s,BX,mid,xl,mid,PK,2.25)
line(s,xl,mid,xl,Y0+CH+0.03,PK,2.25,arrow=True)
for e in s._element.iter(qn('a:effectRef')): e.set('idx','0')
for p_ in s._element.iter(qn('a:p')):
    for e in p_.findall(qn('a:endParaRPr')): p_.remove(e); p_.append(e)
prs.save('메타_오버뷰_3단계.pptx')
