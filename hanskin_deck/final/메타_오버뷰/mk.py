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
CW=3.95; G=(12.33-3*CW)/2; Y0=1.68; CH=4.12
for k,(en,ko,hl,itag,inp,isub,mech,msub,out,kpi) in enumerate(cols):
    x=0.5+k*(CW+G)
    R(s,x,Y0,CW,CH,P3 if hl else "F4F3F4",adj=0.05)
    # 헤더
    R(s,x+0.15,Y0+0.15,CW-0.3,0.72,P1 if hl else DK,adj=0.12)
    T(s,x+0.35,Y0+0.22,CW-0.6,0.2,[(en,FB,"FFD3E3" if hl else "B9B1B6")],8.5)
    T(s,x+0.35,Y0+0.43,CW-0.6,0.36,[(ko,FB,"FFFFFF")],15)
    # 입력
    iy=Y0+1.02
    if hl:
        for j,fn in enumerate(['pdrn.png','bb.png','oil.png']):
            R(s,x+0.35+j*0.5,iy,0.44,0.44,"FFFFFF",line="F4D3E0",shape=MSO_SHAPE.OVAL)
            s.shapes.add_picture('img/'+fn,I(x+0.39+j*0.5),I(iy+0.04),I(0.36),I(0.36))
        T(s,x+1.95,iy,CW-2.1,0.44,[(inp,FB,BK)],10,anchor=MSO_ANCHOR.MIDDLE)
    else:
        R(s,x+0.35,iy,CW-0.7,0.6,"FFFFFF",line="D9D4D8",adj=0.12)
        chip_=R(s,x+0.5,iy+0.17,0.55,0.24,DK,adj=0.5,text=itag,size=7)
        T(s,x+1.15,iy+0.06,CW-1.6,0.25,[(inp,FB,BK)],10)
        T(s,x+1.15,iy+0.31,CW-1.6,0.22,[(isub,FR,GRAY)],8.5)
    ay=iy+0.66
    line(s,x+CW/2,ay,x+CW/2,ay+0.22,P1 if hl else "9E969B",1.25,arrow=True)
    # 메커니즘
    my=ay+0.28
    R(s,x+0.35,my,CW-0.7,0.72,"FFFFFF",line=P1 if hl else None,adj=0.12)
    T(s,x+0.35,my+0.1,CW-0.7,0.3,[(mech,FB,BK)],13,PP_ALIGN.CENTER)
    T(s,x+0.35,my+0.42,CW-0.7,0.22,[(msub,FR,GRAY)],9,PP_ALIGN.CENTER)
    line(s,x+CW/2,my+0.78,x+CW/2,my+1.0,P1 if hl else "9E969B",1.25,arrow=True)
    # 성과
    oy=my+1.06
    T(s,x+0.2,oy,CW-0.4,0.36,[(out,FB,P1 if hl else BK)],14,PP_ALIGN.CENTER,MSO_ANCHOR.MIDDLE)
    line(s,x+0.4,oy+0.48,x+CW-0.4,oy+0.48,"E9B5C9" if hl else "D9D4D8",0.75)
    T(s,x+0.2,oy+0.56,CW-0.4,0.2,[("KPI",FB,P1 if hl else GRAY)],8,PP_ALIGN.CENTER)
    T(s,x+0.2,oy+0.76,CW-0.4,0.25,[(kpi,FB,BK)],10.5,PP_ALIGN.CENTER)
    if k<2:
        line(s,x+CW+0.03,Y0+0.51,x+CW+G-0.03,Y0+0.51,"9E969B",1.25,arrow=True)
# DATA LOOP
LY=6.0
R(s,0.5,LY,12.33,0.62,"FFFFFF",line=P1,adj=0.18)
R(s,0.7,LY+0.17,1.25,0.28,P1,adj=0.5,text="DATA LOOP",size=8.5)
T(s,2.1,LY,7.5,0.62,[("구매 고객 데이터와 우수 소구점을 다시 ",FB,BK),("신규 고객 발굴",FB,P1),("에 활용",FB,BK)],12,anchor=MSO_ANCHOR.MIDDLE)
T(s,8.6,LY,4.05,0.62,[("RETENTION 구매 데이터 · 소구점 성과 → EXPANSION 타겟 · 소재",FR,GRAY)],8.5,PP_ALIGN.RIGHT,MSO_ANCHOR.MIDDLE)
# 루프 연결선: RETENTION 하단 → 루프 바 / 루프 바 → EXPANSION 하단
xr=0.5+2*(CW+G)+CW/2; xl=0.5+CW/2
line(s,xr,Y0+CH,xr,LY,"9E969B",1.25,arrow=True)
line(s,xl,LY,xl,Y0+CH+0.02,P1,1.25,arrow=True)
for e in s._element.iter(qn('a:effectRef')): e.set('idx','0')
for p_ in s._element.iter(qn('a:p')):
    for e in p_.findall(qn('a:endParaRPr')): p_.remove(e); p_.append(e)
prs.save('메타_오버뷰_3단계.pptx')
