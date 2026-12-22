exec(open('../cx/mk.py').read().split("# ───── Slide 1")[0])
from pptx.enum.shapes import MSO_SHAPE, MSO_CONNECTOR
BK2="28232A"; SUBC="6B6B6B"; BD="E4E0E3"; DK="2B2628"; GB="F4F3F4"
def line(s,x1,y1,x2,y2,col="C9C2C7",w=1.0,arrow=False,dash=False):
    c=s.shapes.add_connector(MSO_CONNECTOR.STRAIGHT,I(x1),I(y1),I(x2),I(y2));c.line.color.rgb=RGBColor.from_string(col);c.line.width=Pt(w)
    ln=c.line._get_or_add_ln()
    if dash: d=etree.SubElement(ln,qn('a:prstDash')); d.set('val','sysDot')
    if arrow: te=etree.SubElement(ln,qn('a:tailEnd')); te.set('type','triangle')
    return c
def P(s,fn,x,y,w,h): return s.shapes.add_picture('img/'+fn,I(x),I(y),I(w),I(h))
s=prs.slides.add_slide(prs.slide_layouts[6])
T(s,0.5,0.41,9,0.18,[("PERFORMANCE MEDIA · 현황 진단",FB,P1)],9)
T(s,0.5,0.62,12.33,0.52,[("한스킨의 구매 전환 확대를 위한 ",FB,BK2),("3대 개선 과제",FB,P1)],24,anchor=MSO_ANCHOR.MIDDLE)
T(s,0.5,1.17,12.33,0.3,[("광고 소재 · 광고 지면 · 판매 접점에서 확인되는 개선 필요 영역",FR,SUBC)],12)
bt="현황 진단"; bw=max(0.5,0.3+0.1*len(bt)); R(s,12.85-bw,0.38,bw,0.21,P1,adj=0.5,text=bt,size=7)
T(s,0.5,7.08,6,0.2,[("HANSKIN · PERFORMANCE MEDIA PROPOSAL 2027",FR,LG)],7)

G=0.25; CW=(12.33-2*G)/3; Y0=1.7
cols=[("광고 소재 및 상품군 편중","PDRN 광채세럼 중심의 상품 및 유사 소구점 반복","제품군 · 소구점별 광고 소재 다변화"),
      ("콘텐츠와 상품 구매 간 연결 강화","콘텐츠에서 개별 상품 구매로 연결되는 접점 제한","파트너십 광고 + 상품 카탈로그 결합, 상품별 구매 행동 데이터 활용"),
      ("공식몰 직접 판매 접점 확대","외부 유통채널 중심의 상품 노출, 공식몰 판매 접점 확대 필요","GMC 상품 피드 활성화 및 네이버 기존 상품 DB 활용 확대")]
IY=Y0+0.62; IH=2.92
for k,(t,prob,fix) in enumerate(cols):
    x=0.5+k*(CW+G)
    T(s,x,Y0,0.6,0.45,[(f"0{k+1}",FB,P1)],20,anchor=MSO_ANCHOR.MIDDLE)
    T(s,x+0.55,Y0,CW-0.55,0.45,[(t,FB,BK)],15,anchor=MSO_ANCHOR.MIDDLE)
    line(s,x,Y0+0.52,x+CW,Y0+0.52,BK,1.25)
    R(s,x,IY,CW,IH,GB,adj=0.04)
    R(s,x+0.15,IY+0.14,0.62,0.22,DK,adj=0.5,text="AS-IS",size=7.5)
    # 문제점
    py=IY+IH+0.14
    T(s,x,py,0.7,0.22,[("문제점",FB,P1)],9)
    T(s,x,py+0.24,CW,0.5,[(prob,FB,BK)],12,ls=1.15)
    fy=py+0.86
    R(s,x,fy,CW,0.5,P3,adj=0.15)
    T(s,x+0.15,fy,0.85,0.5,[("개선 방향",FB,P1)],8.5,anchor=MSO_ANCHOR.MIDDLE)
    T(s,x+0.95,fy,CW-1.05,0.5,[(fix,FR,BK)],9,anchor=MSO_ANCHOR.MIDDLE,ls=1.1)
# ① 소재 3개
x=0.5; sz=1.17; gap=(CW-0.3-3*sz)/2; yy=IY+0.5
tags=["물복숭아 광채","속광 메이크업","1+1 특가"]
for j in range(3):
    xx=x+0.15+j*(sz+gap)
    P(s,f"as{j+1}.jpg",xx,yy,sz,sz)
    R(s,xx,yy+sz+0.08,sz,0.24,"FFFFFF",line="F4D3E0",adj=0.5,text="PDRN 광채세럼",size=7.5,col=P1)
    T(s,xx-0.05,yy+sz+0.34,sz+0.1,0.2,[(tags[j],FR,GRAY)],8,PP_ALIGN.CENTER)
by=yy+sz+0.66
line(s,x+0.15+sz/2,by,x+CW-0.15-sz/2,by,P1,1.25)
for j in range(3): line(s,x+0.15+sz/2+j*(sz+gap),by-0.08,x+0.15+sz/2+j*(sz+gap),by,P1,1.25)
T(s,x+0.15,by+0.08,CW-0.3,0.3,[("동일 상품 · 광채 계열 소구 반복",FB,P1)],10.5,PP_ALIGN.CENTER)
# ② 메타 기존 광고
x=0.5+(CW+G); ih=IH-0.5; iw=ih*506/(1097*0.76); ix=x+0.3; iy=IY+0.4
P(s,"meta_now.jpg",ix,iy,iw,ih); R(s,ix,iy,iw,ih,line=BD,shape=MSO_SHAPE.RECTANGLE)
cta=iy+ih*(0.62/0.76)
R(s,ix+0.08,cta-0.14,iw*0.72,0.28,line=P1,adj=0.2).line.width=Pt(1.75)
cx_=ix+iw+0.2
line(s,ix+0.08+iw*0.72,cta,cx_,cta,P1,1,dash=True)
T(s,cx_+0.05,cta-0.42,CW-(cx_-x)-0.15,0.84,[[("'더 알아보기' 단일 링크",FB,P1)],[("콘텐츠 시청 후 상품 선택 단계 별도 필요",FR,BK)]],9,anchor=MSO_ANCHOR.MIDDLE,ls=1.2)
T(s,cx_+0.05,iy+0.05,CW-(cx_-x)-0.15,0.5,[[("한스킨 공식 계정",FB,BK)],[("기존 릴스 광고 화면",FR,GRAY)]],8.5,ls=1.15)
# ③ 구글 검색 결과
x=0.5+2*(CW+G); iw=ih*1080/(2340*0.84); ix=x+0.3
P(s,"google_now.jpg",ix,iy,iw,ih); R(s,ix,iy,iw,ih,line=BD,shape=MSO_SHAPE.RECTANGLE)
sy_=iy+ih*((0.777-0.06)/0.84)
R(s,ix+0.02,sy_-0.07,iw-0.04,0.15,line=P1,adj=0.2).line.width=Pt(1.75)
cx_=ix+iw+0.2
line(s,ix+iw-0.02,sy_,cx_,sy_,P1,1,dash=True)
T(s,cx_+0.05,sy_-0.42,CW-(cx_-x)-0.15,0.84,[[("판매처 · 외부 유통채널",FB,P1)],[("공식몰 상품 노출 확인 필요",FR,BK)]],9,anchor=MSO_ANCHOR.MIDDLE,ls=1.2)
T(s,cx_+0.05,iy+0.05,CW-(cx_-x)-0.15,0.5,[[("'한스킨 클렌징오일'",FB,BK)],[("Google 검색 결과",FR,GRAY)]],8.5,ls=1.15)
T(s,0.5,6.82,12.33,0.18,[("* 기존 광고 소재 · 광고 화면 · 검색 결과 캡처 예시 기준이며, 계정 설정 및 연동 현황은 확인 후 반영",FR,LG)],7.5)
for e in s._element.iter(qn('a:effectRef')): e.set('idx','0')
for p_ in s._element.iter(qn('a:p')):
    for e in p_.findall(qn('a:endParaRPr')): p_.remove(e); p_.append(e)
prs.save('현황진단_3대과제.pptx')
