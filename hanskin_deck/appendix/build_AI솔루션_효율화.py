exec(open('../cx/mk.py').read().split("# ───── Slide 1")[0].replace('IMG="img/"','IMG="img/"'))
from pptx.enum.shapes import MSO_SHAPE
BADGE="AI SOLUTION"
def frame2(eb,title,sub,page,note=None):
    s=frame(eb,title,sub,page)
    for sh in s.shapes:
        if sh.has_text_frame and sh.text_frame.text=="AI AGENT": sh.text_frame.paragraphs[0].runs[0].text=BADGE
    if note: T(s,4.6,7.08,7.15,0.2,[(note,FR,LG)],7,PP_ALIGN.RIGHT)
    return s
def pic(s,fn,x,y,w,h):
    p=s.shapes.add_picture(IMG+fn,I(x),I(y),I(w),I(h)); R(s,x,y,w,h,line="E4E0E3",adj=0.03); return p
NOTE="* 화면은 캘리버 서비스 예시 화면 (가상 데이터 · 고객사명 대체) · 메타 · 네이버 연동과 자동 입찰은 매체 승인 후 단계적 적용"
MOD={
 "ad":("Ad Cockpit","Caliber Board","f05.jpg","구글 · 메타 · 네이버 광고를 한 화면에서 보고 조정",
       ["메타 · 구글 · 네이버 SA 성과를 같은 기준으로 한 화면 비교",
        "키워드 순위 하락 · 광고비 대비 구매 0건 등 이상 신호에 입찰 조정 제안",
        "입찰가 · 예산 변경은 담당자 승인 후 반영, 반영 금액 재확인"]),
 "rp":("Monday 9AM","Caliber Report","f07.jpg","매주 월요일 오전 9시, 주간 광고 성적표 자동 발송",
       ["매주 월 09:00 매체별 주간 성과표 + 엑셀 원본 자동 발송",
        "광고비 · 노출 · 클릭 · 구매를 매체별 · 날짜별 추이로 비교",
        "리포트 작성 시간 → 소재 교체 · 예산 재배분 판단에 재투입"]),
 "dp":("Daily Pulse","Caliber Radar","f09.jpg","우리와 경쟁사 소식을 매일 아침 한 화면에",
       ["기초 · 오일 · 비비 카테고리 및 경쟁 브랜드 검색어 매일 수집",
        "경쟁사 메타 · 구글 신규 광고 소재 자동 추적",
        "브랜드 계정 팔로워 성별 · 연령 구성으로 타겟 세그먼트 점검"]),
 "sp":("AI Spotlight","Caliber Search","f14.jpg","챗GPT에 물어봐도 한스킨이 답에 나오도록",
       ["챗GPT 등 AI 검색 답변 내 한스킨 · 대표 제품 노출 진단",
        "공식몰 46개 항목 점검, 먼저 고칠 항목 우선순위 도출",
        "국내 주요 기업 109곳 평균 (64점) 대비 위치 확인"]),
 "bf":("Brief to Feed","Caliber Studio","f12.jpg","요청서 한 장으로 배너 · SNS 콘텐츠까지",
       ["요청서 1장으로 시즌 · 프로모션 이미지 · SNS 문구 초안 제작",
        "채널별 콘텐츠 보관함에서 제작 · 검토 상태 일괄 관리",
        "소재 변주안 상시 확보 → 주간 하위 30% 소재 교체 주기 유지"]),
 "ci":("Creator Index","Caliber Cast","f16.jpg","크리에이터 협업 결과를 다음 캠페인의 기준으로",
       ["파트너십 광고 후보를 플랫폼 · 규모 · 반응률로 선별",
        "게시물 링크 입력만으로 반응 성과 자동 집계",
        "형식별 단가 · 성과 누적 → 다음 섭외 · 광고 전환 기준"]),
}
GROUPS=[("운영 자동화","OPERATION",["ad","rp"]),("시장 · 검색 분석","INSIGHT",["dp","sp"]),("콘텐츠 · 크리에이터","CONTENTS",["bf","ci"])]

# ───── A-1 개요
s=frame2("APPENDIX · AI SOLUTION · CALIBER",
   [("자회사 ",FB,BK),("캘리버 AI 솔루션",FB,P1),("으로 운영 · 분석 · 제작 업무 효율화",FB,BK)],
   "크리에이팁 AI 자회사 캘리버의 자체 개발 솔루션 중 한스킨 퍼포먼스 운영에 바로 쓰는 6개 모듈 선별 적용","A-1",NOTE)
cw=3.95; gap=(12.33-3*cw)/2
for g,(gn,ge,ks) in enumerate(GROUPS):
    x=0.5+g*(cw+gap)
    R(s,x,1.68,cw,0.36,BK if g!=0 else P1,adj=0.3)
    T(s,x+0.18,1.68,cw-0.3,0.36,[(ge,FB,"F7A6C4" if g==0 else LG),("   "+gn,FB,"FFFFFF")],10.5,anchor=MSO_ANCHOR.MIDDLE)
    for k,key in enumerate(ks):
        n,sub,img,one,_=MOD[key]; y=2.17+k*2.12
        R(s,x,y,cw,2.0,"FFFFFF",line="E4E0E3",adj=0.05)
        pic(s,img,x+0.1,y+0.1,cw-0.2,(cw-0.2)/2.45)
        T(s,x+0.15,y+1.7,cw-0.3,0.25,[(n,FB,P1),("  "+sub,FR,GRAY)],11)
R(s,0.5,6.45,12.33,0.45,P1,adj=0.25)
T(s,0.75,6.45,11.9,0.45,[("반복 업무는 AI가 처리, 운영 인력은 예산 재배분 · 소재 판단 등 ",FB,"FFFFFF"),("성과를 바꾸는 의사결정",FB,"FFFFFF"),("에 집중",FB,"FFFFFF")],12,anchor=MSO_ANCHOR.MIDDLE)

# ───── A-2~4 상세
TIT={0:([("매체 성과 확인 · 입찰 조정 · 주간 리포트를 ",FB,BK),("자동화",FB,P1)],
         "매체별 관리 화면을 오가며 숫자를 옮기던 일을 한 화면 · 정해진 시간 자동 발송으로 전환",
         "확인 · 집계 업무 시간을 줄이고, 이상 신호에는 당일 대응"),
     1:([("경쟁사 · 검색 · AI 답변까지 ",FB,BK),("시장 신호를 매일 수집",FB,P1)],
         "검색어 · 경쟁사 광고 · SNS 반응을 매일 모으고, AI 검색 시대의 브랜드 노출까지 점검",
         "시장 수요가 움직이는 시점을 먼저 확인하고 검색 · 소재 운영에 선반영"),
     2:([("소재 제작 · 크리에이터 관리 속도를 높여 ",FB,BK),("테스트 주기 단축",FB,P1)],
         "요청서 기반 콘텐츠 제작과 크리에이터 성과 장부로 소재 공급과 섭외 판단을 빠르게",
         "더 많은 소재를 더 빨리 테스트하고, 성과가 검증된 크리에이터에 예산 집중")}
W=6.04
for g,(gn,ge,ks) in enumerate(GROUPS):
    tt,sub,msg=TIT[g]
    s=frame2(f"APPENDIX · AI SOLUTION · {ge}",tt,sub,f"A-{g+2}",NOTE)
    for c,key in enumerate(ks):
        n,sb,img,one,apps=MOD[key]; x=0.5+c*(W+0.25)
        R(s,x,1.68,0.3,0.3,P1,shape=MSO_SHAPE.OVAL,text=str(c+1),size=10)
        T(s,x+0.42,1.66,W-0.5,0.34,[(n,FB,P1),("  "+sb,FR,GRAY)],16,anchor=MSO_ANCHOR.MIDDLE)
        T(s,x,2.08,W,0.28,[(one,FB,BK)],11.5)
        pic(s,img,x,2.45,W,W/2.45)
        y=2.45+W/2.45+0.15
        R(s,x,y,W,1.22,P3,adj=0.06)
        T(s,x+0.2,y+0.13,1.4,0.22,[("HANSKIN 적용",FB,P1)],9)
        for k,a in enumerate(apps):
            yy=y+0.4+k*0.26
            R(s,x+0.22,yy+0.07,0.08,0.08,P1,shape=MSO_SHAPE.OVAL)
            T(s,x+0.42,yy,W-0.6,0.25,[(a,FR,BK)],10.5)
    R(s,0.5,6.45,12.33,0.45,P1,adj=0.25)
    T(s,0.75,6.45,11.9,0.45,[(msg,FB,"FFFFFF")],12,anchor=MSO_ANCHOR.MIDDLE)
for sl in prs.slides:
    for e in sl._element.iter(qn('a:effectRef')): e.set('idx','0')
prs.save("AI_Appendix_캘리버_AI솔루션_효율화.pptx")
