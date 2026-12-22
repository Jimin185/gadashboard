"""PPT_1 최종 제출 전 수정 (GPT 체크리스트 반영)
usage: python3 fix_final.py in.pptx out.pptx"""
import sys, copy
from pptx import Presentation
from pptx.util import Inches as I, Pt
from pptx.oxml.ns import qn
from lxml import etree

IN, OUT = sys.argv[1:3]
prs = Presentation(IN)
S = list(prs.slides)
E = 914400
A = '{http://schemas.openxmlformats.org/drawingml/2006/main}'
log = []

def walk(shs):
    for sh in shs:
        if sh.shape_type == 6: yield from walk(sh.shapes)
        else: yield sh

def set_para_text(para, text):
    rs = para.runs
    rs[0].text = text
    for r in rs[1:]:
        r._r.getparent().remove(r._r)

def find(sl, pred):
    return [sh for sh in walk(sl.shapes) if sh.has_text_frame and pred(sh)]

# ── 0. 투명 텍스트 외곽선(alpha 0) 제거 : 일부 뷰어에서 글자 전체가 투명 처리되는 문제
n0 = 0
for part in S + list(prs.slide_layouts) + list(prs.slide_masters):
    for ln in list(part._element.iter(A + 'ln')):
        par = ln.getparent()
        if par.tag not in (A + 'rPr', A + 'endParaRPr', A + 'defRPr'):
            continue
        al = ln.find(f'.//{A}alpha')
        if al is not None and al.get('val') == '0':
            par.remove(ln); n0 += 1
log.append(f'투명 텍스트 외곽선 제거 {n0}건')

# ── 1. 표지 작업용 문구 교체
for sh in find(S[0], lambda s: s.text_frame.text.strip() == '한국 퍼포먼스 캠페인 한 줄 요약'):
    set_para_text(sh.text_frame.paragraphs[0], '브랜드 캠페인이 만든 관심을 실질적인 상품 구매로 연결하는 국내 퍼포먼스 전략')
    log.append('p1 작업용 문구 교체')

# ── 1-1. 6번 예상 성과 : 연 10억 믹스 기준 재산정 (한스킨_2027_10억_미디어믹스.xlsx 기준 시나리오)
REP6 = {'연간 15억 원 기준의 예상 미디어 성과 및 구매 목표': '연간 10억 원 기준의 예상 미디어 성과 및 구매 목표',
        '2.5억': '1.5억', '238만': '168만', '6.7만': '5.1만',
        '(*연 15억 · 기준 시나리오)': '(* 연 10억 · 청구액 기준 (VAT 별도 · 수수료 포함) · 기준 시나리오, 인지 매체는 구매 산정 제외)'}
for sh in walk(S[5].shapes):
    if not sh.has_text_frame: continue
    t = sh.text_frame.text.strip()
    for para in sh.text_frame.paragraphs:
        pt = para.text.strip()
        if pt in REP6:
            set_para_text(para, REP6[pt])
        elif pt.startswith('노출 2.5억'):
            set_para_text(para, '노출 1.5억 · 유입 168만 · 구매 5.1만 건 기준 시나리오, 집행 실적과 매체 단가에 따라 분기별 재산정')
log.append('p6 10억 기준 재산정')

# ── 2. 17번 tROAS 전환 기준
for sh in find(S[16], lambda s: '월 전환 50건' in s.text_frame.text):
    for para in sh.text_frame.paragraphs:
        if '50건' in para.text:
            set_para_text(para, 'PMax는 전환 극대화로 시작, 월 전환 50건 이상 누적 후 실제 전환 가치 데이터를 확인해 tROAS 전환 여부를 판단합니다. Demand Gen은 목표값 없이 전환 극대화로 운영합니다')
    log.append('p17 tROAS 문구 수정')

# ── 3. 헤더(eyebrow) · 퍼널 배지 통일 : 섹션 번호는 장표 순서(매체) 기준, 배지는 퍼널 단계
H = {
 2: ('01 미디어 전략 · 시장 현황', '미디어 전략'), 3: ('01 미디어 전략 · 성공 공식', '미디어 전략'),
 4: ('01 미디어 전략 · 4대 운영 전략', '미디어 전략'), 5: ('01 미디어 전략 · 콘텐츠 자산', '미디어 전략'),
 6: ('01 미디어 전략 · 예상 성과', '미디어 전략'),
 7: ('02 NOSP · 유튜브 · 브랜드 연계', '인지'), 8: ('02 NOSP · 유튜브 · 시청 맥락 타겟팅', '인지'),
 9: ('03 메타 · OVERVIEW', '전체 퍼널'), 10: ('03 메타 · 파트너십 광고', '고려·방문'),
 11: ('03 메타 · 소재 전략', '고려·방문'), 12: ('03 메타 · 리텐션', '구매'),
 13: ('03 메타 · 리테일 협력광고', '구매'), 14: ('03 메타 · 크리에이터 어필리에이트', '구매'),
 15: ('04 카카오 · 비즈보드', '고려·방문'), 16: ('04 카카오 · 카탈로그 리타겟팅', '구매'),
 17: ('05 구글 · OVERVIEW', '전체 퍼널'), 18: ('05 구글 · 소재 확장', '구매'),
 19: ('05 구글 · GMC 연동', '구매'), 20: ('05 구글 · 상품 피드 결합', '구매'), 21: ('05 구글 · SKU 운영', '구매'),
 22: ('06 네이버 검색 · 운영 구조', '고려·방문'), 23: ('06 네이버 검색 · 상품 경쟁력', '고려·방문'),
 24: ('06 네이버 검색 · 애드부스트', '고려·방문'), 25: ('06 네이버 검색 · 파워링크', '고려·방문'),
 26: ('06 네이버 검색 · 브랜드검색', '고려·방문'),
 27: ('07 측정 · TRACKING STRATEGY', None), 28: ('07 측정 · 데이터 전략', '측정'), 29: ('07 측정 · 운영 의사결정', '측정'),
}
TPL_BADGE = next(sh for sh in S[4].shapes if sh.name == 'Rounded Rectangle 126')
for i, (eb, bd) in H.items():
    sl = S[i - 1]
    ebs = find(sl, lambda s: s.text_frame.text.startswith('PERFORMANCE MEDIA') and s.top < 0.7 * E)
    for sh in ebs:
        set_para_text(sh.text_frame.paragraphs[0], 'PERFORMANCE MEDIA · ' + eb)
    if bd:
        for sh in list(sl.shapes):
            if sh.top < 0.62 * E and sh.left > 11.2 * E and sh.height < 0.4 * E:
                sh._element.getparent().remove(sh._element)
        nb = copy.deepcopy(TPL_BADGE._element)
        sl.shapes._spTree.append(nb)
        b = sl.shapes[-1]
        w = max(0.5, 0.3 + 0.1 * len(bd))
        b.left, b.top, b.width, b.height = I(12.85 - w), I(0.38), I(w), I(0.21)
        set_para_text(b.text_frame.paragraphs[0], bd)
log.append('헤더 · 배지 통일 28장')

# ── 4. 페이지 번호 : 표지 44 기준 연속 번호 (자동 슬라이드 번호 필드 + 시작 번호 44)
for L in prs.slide_layouts:
    for sh in list(L.shapes):
        if not sh.is_placeholder and list(sh._element.iter(A + 'fld')):
            sh._element.getparent().remove(sh._element)      # 배지 아래 '-#-' 중복 번호 제거
FOOT = next(sh for sh in S[1].shapes if sh.has_text_frame and sh.text_frame.text.startswith('HANSKIN'))
def num_box(sl, n, x=11.85, y=7.155):
    el = copy.deepcopy(FOOT._element); sl.shapes._spTree.append(el); b = sl.shapes[-1]
    b.left, b.top, b.width = I(x), I(y), I(1.0)
    p = b.text_frame.paragraphs[0]; p.alignment = 3   # right
    r = p.runs[0]; rpr = copy.deepcopy(r._r.find(A + 'rPr'))
    for rr in p.runs: rr._r.getparent().remove(rr._r)
    run = etree.SubElement(p._p, A + 'r')
    if rpr is not None: run.append(rpr)
    t = etree.SubElement(run, A + 't'); t.text = str(n)
    end = p._p.find(A + 'endParaRPr')
    if end is not None: p._p.remove(end); p._p.append(end)
    return b
for i, sl in enumerate(S, 1):
    for sh in list(walk(sl.shapes)):
        if sh.has_text_frame and sh.top > 6.85 * E and sh.left > 10 * E and sh.text_frame.text.strip().isdigit():
            sh._element.getparent().remove(sh._element)
    if i == 1:
        num_box(sl, 44, 11.94, 7.105)
    elif i != 27:
        num_box(sl, 43 + i)
log.append('페이지 번호 44~72 연속 번호로 통일 (간지 제외)')

# ── 5. 26번 모델 키워드 브랜드검색 검토 추가 + 제목 바 폭 보정
sl = S[25]
for sh in sl.shapes:
    if sh.has_text_frame and sh.text_frame.text.strip() == '비용 효율적인 브랜드검색 선계약':
        sh.width = I(3.9)
el = copy.deepcopy(FOOT._element); sl.shapes._spTree.append(el); b = sl.shapes[-1]
b.left, b.top, b.width, b.height = I(0.41), I(6.42), I(5.3), I(0.4)
tf = b.text_frame; tf.word_wrap = True
p0 = tf.paragraphs[0]
set_para_text(p0, '+ 모델 키워드  한스킨리센느 등 모델 연계 키워드의 브랜드검색 계약 가능 여부 확인')
p0.runs[0].font.size = Pt(8.5); p0.runs[0].font.color.rgb = __import__('pptx').dml.color.RGBColor.from_string('6B6B6B')
p1 = copy.deepcopy(p0._p); tf._txBody.append(p1)
set_para_text(tf.paragraphs[1], '   → 가능 시 모델 캠페인 · 콘텐츠 공개 시점에 맞춰 키워드 POOL 편입 및 소재 연계 검토')
log.append('p26 모델 키워드 검토 문구 추가')

# ── 5-1. 27번 간지 부제 폭 확대 (줄바꿈 겹침 방지)
for sh in S[26].shapes:
    if sh.has_text_frame and sh.top > 3.8 * E and sh.top < 4.5 * E:
        sh.left, sh.width = I(0.9), I(11.53)

# ── 6. 소재 시안 주석 (예시 vs 실증 구분)
NOTE = '* 소재 시안의 할인율 · 효능 수치 · 후기 문구는 예시이며, 집행 시 실증 자료 기준으로 확정'
for i in (7, 11, 12, 15, 18, 20):
    sl = S[i - 1]
    el = copy.deepcopy(FOOT._element); sl.shapes._spTree.append(el); b = sl.shapes[-1]
    b.left, b.top, b.width, b.height = I(5.3), I(7.08), I(6.45), I(0.2)
    b.text_frame.paragraphs[0].alignment = 3
    set_para_text(b.text_frame.paragraphs[0], NOTE)
log.append('소재 시안 주석 6장 (p7·11·12·15·18·20)')

# 17번 'CONSIDERATION' 줄바꿈 방지
for sh in walk(S[16].shapes):
    if sh.has_text_frame and 'CONSIDERATION' in sh.text_frame.text:
        for para in sh.text_frame.paragraphs:
            for r in para.runs:
                if 'CONSIDERATION' in r.text and r.font.size:
                    r.font.size = Pt(r.font.size.pt * 0.85)
prs.save(OUT)
print('\n'.join(log))
