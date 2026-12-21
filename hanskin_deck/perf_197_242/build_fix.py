"""한스킨 국내 퍼포먼스 197~242 워딩·순서 개선
usage: python3 fix.py in.pptx out.pptx
"""
import sys, copy, re
from pptx import Presentation
from pptx.util import Inches as I, Pt
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.oxml.ns import qn
from lxml import etree

IN, OUT = sys.argv[1:3]
prs = Presentation(IN)
S = list(prs.slides)               # 원래 순서 (S[0] = 원본 197)
PINK, DARK, GRAY, LG, P2, P3 = "EE3D7A", "28232A", "6B6B6B", "F1F1F1", "FDE8F0", "FFF2F6"
FB, FR = "Paperlogy 7 Bold", "Paperlogy 4 Regular"


def walk(shapes):
    for sh in shapes:
        if sh.shape_type == 6:
            yield from walk(sh.shapes)
        else:
            yield sh


def by_id(sl, sid):
    for sh in walk(sl.shapes):
        if sh.shape_id == sid:
            return sh
    raise KeyError((sl, sid))


def tshape(sl, kind):
    """kind: eyebrow / title / sub"""
    best = None
    for sh in sl.shapes:
        if not sh.has_text_frame or not sh.text_frame.text.strip():
            continue
        t, w, tx = sh.top / 914400, sh.width / 914400, sh.text_frame.text
        if kind == "eyebrow" and tx.startswith("PERFORMANCE MEDIA"):
            return sh
        if kind == "title" and 0.55 <= t <= 0.75 and w > 11:
            return sh
        if kind == "sub" and 1.05 <= t <= 1.3 and w > 11:
            best = sh
    return best


def em(text):
    w = 0
    for ch in text:
        if ch == " ":
            w += 0.33
        elif ch in "·,.‘’'()/":
            w += 0.36
        elif ord(ch) < 128:
            w += 0.62
        else:
            w += 1.0
    return w


def set_runs(sh, segs, size=None, keep_paras=False):
    """segs: [(text, color|None)]  첫 run 서식을 유지하며 텍스트 교체"""
    txb = sh.text_frame._txBody
    ps = txb.findall(qn("a:p"))
    p0 = ps[0]
    r0 = None
    for p in ps:
        r0 = p.find(qn("a:r"))
        if r0 is not None:
            break
    rpr = copy.deepcopy(r0.find(qn("a:rPr"))) if r0 is not None else etree.Element(qn("a:rPr"))
    for p in ps[1:]:
        txb.remove(p)
    for el in list(p0):
        if el.tag in (qn("a:r"), qn("a:br"), qn("a:fld")):
            p0.remove(el)
    end = p0.find(qn("a:endParaRPr"))
    for text, col in segs:
        r = etree.Element(qn("a:r"))
        rp = copy.deepcopy(rpr)
        for k in ("err", "dirty"):
            rp.attrib.pop(k, None)
        if size:
            rp.set("sz", str(int(size * 100)))
        if col:
            sf = rp.find(qn("a:solidFill"))
            if sf is None:
                sf = etree.SubElement(rp, qn("a:solidFill"))
                rp.remove(sf); rp.insert(0 if rp.find(qn("a:ln")) is None else 1, sf)
            for c in list(sf):
                sf.remove(c)
            etree.SubElement(sf, qn("a:srgbClr")).set("val", col)
        r.append(rp)
        etree.SubElement(r, qn("a:t")).text = text
        if end is not None:
            end.addprevious(r)
        else:
            p0.append(r)


def set_para(sh, idx, text):
    """paragraph idx의 run들을 첫 run 서식으로 합쳐 텍스트 교체"""
    p = sh.text_frame.paragraphs[idx]
    rs = p.runs
    rs[0].text = text
    for r in rs[1:]:
        r._r.getparent().remove(r._r)


def title(sl, segs, maxw=12.33):
    sh = tshape(sl, "title")
    segs = [(t, PINK if h else None) for t, h in segs]
    full = "".join(t for t, _ in segs)
    size = 28
    while em(full) * size / 72 > maxw - 0.15 and size > 22:
        size -= 1
    set_runs(sh, segs, size=size)
    sh.width = I(12.33)
    return size


def sub(sl, text):
    sh = tshape(sl, "sub")
    set_runs(sh, [(text, None)])
    return sh


def eyebrow(sl, text):
    set_runs(tshape(sl, "eyebrow"), [(text, None)])


def badge(sl, text):
    for sh in sl.shapes:
        if sh.has_text_frame and sh.top < I(0.5) and sh.left > I(11.5):
            set_runs(sh, [(text, None)])
            return


def em_parts(s):  # 'a**b**c' -> [(a,0),(b,1),(c,0)]
    out = []
    for k, part in enumerate(s.split("**")):
        if part:
            out.append((part, k % 2 == 1))
    return out


# ───────────────────────── 공통 도형 헬퍼 (신규 장표) ─────────────────────────
def tb(sl, x, y, w, h, segs, size=11, font=FR, color=DARK, align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.TOP, ls=None):
    s = sl.shapes.add_textbox(I(x), I(y), I(w), I(h))
    tf = s.text_frame; tf.word_wrap = True
    tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
    tf.vertical_anchor = anchor
    paras = segs if isinstance(segs, list) and segs and isinstance(segs[0], list) else [segs]
    for i, pseg in enumerate(paras):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.alignment = align
        if ls:
            p.line_spacing = ls
        if isinstance(pseg, str):
            pseg = [(pseg, font, color)]
        for t, f, c in pseg:
            r = p.add_run(); r.text = t
            r.font.size = Pt(size); r.font.name = f
            r.font.color.rgb = RGBColor.from_string(c)
            rp = r._r.get_or_add_rPr()
            ea = etree.SubElement(rp, qn("a:ea")); ea.set("typeface", f)
    return s


def rr(sl, x, y, w, h, fill=None, line=None, lw=0.75, shape=MSO_SHAPE.ROUNDED_RECTANGLE, adj=0.12):
    s = sl.shapes.add_shape(shape, I(x), I(y), I(w), I(h))
    if shape == MSO_SHAPE.ROUNDED_RECTANGLE:
        s.adjustments[0] = adj
    if fill:
        s.fill.solid(); s.fill.fore_color.rgb = RGBColor.from_string(fill)
    else:
        s.fill.background()
    if line:
        s.line.color.rgb = RGBColor.from_string(line); s.line.width = Pt(lw)
    else:
        s.line.fill.background()
    s.shadow.inherit = False
    st = s._element.find(qn("p:style"))
    if st is not None:
        s._element.remove(st)
    return s


def label(s, text, size=10, color="FFFFFF", font=FB, align=PP_ALIGN.CENTER):
    tf = s.text_frame; tf.word_wrap = True
    tf.margin_left = tf.margin_right = I(0.06); tf.margin_top = tf.margin_bottom = 0
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    lines = text.split("\n")
    for i, ln in enumerate(lines):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.alignment = align
        r = p.add_run(); r.text = ln
        r.font.size = Pt(size); r.font.name = font; r.font.color.rgb = RGBColor.from_string(color)
        etree.SubElement(r._r.get_or_add_rPr(), qn("a:ea")).set("typeface", font)
    return s


TPL = S[3]          # 원본 200 : eyebrow/title/sub/badge 템플릿
FOOT = next(sh for sh in S[1].shapes if sh.has_text_frame and sh.text_frame.text.startswith("HANSKIN"))
LAY = S[1].slide_layout


def new_slide(eb, tsegs, subtext, bdg):
    sl = prs.slides.add_slide(LAY)
    for ph in list(sl.placeholders):
        ph._element.getparent().remove(ph._element)
    for sh in TPL.shapes:
        if sh.has_text_frame and (sh.top < I(1.4)):
            sl.shapes._spTree.append(copy.deepcopy(sh._element))
    sl.shapes._spTree.append(copy.deepcopy(FOOT._element))
    eyebrow(sl, eb); title(sl, tsegs); sub(sl, subtext); badge(sl, bdg)
    return sl


# ───────────────────────── 1. 장표별 워딩 ─────────────────────────
E = "PERFORMANCE MEDIA · "
W = {
 0: ("01 미디어 전략 · 시장 변화", "뷰티 퍼포먼스의 핵심 변화, **콘텐츠·커머스·고객 데이터**의 연계",
     "할인·성분 나열형 소재에서 크리에이터 실사용 콘텐츠, 리테일 지면 연계, 행동 이력 기반 재접촉으로 성과 공식 이동"),
 1: ("01 미디어 전략 · IMC 연계", "브랜드 캠페인 콘텐츠와 인플루언서 자산의 **광고 활용 가치 확대**",
     "인플루언서 1,276명 · 유가 콘텐츠 712건 중 성과·브랜드 적합성 기준 우수 콘텐츠 선별, 2차 활용권(80건 확보 계획) 계약 범위 내 광고 소재화"),
 2: ("01 미디어 전략 · 매체 역할", "인지부터 구매 이후까지, **고객 여정별 매체 역할** 구체화",
     "상위 유입 확대 위주의 선형 퍼널 대신 구매·참여·추천 사이클 기준으로 매체별 역할과 KPI 분리"),
 3: ("01 미디어 전략 · 운영 구조", "신규 수요 발굴·구매 전환·재구매를 연결하는 **국내 미디어 운영 구조**",
     "인지 매체의 검색·반응 신호는 고려 단계 모수로, 구매 데이터는 유사 타겟 시드로 재활용하는 순환 구조"),
 4: ("01 미디어 전략 · 목표", "연간 **15억 원** 기준의 예상 미디어 성과 및 구매 목표",
     "노출 2.5억 · 유입 238만 · 구매 6.7만 건 기준 시나리오, 집행 실적과 매체 단가에 따라 분기별 재산정"),
 5: ("02 인지 · NOSP · 유튜브", "**주요 런칭 및 판매 시즌**에 집중하는 브랜드 대세감 확보 전략",
     "NOSP 보장형은 상시 집행이 아닌 런칭·기획전 시점에 집중, 집행 전·당일·이후 GFA·브랜드검색·기획전 광고로 관심층 회수"),
 6: ("02 인지 · NOSP · 유튜브", "NOSP 집행 전후 **검색·성과형 광고 연계**를 통한 캠페인 효과 확대",
     "집행 전 GFA로 관심 모수 확보 → 당일 브랜드검색·기획전 랜딩 연결 → 이후 반응 모수 GFA 리타겟팅"),
 7: ("02 인지 · NOSP · 유튜브", "PPL 콘텐츠를 활용한 **유튜브 광고 접점 및 소재 활용** 확대",
     "PPL 영상 → 크리에이터 명의 인스트림 광고 → 쇼츠 파트너십 광고, 동일 영상으로 세 번 접촉 (광고 사용은 계약 범위 내)"),
 8: ("02 인지 · NOSP · 유튜브", "크리에이터 콘텐츠 시청 접점을 활용한 **고관여 타겟 도달**",
     "PPL 채널·관련 동영상 게재위치 + 공식몰 구매자 유사·뷰티 관심 타겟 조합, 지면 독점이 아닌 시청 맥락 기반 노출"),
 9: ("03 고려·방문 · 브랜드검색", "상품 및 프로모션별 **브랜드검색 소재·랜딩** 최적화",
     "시즌·프로모션·주력 상품별 소재와 랜딩을 분리 세팅, CTR·전환율 비교 결과로 다음 시즌 소재 선정"),
 10: ("03 고려·방문 · 브랜드검색", "검색량 추이를 반영한 **브랜드검색 계약 시점** 및 키워드 운영 최적화",
      "전년 동기 검색량 저점 시기 3개월 단위 선계약, 브랜드·제품 키워드 POOL의 PC·MO 반영 여부 사전 점검"),
 14: ("04 메타 · OVERVIEW", "신규 고객 발굴은 **넓게**, 구매 전환은 **상품·행동 데이터 기반**으로 정교하게",
      "EXPANSION·CONVERSION·RETENTION 구조, 행동 데이터는 상품 단위로 나누되 광고그룹은 전환이 충분히 쌓이는 단위로 통합"),
 11: ("04 메타 · EXPANSION", "크리에이터의 신뢰도와 광고 도달을 결합한 **신규 고객 확보**",
      "크리에이터 명의 파트너십 광고 + Broad·유사 타겟 도달로 미구매 고객의 자사몰 상품 페이지 유입 확보"),
 12: ("04 메타 · CONVERSION", "파트너십 소재와 상품 컬렉션을 활용한 **구매 동선 단축**",
      "크리에이터 영상 하단에 상품 컬렉션 연결, 영상 시청에서 상품 상세 진입까지 한 단계로 축소"),
 13: ("04 메타 · 소재 전략", "뷰티 업종 우수 소재의 **소구점별 성과 분석** 및 한스킨 소재 전략 반영",
      "할인·1+1·모델컷·제품컷 등 소구점별 성과 비교 → 상위 소구점 우선 제작, 하위 소구점은 첫 장면·문구 교체 후 재검증"),
 15: ("04 메타 · 캠페인 구조", "신규 모수 확장과 **고관여 고객 전환**을 병행하는 캠페인 구조",
      "구매·VIP 모수는 유사 타겟 시드로 신규 확장, 고려·구매 모수는 제품 × 퍼널 단위로 전환 관리"),
 16: ("04 메타 · CONVERSION", "제품별 행동 모수 구축을 통한 **장바구니·미구매 고객** 구매 유도",
      "픽셀·CAPI 상품 ID와 카탈로그 상품 ID 일치 → 제품 세트별 조회·담기·구매 모수 구축, 광고그룹은 전환이 충분한 세트 단위로 통합"),
 17: ("04 메타 · RETENTION", "구매 횟수·금액·최근 구매일에 따른 **고객별 운영 전략** 차등화",
      "자사몰 고객 목록(CRM) + 픽셀·CAPI 구매 이벤트로 VIP·1회 구매·휴면 고객 구분, 등급별 메시지와 예산 역할 분리"),
 18: ("04 메타 · RETENTION", "제품별 사용 주기를 반영한 **재구매 및 교차 구매** 설계",
      "신규 캠페인은 구매자 제외, 리텐션 캠페인은 구매 후 D+7~30 교차 구매 · D+30~90 재구매 시점별 소재 교체"),
 19: ("04 메타 · 리테일 연계", "자사몰에서 축적한 고객 접점의 **리테일 협력광고** 활용",
      "올리브영·무신사 협력광고 집행 시 한스킨 반응 고객 기반 타겟 활용 검토, 공유 범위·방식은 매체·리테일사 정책 확인 후 적용"),
 20: ("04 메타 · 어필리에이트", "**매출 기여도가 검증된** 크리에이터 중심의 어필리에이트 운영",
      "크리에이터별 전용 링크·쿠폰 코드로 셀트리온몰 매출 추적, 취소·반품 제외 실결제 기준 정산 및 광고 전환과 중복 집계 방지"),
 21: ("04 메타 · 틱톡", "메타·틱톡의 **콘텐츠 소비 특성**을 반영한 소재 전략 차별화",
      "메타는 상품·행동 데이터 기반 타겟 매칭, 틱톡은 첫 3초 후킹과 9:16 세로 숏폼 중심으로 소재 문법 분리"),
 23: ("05 카카오 · OVERVIEW", "비즈보드·카탈로그·채널 메시지 중심의 **카카오 운영 집중도** 강화",
      "운영 규모를 고려해 광고그룹 세분화 대신 3개 상품에 집중, 비즈보드는 유입 · 카탈로그는 상품 재노출 · 채널 메시지는 재구매"),
 24: ("05 카카오 · 비즈보드", "고객의 **구매 단계별**로 차별화하는 카카오톡 광고 메시지",
      "카카오톡 채팅탭 상단 비즈보드에 방문·상품 조회·장바구니·구매 단계별 문구와 혜택을 다르게 노출"),
 25: ("05 카카오 · 카탈로그", "상품 조회 및 장바구니 이력에 따른 **미구매 고객 재접촉**",
      "공식몰 상품 카탈로그 연동, 조회·장바구니 상품을 카카오톡 지면에 다시 노출해 개별 상품 상세로 연결"),
 26: ("05 카카오 · 채널 메시지", "프로모션 및 구매 주기에 맞춘 **자사몰 재방문·재구매** 유도",
      "채널 친구 대상 기획전·연말결산 알림과 구매 주기 도래 고객 메시지 발송, 첫 구매·재구매 쿠폰으로 재방문 연결"),
 27: ("06 구글 · OVERVIEW", "영상 노출 채널을 넘어, Google을 **한스킨 공식몰 판매 채널**로 확장",
      "콘텐츠 활용 → Demand Gen 신규 수요 → GMC 상품 피드 연동 → SKU별 PMax 확장 → 고객 가치 기반 최적화 순서로 구축"),
 28: ("06 구글 · 소재", "메타 및 인플루언서 우수 콘텐츠의 **Google 광고 소재** 확장",
      "메타에서 검증된 소구점과 인플루언서 콘텐츠를 유튜브·Shorts·Demand Gen 규격으로 변주, 소재 유형별 구매 기여도 검증"),
 29: ("06 구글 · 소재", "크리에이터 영상의 **광고 활용권 확보** 및 전환형 에셋 운영",
      "광고 사용 권리·기간은 크리에이터 계약에 명시, 크리에이터 채널 연결 광고로 PMax·Demand Gen 에셋 활용"),
 30: ("06 구글 · Demand Gen", "검색 이전의 잠재 구매층 발굴, **Demand Gen**을 통한 신규 수요 확보",
      "아직 한스킨을 검색하지 않은 뷰티 관심층에 Shorts·Discover·Gmail로 제품 노출, 신규 고객 CPA 검증 후 상시 운영 전환"),
 31: ("06 구글 · GMC", "GMC 연동을 통한 한스킨 공식몰의 **Google 상품 판매 접점** 확보",
      "공식몰 상품 피드 등록(정기 피드 업로드 또는 API 연동) → 가격·재고 갱신 주기 관리 → 쇼핑 탭·PMax 상품 광고에 공식몰 상품 노출"),
 32: ("06 구글 · 상품 피드", "콘텐츠와 상품 피드의 결합으로 **상품 상세 진입**까지의 구매 동선 단축",
      "콘텐츠 시청 → 자사몰 접속 → 상품 탐색 단계를 콘텐츠 시청 → 상품 상세로 축소, 콘텐츠별 연계 상품 매칭 A/B 검증"),
 33: ("06 구글 · PMax", "매출·마진·성장성에 따른 **SKU별 투자 우선순위** 차등화",
      "HERO는 예산 집중 · GROWTH는 테스트 예산으로 발굴 · PROMOTION은 객단가 확대, GMC 맞춤 라벨로 전환이 충분한 단위 운영"),
 34: ("06 구글 · 고객 가치", "단기 ROAS가 아닌 **신규 획득 비용·재구매 가치** 기준의 D2C 최적화",
      "신규 고객 비중 · nCAC · 첫 구매 객단가 · 30·60·90일 재구매율로 입찰·예산 판단, 신규 고객 가치 설정은 데이터 확보 후 적용"),
 35: ("07 네이버 검색 · OVERVIEW", "**쇼핑검색** 중심의 판매 효율 확보, **애드부스트**로 검증 상품의 판매 규모 확대",
      "상품 판매 중심 사업 목표에 맞춰 쇼핑검색에 예산 우선 배분, 애드부스트는 검증 SKU 확장 · 파워링크는 고민·성분·시즌 검색 확보"),
 36: ("07 네이버 검색 · 쇼핑검색", "상품 비교가 활발한 뷰티 시장, **상품 자체의 구매 경쟁력** 확보",
      "방문은 늘고 전환율·객단가는 낮아진 시장, 상품명·대표 이미지·가격·리뷰 등 비교 화면의 선택 요소 우선 정비"),
 37: ("07 네이버 검색 · 쇼핑검색", "쇼핑검색 **SKU별 경쟁력 진단** 및 예산 증액 대상 선별",
      "상품 정보·카테고리 기반 자동 매칭 구조, 상품 정보 정비 → SKU별 ROAS·CVR 진단 → 우수 SKU 예산 증액 및 애드부스트 후보 선정"),
 38: ("07 네이버 검색 · 애드부스트", "애드부스트, 전 상품 일괄 투입이 아닌 **판매 경쟁력이 검증된 SKU** 중심 확장",
      "타겟·지면 탐색은 AI, 학습 상품 선정은 대행사 판단, 쇼핑검색에서 검증된 HERO 상품부터 투입 후 GROWTH 상품 순차 확대"),
 39: ("07 네이버 검색 · 파워링크", "쇼핑검색을 보완하는 **고민·성분·기능별 파워링크** 운영",
      "상품명으로 잡히지 않는 고민·성분·효능·시즌 검색 의도를 6단계로 구분, 단계별 매체·입찰·랜딩 분리"),
 41: ("07 네이버 검색 · 파워링크", "**실제 구매 검색어**를 기반으로 한 신규 키워드 발굴 및 검증",
      "쇼핑검색 실구매 검색어·콘텐츠 관심 키워드·검색 트렌드로 POOL 확장, 검색량·연관성·경쟁도·실제 전환 기준 테스트 후 편입"),
 42: ("07 네이버 검색 · 파워링크", "검색 의도별 **T&D·랜딩 차별화**를 통한 유입 이후 구매 전환 개선",
      "브랜드·제품·혜택 검색 의도별 문안 분리, 그룹당 2개 이상 문안 A/B와 의도별 랜딩(기획전·상품 상세) 연결"),
 43: ("07 네이버 검색 · 파워링크", "상품·가격·구매 혜택을 반영한 **검색 확장소재** 최적화",
      "파워링크 이미지·추가제목·서브링크·가격링크에 주력 상품·가격·혜택 정보 노출, 검색 결과 내 노출 영역 확대"),
 45: ("08 측정 · 데이터 전략", "매체·자사몰·시장 데이터를 통합한 **상시 성과 분석 체계** 구축",
      "매체별 광고 성과부터 자사몰 구매 행동, 경쟁사·리테일 시장 동향까지 내·외부 데이터 통합 모니터링"),
}
FIT = {}
for k, (eb, tt, st) in W.items():
    sl = S[k]
    eyebrow(sl, E + eb)
    FIT[k] = title(sl, em_parts(tt))
    sub(sl, st)

# 197: 배지 추가 (다른 도입부 장표와 통일)
bd = next(sh for sh in S[1].shapes if sh.has_text_frame and sh.text_frame.text == "미디어 전략")
S[0].shapes._spTree.append(copy.deepcopy(bd._element))
# 216(리테일 연계) 배지 유지, Appendix 표기 제거 완료

# ───────────────────────── 2. 본문 정확성 수정 ─────────────────────────
# 198 : 콘텐츠 자산 수치
set_para(by_id(S[1], 98), 0, "인플루언서 콘텐츠"); set_para(by_id(S[1], 99), 0, "1,276명 · 유가 콘텐츠 712건")
set_para(by_id(S[1], 104), 0, "매니페스토 필름 · 시즌 KV")
# 204 : 지면 독점 표현 완화
sh = by_id(S[7], 58); set_para(sh, 0, "PPL 채널을 게재위치로 지정해"); set_para(sh, 1, "같은 시청자에게 한스킨 광고 재노출")
# 216 : 타겟 공유 확정 표현 완화
set_para(by_id(S[19], 39), 0, "한스킨 → 몰 : 활용 검토")
set_para(by_id(S[19], 41), 0, "몰 → 한스킨 : 데이터 몰 소유")
set_para(by_id(S[19], 157), 0, "+ 유사 타겟(1~3%) 활용 범위 협의  →  몰 광고도 한스킨 반응 고객 중심 집행 목표")
sh = by_id(S[19], 165); set_para(sh, 0, "“공식몰 반응 고객을 협력광고 타겟으로 활용”")
set_para(sh, 1, "* 공유 범위는 매체·리테일사 정책 확인 후 적용"); sh.text_frame.paragraphs[1].runs[0].font.size = Pt(10)
# 228 : GMC ↔ 비즈니스 프로필 혼동 수정, 실시간 표현 수정
set_para(by_id(S[31], 103), 0, "공식몰 상품을 Google 검색 쇼핑 탭 · 이미지 등 상품 지면에 노출해 상품 상세로 연결")
set_para(by_id(S[31], 115), 0, "가격 · 재고 정보 갱신")
sh = by_id(S[31], 33); set_para(sh, 0, "피드 업로드 · API 연동 방식에 따라"); set_para(sh, 1, "가격 · 재고 · 이미지 정보 주기적 갱신")
sh = by_id(S[31], 108); set_para(sh, 0, "상품별 노출 · 클릭 성과와"); set_para(sh, 1, "인기 상품 · 가격 경쟁력 리포트 확인")
sh = by_id(S[31], 109); set_para(sh, 0, "GMC · 구글 애즈 연결 후"); set_para(sh, 1, "쇼핑 광고 · PMax 상품 광고 운영")
set_para(by_id(S[31], 61), 0, "한스킨 공식몰")
# 229 : 자동 갱신 → 갱신 주기
sh = by_id(S[32], 84); set_para(sh, 0, "·  자사몰 상품 DB · GMC 피드 연동, 갱신 주기 관리")
# 238 : GA4 자연검색 키워드 = Search Console 연동 필요
set_para(by_id(S[41], 31), 0, "서치콘솔 키워드")
sh = by_id(S[41], 32); set_para(sh, 0, "Search Console 연동 시"); set_para(sh, 1, "자연검색 클릭·노출 키워드 확인")
# 237 피라미드 장표 : 상단 메시지
set_para(by_id(S[40], 25), 0, "구매 의도별 키워드 예산 및 입찰 우선순위 설계")
set_para(by_id(S[40], 26), 0, "브랜드 KW 상시 노출 · 제품·고민 KW 전환 데이터 선확보 · 시즌 KW 성수기 2~4주 전 예산 선확대")
eyebrow(S[40], E + "07 네이버 검색 · 파워링크")
# 241 트래킹 간지
set_para(by_id(S[44], 22), 0, "매체 리포트에서 자사몰·리테일 실매출까지, 성과 판단 기준 확대")
set_para(by_id(S[44], 23), 0, "매체 간 중복 전환 · 어필리에이트 중복 정산 · 취소·반품을 걸러낸 실매출 기준으로 매체 기여도 판단")
eyebrow(S[44], E + "08 측정 · TRACKING")

# ───────────────────────── 3. 219 틱톡샵 장표 (제목·본문 없음 → 구성) ─────────────────────────
sl = S[22]
for sh in TPL.shapes:
    if sh.has_text_frame and sh.top < I(1.4) and sh.left < I(11):
        sl.shapes._spTree.append(copy.deepcopy(sh._element))
sl.shapes._spTree.append(copy.deepcopy(FOOT._element))
eyebrow(sl, E + "04 메타 · 틱톡샵")
FIT[22] = title(sl, em_parts("틱톡샵 국내 도입 대비 **콘텐츠·커머스 운영 기반** 사전 확보"))
sub(sl, "출시 이전 틱톡 광고로 숏폼 소재·크리에이터 성과 데이터 축적, 입점 시점에 검증 상품·크리에이터부터 판매 연결")
X0, Y0, CW, GAP = 4.35, 2.28, 2.72, 0.16
cols = [
    ("CONTENT", "숏폼 소재 문법 축적", ["틱톡 광고로 첫 3초 후킹 · 9:16 소재 테스트", "메타 성과 소재의 틱톡 문법 재편집", "소구점별 완주율 · CTR 기록"]),
    ("CREATOR", "판매형 크리에이터 풀", ["어필리에이트 링크 매출 기여도로 선별", "Spark Ads 등 크리에이터 명의 광고 검증", "라이브 · 숏폼 판매 가능 크리에이터 확보"]),
    ("COMMERCE", "입점 상품 · 혜택 준비", ["쇼핑검색 · PMax 검증 SKU 우선 편성", "틱톡샵 전용 기획세트 · 가격 구성 검토", "자사몰과 가격 · 혜택 충돌 사전 조율"]),
]
for k, (en, kr, items) in enumerate(cols):
    x = X0 + k * (CW + GAP)
    rr(sl, x, Y0, CW, 3.38, fill="FFFFFF", line="E4E0E3")
    hd = rr(sl, x, Y0, CW, 0.62, fill=PINK if k == 1 else DARK, adj=0.2)
    label(hd, en, 12)
    tb(sl, x + 0.22, Y0 + 0.8, CW - 0.44, 0.3, kr, 13, FB, DARK)
    for j, it in enumerate(items):
        y = Y0 + 1.35 + j * 0.62
        c = rr(sl, x + 0.22, y + 0.05, 0.26, 0.26, fill=P2, shape=MSO_SHAPE.OVAL)
        label(c, str(j + 1), 8, PINK)
        tb(sl, x + 0.58, y, CW - 0.78, 0.5, it, 10, FR, GRAY)
bar = rr(sl, X0, 5.84, 3 * CW + 2 * GAP, 0.5, fill=P3, line=P2)
label(bar, "도입 전 : 틱톡 광고로 데이터 축적   →   입점 시점 : 검증 상품 · 크리에이터 우선 연결   →   이후 : 판매 성과 기준 확대", 10, PINK, FB)
tb(sl, X0, 6.5, 8.9, 0.25, "* 틱톡샵 국내 출시 일정 · 입점 조건 · 광고 상품은 공식 발표 기준으로 재확인 후 확정", 8, FR, "A8A8A8")

# ───────────────────────── 4. 신규 : 4대 운영 전략 (198 다음) ─────────────────────────
N1 = new_slide(E + "01 미디어 전략 · 4대 운영 전략",
               em_parts("브랜드 캠페인이 만든 관심을 **자사몰 매출·고객 데이터**로 전환하는 4대 운영 축"),
               "매니페스토 필름 → 인플루언서 캠페인 → 비주얼 → 디지털 미디어 흐름의 마지막 단계, 국내 퍼포먼스의 판매 전환 역할", "미디어 전략")
flow = ["매니페스토 필름", "인플루언서 캠페인", "비주얼", "디지털 미디어 · 국내 퍼포먼스"]
fw = [2.55, 2.55, 2.55, 4.68]
x = 0.5
for k, (t, w) in enumerate(zip(flow, fw)):
    s = rr(sl := N1, x, 1.78, w, 0.5, fill=PINK if k == 3 else LG, shape=MSO_SHAPE.CHEVRON if k else MSO_SHAPE.PENTAGON)
    label(s, t, 11, "FFFFFF" if k == 3 else GRAY, FB)
    x += w - 0.12
tb(N1, 0.5, 2.38, 12.33, 0.25, [("브랜드 정체성  ", FB, DARK), ("발견 · 설렘 · 자신감  |  Hello, Me.", FR, GRAY),
                               ("      →      퍼포먼스 메시지  ", FB, DARK), ("제품 USP · 실사용 경험 · 구매 혜택", FR, PINK)], 10)
cards = [
    ("CONTENT", "콘텐츠의 광고 활용 가치 확대", "우수 콘텐츠 선별 → 2차 활용권 계약 → 파트너십 광고 · PMax · Demand Gen 소재 전환",
     "메타 파트너십 · 유튜브 · Demand Gen", "소구점별 CTR · CVR · CPA"),
    ("COMMERCE", "SKU별 예산 집중", "쇼핑검색 SKU 진단 → 판매 경쟁력이 검증된 SKU만 애드부스트 · PMax 확장",
     "네이버 쇼핑검색 · 애드부스트 · GMC · 카탈로그", "SKU별 ROAS · 전환율 · 마진"),
    ("CUSTOMER", "신규 획득 · 재구매 관리", "신규 발굴은 Broad, 조회 · 장바구니 고객 재접촉, 구매 주기별 재구매 · 교차 구매",
     "메타 · 카카오 비즈보드 · 채널 메시지 · 어필리에이트", "신규 고객 획득 비용 · 재구매율"),
    ("DATA", "실매출 · 고객 가치 기준 의사결정", "매체 리포트 + GA4 + 자사몰 · 리테일 주문 교차 검증, 중복 전환 · 취소 · 반품 반영",
     "통합 대시보드 · GA4 · 자사몰 주문 데이터", "실매출 · 신규 고객 수 · 고객 가치"),
]
CW4, G4, Y4 = 2.92, 0.22, 2.82
for k, (en, kr, how, media, kpi) in enumerate(cards):
    x = 0.5 + k * (CW4 + G4)
    rr(N1, x, Y4, CW4, 3.62, fill="FFFFFF", line="E4E0E3")
    h = rr(N1, x, Y4, CW4, 0.9, fill=DARK if k != 1 else PINK, adj=0.15)
    tf = h.text_frame
    label(h, en + "\n" + kr, 11)
    tf.paragraphs[0].runs[0].font.size = Pt(9); tf.paragraphs[0].runs[0].font.color.rgb = RGBColor.from_string("FFFFFF" if k == 1 else "F7A6C4")
    tb(N1, x + 0.2, Y4 + 1.05, CW4 - 0.4, 0.2, "운영 방식", 8, FB, PINK)
    tb(N1, x + 0.2, Y4 + 1.3, CW4 - 0.4, 0.95, how, 10, FR, DARK, ls=1.1)
    tb(N1, x + 0.2, Y4 + 2.3, CW4 - 0.4, 0.2, "실행 매체", 8, FB, PINK)
    tb(N1, x + 0.2, Y4 + 2.5, CW4 - 0.4, 0.45, media, 9.5, FR, GRAY)
    tb(N1, x + 0.2, Y4 + 2.98, CW4 - 0.4, 0.2, "판단 지표", 8, FB, PINK)
    k2 = rr(N1, x + 0.2, Y4 + 3.2, CW4 - 0.4, 0.32, fill=P3, adj=0.3)
    label(k2, kpi, 9, PINK, FB)
tb(N1, 0.5, 6.58, 12.33, 0.22, "* 인플루언서 콘텐츠 전량이 아닌, 성과 · 브랜드 적합성 기준으로 선별한 콘텐츠에 한해 계약상 광고 사용 권한 확보", 8, FR, "A8A8A8")

# 242 : 중앙 하단 문구 변경
for sh in S[45].shapes:
    if sh.has_text_frame and sh.text_frame.text.strip() == "인사이트 도출 및 성과 개선":
        rs = sh.text_frame.paragraphs[0].runs
        rs[0].text = "한스킨 "; rs[0].font.color.rgb = RGBColor.from_string(DARK)
        rs[1].text = "통합 성과 모니터링"; rs[1].font.color.rgb = RGBColor.from_string(PINK)
        rs[2]._r.getparent().remove(rs[2]._r)
REP = {"·  매체 API로 성과 · 비용 자동 수집, 수작업 없는 리포트": "·  매체 API 기반 성과 · 비용 자동 수집 및 리포팅 자동화",
       "잘하고 있는지 시장 기준점으로 비교": "경쟁 브랜드 및 리테일 시장 내 한스킨의 경쟁력 진단",
       "·  NOSP · PPL 집행 전후 브랜드 검색량으로 인지 효과 측정": "·  NOSP · PPL 캠페인 집행 전후 브랜드 검색 수요 변화 분석"}
for sh in S[45].shapes:
    if sh.has_text_frame:
        for para in sh.text_frame.paragraphs:
            if para.text in REP:
                para.runs[0].text = REP[para.text]
                for r in para.runs[1:]:
                    r._r.getparent().remove(r._r)
# 242 : 그림자 · 입체 효과 제거 (테마 effectRef 무력화)
def flat(sl):
    for e in sl.shapes._spTree.iter(qn("a:effectRef")):
        e.set("idx", "0")
flat(S[45])

# ───────────────────────── 5. 신규 243 : 분석 결과 → 운영 의사결정 (국내 퍼포먼스 마무리) ─────────────────────────
N2 = new_slide(E + "08 측정 · 운영 의사결정", em_parts("**실매출 · 신규 고객 · 상품 수익성**을 기준으로 광고 예산 재배분"),
               "매체 성과와 실제 구매 데이터를 교차 분석해 증액·유지·개선·축소를 판단하고, 운영 결과를 다음 전략에 반영", "측정")
rows = [
    ("MEDIA", "매체", "매체 ROAS 상승 · 신규 고객 비중 하락", "기존 고객 매출 의존도 · 신규 고객 CPA 비교", "신규 · 기존 고객 캠페인 예산 재배분"),
    ("PRODUCT", "상품", "판매량 · 전환율 · 마진 우수", "상품별 수익성 · 판매량 · 재고 검토", "우수 SKU 애드부스트 · PMax 확장"),
    ("CREATIVE", "소재", "CTR 우수 · 구매율 저조", "소구점별 CTR · CVR 및 랜딩 이탈 분석", "비효율 소재 교체 · 우수 소구점 확대"),
    ("CUSTOMER", "고객", "특정 SKU 구매 고객의 재구매율 우수", "상품별 재구매율 · 누적 구매액 비교", "고가치 고객군 획득 및 재구매 예산 확대"),
    ("MARKET", "시장", "브랜드 검색량 · 카테고리 수요 상승", "브랜드 · 카테고리 검색 수요 변화 확인", "수요 상승 시점에 검색 예산 선제적 확대"),
]
CX = [(0.5, 1.6), (2.3, 3.05), (5.75, 3.05), (9.2, 3.63)]   # (x, w)
HY, RY, RH, RG = 1.72, 2.28, 0.58, 0.1
heads = [("AREA", "분석 영역", LG, GRAY), ("DATA SIGNAL", "데이터 신호", DARK, "FFFFFF"),
         ("PERFORMANCE DIAGNOSIS", "판단 기준", DARK, "FFFFFF"), ("ACTION", "운영 액션", PINK, "FFFFFF")]
for (x, w), (en, ko, f, c) in zip(CX, heads):
    h = rr(N2, x, HY, w, 0.42, fill=f, adj=0.2)
    tb(N2, x, HY, w, 0.42, [(en + "  ", FB, c), (ko, FR, c)], 10, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
def arrow(x, y, col):
    t = rr(N2, x, y, 0.16, 0.2, fill=col, shape=MSO_SHAPE.ISOSCELES_TRIANGLE); t.rotation = 90
for k in range(1, 3):
    arrow(CX[k][0] + CX[k][1] + 0.12, HY + 0.11, "C9C2C7" if k == 1 else PINK)
for j, (en, ko, sig, crit, act) in enumerate(rows):
    y = RY + j * (RH + RG)
    rr(N2, CX[0][0], y, CX[0][1], RH, fill=LG, adj=0.15)
    tb(N2, CX[0][0], y + 0.07, CX[0][1], 0.25, en, 11, FB, DARK, align=PP_ALIGN.CENTER)
    tb(N2, CX[0][0], y + 0.31, CX[0][1], 0.2, ko, 8.5, FR, GRAY, align=PP_ALIGN.CENTER)
    s1 = rr(N2, CX[1][0], y, CX[1][1], RH, fill="FFFFFF", line="DCD6DA", adj=0.15); label(s1, sig, 11, DARK, FR)
    s2 = rr(N2, CX[2][0], y, CX[2][1], RH, fill="FFFFFF", line="DCD6DA", adj=0.15); label(s2, crit, 11, DARK, FR)
    s3 = rr(N2, CX[3][0], y, CX[3][1], RH, fill=PINK, adj=0.15); label(s3, act, 11.5, "FFFFFF", FB)
    arrow(CX[1][0] + CX[1][1] + 0.12, y + RH / 2 - 0.1, "C9C2C7")
    arrow(CX[2][0] + CX[2][1] + 0.12, y + RH / 2 - 0.1, PINK)
flat(N2)
# 하단 순환 프로세스
PY = 5.74
tb(N2, 0.5, PY, 1.6, 0.44, [("OPERATING LOOP", FB, PINK)], 10, anchor=MSO_ANCHOR.MIDDLE)
steps = ["데이터 분석", "운영 의사결정", "실행", "성과 재검증 → 다음 전략 반영"]
SWd, SGd, SX = 2.18, 0.4, 2.3
for k, st in enumerate(steps):
    x = SX + k * (SWd + SGd)
    w_ = SWd if k < 3 else 12.83 - x
    s = rr(N2, x, PY, w_, 0.44, fill=P3 if k != 1 else PINK, line=None if k == 1 else P2, adj=0.5)
    label(s, st, 11.5, "FFFFFF" if k == 1 else PINK, FB)
    if k < 3:
        arrow(x + SWd + 0.13, PY + 0.12, PINK)
tb(N2, 0.5, 6.36, 12.33, 0.5, [
    [("* 제시된 데이터 신호는 운영 판단 기준 예시로, 한스킨 실제 성과 아님", FR, "A8A8A8")],
    [("* 자사몰 주문은 매출 검증 기준, GA4·UTM·주문 ID 등 추적 가능 데이터와 합의된 어트리뷰션 기준 내 교차 분석 (전체 주문의 광고 기여 추적 아님) · 미식별 주문·중복 전환·취소·반품·리테일 판매는 별도 집계", FR, "A8A8A8")]], 7.5, ls=1.15)

# ───────────────────────── 7. 정적 페이지 번호 제거 (레이아웃 자동 번호 사용) ─────────────────────────
for sl in S:
    for sh in list(sl.shapes):
        if sh.has_text_frame and re.fullmatch(r"\s*\d{1,3}\s*", sh.text_frame.text or "") and sh.top > I(6.9) and sh.left > I(11):
            sh._element.getparent().remove(sh._element)

# ───────────────────────── 8. 순서 재배치 ─────────────────────────
lst = prs.slides._sldIdLst
ids = list(lst)
orig = ids[:46]
n1, n2 = ids[46], ids[47]
order = orig[0:2] + [n1] + orig[2:11] + [orig[14]] + orig[11:14] + orig[15:46] + [n2]
for e in ids:
    lst.remove(e)
for e in order:
    lst.append(e)
prs.save(OUT)
print("saved", OUT, len(order))
print({k: v for k, v in FIT.items() if v < 28})

