# Creatip 광고 성과 대시보드

Creatip 광고 성과 추이 · GA 유입 분석 · 문의 전환 분석을 담은 정적 대시보드입니다.
외부 라이브러리 의존성 없이 단일 `index.html` 파일로 동작합니다.

## 구성

- **이번 주 요약** — 주요 성과 하이라이트 5가지
- **성과 추이** — 매체별 지출 · 노출 · 클릭 · CPC 추이 (일별/주차별 전환, 지표 토글, 툴팁)
- **GA 3개월 추이** — 기기 구성, 지역 TOP 20 (지역별 유입 매체 드릴다운)
- **문의 전환 분석** — 매체별 CTA 클릭 → 폼 제출 퍼널, 폼 제출 출처, 매체별 역할, 네이버 파워링크 광고그룹별 CPA

라이트/다크 모드 자동 대응, 모바일 반응형, 인쇄 스타일이 포함되어 있습니다.

## 배포

### GitHub Pages (자동 배포)

`main` 브랜치에 push하면 `.github/workflows/deploy.yml` 워크플로우가 자동으로 GitHub Pages에 배포합니다.

최초 1회 설정: 저장소 **Settings → Pages → Build and deployment → Source**를 **GitHub Actions**로 변경해 주세요.

배포 URL: `https://<계정명>.github.io/gadashboard/`

### Vercel / Netlify

정적 사이트이므로 별도 빌드 설정 없이 저장소를 연결하기만 하면 됩니다.
(Framework Preset: **Other**, Build Command: 없음, Output Directory: 루트)

### 로컬 미리보기

```bash
python3 -m http.server 8000
# http://localhost:8000 접속
```

## 데이터 갱신

데이터는 `index.html` 내 `<script>` 상단의 상수에 인라인되어 있습니다.

| 상수 | 내용 |
|------|------|
| `D` | 매체별 일별/주차별 지출·노출·클릭 |
| `M` | GA 월별 세션·기기·지역·유입 경로 |
| `C` | 매체별 CTA/폼 제출, 파워링크 광고그룹, 폼 출처 |

새 기간의 리포트를 반영하려면 해당 상수의 값을 교체한 뒤 push하면 됩니다.

## 데이터 기준

- 광고 성과: 2026-07-01 ~ 07-28 (주차 구분: 수요일 시작), 광고비 VAT 미포함
- GA: 2026-05-01 ~ 07-28 (3개월), 활성 사용자 기준
- 출처: 구글 애즈 · 네이버 검색광고 · ChatGPT Ads · LinkedIn · Meta 각 매체 리포트
