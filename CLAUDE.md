# 매체 운영 작업 안내 (Claude 세션용)

이 저장소 세션에서 광고 매체(네이버 SA·GFA, 메타, 구글) 조회·변경을 할 때는 **매체 API에 직접 붙지 말고 Creatip 광고운영 대시보드 API를 거친다.**
클라우드 세션에는 매체 API 키가 없고 네트워크도 막혀 있지만, 대시보드 서버가 키를 들고 대신 호출해 준다.

## 접속

- 대시보드 주소와 키(`x-dashboard-key` 헤더 값)는 **사용자에게 채팅으로 받는다.** 파일·코드·커밋에 절대 적지 않는다.
- 모든 요청에 `x-dashboard-key: <키>` 헤더를 붙인다. POST는 `content-type: application/json`.

## 주요 엔드포인트

| 용도 | 요청 |
|---|---|
| 등록된 매체 계정 목록 | `GET /api/accounts` |
| 네이버 SA 조회 | `GET /api/sa/probe?customerId=<계정ID>&path=/ncc/campaigns` (path는 `/ncc/`로 시작: `/ncc/adgroups?nccCampaignId=`, `/ncc/ads?nccAdgroupId=` 등) |
| 네이버 SA 키워드·검색어 성과 | `GET /api/sa-insights?customerId=&since=YYYY-MM-DD&until=` (`status`가 `ready`가 될 때까지 재호출. 상세 리포트는 최근 약 50일만 생성됨) |
| 일예산 변경 (SA 캠페인 등) | `POST /api/manual/apply` `{"operations":[{"kind":"update_budget","channel":"naver_sa","entityType":"campaign","id":"naver_sa|<계정ID>|<캠페인ID>","dailyBudget":<원>}]}` |
| ON/OFF | 같은 엔드포인트, `{"kind":"set_status", ..., "status":"on"|"off"}` (`entityType`: campaign / adgroup / ad) |
| 파워링크 소재 등록·교체 | `POST /api/sa/ads` `{customerId, adgroupId, headline, description, pcUrl, mobileUrl, deleteAdId?}` (그룹당 소재 5개 한도, 제목 15자·설명 45자) |
| 날짜 예약 ON/OFF | `POST /api/schedules` `{advertiserId, add:[{channel, entityType, entityId, name, status, date}]}` (OFF는 전날 23:30, ON은 당일 00:10 실행) |
| 메타 | `GET /api/meta/probe?path=<그래프 경로>` / `POST /api/meta/probe` `{method:"POST", path, body}` |
| 구글 애즈 | `POST /api/google/ops` `{action:"search"|"mutate", customerId, query | path+payload}` |
| GFA | `POST /api/gfa/ops` `{method, path:"adAccounts/<계정>/...", payload}` |
| 광고주별 월 믹스 | `GET /api/mixes`, 수정은 `PUT /api/mixes` (믹스 객체 전체) |

현재 대시보드에 등록된 네이버 SA 계정: 950463(IHG), 3501415(JW메리어트하노이), 1922718(데스커).
목록에 없는 계정은 사용자가 대시보드 화면에서 먼저 등록해야 한다.

## 금액 기준

- 네이버 SA: 마크업 없음, VAT 별도 금액으로 입력·비교. (`sa-insights`의 cost는 VAT 포함 → ÷1.1)
- 메타·구글: 믹스 금액(마크업 포함) ÷ 1.14 = 매체 집행액.
- GFA: 마크업 없음. 예산 입력과 API sales는 VAT 포함 → 믹스 × 1.1과 비교.
- 구글은 일예산의 1.1~1.4배까지 소진될 수 있다.

## 작업 순서 (변경 시)

1. 바꾸기 전 현재 값을 조회해 기록한다.
2. 변경한다.
3. 다시 조회해서 목표값과 일치하는지 확인하고, 사용자에게 전/후 값을 보고한다.
4. 대량 변경·삭제처럼 되돌리기 어려운 작업은 실행 전에 사용자 확인을 받는다.
