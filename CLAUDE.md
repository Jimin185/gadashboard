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

## 메타 생성 작업 (대시보드 API로 가능)

`POST /api/meta/probe` `{method, path, body}`는 Graph API를 그대로 대신 호출해 주는 통로다. 조회·ON/OFF·예산 변경뿐 아니라 **캠페인·광고세트·광고·소재 생성과 타겟 수정도 된다.** 이 방식으로 광고·소재·광고세트를 실제로 만든 적이 있으니 "API로는 생성이 안 된다"고 판단하지 않는다.

- 캠페인: POST `act_<계정ID>/campaigns`
  `{name, objective:"OUTCOME_SALES"|"OUTCOME_TRAFFIC", special_ad_categories:[], status:"PAUSED", is_adset_budget_sharing_enabled:false}`
- 광고세트: POST `act_<계정ID>/adsets`
  `{name, campaign_id, daily_budget:<원, 정수>, billing_event:"IMPRESSIONS", optimization_goal, promoted_object:{pixel_id, custom_event_type}, start_time, end_time, status:"PAUSED", targeting:{...}}`
  - 반경 타겟: `targeting.geo_locations.custom_locations:[{latitude, longitude, radius, distance_unit:"kilometer"}]`
  - 관심사 ID 찾기: GET `search?type=adinterest&q=<키워드>` → `targeting.flexible_spec:[{interests:[{id,name}]}]`
  - 픽셀·전환 이벤트·제외 타겟은 같은 계정의 기존 광고세트를 GET으로 읽어서 그대로 쓴다.
- 기존 광고세트 복사: POST `<adset_id>/copies` `{deep_copy:true, status_option:"PAUSED"}` → 복사본에 POST `<새 adset_id>` `{name, daily_budget, targeting:{...}}`로 이름·예산·반경 등을 고친다. 기존 광고세트의 타겟도 같은 방식(POST `<adset_id>`)으로 수정할 수 있다.
- 광고: 기존 광고의 creative_id를 재사용해 POST `act_<계정ID>/ads` `{name, adset_id, creative:{creative_id}, status:"PAUSED"}`
  - 새 이미지·영상이 필요하면 POST `act_<계정ID>/adimages`(또는 `/advideos`) → POST `act_<계정ID>/adcreatives` 순서로 만든다.
- 생성은 모두 **PAUSED**로 만든다. 세팅 내용(계정·캠페인·타겟·예산·일정·소재)을 사용자에게 표로 보고하고, 확인을 받은 뒤 ACTIVE로 켠다.
- 어느 광고 계정에 만들지는 사용자에게 확인한다. 예: 온크쇼는 협력광고 계정. 다른 계정(B2B 등)의 예전 캠페인을 다시 켜서 재활용하지 않는다.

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
