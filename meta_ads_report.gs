// ==================== 메타 광고 리포트 (Google Apps Script) ====================
// 광고계정 1개(act_1524447442321271), 지표: 노출수 · 도달수 · 클릭수 · 비용 · 재생수
// ⚠️ ACCESS_TOKEN / APP_SECRET은 실제 값으로 교체해서 사용하세요. (저장소에는 커밋하지 않음)

var META_CONFIG = {
  ACCESS_TOKEN: "YOUR_ACCESS_TOKEN",
  APP_ID:     "YOUR_APP_ID",
  APP_SECRET: "YOUR_APP_SECRET",
  ACCOUNTS: [
    { id: "act_1524447442321271", name: "광고계정" },
  ],
  SHEET_ADSET: "메타_광고세트보고서",
  SHEET_AD:    "메타_소재보고서",
  BASE_URL:    "https://graph.facebook.com/v20.0",
};

function _metaFetch(url) {
  var res = UrlFetchApp.fetch(url, { muteHttpExceptions: true });
  Logger.log("[메타] HTTP: " + res.getResponseCode());
  var json = JSON.parse(res.getContentText());
  if (json.error) {
    Logger.log("[메타] 오류: " + JSON.stringify(json.error));
    return null;
  }
  return json;
}

function _metaGetAllPages(url) {
  var rows = [];
  var nextUrl = url;
  while (nextUrl) {
    var json = _metaFetch(nextUrl);
    if (!json || !json.data) break;
    json.data.forEach(function(r) { rows.push(r); });
    nextUrl = (json.paging && json.paging.next) ? json.paging.next : null;
  }
  return rows;
}

function _fetchAdsetInsights(account, startDate, endDate) {
  var fields = [
    "date_start",
    "campaign_name",
    "adset_name",
    "impressions",
    "reach",
    "clicks",
    "spend",
    "video_play_actions",
  ];

  var timeRange = encodeURIComponent('{"since":"' + startDate + '","until":"' + endDate + '"}');

  var url = META_CONFIG.BASE_URL + "/" + account.id + "/insights"
    + "?level=adset"
    + "&time_increment=1"
    + "&time_range=" + timeRange
    + "&fields=" + fields.join(",")
    + "&limit=500"
    + "&access_token=" + META_CONFIG.ACCESS_TOKEN;

  return _metaGetAllPages(url);
}

function _fetchAdInsights(account, startDate, endDate) {
  var fields = [
    "date_start",
    "campaign_name",
    "adset_name",
    "ad_name",
    "impressions",
    "reach",
    "clicks",
    "spend",
    "video_play_actions",
  ];

  var timeRange = encodeURIComponent('{"since":"' + startDate + '","until":"' + endDate + '"}');

  var url = META_CONFIG.BASE_URL + "/" + account.id + "/insights"
    + "?level=ad"
    + "&time_increment=1"
    + "&time_range=" + timeRange
    + "&fields=" + fields.join(",")
    + "&limit=500"
    + "&access_token=" + META_CONFIG.ACCESS_TOKEN;

  return _metaGetAllPages(url);
}

// video_play_actions 합산 → 재생수
function _getVideoPlay(videoPlayActions) {
  var videoPlay = 0;
  if (videoPlayActions) {
    videoPlayActions.forEach(function(v) {
      videoPlay += Number(v.value) || 0;
    });
  }
  return videoPlay;
}

// ==================== 광고세트 보고서 ====================
function startMetaAdsetReport(range) {
  range = range || getReportDateRange();
  Logger.log("===== 메타 광고세트 startReport 시작 =====");
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var startDate = range.startDate;
  var endDate   = range.endDate;
  Logger.log("수집 기간: " + startDate + " ~ " + endDate);
  ss.toast("메타 광고세트 보고서 수집 중...", "⏳", 60);

  var adsetRows = [];

  META_CONFIG.ACCOUNTS.forEach(function(account) {
    Logger.log("[" + account.name + "] 광고세트 수집 시작");
    var insights = _fetchAdsetInsights(account, startDate, endDate);
    insights.forEach(function(r) {
      adsetRows.push([
        r.date_start,
        r.campaign_name || "",
        r.adset_name    || "",
        Number(r.impressions) || 0,
        Number(r.reach)       || 0,
        Number(r.clicks)      || 0,
        Number(r.spend)       || 0,
        _getVideoPlay(r.video_play_actions),
      ]);
    });
  });

  var adsetSheet = ss.getSheetByName(META_CONFIG.SHEET_ADSET);
  if (!adsetSheet) adsetSheet = ss.insertSheet(META_CONFIG.SHEET_ADSET);
  adsetSheet.clear();
  adsetSheet.appendRow(["날짜", "캠페인", "광고세트", "노출수", "도달수", "클릭수", "비용", "재생수"]);
  if (adsetRows.length > 0) {
    adsetSheet.getRange(2, 1, adsetRows.length, adsetRows[0].length).setValues(adsetRows);
  }

  ss.toast("✅ 완료! 광고세트 " + adsetRows.length + "행 저장됨.", "완료", 10);
  Logger.log("===== 메타 광고세트 startReport 완료 =====");
}

// ==================== 소재 보고서 ====================
function startMetaAdReport(range) {
  range = range || getReportDateRange();
  Logger.log("===== 메타 소재 startReport 시작 =====");
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var startDate = range.startDate;
  var endDate   = range.endDate;
  Logger.log("수집 기간: " + startDate + " ~ " + endDate);
  ss.toast("메타 소재 보고서 수집 중...", "⏳", 60);

  var adRows = [];

  META_CONFIG.ACCOUNTS.forEach(function(account) {
    Logger.log("[" + account.name + "] 소재 수집 시작");
    var adInsights = _fetchAdInsights(account, startDate, endDate);
    adInsights.forEach(function(r) {
      adRows.push([
        r.campaign_name || "",
        r.adset_name    || "",
        r.ad_name       || "",
        r.date_start,
        Number(r.impressions) || 0,
        Number(r.reach)       || 0,
        Number(r.clicks)      || 0,
        Number(r.spend)       || 0,
        _getVideoPlay(r.video_play_actions),
      ]);
    });
  });

  var adSheet = ss.getSheetByName(META_CONFIG.SHEET_AD);
  if (!adSheet) adSheet = ss.insertSheet(META_CONFIG.SHEET_AD);
  adSheet.clear();
  adSheet.appendRow(["캠페인 이름", "광고 세트 이름", "광고 이름", "일", "노출", "도달", "링크 클릭", "지출 금액 (KRW)", "재생수"]);
  if (adRows.length > 0) {
    adSheet.getRange(2, 1, adRows.length, adRows[0].length).setValues(adRows);
  }

  ss.toast("✅ 완료! 소재 " + adRows.length + "행 저장됨.", "완료", 10);
  Logger.log("===== 메타 소재 startReport 완료 =====");
}

// ==================== 하위 호환 (기존 startMetaReport 호출 대비) ====================
function startMetaReport(range) {
  startMetaAdsetReport(range);
  startMetaAdReport(range);
}
