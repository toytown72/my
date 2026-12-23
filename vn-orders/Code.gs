/**
 * 베트남 월중 판매 — eTrust 직접 수집기 (단독 Apps Script)
 *   eTrust(로그인된 브라우저) Order Summary 화면 → [북마클릿이 표를 읽어 POST] → 이 웹앱
 *   → inventory-psi 가 읽는 바로 그 구글시트('orders' 탭)에 직접 upsert.
 *   ※ 엑셀 다운로드 + 파이썬(bat) 경로를 '북마클릿 원클릭'으로 대체. 비밀번호는 다루지 않음.
 *
 * 파일
 *   Code.gs  : doGet(상태 확인) · doPost(수집) · 설정
 *   Store.gs : 시트 upsert(Order No.+Product Code 키, 헤더명으로 매핑)
 *   bookmarklet.js : eTrust 화면에서 눌러 전송
 *
 * 핵심: 저장 대상 = inventory-psi 의 PSI.vnSheetId 와 같은 시트 'orders' 탭.
 *       헤더(Order Status/Order Date/Installation date/Application Type/Product Type/
 *       Product Name/Product Code)만 맞추면 inventory-psi 판매현황[베트남]이 그대로 읽음.
 */
var VN = {
  secret: 'vn-ord-AGhXDxWkpBr-2026',                          // 북마클릿 SECRET 과 동일해야 저장됨
  salesTypes: ['Rental', 'Outright', 'Outright Plus'],         // 판매로 치는 신청유형(요약용)
  ssId: '1Gjy41BgIogGZV-5ry549PuV2hXccOJ2yyIpkQi52WTA',       // inventory-psi PSI.vnSheetId 와 동일
  tab: 'orders'                                                // inventory-psi PSI.vnSheetTab 와 동일
};

/** 북마클릿 수집 요청. Content-Type text/plain 으로 보내 preflight 없이 받음 */
function doPost(e) {
  var out = { ok: false };
  try {
    var body = JSON.parse(e.postData.contents);
    if (body.secret !== VN.secret) throw new Error('비밀키 불일치 — 북마클릿 SECRET 과 Code.gs 의 VN.secret 을 맞춰 주세요.');
    if (!Array.isArray(body.rows)) throw new Error('rows 없음');
    var r = upsertOrders_(body.rows);
    out = { ok: true, received: body.rows.length, added: r.added, updated: r.updated, total: r.total, snapshot: r.snapshot };
  } catch (err) {
    out = { ok: false, error: String(err && err.message || err) };
  }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}

/** 브라우저로 /exec 를 열면 수집기 상태(시트·행수) 확인 */
function doGet() {
  var info;
  try {
    var ss = storeSs_(), sh = ss.getSheetByName(VN.tab);
    info = '<p>시트: <a href="' + ss.getUrl() + '" target="_blank">' + ss.getName() + '</a> · 탭 <b>' + VN.tab + '</b></p>' +
           '<p>현재 행수: <b>' + (sh ? Math.max(0, sh.getLastRow() - 1) : 0) + '</b></p>';
  } catch (err) {
    info = '<p style="color:#D70015">시트 접근 실패: ' + (err && err.message || err) + '<br>편집기에서 checkVn 을 한 번 실행해 권한을 승인해 주세요.</p>';
  }
  return HtmlService.createHtmlOutput(
    '<meta name="viewport" content="width=device-width,initial-scale=1">' +
    '<div style="font-family:system-ui,sans-serif;max-width:560px;margin:40px auto;padding:0 16px;line-height:1.6">' +
    '<h2 style="margin:0 0 4px">베트남 eTrust 수집기 ✓</h2>' +
    '<p style="color:#666;margin:0 0 16px">eTrust Order Summary 에서 북마클릿을 누르면 이 시트에 누적됩니다.</p>' +
    info + '</div>'
  ).setTitle('베트남 eTrust 수집기');
}

/** 편집기에서 1회 실행: 권한 승인 + 시트 접근 확인 */
function checkVn() {
  var ss = storeSs_(), sh = ss.getSheetByName(VN.tab);
  Logger.log('시트: %s', ss.getUrl());
  Logger.log('탭 %s 행수: %s', VN.tab, sh ? sh.getLastRow() - 1 : '(탭 없음 — 첫 수집 때 생성)');
}
