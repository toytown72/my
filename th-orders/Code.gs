/**
 * 태국 월중판매 — eTrust Order Summary 직접 수집기 (단독 Apps Script)
 *   eTrust(로그인된 브라우저) Order Summary 화면 → [북마클릿이 표를 읽어 POST] → 이 웹앱
 *   → inventory-psi 가 읽는 '태국_월중판매_누적' 시트(Order Date 월별 탭)에 직접 upsert.
 *   ※ 엑셀 다운로드 + 파이썬(태국업로드.bat) 경로를 '북마클릿 원클릭'으로 대체. 비밀번호는 다루지 않음.
 *
 * 파일
 *   Code.gs  : doGet(상태 확인) · doPost(수집) · 설정
 *   Store.gs : 시트 upsert(Order No. 키, Order Date 월별 탭 분배, 헤더명으로 매핑)
 *   bookmarklet.js : eTrust 태국 Order Summary 화면에서 눌러 전송
 *
 * 베트남(vn-orders)과 차이
 *   · 저장 시트가 월별 탭("11월","12월"…) 구조 → 행마다 Order Date 월 탭으로 분배.
 *   · upsert 키 = Order No. 단독(태국 데이터는 Order No. 중복 0).
 *   · inventory-psi ThSales.gs(thSalesData_)가 쓰는 헤더만 채움:
 *       Order No. / Order Status(="Net Order"만 판매 집계) / Active Month(설치월) /
 *       Product(모델코드) / Gross YM(주문월) / Order Date(주문일·탭 분배).
 */
var TH = {
  secret: 'th-ord-Qp7mZk3Rtx-2026',                            // 북마클릿 SECRET 과 동일해야 저장됨
  ssId: '1HjvXiIwx_ymisr_wLNBymz8kr-f5Pg2xYPnZCKKS9PU',       // inventory-psi PSI.thSales.id 와 동일
  net: 'Net Order'                                             // Order Status 가 이 값인 행만 '순주문'(요약용)
};

/** 북마클릿 수집 요청. Content-Type text/plain 으로 보내 preflight 없이 받음 */
function doPost(e) {
  var out = { ok: false };
  try {
    var body = JSON.parse(e.postData.contents);
    if (body.secret !== TH.secret) throw new Error('비밀키 불일치 — 북마클릿 SECRET 과 Code.gs 의 TH.secret 을 맞춰 주세요.');
    if (!Array.isArray(body.rows)) throw new Error('rows 없음');
    var r = upsertOrders_(body.rows);
    out = { ok: true, received: body.rows.length, added: r.added, updated: r.updated, tabs: r.tabs, snapshot: r.snapshot };
  } catch (err) {
    out = { ok: false, error: String(err && err.message || err) };
  }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}

/** 브라우저로 /exec 를 열면 수집기 상태(시트·탭별 행수) 확인 */
function doGet() {
  var info;
  try {
    var ss = storeSs_();
    var rows = ss.getSheets().map(function (sh) {
      return '<tr><td style="padding:2px 12px 2px 0">' + sh.getName() + '</td><td align="right"><b>' +
        Math.max(0, sh.getLastRow() - 1) + '</b></td></tr>';
    }).join('');
    info = '<p>시트: <a href="' + ss.getUrl() + '" target="_blank">' + ss.getName() + '</a></p>' +
           '<table style="border-collapse:collapse">' + rows + '</table>';
  } catch (err) {
    info = '<p style="color:#D70015">시트 접근 실패: ' + (err && err.message || err) + '<br>편집기에서 checkTh 를 한 번 실행해 권한을 승인해 주세요.</p>';
  }
  return HtmlService.createHtmlOutput(
    '<meta name="viewport" content="width=device-width,initial-scale=1">' +
    '<div style="font-family:system-ui,sans-serif;max-width:560px;margin:40px auto;padding:0 16px;line-height:1.6">' +
    '<h2 style="margin:0 0 4px">태국 eTrust 수집기 ✓</h2>' +
    '<p style="color:#666;margin:0 0 16px">eTrust Order Summary 에서 북마클릿을 누르면 Order Date 월별 탭에 누적됩니다.</p>' +
    info + '</div>'
  ).setTitle('태국 eTrust 수집기');
}

/** 편집기에서 1회 실행: 권한 승인 + 시트 접근 확인 */
function checkTh() {
  var ss = storeSs_();
  Logger.log('시트: %s', ss.getUrl());
  ss.getSheets().forEach(function (sh) { Logger.log('  탭 %s 행수: %s', sh.getName(), Math.max(0, sh.getLastRow() - 1)); });
}
