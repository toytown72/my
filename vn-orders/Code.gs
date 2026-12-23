/**
 * 베트남 월중 판매 누적 — 수집 + 조회 웹앱 (단독 Apps Script, inventory-psi 와 별개)
 *   Code.gs   : 진입(doGet 조회화면 · doPost 수집) · 설정
 *   Store.gs  : 구글 시트에 누적(오더번호로 upsert) · 년/월/일 집계
 *   Index.html: 조회 화면 (년·월·일, 총주문/순주문, 차트)
 *   App.html  : 화면 동작
 *   bookmarklet.js : eTrust Order Summary 화면에서 눌러 전송 (비밀번호 저장 안 함)
 *
 * 데이터 흐름
 *   eTrust(로그인된 브라우저) → [북마클릿이 화면 표를 읽어 POST] → 이 웹앱 → 구글 시트 누적
 *   총주문 = 오더일(ordDt) 기준 / 순주문 = 설치일(installDt) 기준 + 상태 COM (전월 오더→당월 설치 포함)
 */
var VN = {
  // 전송 비밀키 — 북마클릿과 똑같이 맞춰야 저장됨. 미리 채워 뒀어요(bookmarklet.js 와 동일). 바꾸려면 둘 다 같이 바꾸세요.
  secret: 'vn-ord-AGhXDxWkpBr-2026',
  // 판매로 치는 신청유형 (렌탈+일시불). 조회 화면에서 '전체'로 바꿀 수 있음
  salesTypes: ['Rental', 'Outright', 'Outright Plus'],
  sheetName: '베트남_월중판매_누적',
  folderId: '1I9y-IxSWBTUgPwgObXD1xaaSOanwb4wj'   // 이 폴더 안에 누적 시트를 만듦
};

function doGet() {
  return HtmlService.createTemplateFromFile('Index').evaluate()
    .setTitle('베트남 월중 판매 (누적)')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

/** 북마클릿에서 오는 수집 요청. Content-Type text/plain 으로 보내 preflight 없이 받음 */
function doPost(e) {
  var out = { ok: false };
  try {
    var body = JSON.parse(e.postData.contents);
    if (body.secret !== VN.secret) throw new Error('비밀키 불일치 — 북마클릿의 secret 과 Code.gs 의 VN.secret 을 맞춰 주세요.');
    if (!Array.isArray(body.rows)) throw new Error('rows 없음');
    var r = upsertOrders_(body.rows);
    out = { ok: true, received: body.rows.length, added: r.added, updated: r.updated, total: r.total, snapshot: r.snapshot };
  } catch (err) {
    out = { ok: false, error: String(err && err.message || err) };
  }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}

function include(name) {
  try { return HtmlService.createHtmlOutputFromFile(name).getContent(); }
  catch (e) {
    return '<div style="margin:24px;padding:12px 16px;border-radius:12px;background:#FFEBEB;color:#D70015;font-size:14px">' +
      'HTML 파일 "' + name + '" 이(가) 없습니다. + → HTML → 이름 "' + name + '" 으로 만들어 주세요.</div>';
  }
}

function getConfig() { return { salesTypes: VN.salesTypes, sheetUrl: storeSs_().getUrl() }; }
