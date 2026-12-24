/**
 * 미국 시판 판매현황(셀인·셀아웃, 일별) 누적 — 수집 웹앱 (단독 Apps Script, inventory-psi 와 별개)
 *   Code.gs  : 진입(doGet 상태화면 · doPost 수집) · 설정
 *   Store.gs : 구글 시트에 누적(날짜 구간 단위로 교체 upsert — 같은 구간 재전송 시 그 구간만 교체)
 *
 * 데이터 흐름
 *   psi.coway.do(로그인) → [북마클릿이 셀아웃 API + 셀인 PSI 를 일별 집계해 POST] → 이 웹앱 → 구글 시트 누적
 *   → inventory-psi 판매현황 [미국 시판] 가 이 시트를 읽어 셀인/셀아웃·추이를 표시
 *
 * 두 계열
 *   셀아웃(sellout) : 판매조회 /api/sales/lookup — 건별 거래를 (일자×제품) 으로 집계(수량·금액). 미국+캐나다 전체.
 *   셀인(sellin)    : PSI 페이지 initialSalesBuckets — (일자×제품) 수량. 제품코드는 셀아웃 맵으로 해석.
 *   ※ 두 계열은 시차가 있음(셀아웃이 eTrust 배치라 ~8일 지연). 일별 저장 → 뷰에서 주/월 롤업.
 */
var USR = {
  // 전송 비밀키 — 북마클릿의 secret 과 똑같이 맞춰야 저장됨. 바꾸려면 두 곳 같이.
  secret: 'us-ret-Zx8kLp4Qmv-2026',
  sheetName: '미국시판_판매현황',
  folderId: '1I9y-IxSWBTUgPwgObXD1xaaSOanwb4wj'   // 다른 수집 시트와 같은 폴더(바꿔도 됨)
};

function doGet() {
  var ss = storeSs_();
  var nOut = ss.getSheetByName('sellout').getLastRow() - 1;
  var nIn = ss.getSheetByName('sellin').getLastRow() - 1;
  var stk = ss.getSheetByName('stock'); var nStk = stk ? stk.getLastRow() - 1 : 0;
  var html = '<!doctype html><meta charset="utf-8"><meta name="viewport" content="width=device-width, initial-scale=1">' +
    '<div style="font:15px/1.6 -apple-system,Segoe UI,Roboto,sans-serif;max-width:640px;margin:40px auto;padding:0 20px;color:#1d1d1f">' +
    '<h2 style="margin:0 0 4px">미국 시판 판매현황 수집기</h2>' +
    '<p style="color:#6e6e73;margin:0 0 20px">psi.coway.do 의 셀아웃(판매조회)·셀인(PSI)을 일별로 받아 누적합니다. 조회는 <b>재고·PSI 앱 → 판매현황 → [미국 시판]</b> 에서 보세요.</p>' +
    '<div style="padding:14px 16px;border:1px solid #e5e5ea;border-radius:12px">셀아웃 행수: <b>' + nOut + '</b> · 셀인 행수: <b>' + nIn + '</b> · 재고 스냅샷: <b>' + nStk + '</b><br>누적 시트: <a href="' + ss.getUrl() + '" target="_blank">' + USR.sheetName + '</a></div>' +
    '<p style="color:#6e6e73;font-size:13px;margin-top:16px">이 주소(/exec)가 수집 창구입니다. POST 로 데이터를 받습니다.</p></div>';
  return HtmlService.createHtmlOutput(html).setTitle('미국 시판 판매현황 수집기')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

/** POST 수집. Content-Type text/plain 으로 보내 preflight 없이 받음.
 *  body = {
 *    secret,
 *    sellout: { from:'YYYY-MM-DD', to:'YYYY-MM-DD', rows:[ {date,code,name,cat,line,qty,amt} ] },
 *    sellin:  { from:'YYYY-MM-DD', to:'YYYY-MM-DD', rows:[ {date,code,name,cat,qty} ] },
 *    stock:   { rows:[ {date,code,name,cat,qty} ] }   // 실재고 스냅샷(전체 교체)
 *  }  (셋 중 하나만 보내도 됨) */
function doPost(e) {
  var out = { ok: false };
  try {
    var body = JSON.parse(e.postData.contents);
    if (body.secret !== USR.secret) throw new Error('비밀키 불일치 — 북마클릿 secret 과 Code.gs 의 USR.secret 을 맞춰 주세요.');
    var r = { sellout: null, sellin: null, stock: null };
    if (body.sellout) r.sellout = replaceSellout_(body.sellout);
    if (body.sellin)  r.sellin  = replaceSellin_(body.sellin);
    if (body.stock)   r.stock   = replaceStock_(body.stock);
    if (!body.sellout && !body.sellin && !body.stock) throw new Error('sellout·sellin·stock 모두 없음');
    out = { ok: true, sellout: r.sellout, sellin: r.sellin, stock: r.stock };
  } catch (err) {
    out = { ok: false, error: String(err && err.message || err) };
  }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}

/** 편집기에서 1회 실행: 권한 승인 + 시트 생성 확인 */
function checkUs() {
  var ss = storeSs_();
  Logger.log('누적 시트 URL: %s', ss.getUrl());
  Logger.log('시트 ID (inventory-psi 에 넣을 값): %s', ss.getId());
  Logger.log('셀아웃 행수: %s · 셀인 행수: %s', ss.getSheetByName('sellout').getLastRow() - 1, ss.getSheetByName('sellin').getLastRow() - 1);
}
