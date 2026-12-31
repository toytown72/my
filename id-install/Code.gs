/**
 * 인니 설치 수량(월×모델 설치완료) 누적 — 수집 웹앱 (단독 Apps Script, inventory-psi 와 별개)
 *   Code.gs  : 진입(doGet 상태화면 · doPost 수집) · 설정
 *   Store.gs : 구글 시트에 누적(월+모델로 upsert, 같은 달 재전송 시 그 달만 교체)
 *
 * 데이터 흐름
 *   dashboard.coway.id(로그인) → [Claude 또는 파이썬이 월별 설치완료를 읽어 POST] → 이 웹앱 → 구글 시트 누적
 *   → inventory-psi 판매현황 [인니] 가 이 시트를 읽어 추이·모델별로 표시
 *
 * 단계(퍼널): Verified(검증) → Task(net 주문, 전월이월 포함) → Complete(설치 완료) ← '설치 수량' 기본값
 */
var IDI = {
  // 전송 비밀키 — POST 하는 쪽(파이썬/Claude)과 똑같이 맞춰야 저장됨. 바꾸려면 두 곳 같이.
  secret: 'id-inst-Km7PwQ2bLx-2026',
  sheetName: '인니_설치_누적',
  folderId: '1I9y-IxSWBTUgPwgObXD1xaaSOanwb4wj'   // 이 폴더 안에 누적 시트를 만듦 (베트남 월중판매와 같은 폴더; 바꿔도 됨)
};

function doGet() {
  var ss = storeSs_(), n = ss.getSheetByName('install').getLastRow() - 1;
  var html = '<!doctype html><meta charset="utf-8"><meta name="viewport" content="width=device-width, initial-scale=1">' +
    '<div style="font:15px/1.6 -apple-system,Segoe UI,Roboto,sans-serif;max-width:640px;margin:40px auto;padding:0 20px;color:#1d1d1f">' +
    '<h2 style="margin:0 0 4px">인니 설치 수량 수집기</h2>' +
    '<p style="color:#6e6e73;margin:0 0 20px">dashboard.coway.id 의 월별 설치완료(모델별)를 받아 누적합니다. 조회는 <b>재고·PSI 앱 → 판매현황 → [인니]</b> 에서 보세요.</p>' +
    '<div style="padding:14px 16px;border:1px solid #e5e5ea;border-radius:12px">누적 행수: <b>' + n + '</b><br>누적 시트: <a href="' + ss.getUrl() + '" target="_blank">' + IDI.sheetName + '</a></div>' +
    '<p style="color:#6e6e73;font-size:13px;margin-top:16px">이 주소(/exec)가 수집 창구입니다. POST 로 데이터를 받습니다.</p></div>';
  return HtmlService.createHtmlOutput(html).setTitle('인니 설치 수량 수집기')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

/** POST 수집. Content-Type text/plain 으로 보내 preflight 없이 받음.
 *  body = { secret, months: [ { ym:'2026-12', period:'December-2026', rows:[ {group,model,verified,task,complete} ] } ] } */
function doPost(e) {
  var out = { ok: false };
  try {
    var body = JSON.parse(e.postData.contents);
    if (body.secret !== IDI.secret) throw new Error('비밀키 불일치 — POST 쪽 secret 과 Code.gs 의 IDI.secret 을 맞춰 주세요.');
    if (!Array.isArray(body.months)) throw new Error('months 없음');
    var r = replaceMonths_(body.months);
    out = { ok: true, months: body.months.length, rows: r.rows, total: r.total };
  } catch (err) {
    out = { ok: false, error: String(err && err.message || err) };
  }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}

/** 편집기에서 1회 실행: 권한 승인 + 시트 생성 확인 */
function checkId() {
  var ss = storeSs_();
  Logger.log('누적 시트 URL: %s', ss.getUrl());
  Logger.log('시트 ID (inventory-psi 에 넣을 값): %s', ss.getId());
  Logger.log('install 행수: %s', ss.getSheetByName('install').getLastRow() - 1);
}
