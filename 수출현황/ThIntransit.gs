/**
 * 전 법인 운송중(출발했지만 미도착) 요약을 작은 시트로 내보냄 → 재고·PSI 앱이 읽어 '+운송중'에 쓴다.
 *   운송중 = 코웨이 법인(수출국/바이어) · ETD(출항) 지남 · ETA(도착) 전 · 실제 출하분. 법인·제품코드별 대수.
 *   기존 수출현황 로직은 건드리지 않고, getMalaysiaOpenPoStatus_(enriched 행)를 재사용해 필터·집계만 한다.
 *
 *   exportThIntransit() : SPREADSHEET_ID 의 '법인_운송중_요약' 탭을 갱신 [법인, 제품코드, 모델명, 운송중대수, 기준일].
 *                         수동 실행 또는 시간 트리거(매일 1회) — 트리거는 이 함수명으로 등록돼 있음.
 */
var INTRANSIT_TAB = '법인_운송중_요약';
var PENDINGPO_TAB = '법인_펜딩PO_요약';

/** 수출국/바이어 → PSI 법인명. 매칭 안 되면 ''(제외: 인도 등). */
function corpOfRow_(r) {
  var c = String(r.country || ''), b = String(r.buyer || '');
  if (/태국|thailand/i.test(c) || /thailand/i.test(b)) return '태국';
  if (/인도네시아|인니|indonesia/i.test(c) || /INDONESIA/i.test(b)) return '인도네시아';
  if (/베트남|vietnam|vina/i.test(c) || /VINA/i.test(b)) return '베트남';
  if (/말레이|말련|malaysia/i.test(c) || /SDN BHD/i.test(b)) return '말레이시아';
  if (/미국|usa|united/i.test(c) || /USA|NECOA/i.test(b)) return /시판/.test(b) ? '미국 시판' : '미국 방판';
  return '';
}

function getThIntransit_() {
  var res = getMalaysiaOpenPoStatus_(getContainerPartIndex_(), getTrackingRecords_(), true);   // 전 국가
  var today = Utilities.formatDate(new Date(), 'Asia/Seoul', 'yyyy-MM-dd');
  var byKey = {}, total = 0;
  (res.rows || []).forEach(function (r) {
    var corp = corpOfRow_(r); if (!corp) return;
    var etd = String(r.etd || ''), eta = String(r.eta || ''), qty = +r.shippedQtyActual || 0;
    if (qty <= 0 || !etd || !eta) return;
    if (!(etd <= today && eta > today)) return;            // 출항했고(ETD≤오늘) 아직 도착 전(ETA>오늘)
    var code = String(r.code || '').trim(); if (!code) return;
    var k = corp + '|' + code;
    var o = byKey[k] || (byKey[k] = { corp: corp, code: code, name: String(r.name || '').trim(), qty: 0 });
    o.qty += qty; total += qty;
  });
  return { asOf: today, byKey: byKey, total: total, generatedAt: res.generatedAt };
}

function exportThIntransit() {
  var d = getThIntransit_();
  var ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  var sh = ss.getSheetByName(INTRANSIT_TAB) || ss.insertSheet(INTRANSIT_TAB);
  sh.clearContents();
  var out = [['법인', '제품코드', '모델명', '운송중대수', '기준일']];
  Object.keys(d.byKey).sort().forEach(function (k) { var o = d.byKey[k]; out.push([o.corp, o.code, o.name, o.qty, d.asOf]); });
  sh.getRange(1, 1, out.length, 5).setValues(out);
  Logger.log('운송중 %s건 · 합계 %s대 (기준 %s) → "%s" 탭 갱신', Object.keys(d.byKey).length, d.total, d.asOf, INTRANSIT_TAB);
  try { exportThPendingPo(); } catch (e) { Logger.log('펜딩PO 내보내기 실패: %s', e.message); }   // 같은 트리거로 펜딩PO도 갱신
  return d;
}

/** 전 법인 펜딩PO(발행했으나 아직 미선적) = Open PO 요청수량 − 실제 출하수량.  법인·제품코드별 대수. */
function getThPendingPo_() {
  var res = getMalaysiaOpenPoStatus_(getContainerPartIndex_(), getTrackingRecords_(), true);   // 전 국가
  var today = Utilities.formatDate(new Date(), 'Asia/Seoul', 'yyyy-MM-dd');
  var byKey = {}, total = 0;
  (res.rows || []).forEach(function (r) {
    var corp = corpOfRow_(r); if (!corp) return;
    var po = +r.poQty || 0, shipped = +r.shippedQtyActual || 0;
    var pend = po - shipped;                                 // 아직 출하되지 않은(=선적 전) 수량
    if (!(pend > 0)) return;
    var code = String(r.code || '').trim(); if (!code) return;
    var k = corp + '|' + code;
    var o = byKey[k] || (byKey[k] = { corp: corp, code: code, name: String(r.name || '').trim(), qty: 0 });
    o.qty += pend; total += pend;
  });
  return { asOf: today, byKey: byKey, total: total, generatedAt: res.generatedAt };
}

function exportThPendingPo() {
  var d = getThPendingPo_();
  var ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  var sh = ss.getSheetByName(PENDINGPO_TAB) || ss.insertSheet(PENDINGPO_TAB);
  sh.clearContents();
  var out = [['법인', '제품코드', '모델명', '펜딩대수', '기준일']];
  Object.keys(d.byKey).sort().forEach(function (k) { var o = d.byKey[k]; out.push([o.corp, o.code, o.name, o.qty, d.asOf]); });
  sh.getRange(1, 1, out.length, 5).setValues(out);
  Logger.log('펜딩PO %s건 · 합계 %s대 (기준 %s) → "%s" 탭 갱신', Object.keys(d.byKey).length, d.total, d.asOf, PENDINGPO_TAB);
  return d;
}

/** 편집기 1회: 법인별 합계만 로그(시트는 안 건드림) */
function checkThIntransit() {
  var d = getThIntransit_();
  var byCorp = {};
  Object.keys(d.byKey).forEach(function (k) { var o = d.byKey[k]; byCorp[o.corp] = (byCorp[o.corp] || 0) + o.qty; });
  Logger.log('법인별 운송중 합계: %s (총 %s대, 기준 %s)', JSON.stringify(byCorp), d.total, d.asOf);
}
