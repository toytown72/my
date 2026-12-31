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
var ARRIVAL_TAB = '법인_도착_요약';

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

/* [2026-12-28] 30분 제한 초과(12/24·12/25) 대응: 전 국가 생산현황을 매번 두 번 새로 계산하던 것 →
 *   화면 저장본(refreshWebSnapshots, 매일 08:30·12:30·19:30)에 든 같은 결과를 읽는다.
 *   저장본이 없거나 TH_SNAP_MAX_H 시간보다 오래됐으면 직접 계산. 한 번 실행하는 동안 결과는 한 번만 구함(운송중·펜딩PO 공용) */
var TH_SNAP_MAX_H = 20;
var TH_STATUS_MEMO_ = null;
function openPoStatusForExport_() {
  if (TH_STATUS_MEMO_) return TH_STATUS_MEMO_;
  var t0 = Date.now(), why = '저장본 없음';
  try {
    var json = snapLoad_('ledger'), snap = json ? JSON.parse(json) : null, m = snap && snap.malaysia;
    if (m && m.rows && m.rows.length && m.generatedAt) {
      var ageH = (Date.now() - Utilities.parseDate(m.generatedAt, 'Asia/Seoul', 'yyyy-MM-dd HH:mm').getTime()) / 3600000;
      if (ageH <= TH_SNAP_MAX_H) {
        Logger.log('화면 저장본 사용 (%s 생성, %s줄, %s초)', m.generatedAt, m.rows.length, ((Date.now() - t0) / 1000).toFixed(1));
        return (TH_STATUS_MEMO_ = m);
      }
      why = '저장본이 오래됨(' + m.generatedAt + ')';
    }
  } catch (e) { why = '저장본 읽기 실패: ' + e.message; }
  Logger.log('%s → 직접 계산', why);
  TH_STATUS_MEMO_ = getMalaysiaOpenPoStatus_(getContainerPartIndex_(), getTrackingRecords_(), true);
  Logger.log('직접 계산 %s초', ((Date.now() - t0) / 1000).toFixed(1));
  return TH_STATUS_MEMO_;
}
/** 날짜 → 'yyyy-MM-dd' (저장본에서는 Date 가 "…T15:00:00.000Z" 글자로 바뀌어 있어 한국 날짜로 되돌림) */
function thYmd_(v) {
  if (!v) return '';
  if (typeof v === 'string' && /^\d{4}-\d{2}-\d{2}T.*Z$/.test(v)) v = new Date(v);
  if (Object.prototype.toString.call(v) === '[object Date]') return isNaN(v) ? '' : Utilities.formatDate(v, 'Asia/Seoul', 'yyyy-MM-dd');
  return String(v).trim();
}

function getThIntransit_() {
  var res = openPoStatusForExport_();   // 전 국가 (화면 저장본 재사용)
  var today = Utilities.formatDate(new Date(), 'Asia/Seoul', 'yyyy-MM-dd');
  var byKey = {}, total = 0;
  (res.rows || []).forEach(function (r) {
    var corp = corpOfRow_(r); if (!corp) return;
    var etd = thYmd_(r.etd), eta = thYmd_(r.eta), qty = +r.shippedQtyActual || 0;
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
  try { exportThArrival(); } catch (e) { Logger.log('도착 내보내기 실패: %s', e.message); }        // 같은 트리거로 당월 도착도 갱신
  return d;
}

/** 전 법인 당월 도착(ETA 이번 달 · 오늘까지 도착) = 실시간 '도착으로 변경'된 분. 월이 바뀌면 자동 리셋. 법인·제품코드별 대수. */
function getThArrival_() {
  var res = openPoStatusForExport_();   // 전 국가 (화면 저장본 재사용)
  var today = Utilities.formatDate(new Date(), 'Asia/Seoul', 'yyyy-MM-dd');
  var ym = today.slice(0, 7);           // 이번 달(yyyy-MM)
  var byKey = {}, total = 0;
  (res.rows || []).forEach(function (r) {
    var corp = corpOfRow_(r); if (!corp) return;
    var eta = thYmd_(r.eta), qty = +r.shippedQtyActual || 0;
    if (qty <= 0 || !eta) return;
    if (eta.slice(0, 7) !== ym || eta > today) return;     // ETA 가 이번 달이고 오늘까지(이미 도착)
    var code = String(r.code || '').trim(); if (!code) return;
    var k = corp + '|' + code;
    var o = byKey[k] || (byKey[k] = { corp: corp, code: code, name: String(r.name || '').trim(), qty: 0 });
    o.qty += qty; total += qty;
  });
  return { asOf: today, ym: ym, byKey: byKey, total: total, generatedAt: res.generatedAt };
}

function exportThArrival() {
  var d = getThArrival_();
  var ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  var sh = ss.getSheetByName(ARRIVAL_TAB) || ss.insertSheet(ARRIVAL_TAB);
  sh.clearContents();
  var out = [['법인', '제품코드', '모델명', '도착대수', '기준일', '대상월']];
  Object.keys(d.byKey).sort().forEach(function (k) { var o = d.byKey[k]; out.push([o.corp, o.code, o.name, o.qty, d.asOf, d.ym]); });
  sh.getRange(1, 1, out.length, 6).setValues(out);
  Logger.log('당월 도착 %s건 · 합계 %s대 (%s, 기준 %s) → "%s" 탭 갱신', Object.keys(d.byKey).length, d.total, d.ym, d.asOf, ARRIVAL_TAB);
  return d;
}

/** 전 법인 펜딩PO(발행했으나 아직 미선적) = Open PO 요청수량 − 실제 출하수량.  법인·제품코드별 대수. */
function getThPendingPo_() {
  var res = openPoStatusForExport_();   // 전 국가 (화면 저장본 재사용)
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
