/**
 * 태국 월중판매 누적 시트 → 설치완료(COM) 집계로 수불부 재고를 "판매 반영 현재고"로.
 *   시트: PSI.thSales (건별 주문, 월별 탭). 1행 = 1대.
 *   열(헤더명으로 탐색): Order Status(…Net Order만), Active Month(설치완료 YYYYMM), Product(모델코드).
 *
 *   thSalesData_()        : 모델별 집계(캐시 6h). {byModel:{정규모델:{model,com:{주문월:n},inst:{설치월:n},total}}, maxYm}
 *                           com=주문월(순주문)=판매 막대 / inst=설치완료월=재고 차감.
 *   getThStockAdj(baseYm) : 기준월(수불부) 이후 설치완료(inst) 차감량. {asOf, base, total, byModel:{정규모델:{model,dec}}}
 *   checkThSales()        : 편집기 1회 실행 → 권한 승인 + 집계 로그
 */

function tsNorm_(s) { return String(s == null ? '' : s).toUpperCase().replace(/[^A-Z0-9]/g, ''); }
function tsPad2_(n) { return (n < 10 ? '0' : '') + n; }
function tsYm_(v) {   // Active Month → 'YYYYMM'
  if (v == null || v === '') return '';
  if (Object.prototype.toString.call(v) === '[object Date]') {
    if (isNaN(v.getTime())) return '';
    return '' + v.getFullYear() + tsPad2_(v.getMonth() + 1);
  }
  var s = String(v).replace(/[^0-9]/g, '');
  return s.length >= 6 ? s.slice(0, 6) : '';
}
function tsOrderYm_(g, o) {   // 주문월 'YYYYMM' — Gross YM 우선, 없으면 Order Date
  var gs = String(g == null ? '' : g).replace(/[^0-9]/g, '');
  if (gs.length >= 6) { var y = +gs.slice(0, 4); if (y >= 2015 && y <= 2035) return gs.slice(0, 6); }
  if (Object.prototype.toString.call(o) === '[object Date]') {
    if (!isNaN(o.getTime())) { var y2 = o.getFullYear(); if (y2 >= 2015 && y2 <= 2035) return '' + y2 + tsPad2_(o.getMonth() + 1); }
    return '';
  }
  if (o != null && o !== '') { var d = new Date(o); if (d && !isNaN(d.getTime())) { var y3 = d.getFullYear(); if (y3 >= 2015 && y3 <= 2035) return '' + y3 + tsPad2_(d.getMonth() + 1); } }
  return '';
}
function tsFindCol_(head, needle, exact) {
  for (var i = 0; i < head.length; i++) {
    var h = String(head[i]).replace(/\s+/g, ' ').trim();
    if (exact ? (h.toLowerCase() === needle.toLowerCase()) : (h.toLowerCase().indexOf(needle.toLowerCase()) >= 0)) return i;
  }
  return -1;
}

/** 모든 월탭 → 모델별 주문월(com·순주문)+설치월(inst) 건수 (Net Order만). 캐시 6h. */
function thSalesData_() {
  var cache = CacheService.getScriptCache(), key = 'th_sales_v2';
  var hit = cache.get(key);
  if (hit) { try { return JSON.parse(hit); } catch (e) {} }
  var c = PSI.thSales;
  var ss; try { ss = SpreadsheetApp.openById(c.id); } catch (e) { return { error: '태국 월중판매 시트를 열지 못했어요(' + e.message + ').', byModel: {}, maxYm: '' }; }
  var byModel = {}, maxYm = '', scanned = 0, netN = 0;
  ss.getSheets().forEach(function (sh) {
    var last = sh.getLastRow(), lastC = sh.getLastColumn();
    if (last < 2 || lastC < 1) return;
    var head = sh.getRange(1, 1, 1, lastC).getValues()[0];
    var iProd = tsFindCol_(head, c.colProduct, true);
    var iGross = tsFindCol_(head, c.colGross, false);
    var iOrder = tsFindCol_(head, c.colOrder, false);
    var iActive = tsFindCol_(head, c.colActive, false);
    var iStatus = tsFindCol_(head, c.colStatus, false);
    if (iProd < 0) return;
    if (iGross < 0 && iOrder < 0 && iActive < 0) return;
    var cols = [iProd]; [iGross, iOrder, iActive, iStatus].forEach(function (x) { if (x >= 0) cols.push(x); });
    var minC = Math.min.apply(null, cols), maxC = Math.max.apply(null, cols);
    var n = last - 1, w = maxC - minC + 1;                      // 필요한 열 구간만 1회 읽기(왕복 최소화)
    var block = sh.getRange(2, minC + 1, n, w).getValues();
    var pP = iProd - minC, pG = iGross >= 0 ? iGross - minC : -1, pO = iOrder >= 0 ? iOrder - minC : -1, pA = iActive >= 0 ? iActive - minC : -1, pS = iStatus >= 0 ? iStatus - minC : -1;
    for (var i = 0; i < n; i++) {
      var r = block[i];
      scanned++;
      if (pS >= 0) { if (!/net\s*order/i.test(String(r[pS]))) continue; }
      netN++;
      var prod = String(r[pP] == null ? '' : r[pP]).trim(); if (!prod) continue;
      var nm = tsNorm_(prod);
      var m = byModel[nm] || (byModel[nm] = { model: prod, com: {}, inst: {}, total: 0 });
      var oym = tsOrderYm_(pG >= 0 ? r[pG] : '', pO >= 0 ? r[pO] : '');   // 주문월(순주문)
      if (oym) { m.com[oym] = (m.com[oym] || 0) + 1; m.total++; if (oym > maxYm) maxYm = oym; }
      if (pA >= 0) { var aym = tsYm_(r[pA]); if (aym) m.inst[aym] = (m.inst[aym] || 0) + 1; }   // 설치완료월(재고 차감)
    }
  });
  var out = { byModel: byModel, maxYm: maxYm, scanned: scanned, net: netN, url: ss.getUrl() };
  try { cache.put(key, JSON.stringify(out), 21600); } catch (e) {}   // 6시간(트리거로 30분마다 데움, 너무 크면 캐시 생략)
  return out;
}

/** 수불부 기준월(baseYm 'YYYY-MM') 이후 설치완료 차감량 (모델별 + 합계). */
function getThStockAdj(baseYm) {
  var d = thSalesData_();
  if (d.error) return { error: d.error, byModel: {}, total: 0 };
  var base = String(baseYm || '').replace(/[^0-9]/g, '').slice(0, 6);   // '202611'
  var byModel = {}, total = 0;
  Object.keys(d.byModel).forEach(function (nm) {
    var com = d.byModel[nm].inst || {}, sum = 0;   // 설치완료월(재고 차감)
    Object.keys(com).forEach(function (ym) { if (ym > base) sum += com[ym]; });
    if (sum > 0) { byModel[nm] = { model: d.byModel[nm].model, dec: sum }; total += sum; }
  });
  return { asOf: d.maxYm, base: base, total: total, byModel: byModel, url: d.url };
}

/** 수출현황이 내보낸 '법인_운송중_요약' 읽기 → 해당 법인만 {total, lookup:{정규모델:대수}, asOf}. 제품코드·모델명 둘 다 키로. */
function getThIntransit(corp) {
  var c = PSI.thIntransit; if (!c) return { total: 0, lookup: {} };
  var ss; try { ss = SpreadsheetApp.openById(c.sheetId); } catch (e) { return { error: '수출현황 운송중 시트를 열지 못했어요(공유 확인).', total: 0, lookup: {} }; }
  var sh = ss.getSheetByName(c.tab);
  if (!sh) return { note: '운송중 요약 시트 없음 — 수출현황에서 exportThIntransit 실행 필요', total: 0, lookup: {} };
  var last = sh.getLastRow(); if (last < 2) return { total: 0, lookup: {}, asOf: '' };
  var V = sh.getRange(2, 1, last - 1, 5).getValues();   // 법인, 제품코드, 모델명, 운송중대수, 기준일
  var want = String(corp || '').trim();
  var lookup = {}, total = 0, asOf = '';
  V.forEach(function (r) {
    if (want && String(r[0] || '').trim() !== want) return;    // 해당 법인만
    var code = String(r[1] || '').trim(), name = String(r[2] || '').trim(), qty = +r[3] || 0;
    if (r[4]) asOf = (Object.prototype.toString.call(r[4]) === '[object Date]') ? Utilities.formatDate(r[4], 'Asia/Seoul', 'yyyyMMdd') : String(r[4]);
    if (!qty) return;
    total += qty;
    var kc = tsNorm_(code), kn = tsNorm_(name);
    if (kc) lookup[kc] = (lookup[kc] || 0) + qty;
    if (kn && kn !== kc) lookup[kn] = (lookup[kn] || 0) + qty;   // 모델명으로도 매칭되게
  });
  return { total: total, lookup: lookup, asOf: asOf };
}

/** 전 법인 당월 도착(수출현황 exportThArrival 생성) → 판매현황 '도착' 열(참고). corp 지정 시 해당 법인만. */
function getThArrival(corp) {
  var c = PSI.thArrival; if (!c) return { total: 0, lookup: {} };
  var ss; try { ss = SpreadsheetApp.openById(c.sheetId); } catch (e) { return { error: '수출현황 도착 시트를 열지 못했어요(공유 확인).', total: 0, lookup: {} }; }
  var sh = ss.getSheetByName(c.tab);
  if (!sh) return { note: '도착 요약 시트 없음 — 수출현황에서 exportThArrival 실행 필요', total: 0, lookup: {} };
  var last = sh.getLastRow(); if (last < 2) return { total: 0, lookup: {}, asOf: '' };
  var V = sh.getRange(2, 1, last - 1, 6).getValues();   // 법인, 제품코드, 모델명, 도착대수, 기준일, 대상월
  var want = String(corp || '').trim();
  var lookup = {}, total = 0, asOf = '', ym = '';
  V.forEach(function (r) {
    if (want && String(r[0] || '').trim() !== want) return;
    var code = String(r[1] || '').trim(), name = String(r[2] || '').trim(), qty = +r[3] || 0;
    if (r[4]) asOf = (Object.prototype.toString.call(r[4]) === '[object Date]') ? Utilities.formatDate(r[4], 'Asia/Seoul', 'yyyyMMdd') : String(r[4]);
    if (r[5]) ym = String(r[5]).trim();
    if (!qty) return;
    total += qty;
    var kc = tsNorm_(code), kn = tsNorm_(name);
    if (kc) lookup[kc] = (lookup[kc] || 0) + qty;
    if (kn && kn !== kc) lookup[kn] = (lookup[kn] || 0) + qty;
  });
  return { total: total, lookup: lookup, asOf: asOf, ym: ym };
}

/** 편집기 1회: 권한 승인 + 집계 확인 */
function checkThSales() {
  var d = thSalesData_();
  if (d.error) { Logger.log(d.error); return; }
  Logger.log('스캔 %s행 · Net Order %s건 · 모델 %s종 · 최신 설치월 %s', d.scanned, d.net, Object.keys(d.byModel).length, d.maxYm);
  var top = Object.keys(d.byModel).map(function (k) { return [d.byModel[k].model, d.byModel[k].total]; }).sort(function (a, b) { return b[1] - a[1]; }).slice(0, 8);
  Logger.log('상위 모델(설치완료 누계): %s', top.map(function (x) { return x[0] + '=' + x[1]; }).join(', '));
  var adj = getThStockAdj('2026-11');
  Logger.log("2026-11 기준 이후 설치완료 차감 합계 = %s대 (최신 %s)", adj.total, adj.asOf);
}

/** 집계 캐시 데우기(트리거용). 월중판매 재계산 + 6h 재캐시 → 사용자는 즉시 응답. */
function warmThSalesCache() {
  CacheService.getScriptCache().remove('th_sales_v2');
  thSalesData_();
}
/** 편집기 1회: 30분마다 캐시 데우는 트리거 설치 + 지금 1회 데움(권한 승인 필요). */
function setupThWarm() {
  ScriptApp.getProjectTriggers().forEach(function (tr) { if (tr.getHandlerFunction() === 'warmThSalesCache') ScriptApp.deleteTrigger(tr); });
  ScriptApp.newTrigger('warmThSalesCache').timeBased().everyMinutes(30).create();
  warmThSalesCache();
  Logger.log('warmThSalesCache 트리거 30분 설정 + 캐시 데움 완료');
}
