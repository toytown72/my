/**
 * 비교 탭 — 내 제시 수량 ↔ 법인이 보낸 PO·FCST 수량을 SKU별·월별로 누적 비교.
 *   누적 저장: 캐시 스프레드시트(cacheSs_)의 '비교이력' 시트.
 *   열: capturedAt | corp | kind(po|fcst) | ym(YYYY-MM) | code | name | cat | corpQty | propQty
 *   - PO  : recordPoCompare  — 법인 PO 판정행 + getPoPropose(live) 제시 → 입고월(m2)에 기록
 *   - FCST: recordFcstCompare — FcstApp가 만든 월별(4개월) corpPO·제시 스냅샷을 그대로 기록
 *   재기록 = '그 달 전체 교체': 기록하는 입고월(들)의 기존 (corp,kind) 행을 지우고 새로 씀
 *     → 수정본에서 빠진 코드도 자동 정리(clearCompareYms_). 다른 월은 그대로 누적.
 *   읽기: getCompare — (corp,kind)별, (ym,code) 최신 1건 집계 + 예상 기말재고·회전월.
 *   궤적: 2026 기말(현재고포지션) 출발 → 기록월마다 입고(제시/법인)−판매(동일) → 월별 누적 기말재고 2선.
 *         제시·법인 궤적 간격 = 누적 PO 차이(판매·현재고 상쇄) → 연말로 벌어지는 재고차가 그대로 드러남.
 */

var COMPARE_SHEET = '비교이력';

function compareSheet_() {
  var ss = cacheSs_();
  var sh = ss.getSheetByName(COMPARE_SHEET);
  if (!sh) {
    sh = ss.insertSheet(COMPARE_SHEET);
    sh.getRange(1, 1, 1, 9).setValues([['capturedAt', 'corp', 'kind', 'ym', 'code', 'name', 'cat', 'corpQty', 'propQty']]);
    sh.getRange('A:I').setNumberFormat('@');
    sh.setFrozenRows(1);
  }
  return sh;
}

/** 비교 탭 초기화 — 법인 목록(PO 설정 법인 재사용) */
function getCompareInit() {
  var corps = [];
  try { corps = (getPoCountries() || []).map(function (x) { return x.corp; }); } catch (e) {}
  if (!corps.length) corps = ['태국', '인니', '베트남', '미국'];
  return { corps: corps };
}

/** PO검증 판정행 → 비교이력 기록. rows=[{code,name,desc,cat,qty}] (PoApp P.data.rows) */
function recordPoCompare(corp, rows) {
  if (!Array.isArray(rows) || !rows.length) return { error: '기록할 PO 품목이 없어요.' };
  var c = {};
  try { c = poCfg_(corp) || {}; } catch (e) {}
  var lag = (c && c.lead != null) ? +c.lead : ((typeof PSI !== 'undefined' && PSI.po && PSI.po.inboundLag) || 2);
  var now = new Date();
  var d = new Date(now.getFullYear(), now.getMonth() + lag, 1);          // 입고월 = 당월 + 리드
  var ym = Utilities.formatDate(d, Session.getScriptTimeZone() || 'Asia/Seoul', 'yyyy-MM');

  // 제시(실판매 live) — code 정규화 매핑
  var prop = {};
  try {
    var pp = getPoPropose(corp, { bases: ['live'], cat: 'all' });
    (pp && pp.rows || []).forEach(function (r) {
      var k = poNorm_(r.code); if (k) prop[k] = (r.poLive != null ? r.poLive : 0);
    });
  } catch (e) {}

  var cap = Date.now(), out = [];
  rows.forEach(function (r) {
    var code = String(r.code || ''), qty = +r.qty || 0;
    if (!code && !qty) return;
    var k = poNorm_(code);
    var p = (prop[k] != null) ? prop[k] : 0;
    out.push([String(cap), String(corp), 'po', ym, code, String(r.name || r.desc || ''), String(r.cat || 'product'), qty, p]);
  });
  if (!out.length) return { error: '기록할 유효 품목이 없어요.' };
  var ymSet = {}; ymSet[ym] = 1;
  var replaced = clearCompareYms_(corp, 'po', ymSet);        // 같은 입고월 기존 기록 교체(이전 코드 정리)
  var sh = compareSheet_();
  sh.getRange(sh.getLastRow() + 1, 1, out.length, 9).setValues(out);
  return { saved: out.length, ym: ym, replaced: replaced };
}

/** FcstApp 스냅샷 → 비교이력 기록. rows=[{code,name,cat,ym,corpQty,propQty}] (SKU×4개월) */
function recordFcstCompare(corp, rows) {
  if (!Array.isArray(rows) || !rows.length) return { error: '기록할 FCST 품목이 없어요.' };
  var cap = Date.now(), out = [];
  rows.forEach(function (r) {
    var code = String(r.code || ''), ym = String(r.ym || '');
    if (!code || !/^\d{4}-\d{2}$/.test(ym)) return;
    out.push([String(cap), String(corp), 'fcst', ym, code, String(r.name || ''), String(r.cat || 'product'), +r.corpQty || 0, +r.propQty || 0]);
  });
  if (!out.length) return { error: '기록할 유효 품목이 없어요.' };
  var ymSet = {}; out.forEach(function (r) { ymSet[r[3]] = 1; });
  var replaced = clearCompareYms_(corp, 'fcst', ymSet);      // 업로드한 월 전체 교체(이전 코드 정리)
  var sh = compareSheet_();
  sh.getRange(sh.getLastRow() + 1, 1, out.length, 9).setValues(out);
  return { saved: out.length, replaced: replaced };
}

/** (corp,kind)에서 ym 집합에 해당하는 기존 행 제거 — 재기록 시 '그 달 전체 교체'용 */
function clearCompareYms_(corp, kind, yms) {
  var sh = compareSheet_(), last = sh.getLastRow();
  if (last < 2) return 0;
  var vals = sh.getRange(2, 1, last - 1, 4).getValues();   // capturedAt,corp,kind,ym
  var removed = 0;
  for (var i = last - 1; i >= 2; i--) {
    var r = vals[i - 2];
    if (String(r[1]) === corp && String(r[2]) === kind && yms[String(r[3])]) { sh.deleteRow(i); removed++; }
  }
  return removed;
}

/** (corp,kind)별 누적 비교 — (ym,code) 최신 1건 dedupe 후 SKU 집계 */
function getCompare(corp, kind) {
  kind = (kind === 'fcst') ? 'fcst' : 'po';
  var sh = compareSheet_(), last = sh.getLastRow();
  if (last < 2) return { corp: corp, kind: kind, months: [], rows: [], capturedAt: null };
  var vals = sh.getRange(2, 1, last - 1, 9).getValues();   // capturedAt,corp,kind,ym,code,name,cat,corpQty,propQty
  var byKey = {}, lastCap = 0;
  vals.forEach(function (r) {
    if (String(r[1]) !== corp || String(r[2]) !== kind) return;
    var ym = String(r[3]), code = String(r[4]);
    if (!ym || !code) return;
    var cap = +r[0] || 0;
    var key = ym + '|' + code;
    var ex = byKey[key];
    if (!ex || cap >= ex.cap) byKey[key] = { cap: cap, ym: ym, code: code, name: String(r[5] || ''), cat: String(r[6] || 'product'), c: +r[7] || 0, p: +r[8] || 0 };
    if (cap > lastCap) lastCap = cap;
  });
  var months = {}, skus = {};
  Object.keys(byKey).forEach(function (k) {
    var x = byKey[k];
    months[x.ym] = 1;
    var s = skus[x.code] || (skus[x.code] = { code: x.code, name: x.name, cat: x.cat, byYm: {}, sumC: 0, sumP: 0 });
    s.byYm[x.ym] = { c: x.c, p: x.p, d: x.p - x.c };
    s.sumC += x.c; s.sumP += x.p;
    if (!s.name && x.name) s.name = x.name;
    if (!s.cat && x.cat) s.cat = x.cat;
  });
  var monthsArr = Object.keys(months).sort();
  var rows = Object.keys(skus).map(function (code) { var s = skus[code]; s.sumD = s.sumP - s.sumC; return s; });
  rows.sort(function (a, b) { return Math.abs(b.sumD) - Math.abs(a.sumD); });   // 차이 큰 순

  // ── 예상 기말재고·회전월 (현재고·월평균판매 가정, getPoPropose 재사용) ──
  //   재고포지션 = 현재고 + 운송중 + 펜딩,  소진 = 월평균판매 × 누적월수
  //   기말(제시) = 재고포지션 + 제시PO누적 − 소진,  기말(법인) = 재고포지션 + 법인PO누적 − 소진
  //   회전월 = 기말 ÷ 월평균판매  → 제시는 목표 근처, 법인은 과재고/부족이 드러남
  var stk = { available: false };
  try {
    var pp = getPoPropose(corp, { bases: ['live'], cat: 'all' });
    var pm = {};
    (pp && pp.rows || []).forEach(function (r) {
      var k = poNorm_(r.code); if (!k) return;
      var base = (r.stock == null) ? null : (r.stock + (+r.intransit || 0) + (+r.pending || 0));
      pm[k] = { base: base, demand: (r.dLive != null ? +r.dLive : null), turn: r.turn };
    });
    var nM = monthsArr.length || 1, sB = 0, sDem = 0, sEP = 0, sEC = 0, nOk = 0, sTurn = 0;
    var totP = [], totC = [];                                  // 월별 누적 기말재고(합계) — 궤적
    for (var mi = 0; mi < nM; mi++) { totP[mi] = 0; totC[mi] = 0; }
    rows.forEach(function (s) {
      var m = pm[poNorm_(s.code)];
      if (!m || m.base == null || !(m.demand > 0)) return;
      var consume = m.demand * nM;
      s.base = Math.round(m.base); s.demand = Math.round(m.demand * 10) / 10; s.turnTarget = m.turn;
      s.endProp = Math.round(m.base + s.sumP - consume);
      s.endCorp = Math.round(m.base + s.sumC - consume);
      s.turnProp = Math.round((s.endProp / m.demand) * 10) / 10;
      s.turnCorp = Math.round((s.endCorp / m.demand) * 10) / 10;
      // ── 월별 누적 궤적: 2026 기말(현재고포지션) 출발 → 월마다 입고−판매 ──
      var curP = m.base, curC = m.base, pP = [], pC = [], qP = [], qC = [];
      for (var i = 0; i < nM; i++) {
        var by = s.byYm[monthsArr[i]] || { c: 0, p: 0 };
        curP += (by.p || 0) - m.demand;
        curC += (by.c || 0) - m.demand;
        pP.push(Math.round(curP)); pC.push(Math.round(curC));
        qP.push(Math.round((curP / m.demand) * 10) / 10);
        qC.push(Math.round((curC / m.demand) * 10) / 10);
        totP[i] += curP; totC[i] += curC;
      }
      s.pathProp = pP; s.pathCorp = pC; s.turnPathProp = qP; s.turnPathCorp = qC;
      sB += m.base; sDem += m.demand; sEP += s.endProp; sEC += s.endCorp; nOk++;
      if (m.turn) sTurn += m.turn;
    });
    if (nOk) stk = {
      available: true, nSku: nOk, nMonths: nM,
      baseSum: Math.round(sB), demandSum: Math.round(sDem),
      endProp: Math.round(sEP), endCorp: Math.round(sEC),
      turnProp: sDem > 0 ? Math.round((sEP / sDem) * 10) / 10 : null,
      turnCorp: sDem > 0 ? Math.round((sEC / sDem) * 10) / 10 : null,
      turnTargetAvg: Math.round((sTurn / nOk) * 10) / 10,
      // 합계 궤적(월별 기말재고·회전월) — 연말로 벌어지는 재고차이
      pathProp: totP.map(function (v) { return Math.round(v); }),
      pathCorp: totC.map(function (v) { return Math.round(v); }),
      turnPathProp: totP.map(function (v) { return sDem > 0 ? Math.round((v / sDem) * 10) / 10 : null; }),
      turnPathCorp: totC.map(function (v) { return sDem > 0 ? Math.round((v / sDem) * 10) / 10 : null; })
    };
  } catch (e) { stk = { available: false, err: String(e && e.message || e) }; }

  return { corp: corp, kind: kind, months: monthsArr, rows: rows, stock: stk, capturedAt: lastCap || null };
}

/** 특정 달 교정 삭제 — (corp,kind,ym) 행 제거 */
function clearCompare(corp, kind, ym) {
  var sh = compareSheet_(), last = sh.getLastRow();
  if (last < 2) return { removed: 0 };
  var vals = sh.getRange(2, 1, last - 1, 4).getValues();   // capturedAt,corp,kind,ym
  var removed = 0;
  for (var i = last - 1; i >= 2; i--) {
    var r = vals[i - 2];
    if (String(r[1]) === corp && String(r[2]) === kind && (!ym || String(r[3]) === ym)) { sh.deleteRow(i); removed++; }
  }
  return { removed: removed };
}
