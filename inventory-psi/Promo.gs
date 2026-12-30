/**
 * 프로모션분석 — 각국 Coway 사이트에서 수집·축적한 프로모션(제품별·월·할인폭)을
 *   판매현황(월·SKU)과 엮어 "할인폭 대비 판매 증가(uplift)"를 분석.
 *   저장: cacheSs_()의 '프로모션이력' 시트(append-only).
 *   열: capturedAt|country|ym|productName|skuCode|promoTitle|promoType|discountType|discountValue|priceNormal|pricePromo|startDate|endDate|url
 *   - recordPromo(country, rows) : 수집기/수동입력 → append (귀속월 ym 자동)
 *   - getPromo(country)          : (sku|제품명, ym) 최신 1건 dedupe
 *   - getPromoAnalysis(country)  : 프로모션 × 판매 월시계열 조인 → 제품별 uplift
 *   판매 월시계열은 Sales.gs 재사용(태국=thSalesData_, 베트남=salesVnRaw_). 인니·미국은 2차.
 */

var PROMO_SHEET = '프로모션이력';
var PROMO_COLS = ['capturedAt', 'country', 'ym', 'productName', 'skuCode', 'promoTitle', 'promoType', 'discountType', 'discountValue', 'priceNormal', 'pricePromo', 'startDate', 'endDate', 'url'];
var PROMO_CNAME = { th: '태국', vn: '베트남', id: '인니', us: '미국시판' };

/** 수집 북마클릿이 클립보드로 복사한 JSON 을 앱에서 붙여넣어 기록 — 인증된 google.script.run 경로.
 *  통합 북마클릿은 {country, rows} 를 복사하므로 payload 의 country 를 우선 사용(없으면 앱 선택 국가). */
function importPromo(country, json) {
  var parsed;
  try { parsed = JSON.parse(json); } catch (e) { return { error: 'JSON 파싱 실패: ' + (e && e.message || e) }; }
  var rows = Array.isArray(parsed) ? parsed : (parsed && parsed.rows) || null;
  var ctry = (parsed && !Array.isArray(parsed) && parsed.country) || country;
  if (!Array.isArray(rows) || !rows.length) return { error: '행 배열(JSON)이 아니에요.' };
  if (!ctry) return { error: '국가를 알 수 없어요(페이로드에 country 없음).' };
  var res = recordPromo(ctry, rows);
  if (res && !res.error) res.country = ctry;
  return res;
}

function promoSheet_() {
  var ss = cacheSs_(), sh = ss.getSheetByName(PROMO_SHEET);
  if (!sh) {
    sh = ss.insertSheet(PROMO_SHEET);
    sh.getRange(1, 1, 1, PROMO_COLS.length).setValues([PROMO_COLS]);
    sh.getRange('A:N').setNumberFormat('@');
    sh.setFrozenRows(1);
  }
  return sh;
}

function promoCountries_() { return ['th', 'vn', 'id', 'us']; }   // 판매 데이터 있는 국가

function getPromoInit() {
  return { countries: promoCountries_().map(function (c) { return { code: c, name: PROMO_CNAME[c] || c }; }) };
}

function promoYm_(d) {
  return Utilities.formatDate(d || new Date(), Session.getScriptTimeZone() || 'Asia/Seoul', 'yyyy-MM');
}

/** 수집기/수동입력 → 프로모션이력 append.
 *  rows=[{productName,skuCode,promoTitle,promoType,discountType,discountValue,priceNormal,pricePromo,startDate,endDate,url,ym?}] */
function recordPromo(country, rows) {
  if (!country) return { error: '국가가 없어요.' };
  if (!Array.isArray(rows) || !rows.length) return { error: '기록할 프로모션이 없어요.' };
  var cap = Date.now(), defYm = promoYm_(), out = [];
  rows.forEach(function (r) {
    var name = String(r.productName || '').trim(), sku = String(r.skuCode || '').trim();
    if (!name && !sku) return;
    var ym = /^\d{4}-\d{2}$/.test(String(r.ym || '')) ? String(r.ym) : defYm;
    function num(v) { return (v == null || v === '') ? '' : (isNaN(+v) ? '' : +v); }
    out.push([String(cap), String(country), ym, name, sku,
      String(r.promoTitle || ''), String(r.promoType || ''), String(r.discountType || ''),
      num(r.discountValue), num(r.priceNormal), num(r.pricePromo),
      String(r.startDate || ''), String(r.endDate || ''), String(r.url || '')]);
  });
  if (!out.length) return { error: '기록할 유효 프로모션이 없어요.' };
  var sh = promoSheet_();
  sh.getRange(sh.getLastRow() + 1, 1, out.length, PROMO_COLS.length).setValues(out);
  return { saved: out.length, ym: defYm };
}

/** 수동 1건 추가(앱 폼) */
function addPromoManual(country, row) { return recordPromo(country, [row || {}]); }

/** country 프로모션 읽기 → (sku|정규제품명, ym) 최신 capturedAt dedupe → 제품별 byYm */
function getPromo(country) {
  var sh = promoSheet_(), last = sh.getLastRow();
  if (last < 2) return { country: country, months: [], promos: [] };
  var V = sh.getRange(2, 1, last - 1, PROMO_COLS.length).getValues();
  var byKey = {}, months = {};
  V.forEach(function (r) {
    if (String(r[1]) !== country) return;
    var ym = String(r[2]), name = String(r[3]), sku = String(r[4]);
    if (!ym) return;
    var ident = sku ? tsNorm_(sku) : tsNorm_(name);
    if (!ident) return;
    var key = ident + '|' + ym, cap = +r[0] || 0, ex = byKey[key];
    if (!ex || cap >= ex.cap) byKey[key] = {
      cap: cap, ident: ident, ym: ym, name: name, sku: sku,
      title: String(r[5]), promoType: String(r[6]), discountType: String(r[7]),
      discountValue: (r[8] === '' ? null : +r[8]), priceNormal: (r[9] === '' ? null : +r[9]), pricePromo: (r[10] === '' ? null : +r[10])
    };
    months[ym] = 1;
  });
  var byIdent = {};
  Object.keys(byKey).forEach(function (k) {
    var x = byKey[k], p = byIdent[x.ident] || (byIdent[x.ident] = { ident: x.ident, name: x.name, sku: x.sku, byYm: {} });
    if (!p.name && x.name) p.name = x.name;
    if (!p.sku && x.sku) p.sku = x.sku;
    p.byYm[x.ym] = { title: x.title, promoType: x.promoType, discountType: x.discountType, discountValue: x.discountValue, priceNormal: x.priceNormal, pricePromo: x.pricePromo };
  });
  return { country: country, months: Object.keys(months).sort(), promos: Object.keys(byIdent).map(function (k) { return byIdent[k]; }) };
}

/** 국가별 월·SKU 판매 시계열 → {bySku:{정규키:{'yyyy-mm':qty}}, nameByKey, codeByKey, note} */
function salesBySkuMonth_(country) {
  var bySku = {}, nameByKey = {}, codeByKey = {};
  function put(key, ym, qty, name, code) {
    if (!key) return;
    (bySku[key] = bySku[key] || {})[ym] = (bySku[key][ym] || 0) + qty;
    if (name && !nameByKey[key]) nameByKey[key] = name;
    if (code && !codeByKey[key]) codeByKey[key] = code;
  }
  if (country === 'th') {
    var d = thSalesData_();
    if (d.error || !d.byModel) return { bySku: bySku, nameByKey: nameByKey, codeByKey: codeByKey, note: d.error || '태국 판매 데이터가 없어요.' };
    var cbm = (thStockSeries_() || {}).codeByModel || {};
    Object.keys(d.byModel).forEach(function (nm) {
      var m = d.byModel[nm], key = tsNorm_(m.model);
      Object.keys(m.com || {}).forEach(function (ym6) {
        var ym = ym6.slice(0, 4) + '-' + ym6.slice(4, 6);
        put(key, ym, m.com[ym6] || 0, m.model, cbm[key] || '');
      });
    });
  } else if (country === 'vn') {
    var raw = salesVnRaw_();
    if (raw.error) return { bySku: bySku, nameByKey: nameByKey, codeByKey: codeByKey, note: raw.error };
    (raw.recs || []).forEach(function (r) {
      if (!r.com || !r.inst.y) return;
      var sku = r.name || r.code || '', key = tsNorm_(sku || r.code);
      var mk = r.inst.y + '-' + ('0' + r.inst.mo).slice(-2);
      put(key, mk, 1, sku, r.code);
    });
  } else if (country === 'id') {
    var idr = idRows_();
    if (idr.error) return { bySku: bySku, nameByKey: nameByKey, codeByKey: codeByKey, note: idr.error };
    var icbm = (corpStockSeries_('인도네시아') || {}).codeByModel || {};
    (idr.recs || []).forEach(function (r) {
      if (!r.model) return;
      var key = tsNorm_(r.model);
      put(key, r.ym, r.complete || 0, r.model, icbm[key] || '');
    });
  } else if (country === 'us') {
    var ur = usrRaw_();
    if (ur && ur.error) return { bySku: bySku, nameByKey: nameByKey, codeByKey: codeByKey, note: ur.error };
    ((ur && ur.sellout) || []).forEach(function (r) {   // 미국시판 셀아웃(실판매), 월별
      var nm = r.model || r.code;
      put(tsNorm_(nm || r.code), String(r.date).slice(0, 7), r.qty || 0, nm, r.code);
    });
  } else {
    return { bySku: bySku, nameByKey: nameByKey, codeByKey: codeByKey, note: (PROMO_CNAME[country] || country) + ' 판매 월시계열은 준비중이에요.' };
  }
  return { bySku: bySku, nameByKey: nameByKey, codeByKey: codeByKey, note: '' };
}

/** 핵심: 프로모션 × 판매 월시계열 조인 → 제품별 uplift(프로모션 월 평균 vs 평상 월 평균) */
function getPromoAnalysis(country) {
  var promo = getPromo(country), sales = salesBySkuMonth_(country);
  var rows = [], months = {};
  promo.promos.forEach(function (p) {
    var sm = (p.sku && sales.bySku[tsNorm_(p.sku)]) || sales.bySku[tsNorm_(p.name)] || sales.bySku[p.ident] || null;
    var smByYm = sm || {};
    var mset = {};
    Object.keys(smByYm).forEach(function (m) { mset[m] = 1; });
    Object.keys(p.byYm).forEach(function (m) { mset[m] = 1; });
    var ms = Object.keys(mset).sort(), byYm = {}, promoSum = 0, promoN = 0, baseSum = 0, baseN = 0, discSum = 0, discN = 0;
    ms.forEach(function (m) {
      months[m] = 1;
      var s1 = smByYm[m] || 0, pm = p.byYm[m], on = !!pm;
      byYm[m] = { sales: s1, onPromo: on, discountType: on ? pm.discountType : '', discountValue: on ? pm.discountValue : null, title: on ? pm.title : '' };
      if (on) { promoSum += s1; promoN++; if (pm.discountValue != null) { discSum += pm.discountValue; discN++; } }
      else { baseSum += s1; baseN++; }
    });
    var promoAvg = promoN ? promoSum / promoN : null, baseAvg = baseN ? baseSum / baseN : null;
    var uplift = (promoAvg != null && baseAvg != null && baseAvg > 0) ? (promoAvg - baseAvg) / baseAvg : null;
    rows.push({
      sku: p.sku || '', name: p.name || p.sku || p.ident, matched: !!sm, byYm: byYm,
      promoAvg: promoAvg == null ? null : Math.round(promoAvg), baseAvg: baseAvg == null ? null : Math.round(baseAvg),
      uplift: uplift == null ? null : Math.round(uplift * 1000) / 10,
      avgDiscount: discN ? Math.round(discSum / discN * 10) / 10 : null,
      promoMonths: promoN, baseMonths: baseN
    });
  });
  rows.sort(function (a, b) { return (b.uplift == null ? -1e9 : b.uplift) - (a.uplift == null ? -1e9 : a.uplift); });
  return { country: country, cname: PROMO_CNAME[country] || country, months: Object.keys(months).sort(), rows: rows, salesNote: sales.note || '', hasPromo: promo.promos.length > 0 };
}
