/**
 * 미국 시판 판매현황 — us-retail 수집기 시트(셀아웃·셀인, 일별)를 읽어 범용 계약으로 반환.
 *   셀아웃(판매조회 /api/sales/lookup) : (일자×제품) 수량·금액. 미국+캐나다 전체.
 *   셀인(PSI 3지역 initialSalesBuckets) : (일자×제품) 수량.
 *   두 값은 시차(셀아웃이 eTrust 배치라 ~8일 지연) — 한 차트에 셀아웃(막대)·셀인(선)으로 함께 표시.
 *
 *   시트 = PSI.usrSheetId (us-retail 수집기가 자동 생성한 '미국시판_판매현황')
 *     sellout 탭: [date, code, model, category, line, qty, amt, updatedAt]
 *     sellin  탭: [date, code, model, category, qty, updatedAt]
 *
 *   getSalesUsrInit_ : 기간 목록(일/월/년)
 *   getSalesUsr_     : 범용 계약(KPI·추이·표). Sales.gs 라우터(country='usr')에서 호출.
 */

function usrSS_() {
  var id = PSI.usrSheetId;
  if (!id || String(id).indexOf('PASTE') === 0) return null;
  try { return SpreadsheetApp.openById(id); } catch (e) { return null; }
}

/** 날짜 칸 → 'YYYY-MM-DD' (시트가 Date 로 자동변환해도 복원) */
function usrDay_(v) {
  if (v == null || v === '') return '';
  if (Object.prototype.toString.call(v) === '[object Date]') {
    if (isNaN(v.getTime())) return '';
    return v.getFullYear() + '-' + salesPad2_(v.getMonth() + 1) + '-' + salesPad2_(v.getDate());
  }
  var s = String(v).trim(), m = s.match(/(\d{4})\D+(\d{1,2})\D+(\d{1,2})/);
  return m ? (m[1] + '-' + salesPad2_(+m[2]) + '-' + salesPad2_(+m[3])) : '';
}

function usrRaw_() {
  var ss = usrSS_();
  if (!ss) return { error: '미국 시판 수집 시트가 아직 연결되지 않았어요. us-retail 수집기의 스프레드시트 ID 를 Code.gs PSI.usrSheetId 에 넣어 주세요.' };
  var url = ss.getUrl();
  function read(tab, n) {
    var sh = ss.getSheetByName(tab); if (!sh) return [];
    var last = sh.getLastRow(); if (last < 2) return [];
    return sh.getRange(2, 1, last - 1, n).getValues();
  }
  var sellout = read('sellout', 8).map(function (r) {
    return { date: usrDay_(r[0]), code: String(r[1] || '').trim(), model: String(r[2] || '').trim(), cat: String(r[3] || '').trim(), line: String(r[4] || '').trim(), qty: +r[5] || 0, amt: +r[6] || 0 };
  }).filter(function (r) { return r.date && r.code; });
  var sellin = read('sellin', 6).map(function (r) {
    return { date: usrDay_(r[0]), code: String(r[1] || '').trim(), model: String(r[2] || '').trim(), cat: String(r[3] || '').trim(), qty: +r[4] || 0 };
  }).filter(function (r) { return r.date && r.code; });
  var stock = read('stock', 6).map(function (r) {
    return { date: usrDay_(r[0]), code: String(r[1] || '').trim(), model: String(r[2] || '').trim(), cat: String(r[3] || '').trim(), qty: +r[4] || 0 };
  }).filter(function (r) { return r.date && r.code; });
  return { url: url, sellout: sellout, sellin: sellin, stock: stock };
}

/** 실재고 스냅샷(비정기) → 제품명별 시간순 [{d,q}]. 특정 시점 재고 = 그 이전 최신 스냅샷(carry-forward). */
function usrStockByName_(stockRows) {
  var byName = {};
  (stockRows || []).forEach(function (r) {
    if (!r.date) return;
    var nm = r.model || r.code;
    (byName[nm] = byName[nm] || []).push({ d: r.date, q: r.qty });
  });
  Object.keys(byName).forEach(function (nm) { byName[nm].sort(function (a, b) { return a.d < b.d ? -1 : (a.d > b.d ? 1 : 0); }); });
  return byName;
}
function usrStockAsOf_(arr, asof) {   // asof 이하 최신 스냅샷 수량(없으면 null)
  var v = null;
  for (var i = 0; i < arr.length; i++) { if (arr[i].d <= asof) v = arr[i].q; else break; }
  return v;
}

function getSalesUsrInit_() {
  var raw = usrRaw_();
  if (raw.error) return { error: raw.error };
  var ys = {}, ms = {}, ds = {};
  function add(d) { if (!d) return; var p = d.split('-'); ys[p[0]] = 1; ms[p[0] + '-' + p[1]] = 1; ds[d] = 1; }
  raw.sellout.forEach(function (r) { add(r.date); });
  raw.sellin.forEach(function (r) { add(r.date); });
  var res = salesPeriods_(ys, ms, ds, raw.url);
  res.empty = Object.keys(ms).length === 0;
  return res;
}

function getSalesUsr_(filter) {
  filter = filter || {};
  var raw = usrRaw_();
  if (raw.error) return { ok: false, error: raw.error };
  if (!raw.sellout.length && !raw.sellin.length) {
    return { ok: true, country: 'usr', empty: true, sheetUrl: raw.url, rows: 0, periodLabel: '자료 없음',
      kpi: [], trend: { labels: [], series: [] }, table: { cols: [], rows: [] },
      basis: '아직 미국 시판 누적이 없어요. psi.coway.do 에서 통합 북마클릿을 클릭하면 셀아웃·셀인이 일별로 쌓여요.' };
  }
  var unit = filter.unit || 'm';
  var keys = salesKeys_({ unit: unit, mode: filter.mode, values: filter.values, from: filter.from, to: filter.to });
  var keySet = {}; keys.forEach(function (k) { keySet[k] = 1; });
  var model = filter.model || '';
  var catF = filter.cat || 'all';                       // all | prod | part  (표 토글: 제품=Product, 부품=Filter·AS부속)
  function isProd_(c) { return (c || '') === 'Product'; }
  function catOk_(c) { return catF === 'all' ? true : (catF === 'prod' ? isProd_(c) : !isProd_(c)); }
  function keyOf(d) { var p = d.split('-'); return salesKeyOf_(unit, +p[0], +p[1], +p[2]); }

  // KPI·추이 셀아웃/셀인 = '가전(필터 제외)' 기준(제품 선택 시 그 제품). 표만 catF 토글로 걸러요.
  var outKey = {}, inKey = {}; keys.forEach(function (k) { outKey[k] = 0; inKey[k] = 0; });
  var bySku = {}, outTot = 0, inTot = 0, soLast = '', siLast = '';
  var prodModels = {};                                  // 판매 모델 수(가전만, 필터 제외)
  raw.sellout.forEach(function (r) {
    if (r.date > soLast) soLast = r.date;
    var k = keyOf(r.date); if (!keySet[k]) return;
    var nm = r.model || r.code;
    if (isProd_(r.cat) && r.qty > 0) prodModels[nm] = 1;
    var inChart = model ? (nm === model) : isProd_(r.cat);       // 추이/KPI는 필터(부품) 제외
    if (inChart) { outTot += r.qty; outKey[k] += r.qty; }
    if (catOk_(r.cat)) {                                          // 표는 전체/제품/부품 토글
      var s = bySku[nm] || (bySku[nm] = { name: nm, code: r.code, cat: r.cat || '', out: 0, inq: 0, amt: 0 });
      s.out += r.qty; s.amt += r.amt; if (!s.code) s.code = r.code;
    }
  });
  raw.sellin.forEach(function (r) {
    if (r.date > siLast) siLast = r.date;
    var k = keyOf(r.date); if (!keySet[k]) return;
    var nm = r.model || r.code;
    if (isProd_(r.cat) && r.qty > 0) prodModels[nm] = 1;
    var inChart = model ? (nm === model) : isProd_(r.cat);
    if (inChart) { inTot += r.qty; inKey[k] += r.qty; }
    if (catOk_(r.cat)) {
      var s = bySku[nm] || (bySku[nm] = { name: nm, code: r.code, cat: r.cat || '', out: 0, inq: 0, amt: 0 });
      s.inq += r.qty; if (!s.code) s.code = r.code;
    }
  });

  // ── 실재고(실사 스냅샷) carry-forward: 각 기간 끝 시점의 최신 스냅샷 합 ──
  //    실사는 initialProducts(가전 78종)만 수집되고 category 칸이 가전 대분류(category_large)라
  //    'Product' 필터에 안 걸림 → 추가 필터 없이 전부 사용(이미 가전만).
  var stkRows = (raw.stock || []);
  var byName = usrStockByName_(stkRows);
  var hasStock = stkRows.length > 0;
  var stkLast = ''; stkRows.forEach(function (r) { if (r.date > stkLast) stkLast = r.date; });
  function asofOf_(k) {
    if (unit === 'y') return k + '-12-31';
    if (unit === 'm') { var p = k.split('-'); return k + '-' + salesPad2_(new Date(+p[0], +p[1], 0).getDate()); }
    return k;   // 일 단위는 그 날짜 그대로
  }
  function stockTotalAsOf_(asof, mdl) {
    if (mdl) { var a = byName[mdl]; return a ? usrStockAsOf_(a, asof) : null; }
    var tot = 0, any = false;
    Object.keys(byName).forEach(function (nm) { var q = usrStockAsOf_(byName[nm], asof); if (q != null) { tot += q; any = true; } });
    return any ? tot : null;
  }
  var series = [
    { name: '셀아웃(판매)', data: keys.map(function (k) { return outKey[k] || 0; }), color: '#185FA5', type: 'bar', axis: 'y' },
    { name: '셀인(PSI)', data: keys.map(function (k) { return inKey[k] || 0; }), color: '#34C759', type: 'bar', axis: 'y' }
  ];
  if (hasStock) {
    var stkData = keys.map(function (k) { return stockTotalAsOf_(asofOf_(k), model); });
    if (stkData.some(function (v) { return v != null; }))
      series.push({ name: model ? ('재고(' + model + ')') : '재고(실사)', data: stkData, color: '#D70015', type: 'line', axis: 'y1' });
  }
  var curStock = hasStock ? stockTotalAsOf_('9999-12-31', model) : null;
  var usrSkuMonth = {};   // 최근 3개월 월평균(셀아웃)
  raw.sellout.forEach(function (r) { if (!catOk_(r.cat)) return; var nm = r.model || r.code, mk = String(r.date).slice(0, 7);
    (usrSkuMonth[nm] = usrSkuMonth[nm] || {})[mk] = (usrSkuMonth[nm][mk] || 0) + r.qty; });
  var usrA3 = avg3BySku_(usrSkuMonth, Utilities.formatDate(new Date(), 'Asia/Seoul', 'yyyy-MM'));
  var skuRows = Object.keys(bySku).sort(function (a, b) { return (bySku[b].out + bySku[b].inq) - (bySku[a].out + bySku[a].inq); })
    .map(function (nm, i) {
      var s = bySku[nm];
      var st = hasStock ? stockTotalAsOf_('9999-12-31', nm) : null;   // SKU별 현재고(실사 최신)
      return { rank: i + 1, name: s.name, code: s.code, cat: s.cat, out: s.out, avg3: usrA3.avg[nm] || 0, inq: s.inq, amt: Math.round(s.amt),
        stk: st, sales: s.out, stock: st, transit: null };           // 세부용: 판매=셀아웃, 재고=실사, 운송중 없음
    });

  return {
    ok: true, country: 'usr', sheetUrl: raw.url, rows: outTot + inTot, model: model,
    periodLabel: salesPeriodLabel_(unit, keys),
    kpi: [
      { k: '셀아웃(판매)', v: outTot, s: '가전 · 필터 제외' + (model ? ' · ' + model : '') },
      { k: '셀인(PSI)', v: inTot, s: 'PSI 판매 수량' + (model ? ' · ' + model : '') },
      { k: '판매 모델 수', v: Object.keys(prodModels).length, s: '가전 · 필터 제외' },
      { k: '현재고', v: curStock, s: hasStock ? ('실사 ' + (stkLast || '')) : '①실사 수집 필요', color: hasStock ? null : 'mute' }
    ],
    trend: { labels: keys, series: series },
    table: {
      cols: [
        { key: 'code', label: '코드', align: 'left', mute: true },
        { key: 'name', label: '제품', align: 'left', em: true },
        { key: 'cat', label: '구분', align: 'left', mute: true },
        { key: 'out', label: '셀아웃', align: 'right' },
        { key: 'avg3', label: '3개월평균', align: 'right', mute: true },
        { key: 'inq', label: '셀인', align: 'right' },
        { key: 'stk', label: '현재고', align: 'right', mute: true }
      ],
      rows: skuRows
    },
    basis: '· <b>셀아웃(파랑 막대)</b> = 판매조회 실판매 수량 중 <b>가전(필터·부속 제외)</b>, 일 기준(미국+캐나다 전체). 셀인과 같은 기준이라 나란히 비교돼요.<br>· <b>셀인(초록 막대)</b> = PSI 3지역(US·US East·Canada) 판매 수량(가전), 일 기준.<br>· 두 값은 <b>시차</b>가 있어요 — 셀아웃은 eTrust 배치라 보통 ~8일 늦어요 (셀아웃 최신 <b>' + (soLast || '—') + '</b> · 셀인 최신 <b>' + (siLast || '—') + '</b>).<br>· <b>재고(빨강 선)</b> = psi <b>실사 스냅샷(실재고)</b>을 각 시점 기준 최신값으로 이어붙인 선(carry-forward). 실사 최신 <b>' + (stkLast || '—') + '</b>.' + (hasStock ? '' : ' (아직 실사 미수집 — 통합 북마클릿 재클릭 시 수집)') + '<br>· 아래 표의 <b>전체/제품/부품</b> 토글로 품목을 골라 봐요(상단 KPI·추이는 가전 기준 고정). 제품 행을 누르면 그 제품만 추이로.'
  };
}
