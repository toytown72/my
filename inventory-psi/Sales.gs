/**
 * 판매현황 — 베트남(eTrust 주문) · 태국(일일재고 메일) 통합 집계.
 *   추이 = 판매실적(막대) + 총재고(꺾은선, 보조축). 제품(model) 선택 시 그 제품 추이.
 *   두 나라를 같은 레이아웃으로 그리도록 범용 계약을 돌려줌:
 *     { ok, country, periodLabel, rows, sheetUrl,
 *       kpi:[{k,v,s,color}],  trend:{labels,series:[{name,data,color,type,axis}]},
 *       table:{cols:[{key,label,align,em,warn,mute}], rows:[{...}]},  basis, note }
 *
 *   날짜 필터 filter = { unit:'y'|'m'|'d', mode:'pick'|'range', values:[키...], from, to, salesOnly, model }
 *     - 키: 년='2026', 월='2026-11', 일='2026-11-19'
 *   getSalesInit(country)       : 필터용 기간 목록
 *   getSales(country, filter)   : 위 범용 계약
 *
 *   베트남 재고: 최신 수불부(기말+Intransit) − 이후 COM 설치 누계.  수불부 SKU 재고는
 *     재고·PSI 캐시(Data.gs)에서 읽음 → 베트남을 재고·PSI 탭에서 한 번 열어야 캐시가 생김.
 */

function salesPad2_(n) { return ('0' + n).slice(-2); }
function salesKeyOf_(unit, y, mo, d) {
  if (!y) return '';
  if (unit === 'y') return String(y);
  if (unit === 'm') return y + '-' + salesPad2_(mo);
  return y + '-' + salesPad2_(mo) + '-' + salesPad2_(d);
}
function salesKeys_(filter) {
  var unit = filter.unit || 'm';
  if (filter.mode === 'range' && filter.from && filter.to) return salesRangeKeys_(unit, filter.from, filter.to);
  return (filter.values || []).slice().sort();
}
function salesRangeKeys_(unit, from, to) {
  var out = [];
  if (unit === 'y') {
    var a = +from, b = +to; if (a > b) { var t = a; a = b; b = t; }
    for (var y = a; y <= b && out.length < 60; y++) out.push(String(y));
    return out;
  }
  function split(k) { var p = k.split('-'); return { y: +p[0], mo: +(p[1] || 1), d: +(p[2] || 1) }; }
  var s = split(from), e = split(to), cur, end;
  if (unit === 'm') { cur = new Date(s.y, s.mo - 1, 1); end = new Date(e.y, e.mo - 1, 1); }
  else { cur = new Date(s.y, s.mo - 1, s.d); end = new Date(e.y, e.mo - 1, e.d); }
  if (cur > end) { var tmp = cur; cur = end; end = tmp; }
  var guard = 0;
  while (cur <= end && guard++ < 1500) {
    if (unit === 'm') { out.push(cur.getFullYear() + '-' + salesPad2_(cur.getMonth() + 1)); cur.setMonth(cur.getMonth() + 1); }
    else { out.push(cur.getFullYear() + '-' + salesPad2_(cur.getMonth() + 1) + '-' + salesPad2_(cur.getDate())); cur.setDate(cur.getDate() + 1); }
  }
  return out;
}

/* ───────────── 베트남 (eTrust) ───────────── */

function salesVnRaw_() {
  var id = PSI.vnSheetId;
  if (!id) return { error: '베트남 시트가 설정되지 않았어요 (Code.gs PSI.vnSheetId).' };
  var ss; try { ss = SpreadsheetApp.openById(id); } catch (e) { return { error: '베트남 시트를 열지 못했어요: ' + e.message }; }
  var sh = ss.getSheetByName(PSI.vnSheetTab) || ss.getSheets()[0], url = ss.getUrl();
  var last = sh.getLastRow();
  if (last < 2) return { empty: true, url: url, recs: [] };
  var values = sh.getRange(1, 1, last, sh.getLastColumn()).getValues();
  var header = values[0].map(function (h) { return String(h).replace(/\s+/g, ' ').trim(); });
  var ci = {}; header.forEach(function (h, i) { if (ci[h] == null) ci[h] = i; });
  function col() { for (var k = 0; k < arguments.length; k++) if (ci[arguments[k]] != null) return ci[arguments[k]]; return -1; }
  var cStat = col('Order Status'), cOrd = col('Order Date'), cInst = col('Installation date'),
      cApp = col('Application Type'), cProd = col('Product Type', 'Product type'), cName = col('Product Name'), cCode = col('Product Code');
  if (cStat < 0 || cOrd < 0) return { error: '시트에서 Order Status / Order Date 열을 찾지 못했어요.' };
  var recs = [];
  for (var r = 1; r < values.length; r++) {
    var R = values[r];
    if (!R[cOrd] && (cInst < 0 || !R[cInst])) continue;
    recs.push({
      ord: vnSplitDate_(R[cOrd]), inst: cInst < 0 ? { y: 0, mo: 0, d: 0 } : vnSplitDate_(R[cInst]),
      com: String(R[cStat]).trim().toUpperCase() === 'COM',
      app: cApp < 0 ? '' : String(R[cApp]).trim(),
      name: cName < 0 ? '' : String(R[cName]).trim(),
      code: cCode < 0 ? '' : String(R[cCode]).trim()
    });
  }
  return { url: url, recs: recs };
}

function getSalesVnInit_() {
  var raw = salesVnRaw_();
  if (raw.error) return { error: raw.error };
  var ys = {}, ms = {}, ds = {};
  (raw.recs || []).forEach(function (r) {
    [r.inst, r.ord].forEach(function (x) {
      if (!x.y) return;
      ys[x.y] = 1; ms[salesKeyOf_('m', x.y, x.mo, x.d)] = 1; ds[salesKeyOf_('d', x.y, x.mo, x.d)] = 1;
    });
  });
  return salesPeriods_(ys, ms, ds, raw.url);
}

/** 베트남 수불부 월별 총재고(기말+Intransit) — 재고·PSI 캐시에서. 캐시 없으면 cached:false */
function vnStockSeries_() {
  // 월별 총재고는 자주 안 바뀌고 캐시시트 읽기가 느려서(수 초~수십 초) 10분 캐시
  var cache = CacheService.getUserCache(), key = 'vn_stock_' + PSI.parser;
  var hit = cache.get(key);
  if (hit) { try { return JSON.parse(hit); } catch (e) {} }
  var out = vnStockComputed_();
  try { cache.put(key, JSON.stringify(out), 600); } catch (e) {}
  return out;
}
function vnStockComputed_() {
  var list;
  try { list = listLedgers_('베트남'); } catch (e) { return { cached: false }; }
  if (!list || !list.length) return { cached: false };
  var ids = list.map(function (x) { return x.id; }), map;
  try { map = readSkus_(ids); } catch (e) { return { cached: false }; }
  var byMonth = {}, latestYm = '';
  list.forEach(function (x) {
    var j = map[x.id]; if (j == null) return;
    var sk; try { sk = JSON.parse(j).skus || []; } catch (e) { return; }
    var ym = x.folderYm;
    if (byMonth[ym] != null) return;                 // 같은 달 여러 파일이면 최신(mod desc) 먼저 → 유지
    var tot = 0;
    sk.forEach(function (s) { tot += (+s.e || 0) + (+s.t || 0); });
    byMonth[ym] = tot;
    if (ym > latestYm) latestYm = ym;
  });
  var cached = Object.keys(byMonth).length > 0;
  return { cached: cached, byMonth: byMonth, latestYm: latestYm, latestTotal: cached ? byMonth[latestYm] : null };
}
function vnNormCode_(s) { return String(s || '').toUpperCase().replace(/\s+/g, '').replace(/_.*$/, ''); }
/** 선택 월(ym 키)의 총재고: 수불부 있으면 그 값, 최신 이후면 COM 누계 차감, 그 외 null */
function vnStockAt_(key, stock, comByMonth) {
  if (stock.byMonth[key] != null) return stock.byMonth[key];
  if (stock.latestYm && key > stock.latestYm) {
    var s = stock.latestTotal;
    Object.keys(comByMonth).forEach(function (ym) { if (ym > stock.latestYm && ym <= key) s -= comByMonth[ym]; });
    return Math.max(0, s);
  }
  return null;
}
function vnCurrentStock_(stock, comByMonth) {
  if (!stock.cached) return null;
  var s = stock.latestTotal;
  Object.keys(comByMonth).forEach(function (ym) { if (ym > stock.latestYm) s -= comByMonth[ym]; });
  return Math.max(0, s);
}

/** 전 SKU 공통 '최근 3개월(데이터 전체, ≤nowYm)' 월평균 판매 — bySkuMonth{sku:{ym:qty}} → {avg{sku:n}, months[], div} */
function avg3BySku_(bySkuMonth, nowYm) {
  var ms = {};
  Object.keys(bySkuMonth).forEach(function (s) {
    Object.keys(bySkuMonth[s]).forEach(function (m) { if (!nowYm || m <= nowYm) ms[m] = 1; });
  });
  var last3 = Object.keys(ms).sort().slice(-3), set = {}; last3.forEach(function (m) { set[m] = 1; });
  var div = last3.length || 1, out = {};
  Object.keys(bySkuMonth).forEach(function (s) {
    var sum = 0; last3.forEach(function (m) { sum += (bySkuMonth[s][m] || 0); });
    out[s] = Math.round(sum / div);
  });
  return { avg: out, months: last3, div: div };
}

function getSalesVn_(filter) {
  var raw = salesVnRaw_();
  if (raw.error) return { ok: false, error: raw.error };
  if (raw.empty) return salesEmpty_('vn', raw.url);
  var unit = filter.unit || 'm', keys = salesKeys_(filter), keySet = {}; keys.forEach(function (k) { keySet[k] = 1; });
  var salesOnly = filter.salesOnly !== false, model = filter.model || '';
  var types = {}; (PSI.vnSalesTypes || []).forEach(function (t) { types[t] = 1; });

  var perKey = {}; keys.forEach(function (k) { perKey[k] = 0; });
  var bySku = {}, codeBySku = {}, comByMonth = {}, total = 0, rows = 0;
  raw.recs.forEach(function (r) {
    if (r.com && r.inst.y) { var mk = salesKeyOf_('m', r.inst.y, r.inst.mo, r.inst.d); comByMonth[mk] = (comByMonth[mk] || 0) + 1; }
    if (salesOnly && !types[r.app]) return;
    if (!r.com || !r.inst.y) return;
    var k = salesKeyOf_(unit, r.inst.y, r.inst.mo, r.inst.d);
    if (!keySet[k]) return;
    var sku = r.name || r.code || '(미상)';
    if (r.code && !codeBySku[sku]) codeBySku[sku] = r.code;
    bySku[sku] = (bySku[sku] || 0) + 1; rows++;
    if (!model || sku === model) { total++; perKey[k] = (perKey[k] || 0) + 1; }
  });

  var vnSkuMonth = {};   // 최근 3개월 월평균(설치완료)
  raw.recs.forEach(function (r) {
    if (!r.com || !r.inst.y) return;
    if (salesOnly && !types[r.app]) return;
    var sku = r.name || r.code || '(미상)', mk = salesKeyOf_('m', r.inst.y, r.inst.mo, r.inst.d);
    (vnSkuMonth[sku] = vnSkuMonth[sku] || {})[mk] = (vnSkuMonth[sku][mk] || 0) + 1;
  });
  var vnA3 = avg3BySku_(vnSkuMonth, Utilities.formatDate(new Date(), 'Asia/Seoul', 'yyyy-MM'));

  var stock = corpStockSeries_('베트남');
  var curStock = vnCurrentStock_(stock, comByMonth);
  var series = [{ name: '판매실적(설치완료)', data: keys.map(function (k) { return perKey[k] || 0; }), color: '#185FA5', type: 'bar', axis: 'y' }];
  var stockNote = stockLine_(series, keys, unit, model, stock, comByMonth, '베트남');

  var latestMm = (stock.cached && stock.byMonthModel) ? (stock.byMonthModel[stock.latestYm] || {}) : {};
  var latestMmT = (stock.cached && stock.byMonthModelT) ? (stock.byMonthModelT[stock.latestYm] || {}) : {};   // 수불부 운송중 → 재고는 순수 기말
  var vnCbm = (stock.cached && stock.codeByModel) || {};
  var vitr = getThIntransit('베트남'), vilk = (vitr && vitr.lookup) || {};   // 수출현황 운송중(실시간, 참고)
  var varr = getThArrival('베트남'), valk = (varr && varr.lookup) || {};     // 수출현황 당월 도착(월 리셋, 참고)
  var skuRows = Object.keys(bySku).sort(function (a, b) { return bySku[b] - bySku[a]; }).map(function (s, i) {
    var nk = tsNorm_(s), cd = codeBySku[s] || vnCbm[nk] || '';
    var st = (stock.cached && latestMm[nk] != null) ? (latestMm[nk] - (latestMmT[nk] || 0)) : null;   // 기말재고
    var tr = (stock.cached && latestMmT[nk] != null) ? latestMmT[nk] : null;   // 이동중 = 수불부 In-Transit
    var ex = vilk[nk]; if (ex == null && cd) ex = vilk[tsNorm_(cd)];   // 수출운송중
    var ar = valk[nk]; if (ar == null && cd) ar = valk[tsNorm_(cd)];   // 도착(당월)
    return { rank: i + 1, code: cd, name: s, sales: bySku[s], avg3: vnA3.avg[s] || 0, stock: (st == null ? null : st), transit: (tr == null ? null : tr), exTransit: (ex == null ? null : ex), arrival: (ar == null ? null : ar) };
  });

  return {
    ok: true, stockCold: !stock.cached, country: 'vn', sheetUrl: raw.url, rows: rows,
    periodLabel: salesPeriodLabel_(unit, keys), model: model,
    kpi: [
      { k: '판매실적(설치완료)', v: total, s: (salesOnly ? '렌탈+일시불' : '전체유형') + (model ? ' · ' + model : '') },
      { k: '판매 SKU 수', v: skuRows.length, s: '선택 기간' },
      { k: '현재고', v: curStock, s: stock.cached ? ('기준 ' + stock.latestYm + ' − 이후 설치') : '②캐시 필요', color: stock.cached ? null : 'mute' }
    ],
    trend: { labels: keys, series: series },
    table: {
      cols: [
        { key: 'code', label: '코드', align: 'left', mute: true },
        { key: 'name', label: '제품', align: 'left', em: true },
        { key: 'sales', label: '판매실적', align: 'right' },
        { key: 'avg3', label: '3개월평균', align: 'right', mute: true },
        { key: 'stock', label: '기말재고', align: 'right', mute: true }
      ],
      rows: salesCatRows_(skuRows, stock, filter.cat)
    },
    basis: '· <b>판매실적</b> = 설치완료(COM) 수량(설치일 기준). 상단에서 전체유형 전환. <b>3개월평균</b> = 최근 3개월(' + (vnA3.months.join('·') || '—') + ') 월평균 설치완료.<br>· <b>기말재고</b> = 수불부 기말(순수) · <b>이동중</b> = 수불부 In-Transit(선적 후 당월 미입고). 기말+이동중 = 재고·PSI 총재고.<br>· <b>수출운송중</b> = 수출현황 실시간 운송중 · <b>도착</b> = 수출현황 당월 도착(월 리셋). 참고용(가용 미반영).<br>· <b>가용 = 기말재고 + 이동중 − 판매실적</b>, <b>회전월 = 가용 ÷ 월평균 판매</b>. 제품을 누르면 재고 꺾은선이 함께 나와요.' + (stockNote ? '<br>· ' + stockNote : '')
  };
}
function pickSkuStock_(bySku, model) {
  var want = vnNormCode_(model);
  var keys = Object.keys(bySku);
  for (var i = 0; i < keys.length; i++) if (vnNormCode_(keys[i]) === want) return bySku[keys[i]];
  return null;
}

/* ───────────── 태국 (일일재고 메일 누적) ───────────── */

/** asof 칸을 'YYYY-MM-DD' 문자열로. 시트가 날짜를 DATE 로 자동변환해 Date 객체로 와도 처리(안 하면 NaN→null 직렬화). */
function salesThDay_(v) {
  if (v == null || v === '') return '';
  if (Object.prototype.toString.call(v) === '[object Date]') {
    if (isNaN(v.getTime())) return '';
    return v.getFullYear() + '-' + salesPad2_(v.getMonth() + 1) + '-' + salesPad2_(v.getDate());
  }
  var s = String(v).trim();
  var m = s.match(/(\d{4})\D+(\d{1,2})\D+(\d{1,2})/);           // YYYY-MM-DD
  if (m) return m[1] + '-' + salesPad2_(+m[2]) + '-' + salesPad2_(+m[3]);
  m = s.match(/^(\d{1,2})\D+(\d{1,2})\D+(\d{4})/);              // DD/MM/YYYY
  if (m) return m[3] + '-' + salesPad2_(+m[2]) + '-' + salesPad2_(+m[1]);
  return '';
}
function salesThGrouped_() {
  var sh = thSheet_();
  var url = sh.getParent().getUrl(), last = sh.getLastRow();
  if (last < 2) return { empty: true, url: url, byDate: {}, dates: [] };
  var V = sh.getRange(2, 1, last - 1, TH_HEAD.length).getValues(), byDate = {}, set = {}, seen = {};
  // 과거 중복누적 버그(asof Date 저장 → 중복거르기 실패)로 (날짜,모델)이 여러 번 쌓였을 수 있음.
  //   날짜·모델당 1행만(마지막 값) 사용해 총재고·판매 합계가 중복만큼 부풀려지는 것을 막음.
  V.forEach(function (r) {
    var d = salesThDay_(r[0]); if (!d) return; set[d] = 1;
    var key = d + '||' + String(r[3]);
    if (seen[key] != null) { byDate[d][seen[key]] = r; return; }   // 중복이면 덮어쓰기
    byDate[d] = byDate[d] || [];
    seen[key] = byDate[d].length;
    byDate[d].push(r);
  });
  return { url: url, byDate: byDate, dates: Object.keys(set).sort() };
}
function getSalesThInit_() {
  var d = thSalesData_();
  if (d.error) return { error: d.error };
  var nowYm = Utilities.formatDate(new Date(), 'Asia/Seoul', 'yyyyMM');
  var ys = {}, ms = {};
  Object.keys(d.byModel).forEach(function (nm) {
    Object.keys(d.byModel[nm].com).forEach(function (ym) { if (ym > nowYm) return; var y = ym.slice(0, 4); ys[y] = 1; ms[y + '-' + ym.slice(4, 6)] = 1; });
  });
  var res = salesPeriods_(ys, ms, {}, d.url);
  res.empty = Object.keys(ms).length === 0;
  return res;
}
function thRowModel_(rows, model) {   // 한 스냅샷에서 model 행 {ado, avail}
  var ado = 0, avail = 0;
  (rows || []).forEach(function (r) { if (String(r[3]) === model) { ado += (+r[7] || 0); avail += (+r[16] || 0); } });
  return { ado: ado, avail: avail };
}

/** 태국 수불부 월별 총재고(기말+Intransit) — 재고·PSI 캐시에서. 캐시 없으면 cached:false */
function thStockSeries_() {
  var cache = CacheService.getUserCache(), key = 'th_stock2_' + PSI.parser;
  var hit = cache.get(key);
  if (hit) { try { return JSON.parse(hit); } catch (e) {} }
  var out = thStockComputed_();
  if (out && out.cached) { try { cache.put(key, JSON.stringify(out), 600); } catch (e) {} }   // 빈 결과는 캐시 안 함 — 재파싱 직후 10분 공란 방지
  return out;
}
function thStockComputed_() {
  var list;
  try { list = listLedgers_('태국'); } catch (e) { return { cached: false }; }
  if (!list || !list.length) return { cached: false };
  var ids = list.map(function (x) { return x.id; }), map;
  try { map = readSkus_(ids); } catch (e) { return { cached: false }; }
  var byMonth = {}, byMonthModel = {}, byMonthModelT = {}, codeByModel = {}, partByYm = {}, prodByYm = {}, latestYm = '';
  list.forEach(function (x) {
    var j = map[x.id]; if (j == null) return;
    var sk; try { sk = JSON.parse(j).skus || []; } catch (e) { return; }
    var ym = x.folderYm;
    if (byMonth[ym] != null) return;                 // 같은 달 여러 파일이면 최신(mod desc) 먼저 → 유지
    var tot = 0, mm = {}, mt = {}, pm = {}, pm2 = {};
    sk.forEach(function (s) {
      var tr = (+s.t || 0), e = (+s.e || 0), q = e + tr;         // q=총재고(기말+운송중), tr=운송중
      var kc = tsNorm_(s.c || ''), kn = tsNorm_(s.n || ''), cc = String(s.c || '').trim();   // 코드·제품명 둘 다로 매칭
      if (s.cat === 'product') {                     // 제품(가전)
        tot += q;
        if (kc) { mm[kc] = (mm[kc] || 0) + q; mt[kc] = (mt[kc] || 0) + tr; if (cc && !codeByModel[kc]) codeByModel[kc] = cc; }
        if (kn && kn !== kc) { mm[kn] = (mm[kn] || 0) + q; mt[kn] = (mt[kn] || 0) + tr; if (cc && !codeByModel[kn]) codeByModel[kn] = cc; }
        var pdk = kc || kn; if (pdk) { var pdo = pm2[pdk] || (pm2[pdk] = { code: cc, name: String(s.n || '').trim() || cc, e: 0, t: 0 }); pdo.e += e; pdo.t += tr; if (!pdo.code && cc) pdo.code = cc; }   // 제품별 재고(판매 0 제품 표시용)
      } else if (s.cat === 'filter' || s.cat === 'part') {       // 부품/필터(재고만, 부품 토글용)
        var pk = kn || kc; if (!pk) return;
        var o = pm[pk] || (pm[pk] = { code: cc, name: String(s.n || '').trim() || cc, cat: s.cat, e: 0, t: 0 });
        o.e += e; o.t += tr; if (!o.code && cc) o.code = cc;
      }
    });
    byMonth[ym] = tot; byMonthModel[ym] = mm; byMonthModelT[ym] = mt; partByYm[ym] = pm; prodByYm[ym] = pm2; if (ym > latestYm) latestYm = ym;
  });
  var cached = Object.keys(byMonth).length > 0;
  return { cached: cached, byMonth: byMonth, byMonthModel: byMonthModel, byMonthModelT: byMonthModelT, codeByModel: codeByModel,
    partsLatest: partByYm[latestYm] || {}, prodLatest: prodByYm[latestYm] || {}, latestYm: latestYm, latestTotal: cached ? byMonth[latestYm] : null };
}

/* ───────── 공용: 법인 수불부 모델별 재고 (전 국가 판매현황 재고선) ─────────
 *   재고·PSI 수불부 캐시(listLedgers_/readSkus_)에서 법인별 월×모델 재고(기말+Intransit, 제품만)를 뽑음.
 *   byMonth[ym]=총재고, byMonthModel[ym]={정규모델:재고}. 코드·제품명 둘 다 키로 넣어 매칭률↑. */
function corpStockSeries_(corp) {
  var cache = CacheService.getUserCache(), key = 'corpstk_' + PSI.parser + '_' + corp;
  var hit = cache.get(key); if (hit) { try { return JSON.parse(hit); } catch (e) {} }
  var out = corpStockComputed_(corp);
  if (out && out.cached) { try { cache.put(key, JSON.stringify(out), 600); } catch (e) {} }   // 빈(캐시없음) 결과는 캐시 안 함 — 재파싱 직후 10분 공란 방지
  return out;
}
/** 편집기 1회 실행용 — 재고 캐시(corpstk_/th_stock2_) 즉시 삭제. 재파싱 직후 10분 공란을 바로 해소. */
function __clearStockCache() {
  var c = CacheService.getUserCache(), ks = ['th_stock2_' + PSI.parser];
  ['인도네시아', '베트남', '태국', '미국 방판', '미국'].forEach(function (corp) { ks.push('corpstk_' + PSI.parser + '_' + corp); });
  try { c.removeAll(ks); } catch (e) {}
  Logger.log('재고 캐시 삭제: %s', ks.join(', '));
  return ks;
}
function corpStockComputed_(corp) {
  var list;
  try { list = listLedgers_(corp); } catch (e) { return { cached: false }; }
  if (!list || !list.length) return { cached: false };
  var ids = list.map(function (x) { return x.id; }), map;
  try { map = readSkus_(ids); } catch (e) { return { cached: false }; }
  var byMonth = {}, byMonthModel = {}, byMonthModelT = {}, codeByModel = {}, partByYm = {}, prodByYm = {}, latestYm = '';
  list.forEach(function (x) {
    var j = map[x.id]; if (j == null) return;
    var sk; try { sk = JSON.parse(j).skus || []; } catch (e) { return; }
    var ym = x.folderYm;
    if (byMonth[ym] != null) return;                 // 같은 달 여러 파일이면 최신(mod desc) 먼저 → 유지
    var tot = 0, mm = {}, mt = {}, pm = {}, pm2 = {};
    sk.forEach(function (s) {
      var tr = (+s.t || 0), e = (+s.e || 0), q = e + tr;         // q=총재고(기말+운송중), tr=운송중
      var kc = tsNorm_(s.c || ''), kn = tsNorm_(s.n || ''), cc = String(s.c || '').trim();
      var kn2 = tsNorm_(String(s.n || '').replace(/\([^)]*\)/g, ' '));   // (ID-xxxxx) 등 괄호 꼬리 뗀 키 — 설치 모델명 매칭률↑ (AP-2025A(ID-700476)→AP2025A)
      if (s.cat === 'product') {
        tot += q;
        if (kc) { mm[kc] = (mm[kc] || 0) + q; mt[kc] = (mt[kc] || 0) + tr; if (cc && !codeByModel[kc]) codeByModel[kc] = cc; }
        if (kn && kn !== kc) { mm[kn] = (mm[kn] || 0) + q; mt[kn] = (mt[kn] || 0) + tr; if (cc && !codeByModel[kn]) codeByModel[kn] = cc; }
        if (kn2 && kn2 !== kn && kn2 !== kc) { mm[kn2] = (mm[kn2] || 0) + q; mt[kn2] = (mt[kn2] || 0) + tr; if (cc && !codeByModel[kn2]) codeByModel[kn2] = cc; }
        var pdk = kc || kn; if (pdk) { var pdo = pm2[pdk] || (pm2[pdk] = { code: cc, name: String(s.n || '').trim() || cc, e: 0, t: 0 }); pdo.e += e; pdo.t += tr; if (!pdo.code && cc) pdo.code = cc; }   // 제품별 재고(판매 0 제품 표시용)
      } else if (s.cat === 'filter' || s.cat === 'part') {
        var pk = kn || kc; if (!pk) return;
        var o = pm[pk] || (pm[pk] = { code: cc, name: String(s.n || '').trim() || cc, cat: s.cat, e: 0, t: 0 });
        o.e += e; o.t += tr; if (!o.code && cc) o.code = cc;
      }
    });
    byMonth[ym] = tot; byMonthModel[ym] = mm; byMonthModelT[ym] = mt; partByYm[ym] = pm; prodByYm[ym] = pm2; if (ym > latestYm) latestYm = ym;
  });
  var cached = Object.keys(byMonth).length > 0;
  return { cached: cached, byMonth: byMonth, byMonthModel: byMonthModel, byMonthModelT: byMonthModelT, codeByModel: codeByModel,
    partsLatest: partByYm[latestYm] || {}, prodLatest: prodByYm[latestYm] || {}, latestYm: latestYm, latestTotal: cached ? byMonth[latestYm] : null };
}
/** 추이 series 에 재고 꺾은선 추가 — 모델 미선택=총재고, 선택=그 모델 재고.
 *   instByMonth = 설치완료(차감) 월별 총합('YYYY-MM' 키) → 최신 수불부 이후 투영. 반환 = 안내문(없으면 ''). */
function stockLine_(series, keys, unit, model, stock, instByMonth, corpLabel) {
  if (!stock || !stock.cached) return '재고선은 재고·PSI 탭에서 ' + (corpLabel || '해당 법인') + '을(를) 한 번 열어 캐시를 만든 뒤 나와요.';
  if (unit !== 'm') return '재고(수불부)는 월 단위예요. 단위를 "월"로 바꾸면 재고 선이 나와요.';
  if (!model) {
    series.push({ name: '총재고', data: keys.map(function (k) { return vnStockAt_(k, stock, instByMonth || {}); }), color: '#D70015', type: 'line', axis: 'y1' });
    return '';
  }
  var nmSel = tsNorm_(model), bmm = stock.byMonthModel || {}, baseStock = (bmm[stock.latestYm] || {})[nmSel];
  var mData = keys.map(function (k) {
    var mm = bmm[k];
    if (mm && mm[nmSel] != null) return mm[nmSel];                 // 수불부 있는 달: 실측
    if (baseStock != null && k > stock.latestYm) return baseStock; // 최신 이후: 그 제품 최신 재고 유지
    return null;                                                  // 수불부 없는 과거 달: 공백
  });
  if (mData.some(function (v) { return v != null; })) {
    series.push({ name: '재고(' + model + ')', data: mData, color: '#D70015', type: 'line', axis: 'y1' });
    return '';
  }
  return '선택 제품은 수불부에서 매칭되는 재고가 없어요(코드·제품명 불일치).';
}

/* 태국 판매실적 = 월중판매_누적(건별)의 설치완료(Active Month · Net Order) 월별 집계.
 *   11월 이전 포함 전 기간이 이 시트에 있어, 일일재고 메일(최근분)과 달리 과거까지 나온다.
 *   총재고 = 최신 수불부(기말+Intransit) − 이후 설치 누계(월). 베트남과 같은 범용 계약. */
function getSalesTh_(filter) {
  var d = thSalesData_();
  if (d.error) return { ok: false, error: d.error };
  if (!d.byModel || !Object.keys(d.byModel).length) return salesEmpty_('th', d.url);
  var unit = filter.unit || 'm'; if (unit === 'd') unit = 'm';              // 월중판매는 월 단위
  var keys = salesKeys_({ unit: unit, mode: filter.mode, values: filter.values, from: filter.from, to: filter.to });
  var keySet = {}; keys.forEach(function (k) { keySet[k] = 1; });
  var model = filter.model || '';
  var nowYm = Utilities.formatDate(new Date(), 'Asia/Seoul', 'yyyyMM');
  function ymKey(ym) { return unit === 'y' ? ym.slice(0, 4) : ym.slice(0, 4) + '-' + ym.slice(4, 6); }

  var perKey = {}; keys.forEach(function (k) { perKey[k] = 0; });
  var bySku = {}, instByMonth = {}, total = 0, rows = 0;
  Object.keys(d.byModel).forEach(function (nm) {
    var m = d.byModel[nm];
    Object.keys(m.com || {}).forEach(function (ym) {           // 판매(순주문) = 주문월
      if (ym > nowYm) return;
      var c = m.com[ym] || 0;
      var k = ymKey(ym); if (!keySet[k]) return;
      bySku[m.model] = (bySku[m.model] || 0) + c; rows += c;
      if (!model || m.model === model) { total += c; perKey[k] = (perKey[k] || 0) + c; }
    });
    Object.keys(m.inst || {}).forEach(function (ym) {          // 재고 차감 = 설치완료월
      if (ym > nowYm) return;
      var mk = ym.slice(0, 4) + '-' + ym.slice(4, 6);
      instByMonth[mk] = (instByMonth[mk] || 0) + (m.inst[ym] || 0);
    });
  });

  var thSkuMonth = {};   // 최근 3개월 월평균(순주문)
  Object.keys(d.byModel).forEach(function (nm) { var m = d.byModel[nm];
    Object.keys(m.com || {}).forEach(function (ym) { if (ym > nowYm) return;
      (thSkuMonth[m.model] = thSkuMonth[m.model] || {})[ym] = (thSkuMonth[m.model][ym] || 0) + (m.com[ym] || 0); }); });
  var thA3 = avg3BySku_(thSkuMonth, nowYm);

  var stock = thStockSeries_();
  var curStock = vnCurrentStock_(stock, instByMonth);
  var series = [{ name: '판매(순주문)', data: keys.map(function (k) { return perKey[k] || 0; }), color: '#185FA5', type: 'bar', axis: 'y' }];
  var stockNote = '';
  if (stock.cached && unit === 'm') {
    if (!model) {
      series.push({ name: '총재고', data: keys.map(function (k) { return vnStockAt_(k, stock, instByMonth); }), color: '#D70015', type: 'line', axis: 'y1' });
    } else {
      var nmSel = tsNorm_(model);
      var modelCom = (d.byModel[nmSel] && d.byModel[nmSel].inst) || {};
      var bmm = stock.byMonthModel || {};
      var latestMm = bmm[stock.latestYm] || {};
      var baseStock = latestMm[nmSel];                        // 최신 수불부 그 제품 재고
      var mData = keys.map(function (k) {
        var mm = bmm[k];
        if (mm && mm[nmSel] != null) return mm[nmSel];        // 수불부 있는 달: 실측
        if (baseStock != null && k > stock.latestYm) {        // 최신 이후: 그 제품 설치 차감 투영
          var s = baseStock;
          Object.keys(modelCom).forEach(function (ym) {
            if (ym > nowYm) return;
            var mk = ym.slice(0, 4) + '-' + ym.slice(4, 6);
            if (mk > stock.latestYm && mk <= k) s -= modelCom[ym];
          });
          return Math.max(0, s);
        }
        return null;                                          // 수불부 없는 과거 달: 공백
      });
      if (mData.some(function (v) { return v != null; })) {
        series.push({ name: '재고(' + model + ')', data: mData, color: '#D70015', type: 'line', axis: 'y1' });
      } else {
        stockNote = '선택 제품은 수불부에서 매칭되는 재고가 없어요(코드·제품명 불일치).';
      }
    }
  } else if (!stock.cached) {
    stockNote = '재고선은 재고·PSI 탭에서 태국을 한 번 열어 캐시를 만든 뒤 나와요.';
  } else if (unit !== 'm') {
    stockNote = '재고(수불부)는 월 단위예요. 단위를 "월"로 바꾸면 재고 선이 나와요.';
  }

  var thLatestMm = (stock.cached && stock.byMonthModel) ? (stock.byMonthModel[stock.latestYm] || {}) : {};
  var thLatestMmT = (stock.cached && stock.byMonthModelT) ? (stock.byMonthModelT[stock.latestYm] || {}) : {};   // 수불부 운송중 → 재고는 순수 기말
  var thCbm = (stock.cached && stock.codeByModel) || {};               // 모델명→자재코드(수불부)
  var titr = getThIntransit('태국'), tilk = (titr && titr.lookup) || {};   // 수출현황 운송중(실시간, 참고)
  var tarr = getThArrival('태국'), talk = (tarr && tarr.lookup) || {};     // 수출현황 당월 도착(월 리셋, 참고)
  var skuRows = Object.keys(bySku).sort(function (a, b) { return bySku[b] - bySku[a]; }).map(function (s, i) {
    var nk = tsNorm_(s), cd = thCbm[nk] || '', st = (stock.cached && thLatestMm[nk] != null) ? (thLatestMm[nk] - (thLatestMmT[nk] || 0)) : null;   // 기말재고
    var tr = (stock.cached && thLatestMmT[nk] != null) ? thLatestMmT[nk] : null;   // 이동중 = 수불부 In-Transit
    var ex = tilk[nk]; if (ex == null && cd) ex = tilk[tsNorm_(cd)];   // 수출운송중
    var ar = talk[nk]; if (ar == null && cd) ar = talk[tsNorm_(cd)];   // 도착(당월)
    return { rank: i + 1, code: cd, name: s, sales: bySku[s], avg3: thA3.avg[s] || 0, stock: (st == null ? null : st), transit: (tr == null ? null : tr), exTransit: (ex == null ? null : ex), arrival: (ar == null ? null : ar) };
  });

  return {
    ok: true, stockCold: !stock.cached, country: 'th', sheetUrl: d.url, rows: rows, model: model,
    periodLabel: salesPeriodLabel_(unit, keys),
    kpi: [
      { k: '판매(순주문)', v: total, s: '주문월(Net Order) 기준' + (model ? ' · ' + model : '') },
      { k: '판매 SKU 수', v: skuRows.length, s: '선택 기간' },
      { k: '월평균', v: keys.length ? Math.round(total / keys.length) : 0, s: unit === 'y' ? '연 평균' : '월 평균' },
      { k: '현재고', v: curStock, s: stock.cached ? ('기준 ' + stock.latestYm + ' − 이후 설치') : '②캐시 필요', color: stock.cached ? null : 'mute' }
    ],
    trend: { labels: keys, series: series },
    table: {
      cols: [
        { key: 'code', label: '코드', align: 'left', mute: true },
        { key: 'name', label: '제품', align: 'left', em: true },
        { key: 'sales', label: '판매(순주문)', align: 'right' },
        { key: 'avg3', label: '3개월평균', align: 'right', mute: true },
        { key: 'stock', label: '기말재고', align: 'right', mute: true }
      ],
      rows: salesCatRows_(skuRows, stock, filter.cat)
    },
    basis: '· <b>판매(순주문)</b> = 월중판매_누적의 <b>순주문</b>(Net Order) 건수, <b>주문월</b> 기준(Gross YM·Order Date). <b>3개월평균</b> = 최근 3개월(' + (thA3.months.join('·') || '—') + ') 월평균 순주문.<br>· <b>기말재고</b> = 수불부 기말(순수) · <b>이동중</b> = 수불부 In-Transit(선적 후 당월 미입고). 기말+이동중 = 재고·PSI 총재고.<br>· <b>수출운송중</b> = 수출현황 실시간 운송중 · <b>도착</b> = 수출현황 당월 도착(월 리셋). 참고용(가용 미반영).<br>· <b>가용 = 기말재고 + 이동중 − 순주문</b>, <b>회전월 = 가용 ÷ 월평균 순주문</b>. 제품을 누르면 재고 꺾은선이 함께 나와요.' + (stockNote ? '<br>· ' + stockNote : '')
  };
}

/* ───────────── 공통 ───────────── */

/* 전체/제품/부품 토글(전 법인) — 부품=수불부(필터·부품) 재고 행. 표만 바뀌고 KPI·추이는 제품 기준 유지. */
function salesPartRows_(stock) {
  var pl = (stock && stock.cached && stock.partsLatest) || {};
  return Object.keys(pl).map(function (pk) {
    var p = pl[pk];
    return { code: p.code || '', name: p.name || p.code || pk, cat: (p.cat === 'filter' ? '필터' : '부품'),
      sales: null, task: null, target: null, rate: null, stock: (p.e + p.t), transit: (p.t || null), isPart: true };
  }).sort(function (a, b) { return (b.stock || 0) - (a.stock || 0); });
}
function salesCatRows_(skuRows, stock, catF) {
  catF = catF || 'all';
  var prod = mergeStockedProducts_(skuRows, (stock && stock.cached && stock.prodLatest) || null);   // 판매 0이어도 재고 있는 제품 포함
  if (catF === 'prod') return prod;
  var parts = salesPartRows_(stock);                                               // 필터·부품(수불부 재고 행)
  if (catF === 'part') return parts.filter(function (r) { return r.cat === '부품'; });   // 부품만
  if (catF === 'filter') return parts.filter(function (r) { return r.cat === '필터'; }); // 필터만
  return prod.concat(parts);                                                       // 전체(제품+필터+부품)
}
/** 판매행에 없는 '재고 보유 제품'을 제품 목록에 덧붙임 — 판매 0·재고만 표시. 코드·제품명(접미사 A/B 포함·제거)으로 중복 제거. */
function mergeStockedProducts_(skuRows, prodLatest) {
  skuRows = skuRows || [];
  if (!prodLatest) return skuRows;
  var seen = {}, strip = function (s) { return s.replace(/[A-Z]$/, ''); };
  skuRows.forEach(function (r) {
    var nn = tsNorm_(r.name || ''), nc = tsNorm_(r.code || '');
    if (nn) { seen[nn] = 1; var st = strip(nn); if (st) seen[st] = 1; }            // AP-3018 ↔ AP-3018B 접미사 매칭
    if (nc) seen[nc] = 1;
  });
  var add = [];
  Object.keys(prodLatest).forEach(function (pk) {
    var p = prodLatest[pk], nn = tsNorm_(p.name || ''), nc = tsNorm_(p.code || ''), st = nn ? strip(nn) : '';
    if ((nn && seen[nn]) || (st && seen[st]) || (nc && seen[nc])) return;          // 이미 판매행에 있음
    if (nn) seen[nn] = 1; if (nc) seen[nc] = 1;                                    // 재고 제품끼리 중복만 방지(접미사 변형은 각각 표시)
    add.push({ code: p.code || '', name: p.name || p.code || pk, sales: 0, avg3: 0, stock: (p.e || 0), transit: (p.t || null), noSale: true });
  });
  add.sort(function (a, b) { return (b.stock || 0) - (a.stock || 0); });
  return skuRows.concat(add);
}

function salesPeriods_(ys, ms, ds, url) {
  // NaN/빈값 제거 — 하나라도 섞이면 google.script.run 직렬화가 null 을 돌려줌(앱이 "응답 비었어요")
  var years = Object.keys(ys).map(Number).filter(function (n) { return !isNaN(n); }).sort(function (a, b) { return a - b; });
  var months = Object.keys(ms).filter(function (k) { return k && k.indexOf('NaN') < 0; }).sort();
  var days = Object.keys(ds).filter(function (k) { return k && k.indexOf('NaN') < 0; }).sort();
  return { sheetUrl: url, years: years, months: months, days: days };
}
function salesPeriodLabel_(unit, keys) {
  if (!keys || !keys.length) return '선택 없음';
  if (keys.length === 1) return keys[0];
  return keys[0] + ' ~ ' + keys[keys.length - 1] + ' (' + keys.length + ')';
}
function salesEmpty_(country, url) {
  var msg = country === 'th' ? '아직 누적된 태국 일일재고가 없어요. 새로고침하면 Gmail에서 읽어와요.'
    : country === 'id' ? '아직 누적된 인니 설치 자료가 없어요. 수집 웹앱(id-install)에서 월별 설치완료를 보내면 나와요.'
    : '아직 누적된 베트남 주문이 없어요.';
  return { ok: true, country: country, empty: true, sheetUrl: url, rows: 0, periodLabel: '자료 없음',
    kpi: [], trend: { labels: [], series: [] }, table: { cols: [], rows: [] }, basis: msg };
}

function getSalesInit(country) { return country === 'th' ? getSalesThInit_() : country === 'us' ? getSalesUsInit_() : country === 'usr' ? getSalesUsrInit_() : country === 'id' ? getSalesIdInit_() : getSalesVnInit_(); }
function getSales(country, filter) { filter = filter || {}; return country === 'th' ? getSalesTh_(filter) : country === 'us' ? getSalesUs_(filter) : country === 'usr' ? getSalesUsr_(filter) : country === 'id' ? getSalesId_(filter) : getSalesVn_(filter); }
