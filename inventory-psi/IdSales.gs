/**
 * 인니 판매현황 — 설치 수량(월×모델 설치완료) 집계.
 *   별도 수집 웹앱(id-install)이 dashboard.coway.id 의 월별 설치완료(모델별)를 받아 쌓은
 *   누적 시트(install 탭)를 읽어, 태국·베트남·미국과 같은 범용 계약을 돌려줌.
 *   - '설치 수량' = Complete(설치 완료). 순주문(Net Order, 전월이월 포함)=task 는 표·KPI 로만.
 *   - 추이 꺾은선 = 재고(수불부 기말+Intransit, corpStockSeries_('인도네시아')). 모델 선택 시 그 모델 재고.
 *
 *   시트 열: ym · period · group · model · verified · task(net order) · complete(설치완료) · updatedAt
 *   PSI.id = { sheetId, sheetTab:'install' }  (Code.gs)
 */

var ID_HEAD = ['ym', 'period', 'group', 'model', 'verified', 'task', 'complete', 'updatedAt'];

/* sub 의 글자들이 s 안에 순서대로 다 나오면 true (부분수열). 색상코드 GR⊂GRAY, WT⊂WHITE, BG⊂BEIGE … */
function idSubseq_(sub, s) { var i = 0; for (var j = 0; j < s.length && i < sub.length; j++) if (s[j] === sub[i]) i++; return i === sub.length; }

/* 설치 모델명(dashboard)을 수불부 모델키로 해석.
 *   수불부 이름키: 'CHP-5730R_GR'→CHP5730RGR, 'AP-2025A(ID-700476)'→AP2025AID700476 (색상코드·부가꼬리표 붙음)
 *   설치 모델명  : 'CHP-5730R GRAY'(공백+색상단어), 'AP-2025A'(색상 없음)
 *   1) 정확히 일치하면 그 키. 2) 아니면 (색상단어 제외)기본명을 접두로 갖는 수불부키 중에서
 *      색상단어가 있으면 그 뒤꼬리(=색상코드)가 색상단어의 부분수열인 것, 없으면 가장 짧은 것(기본형). */
function idResolveKey_(model, cbm, nameKeys) {
  var nk = tsNorm_(model); if (cbm[nk] != null) return nk;
  var parts = String(model == null ? '' : model).trim().split(/\s+/);
  var colorWord = parts.length > 1 ? tsNorm_(parts[parts.length - 1]) : '';
  var base = parts.length > 1 ? tsNorm_(parts.slice(0, -1).join(' ')) : nk;
  if (!base) return null;
  if (cbm[base] != null && !colorWord) return base;
  var cands = nameKeys.filter(function (k) { return k.length > base.length && k.indexOf(base) === 0; });
  if (!cands.length) return cbm[base] != null ? base : null;
  if (colorWord) {
    var hit = cands.filter(function (k) { return idSubseq_(k.slice(base.length), colorWord); });
    if (!hit.length) return null;                                   // 색상단어 있는데 색상코드 안 맞으면 추정 안 함
    hit.sort(function (a, b) {                                       // 색상코드가 색상단어의 접두면 우선, 그다음 짧은 것
      var ca = a.slice(base.length), cb = b.slice(base.length);
      return (colorWord.indexOf(ca) === 0 ? 0 : 1) - (colorWord.indexOf(cb) === 0 ? 0 : 1) || ca.length - cb.length;
    });
    return hit[0];
  }
  cands.sort(function (a, b) { return a.length - b.length; });       // 색상 없음 → 기본형(가장 짧은 접두 후보)
  return cands[0];
}

/* 시트가 'YYYY-MM' 칸을 Date 로 자동변환해 와도 문자열 키로 되돌림 */
function idYmStr_(v) {
  if (Object.prototype.toString.call(v) === '[object Date]') {
    if (isNaN(v.getTime())) return '';
    return v.getFullYear() + '-' + ('0' + (v.getMonth() + 1)).slice(-2);
  }
  var s = String(v == null ? '' : v).trim(), m = s.match(/(\d{4})\D+(\d{1,2})/);
  return m ? (m[1] + '-' + ('0' + (+m[2])).slice(-2)) : s;
}

/* ── 누적 시트 → (월,모델) 정규화 ── */
function idRows_() {
  var c = PSI.id;
  if (!c || !c.sheetId) return { error: '인니 수집 시트가 설정되지 않았어요 (Code.gs PSI.id.sheetId).' };
  var ss; try { ss = SpreadsheetApp.openById(c.sheetId); } catch (e) { return { error: '인니 수집 시트를 열지 못했어요: ' + e.message }; }
  var sh = ss.getSheetByName(c.sheetTab || 'install') || ss.getSheets()[0], url = ss.getUrl();
  var last = sh.getLastRow();
  if (last < 2) return { empty: true, url: url, recs: [] };
  var V = sh.getRange(2, 1, last - 1, ID_HEAD.length).getValues(), recs = [];
  V.forEach(function (r) {
    var ym = idYmStr_(r[0]); if (!ym || !r[3]) return;
    recs.push({ ym: ym, group: String(r[2] || ''), model: String(r[3]),
      verified: +r[4] || 0, task: +r[5] || 0, complete: +r[6] || 0 });
  });
  return { url: url, recs: recs };
}

function getSalesIdInit_() {
  var raw = idRows_();
  if (raw.error) return { error: raw.error };
  var nowYm = Utilities.formatDate(new Date(), 'Asia/Seoul', 'yyyy-MM');
  var ys = {}, ms = {};
  (raw.recs || []).forEach(function (r) {
    if (r.ym > nowYm) return;                 // 미래월 제외
    var p = r.ym.split('-'); if (p[0]) { ys[p[0]] = 1; ms[r.ym] = 1; }
  });
  var res = salesPeriods_(ys, ms, {}, raw.url);
  res.empty = Object.keys(ms).length === 0;
  return res;
}

function getSalesId_(filter) {
  var raw = idRows_();
  if (raw.error) return { ok: false, error: raw.error };
  if (raw.empty || !raw.recs.length) return salesEmpty_('id', raw.url);
  var unit = filter.unit || 'm'; if (unit === 'd') unit = 'm';          // 월 단위 집계(일별 없음)
  var keys = salesKeys_({ unit: unit, mode: filter.mode, values: filter.values, from: filter.from, to: filter.to });
  var keySet = {}; keys.forEach(function (k) { keySet[k] = 1; });
  var model = filter.model || '';
  var nowYm = Utilities.formatDate(new Date(), 'Asia/Seoul', 'yyyy-MM');
  function ymKey(ym) { return unit === 'y' ? ym.slice(0, 4) : ym; }

  var perKey = {}, taskKey = {}; keys.forEach(function (k) { perKey[k] = 0; taskKey[k] = 0; });
  var bySku = {}, taskSku = {}, catSku = {}, instByMonthM = {}, total = 0, taskTotal = 0, rows = 0;
  raw.recs.forEach(function (r) {
    if (r.ym > nowYm) return;
    instByMonthM[r.ym] = (instByMonthM[r.ym] || 0) + r.complete;   // 총재고 차감 투영용(월별 설치완료)
    var k = ymKey(r.ym); if (!keySet[k]) return;
    bySku[r.model] = (bySku[r.model] || 0) + r.complete;
    taskSku[r.model] = (taskSku[r.model] || 0) + r.task;
    if (r.group) catSku[r.model] = r.group;
    rows += r.complete;
    if (!model || r.model === model) {
      total += r.complete; perKey[k] += r.complete;
      taskTotal += r.task; taskKey[k] += r.task;
    }
  });

  var idSkuMonth = {};   // 최근 3개월 월평균(설치완료)
  raw.recs.forEach(function (r) { if (r.ym > nowYm) return; (idSkuMonth[r.model] = idSkuMonth[r.model] || {})[r.ym] = (idSkuMonth[r.model][r.ym] || 0) + r.complete; });
  var idA3 = avg3BySku_(idSkuMonth, nowYm);

  var stock = corpStockSeries_('인도네시아');
  var curStock = vnCurrentStock_(stock, instByMonthM);
  var latestMm = (stock.cached && stock.byMonthModel) ? (stock.byMonthModel[stock.latestYm] || {}) : {};
  var latestMmT = (stock.cached && stock.byMonthModelT) ? (stock.byMonthModelT[stock.latestYm] || {}) : {};   // 수불부 자체 In-Transit → 재고는 순수 기말로
  var idCbm = (stock.cached && stock.codeByModel) || {};
  var idNameKeys = Object.keys(idCbm).filter(function (k) { return !/^\d+$/.test(k); });   // 이름키만(코드키 제외)
  var iitr = getThIntransit('인도네시아'), iilk = (iitr && iitr.lookup) || {};   // 수출현황 법인_운송중_요약(실시간, 참고용)
  var iarr = getThArrival('인도네시아'), ialk = (iarr && iarr.lookup) || {};     // 수출현황 당월 도착(실시간, 월 리셋)
  var skuRows = Object.keys(bySku).sort(function (a, b) { return bySku[b] - bySku[a]; }).map(function (s, i) {
    var nk = tsNorm_(s), key = stock.cached ? idResolveKey_(s, idCbm, idNameKeys) : null;   // 설치 모델명 → 수불부 키(색상 매칭)
    if (!key) key = nk;
    var cd = idCbm[key] || '', st = (stock.cached && latestMm[key] != null) ? (latestMm[key] - (latestMmT[key] || 0)) : null;   // 기말재고(수불부 운송중 제외)
    var tr = (stock.cached && latestMmT[key] != null) ? latestMmT[key] : null;   // 이동중 = 수불부 In-Transit(선적 후 당월 미입고)
    var ex = iilk[key]; if (ex == null && cd) ex = iilk[tsNorm_(cd)]; if (ex == null && key !== nk) ex = iilk[nk];   // 수출운송중(수출현황 실시간, 가용 미반영)
    var ar = ialk[key]; if (ar == null && cd) ar = ialk[tsNorm_(cd)]; if (ar == null && key !== nk) ar = ialk[nk];   // 도착(수출현황 당월, 참고)
    return { rank: i + 1, code: cd, name: s, cat: catSku[s] || '', sales: bySku[s], avg3: idA3.avg[s] || 0, task: taskSku[s] || 0, stock: (st == null ? null : st), transit: (tr == null ? null : tr), exTransit: (ex == null ? null : ex), arrival: (ar == null ? null : ar) };
  });

  var series = [{ name: '설치완료', data: keys.map(function (k) { return perKey[k] || 0; }), color: '#185FA5', type: 'bar', axis: 'y' }];
  var stockNote = stockLine_(series, keys, unit, model, stock, instByMonthM, '인도네시아');

  return {
    ok: true, stockCold: !stock.cached, country: 'id', sheetUrl: raw.url, rows: rows, model: model,
    periodLabel: salesPeriodLabel_(unit, keys),
    kpi: [
      { k: '설치완료', v: total, s: '설치 수량(Complete)' + (model ? ' · ' + model : '') },
      { k: '순주문(Net)', v: taskTotal, s: '전월이월 포함' },
      { k: '현재고', v: curStock, s: stock.cached ? ('기준 ' + stock.latestYm + ' − 이후 설치') : '②캐시 필요', color: stock.cached ? null : 'mute' },
      { k: '모델 수', v: skuRows.length, s: '선택 기간' }
    ],
    trend: { labels: keys, series: series },
    table: {
      cols: [
        { key: 'code', label: '코드', align: 'left', mute: true },
        { key: 'name', label: '모델', align: 'left', em: true },
        { key: 'cat', label: '제품군', align: 'left', mute: true },
        { key: 'sales', label: '설치완료', align: 'right' },
        { key: 'avg3', label: '3개월평균', align: 'right', mute: true },
        { key: 'task', label: '순주문', align: 'right', mute: true },
        { key: 'stock', label: '기말재고', align: 'right', mute: true }
      ],
      rows: salesCatRows_(skuRows, stock, filter.cat)
    },
    basis: '· <b>설치완료</b> = dashboard.coway.id 월별 <b>Complete</b>(설치 완료) 수량, 모델별. <b>순주문(Net)</b>=Task(전월이월 포함).<br>' +
      '· <b>3개월평균</b> = 최근 3개월(' + (idA3.months.join('·') || '—') + ') 월평균 설치완료(기간 선택과 무관).<br>' +
      '· <b>기말재고</b> = 수불부 기말(순수) · <b>이동중</b> = 수불부 In-Transit(선적 후 당월 미입고). 기말+이동중 = 재고·PSI 총재고.<br>' +
      '· <b>수출운송중</b> = 수출현황 실시간 운송중(ETD지남·ETA전) · <b>도착</b> = 수출현황 당월 도착(ETA 이번 달, 월 리셋). 참고용(가용 미반영).<br>' +
      '· <b>가용 = 기말재고 + 이동중 − 순주문</b>(남은 재고), <b>회전월 = 가용 ÷ 월평균 설치완료</b>(남은 재고로 몇 개월).<br>' +
      '· 모델을 누르면 그 모델의 재고 꺾은선이 함께 나와요.' + (stockNote ? '<br>· ' + stockNote : '')
  };
}
