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

/* 모델명에서 색상 꼬리표 제거 → 기본 모델명. dashboard는 'CHP-5730R GRAY'로 보내지만 수불부엔 'CHP-5730R'만 있어 매칭 실패 → 색상 떼고 재매칭용 */
function idBaseModel_(s) {
  var COLORS = /\b(GRAY|GREY|WHITE|BLACK|BEIGE|SILVER|GOLD|BLUE|NAVY|PINK|RED|GREEN|IVORY|BROWN|CHAMPAGNE|MINT|ROSE|CORAL|SKY|LIME|VIOLET|PURPLE|YELLOW|ORANGE|COPPER|BRONZE|TITANIUM|PLATINUM|STEEL|WINE|CREAM|SAND|STONE|CHARCOAL)\b/gi;
  return String(s || '').replace(COLORS, ' ').replace(/\s+/g, ' ').trim();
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

  var stock = corpStockSeries_('인도네시아');
  var curStock = vnCurrentStock_(stock, instByMonthM);
  var latestMm = (stock.cached && stock.byMonthModel) ? (stock.byMonthModel[stock.latestYm] || {}) : {};
  var idCbm = (stock.cached && stock.codeByModel) || {};
  var iitr = getThIntransit('인도네시아'), iilk = (iitr && iitr.lookup) || {};   // 인트랜짓 = 법인_운송중_요약
  var skuRows = Object.keys(bySku).sort(function (a, b) { return bySku[b] - bySku[a]; }).map(function (s, i) {
    var nk = tsNorm_(s), cd = idCbm[nk], st = stock.cached ? latestMm[nk] : null, bk = '';
    if ((cd == null || st == null) && stock.cached) {                 // 색상 변형(GRAY/BEIGE 등) → 색상 떼고 기본 모델명으로 재매칭
      bk = tsNorm_(idBaseModel_(s));
      if (bk && bk !== nk) { if (cd == null) cd = idCbm[bk]; if (st == null) st = latestMm[bk]; }
    }
    cd = cd || '';
    var tr = iilk[nk]; if (tr == null && cd) tr = iilk[tsNorm_(cd)]; if (tr == null && bk) tr = iilk[bk];
    return { rank: i + 1, code: cd, name: s, cat: catSku[s] || '', sales: bySku[s], task: taskSku[s] || 0, stock: (st == null ? null : st), transit: (tr == null ? null : tr) };
  });

  var series = [{ name: '설치완료', data: keys.map(function (k) { return perKey[k] || 0; }), color: '#185FA5', type: 'bar', axis: 'y' }];
  var stockNote = stockLine_(series, keys, unit, model, stock, instByMonthM, '인도네시아');

  return {
    ok: true, country: 'id', sheetUrl: raw.url, rows: rows, model: model,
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
        { key: 'task', label: '순주문', align: 'right', mute: true },
        { key: 'stock', label: '재고', align: 'right', mute: true }
      ],
      rows: salesCatRows_(skuRows, stock, filter.cat)
    },
    basis: '· <b>설치완료</b> = dashboard.coway.id 월별 <b>Complete</b>(설치 완료) 수량, 모델별.<br>' +
      '· <b>' + (model ? '재고(' + model + ')' : '총재고') + '</b> = 수불부(기말+Intransit, 제품만). 총재고는 최신 이후 설치완료 차감 투영(월 단위).<br>' +
      '· <b>순주문(Net)</b>=Task(전월이월 포함)는 표·KPI 로만. 모델을 누르면 그 모델의 재고 꺾은선이 함께 나와요.' + (stockNote ? '<br>· ' + stockNote : '')
  };
}
