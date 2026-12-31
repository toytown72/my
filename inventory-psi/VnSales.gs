/**
 * 월중 판매 탭 — 베트남 eTrust Order Summary 누적 시트 읽어 년/월/일 집계
 *   총주문 = 오더일(Order Date) 기준 / 순주문 = 설치일(Installation date)·상태 COM 기준
 *   판매유형 = PSI.vnSalesTypes (렌탈+일시불)
 * 시트는 파이썬 원클릭(vn_orders_upload.py)으로 쌓음. 이 앱은 읽기만 함.
 */

function vnSplitDate_(v) {
  if (v == null || v === '') return { y: 0, mo: 0, d: 0 };
  // 시트에 날짜(DATE) 형식으로 저장되면 getValues 는 Date 객체를 돌려줌.
  // (프로젝트 시간대가 시트와 같은 Asia/Seoul 이라 로컬 게터로 바로 읽음)
  if (Object.prototype.toString.call(v) === '[object Date]') {
    if (isNaN(v.getTime())) return { y: 0, mo: 0, d: 0 };
    return { y: v.getFullYear(), mo: v.getMonth() + 1, d: v.getDate() };
  }
  var s = String(v).trim();
  if (!s) return { y: 0, mo: 0, d: 0 };
  var m = s.match(/^(\d{1,2})\s*[\/.\-]\s*(\d{1,2})\s*[\/.\-]\s*(\d{2,4})/);   // DD/MM/YYYY (eTrust)
  if (m) { var y = +m[3]; if (y < 100) y += 2000; return { y: y, mo: +m[2], d: +m[1] }; }
  m = s.match(/^(\d{4})\s*[.\-\/]\s*(\d{1,2})\s*[.\-\/]\s*(\d{1,2})/);         // YYYY-MM-DD / 2026. 11. 18
  if (m) return { y: +m[1], mo: +m[2], d: +m[3] };
  return { y: 0, mo: 0, d: 0 };
}

/** 월중 판매 시트 집계. year=0 전체, month=0 그해 전체(월별 롤업) */
function getVnAgg(year, month, salesOnly) {
  year = +year || 0; month = +month || 0;
  var id = PSI.vnSheetId;
  if (!id) return { error: '월중 판매 시트가 설정되지 않았어요 (Code.gs PSI.vnSheetId).' };
  var ss, sh;
  try { ss = SpreadsheetApp.openById(id); } catch (e) { return { error: '시트를 열지 못했어요: ' + e.message }; }
  sh = ss.getSheetByName(PSI.vnSheetTab) || ss.getSheets()[0];
  var url = ss.getUrl();
  var last = sh.getLastRow();
  if (last < 2) return { empty: true, sheetUrl: url, years: [], scope: { year: year, month: month, salesOnly: !!salesOnly, rows: 0 },
    totOrd: 0, netInst: 0, rate: 0, buckets: [], byApp: {}, byProduct: {}, bySku: [] };
  var values = sh.getRange(1, 1, last, sh.getLastColumn()).getValues();
  var header = values[0].map(function (h) { return String(h).replace(/\s+/g, ' ').trim(); });
  var ci = {}; header.forEach(function (h, i) { if (ci[h] == null) ci[h] = i; });
  function col() { for (var k = 0; k < arguments.length; k++) if (ci[arguments[k]] != null) return ci[arguments[k]]; return -1; }
  var cStat = col('Order Status'), cOrd = col('Order Date'), cInst = col('Installation date'),
      cApp = col('Application Type'), cProd = col('Product Type', 'Product type'), cName = col('Product Name'), cCode = col('Product Code');
  if (cStat < 0 || cOrd < 0) return { error: '시트에서 Order Status / Order Date 열을 찾지 못했어요. 업로드 형식을 확인해 주세요.' };

  var sales = {}; (PSI.vnSalesTypes || []).forEach(function (t) { sales[t] = 1; });
  var yearsSet = {}, buckets = {}, byApp = {}, byProduct = {}, bySku = {}, totOrd = 0, netInst = 0, rows = 0;

  for (var r = 1; r < values.length; r++) {
    var R = values[r];
    if (!R[cOrd] && (cInst < 0 || !R[cInst])) continue;
    var app = cApp < 0 ? '' : String(R[cApp]).trim();
    if (salesOnly && !sales[app]) continue;
    rows++;
    var o = vnSplitDate_(R[cOrd]), i = cInst < 0 ? { y: 0, mo: 0, d: 0 } : vnSplitDate_(R[cInst]);
    var isCom = String(R[cStat]).trim().toUpperCase() === 'COM';
    if (o.y) yearsSet[o.y] = 1; if (i.y) yearsSet[i.y] = 1;

    var ordIn = year ? (o.y === year && (!month || o.mo === month)) : true;
    var instIn = isCom && (year ? (i.y === year && (!month || i.mo === month)) : true);

    if (ordIn) totOrd++;
    if (instIn) {
      netInst++;
      byApp[app || '?'] = (byApp[app || '?'] || 0) + 1;
      var p = cProd < 0 ? '?' : (String(R[cProd]).trim() || '?'); byProduct[p] = (byProduct[p] || 0) + 1;
      var sk = (cName >= 0 && String(R[cName]).trim()) || (cCode >= 0 && String(R[cCode]).trim()) || '?';
      bySku[sk] = (bySku[sk] || 0) + 1;
    }
    if (month && year) {
      if (ordIn) { var kd = ('0' + o.d).slice(-2); (buckets[kd] = buckets[kd] || { tot: 0, net: 0 }).tot++; }
      if (instIn) { var kd2 = ('0' + i.d).slice(-2); (buckets[kd2] = buckets[kd2] || { tot: 0, net: 0 }).net++; }
    } else if (year) {
      if (ordIn) { var km = ('0' + o.mo).slice(-2) + '월'; (buckets[km] = buckets[km] || { tot: 0, net: 0 }).tot++; }
      if (instIn) { var km2 = ('0' + i.mo).slice(-2) + '월'; (buckets[km2] = buckets[km2] || { tot: 0, net: 0 }).net++; }
    } else {
      if (ordIn && o.y) { var ky = String(o.y); (buckets[ky] = buckets[ky] || { tot: 0, net: 0 }).tot++; }
      if (instIn && i.y) { var ky2 = String(i.y); (buckets[ky2] = buckets[ky2] || { tot: 0, net: 0 }).net++; }
    }
  }
  var order = Object.keys(buckets).sort();
  return {
    sheetUrl: url,
    scope: { year: year, month: month, salesOnly: !!salesOnly, rows: rows },
    totOrd: totOrd, netInst: netInst, rate: totOrd ? Math.round(netInst / totOrd * 100) : 0,
    buckets: order.map(function (k) { return { label: k, tot: buckets[k].tot, net: buckets[k].net }; }),
    byApp: byApp, byProduct: byProduct,
    bySku: Object.keys(bySku).sort(function (a, b) { return bySku[b] - bySku[a]; }).slice(0, 12).map(function (s) { return { sku: s, n: bySku[s] }; }),
    years: Object.keys(yearsSet).map(Number).sort()
  };
}
