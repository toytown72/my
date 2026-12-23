/**
 * 누적 저장 — 구글 시트 (오더번호로 upsert) · 년/월/일 집계
 *   orders 시트 : 오더 1건 = 1행. 오더번호(ordNo) 중복 방지, 상태가 바뀌면 그 행만 갱신(ACT→COM 등)
 *   snap 시트   : 전송할 때마다 1행 — 그 시점의 총주문/순주문 수 (진행 추이 기록)
 */

var COLS = ['ordNo', 'ordDt', 'ordY', 'ordM', 'ordD', 'installDt', 'instY', 'instM', 'instD',
  'status', 'appType', 'product', 'stockCode', 'stockDesc', 'custName', 'custType',
  'region', 'channel', 'salesman', 'netSaleMonth', 'rentFee', 'firstSeen', 'updatedAt'];

function storeSs_() {
  var p = PropertiesService.getScriptProperties(), id = p.getProperty('VN_SS_ID');
  if (id) { try { return SpreadsheetApp.openById(id); } catch (e) {} }
  var lock = LockService.getScriptLock(); lock.waitLock(30000);
  try {
    id = p.getProperty('VN_SS_ID');
    if (id) { try { return SpreadsheetApp.openById(id); } catch (e) {} }
    var ss = SpreadsheetApp.create(VN.sheetName);
    var o = ss.getSheets()[0]; o.setName('orders');
    o.getRange(1, 1, 1, COLS.length).setValues([COLS]); o.setFrozenRows(1);
    var s = ss.insertSheet('snap');
    s.getRange(1, 1, 1, 6).setValues([['전송시각', '받은건수', '신규', '갱신', '누적총주문', '누적순주문']]); s.setFrozenRows(1);
    try { DriveApp.getFolderById(VN.folderId).addFile(DriveApp.getFileById(ss.getId())); DriveApp.getRootFolder().removeFile(DriveApp.getFileById(ss.getId())); }
    catch (e) { /* 폴더 접근 실패해도 시트는 내 드라이브 루트에 남음 */ }
    p.setProperty('VN_SS_ID', ss.getId());
    return ss;
  } finally { lock.releaseLock(); }
}

function splitDate_(s) { var p = String(s || '').split('/'); return p.length === 3 ? { y: +p[2], m: +p[1], d: +p[0] } : { y: '', m: '', d: '' }; }

/** 북마클릿이 보낸 행들 → orders 시트에 upsert(ordNo 기준) */
function upsertOrders_(rows) {
  var lock = LockService.getScriptLock(); lock.waitLock(60000);
  try {
    var ss = storeSs_(), sh = ss.getSheetByName('orders');
    var last = sh.getLastRow(), data = last > 1 ? sh.getRange(2, 1, last - 1, COLS.length).getValues() : [];
    var idx = {}; data.forEach(function (r, i) { idx[String(r[0])] = i; });
    var now = new Date(), added = 0, updated = 0, appends = [];
    rows.forEach(function (x) {
      var od = splitDate_(x.ordDt), id = splitDate_(x.installDt);
      var row = [String(x.ordNo || ''), x.ordDt || '', od.y, od.m, od.d, x.installDt || '', id.y, id.m, id.d,
        x.status || '', x.appType || '', x.product || '', x.stockCode || '', x.stockDesc || '', x.custName || '', x.custType || '',
        x.region || '', x.channel || '', x.salesman || '', x.netSaleMonth || '', x.rentFee || 0, now, now];
      var key = String(x.ordNo || '');
      if (!key) return;
      if (idx[key] != null) { row[21] = data[idx[key]][21] || now; data[idx[key]] = row; updated++; }   // firstSeen 유지
      else { idx[key] = data.length; data.push(row); appends.push(row); added++; }
    });
    if (data.length) sh.getRange(2, 1, data.length, COLS.length).setValues(data);
    // 누적 기준 총주문/순주문 (판매유형만)
    var tot = 0, net = 0, sales = {}; VN.salesTypes.forEach(function (t) { sales[t] = 1; });
    data.forEach(function (r) { if (!sales[r[10]]) return; tot++; if (r[9] === 'COM') net++; });
    ss.getSheetByName('snap').appendRow([now, rows.length, added, updated, tot, net]);
    return { added: added, updated: updated, total: data.length, snapshot: { tot: tot, net: net } };
  } finally { lock.releaseLock(); }
}

/**
 * 조회: year/month 로 좁혀 집계. month=0 이면 그 해 전체(월별 롤업)
 * salesOnly=true 면 판매유형(렌탈+일시불)만
 * 반환: { scope, totOrd, netInst, buckets:[{label, tot, net}], byApp, byProduct, bySku, years }
 */
function getAgg(year, month, salesOnly) {
  var ss = storeSs_(), sh = ss.getSheetByName('orders'), last = sh.getLastRow();
  var data = last > 1 ? sh.getRange(2, 1, last - 1, COLS.length).getValues() : [];
  var sales = {}; VN.salesTypes.forEach(function (t) { sales[t] = 1; });
  var yearsSet = {}, buckets = {}, byApp = {}, byProduct = {}, bySku = {}, totOrd = 0, netInst = 0;
  year = +year || 0; month = +month || 0;

  data.forEach(function (r) {
    if (salesOnly && !sales[r[10]]) return;
    var oY = r[2], oM = r[3], oD = r[4], iY = r[6], iM = r[7], iD = r[8], status = r[9], isCom = status === 'COM';
    if (oY) yearsSet[oY] = 1; if (iY) yearsSet[iY] = 1;

    // 총주문: 오더일이 조회기간에 드는 것
    var ordIn = year ? (oY === year && (!month || oM === month)) : true;
    // 순주문: 설치일(COM)이 조회기간에 드는 것
    var instIn = isCom && (year ? (iY === year && (!month || iM === month)) : true);

    if (ordIn) totOrd++;
    if (instIn) {
      netInst++;
      byApp[r[10] || '?'] = (byApp[r[10] || '?'] || 0) + 1;
      byProduct[r[11] || '?'] = (byProduct[r[11] || '?'] || 0) + 1;
      var sk = r[13] || r[12] || '?'; bySku[sk] = (bySku[sk] || 0) + 1;
    }
    // 버킷: 월 지정이면 일별(오더일/설치일), 아니면 월별
    if (month && year) {
      if (ordIn) { var kd = ('0' + oD).slice(-2); (buckets[kd] = buckets[kd] || { tot: 0, net: 0 }).tot++; }
      if (instIn) { var kd2 = ('0' + iD).slice(-2); (buckets[kd2] = buckets[kd2] || { tot: 0, net: 0 }).net++; }
    } else if (year) {
      if (ordIn) { var km = ('0' + oM).slice(-2) + '월'; (buckets[km] = buckets[km] || { tot: 0, net: 0 }).tot++; }
      if (instIn) { var km2 = ('0' + iM).slice(-2) + '월'; (buckets[km2] = buckets[km2] || { tot: 0, net: 0 }).net++; }
    } else {
      if (ordIn && oY) { var ky = String(oY); (buckets[ky] = buckets[ky] || { tot: 0, net: 0 }).tot++; }
      if (instIn && iY) { var ky2 = String(iY); (buckets[ky2] = buckets[ky2] || { tot: 0, net: 0 }).net++; }
    }
  });
  var order = Object.keys(buckets).sort();
  return {
    scope: { year: year, month: month, salesOnly: !!salesOnly, rows: data.length },
    totOrd: totOrd, netInst: netInst, rate: totOrd ? Math.round(netInst / totOrd * 100) : 0,
    buckets: order.map(function (k) { return { label: k, tot: buckets[k].tot, net: buckets[k].net }; }),
    byApp: byApp, byProduct: byProduct,
    bySku: Object.keys(bySku).sort(function (a, b) { return bySku[b] - bySku[a]; }).slice(0, 15).map(function (s) { return { sku: s, n: bySku[s] }; }),
    years: Object.keys(yearsSet).map(Number).sort()
  };
}

/** 편집기에서 1회 실행: 권한 승인 + 시트 생성 확인 */
function checkVn() {
  var ss = storeSs_();
  Logger.log('누적 시트: %s', ss.getUrl());
  Logger.log('orders 행수: %s', ss.getSheetByName('orders').getLastRow() - 1);
  Logger.log('조회 샘플: %s', JSON.stringify(getAgg(0, 0, true)).slice(0, 300));
}
