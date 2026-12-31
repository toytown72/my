/**
 * 누적 저장 — inventory-psi 가 읽는 시트('orders' 탭)에 직접 upsert.
 *   키 = Order No. + Product Code (오더 1건에 제품 여러 개 가능 → 조합키)
 *   저장은 '헤더명'으로 매핑하므로, 기존 시트(파이썬이 올리던 열 구성)를 그대로 보존하고
 *   필요한 열만 채워 넣는다. 상태가 바뀌면(ACT→COM) 그 행만 갱신.
 */

// inventory-psi salesVnRaw_ 가 헤더명으로 읽는 열들 — 이 헤더가 없으면 뒤에 추가해 보장
var VN_HEADERS = ['Order No.', 'Order Status', 'Order Date', 'Installation date',
  'Application Type', 'Product Type', 'Product Name', 'Product Code',
  'Region', 'Channel', 'Salesman', 'Net Sale Month', 'Rent Fee', 'updatedAt'];

// 시트 헤더 → 북마클릿이 보낸 필드명
var VN_MAP = {
  'Order No.': 'ordNo', 'Order Status': 'status', 'Order Date': 'ordDt', 'Installation date': 'installDt',
  'Application Type': 'appType', 'Product Type': 'product', 'Product Name': 'stockDesc', 'Product Code': 'stockCode',
  'Region': 'region', 'Channel': 'channel', 'Salesman': 'salesman', 'Net Sale Month': 'netSaleMonth', 'Rent Fee': 'rentFee'
};

function storeSs_() { return SpreadsheetApp.openById(VN.ssId); }
function normH_(h) { return String(h == null ? '' : h).replace(/\s+/g, ' ').trim(); }

/** 북마클릿이 보낸 행들 → 시트 upsert(Order No.+Product Code 기준) */
function upsertOrders_(rows) {
  var lock = LockService.getScriptLock(); lock.waitLock(60000);
  try {
    var ss = storeSs_(), sh = ss.getSheetByName(VN.tab);
    if (!sh) { sh = ss.insertSheet(VN.tab); }

    // 헤더 읽기(없으면 표준 헤더 생성). 필수 헤더 중 빠진 것은 뒤에 덧붙임.
    var lastCol = Math.max(sh.getLastColumn(), 1);
    var header = sh.getLastRow() >= 1 ? sh.getRange(1, 1, 1, lastCol).getValues()[0].map(normH_) : [];
    if (!header.join('')) header = [];
    if (!header.length) header = VN_HEADERS.slice();
    VN_HEADERS.forEach(function (h) { if (header.indexOf(h) < 0) header.push(h); });
    sh.getRange(1, 1, 1, header.length).setValues([header]); sh.setFrozenRows(1);
    lastCol = header.length;

    var hidx = {}; header.forEach(function (h, i) { if (hidx[h] == null) hidx[h] = i; });
    function ci(name) { return hidx[name] == null ? -1 : hidx[name]; }
    var cNo = ci('Order No.'), cCode = ci('Product Code'), cUpd = ci('updatedAt');

    var last = sh.getLastRow();
    var data = last > 1 ? sh.getRange(2, 1, last - 1, lastCol).getValues() : [];
    data.forEach(function (r) { while (r.length < lastCol) r.push(''); });   // 폭 정규화

    var idx = {};
    data.forEach(function (r, i) {
      var k = String(r[cNo] || '') + '|' + String(cCode >= 0 ? r[cCode] : '');
      idx[k] = i;
    });

    var now = new Date(), added = 0, updated = 0;
    rows.forEach(function (x) {
      var no = String(x.ordNo || ''); if (!no) return;
      var key = no + '|' + String(x.stockCode || '');
      var row;
      if (idx[key] != null) { row = data[idx[key]]; }
      else { row = []; for (var i = 0; i < lastCol; i++) row.push(''); }
      VN_HEADERS.forEach(function (h) {
        var src = VN_MAP[h]; if (!src) return;
        var c = ci(h); if (c < 0) return;
        row[c] = (x[src] != null ? x[src] : '');
      });
      if (cUpd >= 0) row[cUpd] = now;
      if (idx[key] != null) { data[idx[key]] = row; updated++; }
      else { idx[key] = data.length; data.push(row); added++; }
    });

    if (data.length) sh.getRange(2, 1, data.length, lastCol).setValues(data);

    // 요약(판매유형만, COM=순주문) — 응답 확인용
    var tot = 0, net = 0, sales = {}; VN.salesTypes.forEach(function (t) { sales[t] = 1; });
    var cApp = ci('Application Type'), cStat = ci('Order Status');
    data.forEach(function (r) {
      if (cApp >= 0 && !sales[normH_(r[cApp])]) return;
      tot++;
      if (cStat >= 0 && String(r[cStat]).trim().toUpperCase() === 'COM') net++;
    });
    return { added: added, updated: updated, total: data.length, snapshot: { tot: tot, net: net } };
  } finally { lock.releaseLock(); }
}
