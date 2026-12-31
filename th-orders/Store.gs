/**
 * 누적 저장 — inventory-psi 가 읽는 '태국_월중판매_누적' 시트에 직접 upsert.
 *   · 탭 = 행의 Order Date 월 → "{m}월"(예: "11월"). 기존 파이썬 업로더와 같은 분배.
 *   · 키 = Order No. 단독(태국 데이터는 Order No. 중복 0). 상태가 바뀌면 그 행만 갱신.
 *   · 열은 '헤더 매처'로 찾는다(ThSales.gs thSalesData_ 와 같은 규칙) → 실제 시트 헤더가
 *     "Order Status (DD)" 처럼 생겨도 그 열에 정확히 쓴다. 59열 구성은 보존, 필요한 열만 채움.
 *     새 월 탭은 기존 탭 헤더를 본떠 만들어 구조 유지.
 *
 * 북마클릿이 보내는 필드(개인정보 제외 6개 + 상태):
 *   ordNo, status(="Net Order" 등), activeMonth(YYYYMM), product(모델코드),
 *   grossYm(YYYYMM), ordDt("DD/MM/YYYY")
 */

// 논리열: [시트에서 찾는 규칙, 북마클릿 필드, 없을 때 만들 헤더명]
//   exact=true 면 정확히 일치, false 면 부분일치(소문자 비교) — thSalesData_ 와 동일.
var TH_FIELDS = [
  { src: 'ordNo',        needle: 'Order No.',    exact: true,  make: 'Order No.' },
  { src: 'status',       needle: 'Order Status', exact: false, make: 'Order Status (DD)' },
  { src: 'activeMonth',  needle: 'Active Month', exact: false, make: 'Active Month' },
  { src: 'product',      needle: 'Product',      exact: true,  make: 'Product' },
  { src: 'grossYm',      needle: 'Gross YM',     exact: false, make: 'Gross YM' },
  { src: 'ordDt',        needle: 'Order Date',   exact: false, make: 'Order Date' }
];

function storeSs_() { return SpreadsheetApp.openById(TH.ssId); }
function normH_(h) { return String(h == null ? '' : h).replace(/\s+/g, ' ').trim(); }

/** 헤더 배열에서 needle 찾기(exact/부분). 못 찾으면 -1 */
function thCol_(header, needle, exact) {
  for (var i = 0; i < header.length; i++) {
    var h = normH_(header[i]);
    if (exact ? (h.toLowerCase() === needle.toLowerCase()) : (h.toLowerCase().indexOf(needle.toLowerCase()) >= 0)) return i;
  }
  return -1;
}

/** Order Date("DD/MM/YYYY") → 월 정수. 실패하면 Gross YM("YYYYMM")로 폴백, 그것도 없으면 0 */
function thMonthOf_(x) {
  var od = String(x.ordDt == null ? '' : x.ordDt).trim();
  var m = od.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})/);          // DD/MM/YYYY
  if (m) { var mm = +m[2]; if (mm >= 1 && mm <= 12) return mm; }
  var g = String(x.grossYm == null ? '' : x.grossYm).replace(/[^0-9]/g, '');
  if (g.length >= 6) { var mg = +g.slice(4, 6); if (mg >= 1 && mg <= 12) return mg; }
  return 0;
}

/** 월 탭 얻기(없으면 기존 탭 헤더를 본떠 생성) */
function thTab_(ss, m, templateHeader) {
  var name = m + '월';
  var sh = ss.getSheetByName(name);
  if (sh) return sh;
  sh = ss.insertSheet(name);
  var head = (templateHeader && templateHeader.length) ? templateHeader.slice() : [];
  // 템플릿에 필요한 논리열이 없으면 make 헤더 추가
  TH_FIELDS.forEach(function (f) { if (thCol_(head, f.needle, f.exact) < 0) head.push(f.make); });
  if (head.indexOf('updatedAt') < 0) head.push('updatedAt');
  sh.getRange(1, 1, 1, head.length).setValues([head]); sh.setFrozenRows(1);
  return sh;
}

/** 한 탭에 그 달 행들 upsert(키 Order No.). 반환 {added, updated} */
function thUpsertTab_(sh, rows) {
  var lastCol = Math.max(sh.getLastColumn(), 1);
  var header = sh.getLastRow() >= 1 ? sh.getRange(1, 1, 1, lastCol).getValues()[0].map(normH_) : [];
  if (!header.join('')) header = [];

  // 논리열 → 실제 인덱스. 없으면 끝에 make 헤더 추가.
  var col = {};
  TH_FIELDS.forEach(function (f) {
    var c = thCol_(header, f.needle, f.exact);
    if (c < 0) { header.push(f.make); c = header.length - 1; }
    col[f.src] = c;
  });
  var cUpd = thCol_(header, 'updatedAt', true);
  if (cUpd < 0) { header.push('updatedAt'); cUpd = header.length - 1; }

  sh.getRange(1, 1, 1, header.length).setValues([header]); sh.setFrozenRows(1);
  lastCol = header.length;
  var cNo = col.ordNo;

  var last = sh.getLastRow();
  var data = last > 1 ? sh.getRange(2, 1, last - 1, lastCol).getValues() : [];
  data.forEach(function (r) { while (r.length < lastCol) r.push(''); });

  var idx = {};
  data.forEach(function (r, i) { idx[String(r[cNo] == null ? '' : r[cNo]).trim()] = i; });

  var now = new Date(), added = 0, updated = 0;
  rows.forEach(function (x) {
    var no = String(x.ordNo == null ? '' : x.ordNo).trim(); if (!no) return;
    var row;
    if (idx[no] != null) { row = data[idx[no]]; }
    else { row = []; for (var i = 0; i < lastCol; i++) row.push(''); }
    TH_FIELDS.forEach(function (f) {
      var c = col[f.src]; if (c < 0) return;
      var v = x[f.src];
      if (v != null && v !== '') row[c] = v;                   // 값이 온 열만 덮어씀(빈 값으로 기존 지우지 않음)
    });
    if (cUpd >= 0) row[cUpd] = now;
    if (idx[no] != null) { data[idx[no]] = row; updated++; }
    else { idx[no] = data.length; data.push(row); added++; }
  });

  if (data.length) sh.getRange(2, 1, data.length, lastCol).setValues(data);
  return { added: added, updated: updated };
}

/** 북마클릿이 보낸 행들 → Order Date 월별 탭으로 분배 upsert */
function upsertOrders_(rows) {
  var lock = LockService.getScriptLock(); lock.waitLock(60000);
  try {
    var ss = storeSs_();
    var sheets = ss.getSheets();
    var templateHeader = sheets.length ? sheets[0].getRange(1, 1, 1, Math.max(sheets[0].getLastColumn(), 1)).getValues()[0].map(normH_) : [];

    var byMonth = {}, skipped = 0;
    rows.forEach(function (x) {
      var m = thMonthOf_(x);
      if (!m) { skipped++; return; }
      (byMonth[m] || (byMonth[m] = [])).push(x);
    });

    var added = 0, updated = 0, tabs = {};
    Object.keys(byMonth).forEach(function (m) {
      var sh = thTab_(ss, +m, templateHeader);
      var r = thUpsertTab_(sh, byMonth[m]);
      added += r.added; updated += r.updated;
      tabs[m + '월'] = r.added + r.updated;
    });

    var net = 0;
    rows.forEach(function (x) { if (/net\s*order/i.test(String(x.status == null ? '' : x.status))) net++; });

    return { added: added, updated: updated, tabs: tabs, skipped: skipped, snapshot: { net: net } };
  } finally { lock.releaseLock(); }
}
