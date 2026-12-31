/**
 * 누적 저장 — 구글 시트
 *   sellout 시트 : 1행 = (일자, 제품) 1건. 보낸 날짜구간[from,to] 을 통째로 교체(그 구간 재전송 시 최신으로 갱신).
 *   sellin  시트 : 1행 = (일자, 제품) 1건. 동일하게 구간 교체.
 *   snap    시트 : 전송할 때마다 1행 — 그 시점 구간·행수 기록
 *
 *  구간 교체 방식 이유: 같은 날짜구간을 다시 보내면 그 구간의 기존 행을 지우고 새로 넣어,
 *  판매가 0 이 된 날/제품(환불·정정)도 정확히 반영됨. 구간 밖(과거 다른 날)은 그대로 보존.
 */
var USR_OUT_COLS = ['date', 'code', 'model', 'category', 'line', 'qty', 'amt', 'updatedAt'];
var USR_IN_COLS  = ['date', 'code', 'model', 'category', 'qty', 'updatedAt'];
var USR_STK_COLS = ['date', 'code', 'model', 'category', 'qty', 'updatedAt'];   // 실재고 스냅샷(비정기): (스냅샷일자×제품) 재고수량

function storeSs_() {
  var p = PropertiesService.getScriptProperties(), id = p.getProperty('USR_SS_ID');
  if (id) { try { return SpreadsheetApp.openById(id); } catch (e) {} }
  var lock = LockService.getScriptLock(); lock.waitLock(30000);
  try {
    id = p.getProperty('USR_SS_ID');
    if (id) { try { return SpreadsheetApp.openById(id); } catch (e) {} }
    var ss = SpreadsheetApp.create(USR.sheetName);
    var o = ss.getSheets()[0]; o.setName('sellout');
    o.getRange(1, 1, 1, USR_OUT_COLS.length).setValues([USR_OUT_COLS]); o.setFrozenRows(1);
    o.getRange(1, 1, o.getMaxRows(), 2).setNumberFormat('@');   // date·code 는 텍스트로(자동변환 방지)
    var si = ss.insertSheet('sellin');
    si.getRange(1, 1, 1, USR_IN_COLS.length).setValues([USR_IN_COLS]); si.setFrozenRows(1);
    si.getRange(1, 1, si.getMaxRows(), 2).setNumberFormat('@');
    var s = ss.insertSheet('snap');
    s.getRange(1, 1, 1, 5).setValues([['전송시각', '계열', '구간', '받은 행수', '누적 행수']]); s.setFrozenRows(1);
    try { DriveApp.getFolderById(USR.folderId).addFile(DriveApp.getFileById(ss.getId())); DriveApp.getRootFolder().removeFile(DriveApp.getFileById(ss.getId())); }
    catch (e) { /* 폴더 접근 실패해도 시트는 내 드라이브 루트에 남음 */ }
    p.setProperty('USR_SS_ID', ss.getId());
    return ss;
  } finally { lock.releaseLock(); }
}

function n_(v) { var x = +String(v == null ? 0 : v).replace(/[,\s$]/g, ''); return isFinite(x) ? x : 0; }

/** 일자 정규화: 시트가 날짜로 바꿔 저장해도 "YYYY-MM-DD" 문자열로 되돌림. 날짜 일련번호도 흡수. */
function dateKey_(v) {
  if (v instanceof Date) return v.getFullYear() + '-' + ('0' + (v.getMonth() + 1)).slice(-2) + '-' + ('0' + v.getDate()).slice(-2);
  var s = String(v == null ? '' : v).trim();
  var m = s.match(/^(\d{4})\s*[-\/.]\s*(\d{1,2})\s*[-\/.]\s*(\d{1,2})/);
  if (m) return m[1] + '-' + ('0' + m[2]).slice(-2) + '-' + ('0' + m[3]).slice(-2);
  if (/^\d+(\.\d+)?$/.test(s)) {
    var num = parseFloat(s);
    if (num > 40000 && num < 60000) {
      var d = new Date(Date.UTC(1899, 11, 30) + Math.round(num) * 86400000);
      return d.getUTCFullYear() + '-' + ('0' + (d.getUTCMonth() + 1)).slice(-2) + '-' + ('0' + d.getUTCDate()).slice(-2);
    }
  }
  return s;
}

/** 공통 구간 교체. payload = {from,to,rows}, cols, rowBuilder(x,now)->array */
function replaceRange_(sheetName, cols, payload, rowBuilder) {
  var from = dateKey_(payload.from), to = dateKey_(payload.to);
  var rows = Array.isArray(payload.rows) ? payload.rows : [];
  if (!from || !to) {   // 구간 미지정 시 보낸 행의 min/max 로 대체
    var ds = rows.map(function (x) { return dateKey_(x.date); }).filter(Boolean).sort();
    from = from || ds[0]; to = to || ds[ds.length - 1];
  }
  var lock = LockService.getScriptLock(); lock.waitLock(60000);
  try {
    var ss = storeSs_(), sh = ss.getSheetByName(sheetName);
    sh.getRange(1, 1, sh.getMaxRows(), 2).setNumberFormat('@');   // date·code 텍스트 고정
    var last = sh.getLastRow(), data = last > 1 ? sh.getRange(2, 1, last - 1, cols.length).getValues() : [];
    data.forEach(function (r) { r[0] = dateKey_(r[0]); r[1] = String(r[1]); });
    if (from && to) data = data.filter(function (r) { return !(r[0] >= from && r[0] <= to); });   // 교체 구간 제거
    var now = new Date(), recv = 0;
    rows.forEach(function (x) {
      var code = String(x.code || '').trim(), date = dateKey_(x.date);
      if (!date || !code) return;
      data.push(rowBuilder(x, date, code, now)); recv++;
    });
    data.sort(function (a, b) { return a[0] < b[0] ? -1 : a[0] > b[0] ? 1 : (a[1] < b[1] ? -1 : 1); });
    var body = sh.getRange(2, 1, Math.max(sh.getMaxRows() - 1, 1), cols.length);
    body.clearContent();
    if (data.length) sh.getRange(2, 1, data.length, cols.length).setValues(data);
    ss.getSheetByName('snap').appendRow([now, sheetName, (from || '?') + '~' + (to || '?'), recv, data.length]);
    return { range: (from || '?') + '~' + (to || '?'), rows: recv, total: data.length };
  } finally { lock.releaseLock(); }
}

function replaceSellout_(payload) {
  return replaceRange_('sellout', USR_OUT_COLS, payload, function (x, date, code, now) {
    return [date, code, String(x.name || ''), String(x.cat || ''), String(x.line || ''), n_(x.qty), n_(x.amt), now];
  });
}

function replaceSellin_(payload) {
  return replaceRange_('sellin', USR_IN_COLS, payload, function (x, date, code, now) {
    return [date, code, String(x.name || ''), String(x.cat || ''), n_(x.qty), now];
  });
}

/** 탭이 없으면 만들어 돌려줌(기존 시트에 stock 탭 추가용) */
function ensureSheet_(ss, name, header) {
  var sh = ss.getSheetByName(name);
  if (!sh) {
    sh = ss.insertSheet(name);
    sh.getRange(1, 1, 1, header.length).setValues([header]); sh.setFrozenRows(1);
    sh.getRange(1, 1, sh.getMaxRows(), 2).setNumberFormat('@');
  }
  return sh;
}

/** 실재고 스냅샷 — payload.rows 가 전체 스냅샷이라 통째로 교체(전송마다 최신 전체). */
function replaceStock_(payload) {
  var rows = Array.isArray(payload.rows) ? payload.rows : [];
  var lock = LockService.getScriptLock(); lock.waitLock(60000);
  try {
    var ss = storeSs_(), sh = ensureSheet_(ss, 'stock', USR_STK_COLS);
    sh.getRange(1, 1, sh.getMaxRows(), 2).setNumberFormat('@');
    var now = new Date(), out = [], recv = 0;
    rows.forEach(function (x) {
      var code = String(x.code || '').trim(), date = dateKey_(x.date);
      if (!date || !code) return;
      out.push([date, code, String(x.name || ''), String(x.cat || ''), n_(x.qty), now]); recv++;
    });
    out.sort(function (a, b) { return a[0] < b[0] ? -1 : a[0] > b[0] ? 1 : (a[1] < b[1] ? -1 : 1); });
    var body = sh.getRange(2, 1, Math.max(sh.getMaxRows() - 1, 1), USR_STK_COLS.length);
    body.clearContent();
    if (out.length) sh.getRange(2, 1, out.length, USR_STK_COLS.length).setValues(out);
    ss.getSheetByName('snap').appendRow([now, 'stock', 'ALL', recv, out.length]);
    return { range: 'ALL', rows: recv, total: out.length };
  } finally { lock.releaseLock(); }
}

/** inventory-psi 등에서 읽기 */
function readStock_() {
  var sh = storeSs_().getSheetByName('stock');
  if (!sh) return [];
  var last = sh.getLastRow();
  return last > 1 ? sh.getRange(2, 1, last - 1, USR_STK_COLS.length).getValues() : [];
}
function readSellout_() {
  var sh = storeSs_().getSheetByName('sellout'), last = sh.getLastRow();
  return last > 1 ? sh.getRange(2, 1, last - 1, USR_OUT_COLS.length).getValues() : [];
}
function readSellin_() {
  var sh = storeSs_().getSheetByName('sellin'), last = sh.getLastRow();
  return last > 1 ? sh.getRange(2, 1, last - 1, USR_IN_COLS.length).getValues() : [];
}
