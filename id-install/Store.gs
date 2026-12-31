/**
 * 누적 저장 — 구글 시트
 *   install 시트 : 1행 = (월, 모델) 1건. 같은 달을 다시 전송하면 그 달 행을 통째로 교체(모델 추가/삭제 반영).
 *   snap 시트    : 전송할 때마다 1행 — 그 시점 월·행수 기록
 */
var IDI_COLS = ['ym', 'period', 'group', 'model', 'verified', 'task', 'complete', 'updatedAt'];

function storeSs_() {
  var p = PropertiesService.getScriptProperties(), id = p.getProperty('IDI_SS_ID');
  if (id) { try { return SpreadsheetApp.openById(id); } catch (e) {} }
  var lock = LockService.getScriptLock(); lock.waitLock(30000);
  try {
    id = p.getProperty('IDI_SS_ID');
    if (id) { try { return SpreadsheetApp.openById(id); } catch (e) {} }
    var ss = SpreadsheetApp.create(IDI.sheetName);
    var o = ss.getSheets()[0]; o.setName('install');
    o.getRange(1, 1, 1, IDI_COLS.length).setValues([IDI_COLS]); o.setFrozenRows(1);
    o.getRange(1, 1, o.getMaxRows(), 2).setNumberFormat('@');   // ym·period 는 텍스트로(날짜 자동변환 방지)
    var s = ss.insertSheet('snap');
    s.getRange(1, 1, 1, 4).setValues([['전송시각', '받은 월수', '받은 행수', '누적 행수']]); s.setFrozenRows(1);
    try { DriveApp.getFolderById(IDI.folderId).addFile(DriveApp.getFileById(ss.getId())); DriveApp.getRootFolder().removeFile(DriveApp.getFileById(ss.getId())); }
    catch (e) { /* 폴더 접근 실패해도 시트는 내 드라이브 루트에 남음 */ }
    p.setProperty('IDI_SS_ID', ss.getId());
    return ss;
  } finally { lock.releaseLock(); }
}

function n_(v) { var x = +String(v == null ? 0 : v).replace(/[,\s]/g, ''); return isFinite(x) ? x : 0; }

/** ym 정규화: 시트가 "2026-01" 을 날짜로 바꿔 저장해도 "YYYY-MM" 문자열로 되돌림.
 *  날짜변환분이 텍스트 포맷으로 바뀌며 생긴 '날짜 일련번호'(예: "46023")도 날짜로 환산해 흡수. */
function ymKey_(v) {
  if (v instanceof Date) return v.getFullYear() + '-' + ('0' + (v.getMonth() + 1)).slice(-2);
  var s = String(v == null ? '' : v).trim();
  var m = s.match(/^(\d{4})\s*[-\/.]\s*(\d{1,2})/);   // "2026-01" · "2026. 1. 1"(로케일 표기, 점 뒤 공백) 모두
  if (m) return m[1] + '-' + ('0' + m[2]).slice(-2);
  if (/^\d+(\.\d+)?$/.test(s)) {                 // 순수 숫자 = 날짜 일련번호 가능성
    var num = parseFloat(s);
    if (num > 40000 && num < 60000) {            // 대략 2009~2064년만 날짜로 간주(연도값 오인 방지)
      var d = new Date(Date.UTC(1899, 11, 30) + Math.round(num) * 86400000);
      return d.getUTCFullYear() + '-' + ('0' + (d.getUTCMonth() + 1)).slice(-2);
    }
  }
  return s;
}

/** months = [{ym, period, rows:[{group,model,verified,task,complete}]}] → 월 단위로 교체 upsert */
function replaceMonths_(months) {
  var lock = LockService.getScriptLock(); lock.waitLock(60000);
  try {
    var ss = storeSs_(), sh = ss.getSheetByName('install');
    sh.getRange(1, 1, sh.getMaxRows(), 2).setNumberFormat('@');   // ym·period 텍스트 고정
    var last = sh.getLastRow(), data = last > 1 ? sh.getRange(2, 1, last - 1, IDI_COLS.length).getValues() : [];
    var now = new Date(), repYm = {}, recv = 0;
    months.forEach(function (mo) { if (mo && mo.ym) repYm[ymKey_(mo.ym)] = 1; });
    data = data.filter(function (r) { return !repYm[ymKey_(r[0])]; });   // 교체 대상 월 제거(날짜변환분 포함)
    data.forEach(function (r) { r[0] = ymKey_(r[0]); r[1] = String(r[1]); });   // 기존 행도 텍스트 ym 으로 정규화
    months.forEach(function (mo) {
      var ym = ymKey_(mo.ym), period = String(mo.period || ''); if (!ym || !Array.isArray(mo.rows)) return;
      mo.rows.forEach(function (x) {
        var model = String(x.model || '').trim(); if (!model) return;
        data.push([ym, period, String(x.group || ''), model, n_(x.verified), n_(x.task), n_(x.complete), now]); recv++;
      });
    });
    data.sort(function (a, b) { return a[0] < b[0] ? -1 : a[0] > b[0] ? 1 : (a[3] < b[3] ? -1 : 1); });
    var body = sh.getRange(2, 1, Math.max(sh.getMaxRows() - 1, 1), IDI_COLS.length);
    body.clearContent();
    if (data.length) sh.getRange(2, 1, data.length, IDI_COLS.length).setValues(data);
    ss.getSheetByName('snap').appendRow([now, months.length, recv, data.length]);
    return { rows: recv, total: data.length };
  } finally { lock.releaseLock(); }
}

/** inventory-psi 등에서 읽기: 전체 행 (헤더 제외) */
function readAll_() {
  var sh = storeSs_().getSheetByName('install'), last = sh.getLastRow();
  return last > 1 ? sh.getRange(2, 1, last - 1, IDI_COLS.length).getValues() : [];
}
