/**
 * 데이터 — 수불부 목록 · 파일 읽기 · 요약 캐시
 *
 * 캐시 시트 (처음 실행 때 내 드라이브에 자동 생성: "법인재고PSI_캐시")
 *   agg 시트 : 파일 1개 = 1행. 제품군별 합계(재고·판매·계획·에이징) — 그래프용, 작음
 *   sku 시트 : 파일 1개 = 여러 행. SKU별 요약 JSON 을 45,000자씩 나눠 저장 — 상세표·SKU PSI 용
 *   파일 ID + 수정시각 + parser 버전이 같을 때만 캐시 사용
 */

var CACHE_CHUNK = 45000;   // 셀 1칸 한도 50,000자

/* ───────────── 목록 ───────────── */

function listLedgers_(corp, force) {
  var c = PSI.corps[corp];
  if (!c) throw new Error('법인을 선택해 주세요.');
  var cache = CacheService.getUserCache(), key = 'psi_list_' + PSI.parser + '_' + corp;
  var hit = force ? null : cache.get(key);
  if (hit) { try { return JSON.parse(hit); } catch (e) {} }

  var out = [], it = DriveApp.getFolderById(PSI.root).getFolders();
  while (it.hasNext()) {
    var d = it.next(), m = d.getName().match(/(\d{2,4})년\s*(\d{1,2})월/);
    if (!m) continue;
    var y = +m[1]; if (y < 100) y += 2000;
    var mo = +m[2]; if (mo < 1 || mo > 12) continue;
    var fs = d.getFiles();
    while (fs.hasNext()) {
      var f = fs.next(), n = f.getName();
      if (!/수불/.test(n) || !hasAny_(n, c.keys)) continue;
      if (c.require && n.indexOf(c.require) < 0) continue;
      if (c.exclude && n.indexOf(c.exclude) >= 0) continue;
      out.push({ id: f.getId(), name: n, folderYm: y + '-' + ('0' + mo).slice(-2), mod: f.getLastUpdated().getTime(), url: f.getUrl() });
    }
  }
  out.sort(function (a, b) { return a.folderYm < b.folderYm ? 1 : a.folderYm > b.folderYm ? -1 : b.mod - a.mod; });
  try { cache.put(key, JSON.stringify(out), 600); } catch (e) {}
  return out;
}

/** 첫 화면: 수불부 목록 + 캐시된 합계 */
function getInit(corp, force) {
  var list = listLedgers_(corp, force), aggs = readAggs_(corp);
  list.forEach(function (x) {
    var a = aggs[x.id];
    x.cached = !!(a && a.mod === x.mod && a.parser === PSI.parser);
    x.agg = x.cached ? a.agg : null;
  });
  return { corp: corp, cur: PSI.corps[corp].cur, ledgers: list,
           rootUrl: 'https://drive.google.com/drive/folders/' + PSI.root, cacheUrl: cacheSs_().getUrl() };
}

/* ───────────── 파일 읽기 (캐시 없는 파일만, 처음 한 번) ───────────── */

/** 수불부 1개 → xlsx base64.  DriveApp → 시트 내보내기 → Drive API 순서로 시도 (다운로드 제한 파일 대응) */
function getFile(corp, id) {
  var v = listLedgers_(corp).filter(function (x) { return x.id === id; })[0];
  if (!v) throw new Error('목록에 없는 파일입니다. 새로고침 후 다시 시도해 주세요.');
  var errs = [], bytes = null, isSheet = false;
  try { var f = DriveApp.getFileById(id); isSheet = f.getMimeType() === MimeType.GOOGLE_SHEETS; if (!isSheet) bytes = f.getBlob().getBytes(); }
  catch (e) { errs.push('DriveApp: ' + e.message); }
  if (!bytes) bytes = fetchXlsx_('https://docs.google.com/spreadsheets/d/' + id + '/export?format=xlsx', '시트 내보내기', errs);
  if (!bytes && !isSheet) bytes = fetchXlsx_('https://www.googleapis.com/drive/v3/files/' + id + '?alt=media&supportsAllDrives=true', 'Drive API', errs);
  if (!bytes) throw new Error('파일을 읽지 못했습니다: ' + v.name + ' (' + errs.join(' / ') + ')');
  return { id: id, name: v.name, folderYm: v.folderYm, mod: v.mod, b64: Utilities.base64Encode(bytes) };
}

function fetchXlsx_(url, label, errs) {
  try {
    var r = UrlFetchApp.fetch(url, { headers: { Authorization: 'Bearer ' + ScriptApp.getOAuthToken() }, muteHttpExceptions: true, followRedirects: true });
    var c = r.getResponseCode(), b = r.getContent();
    if (c === 200 && b.length > 4 && b[0] === 0x50 && b[1] === 0x4B) return b;   // 'PK' = xlsx
    errs.push(label + ': ' + c + (c === 200 ? ' (엑셀이 아닌 응답)' : ''));
  } catch (e) { errs.push(label + ': ' + e.message); }
  return null;
}

/* ───────────── 캐시 쓰기 · 읽기 ───────────── */

/** 브라우저가 파싱한 요약 저장. agg = 객체, skusJson = 문자열 */
function saveMonth(corp, meta, agg, skusJson) {
  if (!PSI.corps[corp]) throw new Error('법인 설정 없음');
  var lock = LockService.getUserLock();
  lock.waitLock(30000);
  try {
    var ss = cacheSs_(), A = ss.getSheetByName('agg'), S = ss.getSheetByName('sku');
    deleteById_(A, meta.id);
    deleteById_(S, meta.id);
    A.getRange(A.getLastRow() + 1, 1, 1, 7).setValues([[meta.id, meta.mod, PSI.parser, corp, agg.ym || '', meta.name, '~' + JSON.stringify(agg)]]);
    var rows = [];
    for (var i = 0, k = 0; i < skusJson.length; i += CACHE_CHUNK, k++) rows.push([meta.id, meta.mod, PSI.parser, k, '~' + skusJson.slice(i, i + CACHE_CHUNK)]);
    if (rows.length) S.getRange(S.getLastRow() + 1, 1, rows.length, 5).setValues(rows);
  } finally { lock.releaseLock(); }
  return true;
}

/** 한 파일의 SKU 요약 (JSON 문자열) */
function getMonth(corp, id) {
  var r = readSkus_([id]);
  if (r[id] == null) throw new Error('캐시에 없는 파일입니다. 새로고침해 주세요.');
  return r[id];
}

/** 여러 파일에서 SKU 1개만 → [{id, sku}] */
function getSkuTrend(corp, code, ids) {
  if (!Array.isArray(ids) || ids.length > 40) throw new Error('파일 목록이 올바르지 않습니다.');
  var r = readSkus_(ids);
  return ids.map(function (id) {
    if (r[id] == null) return { id: id, sku: null };
    var list = JSON.parse(r[id]).skus, hit = null;
    for (var i = 0; i < list.length; i++) if (list[i].c === code) { hit = list[i]; break; }
    return { id: id, sku: hit };
  });
}

/** 캐시 비우기 (계산 방식 바꿨을 때 등) */
function clearCache(corp) {
  var lock = LockService.getUserLock(); lock.waitLock(30000);
  try {
    var ss = cacheSs_(), A = ss.getSheetByName('agg'), S = ss.getSheetByName('sku');
    var ids = {};
    if (A.getLastRow() > 1) A.getRange(2, 1, A.getLastRow() - 1, 4).getValues().forEach(function (r) { if (!corp || r[3] === corp) ids[r[0]] = 1; });
    Object.keys(ids).forEach(function (id) { deleteById_(A, id); deleteById_(S, id); });
    return Object.keys(ids).length;
  } finally { lock.releaseLock(); }
}

function readAggs_(corp) {
  var A = cacheSs_().getSheetByName('agg'), n = A.getLastRow() - 1, out = {};
  if (n < 1) return out;
  A.getRange(2, 1, n, 7).getValues().forEach(function (r) {
    if (r[3] !== corp) return;
    try { out[r[0]] = { mod: +r[1], parser: String(r[2]), agg: JSON.parse(String(r[6]).replace(/^~/, '')) }; } catch (e) {}
  });
  return out;
}

function readSkus_(ids) {
  var S = cacheSs_().getSheetByName('sku'), n = S.getLastRow() - 1, out = {};
  if (n < 1) return out;
  var keys = S.getRange(2, 1, n, 4).getValues(), want = {}, pos = {};
  ids.forEach(function (id) { want[id] = 1; });
  keys.forEach(function (r, i) {
    if (!want[r[0]] || String(r[2]) !== PSI.parser) return;
    (pos[r[0]] = pos[r[0]] || []).push({ row: i + 2, seq: +r[3] });
  });
  Object.keys(pos).forEach(function (id) {
    var p = pos[id], lo = Math.min.apply(null, p.map(function (x) { return x.row; })), hi = Math.max.apply(null, p.map(function (x) { return x.row; }));
    var vals = S.getRange(lo, 5, hi - lo + 1, 1).getValues();
    out[id] = p.sort(function (a, b) { return a.seq - b.seq; }).map(function (x) { return String(vals[x.row - lo][0]).replace(/^~/, ''); }).join('');
  });
  return out;
}

function deleteById_(sh, id) {
  var n = sh.getLastRow() - 1;
  if (n < 1) return;
  var col = sh.getRange(2, 1, n, 1).getValues();
  for (var i = n - 1; i >= 0; i--) {
    if (col[i][0] !== id) continue;
    var end = i; while (i - 1 >= 0 && col[i - 1][0] === id) i--;
    sh.deleteRows(i + 2, end - i + 1);
  }
}

function cacheSs_() {
  var p = PropertiesService.getUserProperties(), id = p.getProperty('PSI_CACHE_ID');
  if (id) { try { return SpreadsheetApp.openById(id); } catch (e) {} }
  var lock = LockService.getUserLock(); lock.waitLock(30000);
  try {
    id = p.getProperty('PSI_CACHE_ID');
    if (id) { try { return SpreadsheetApp.openById(id); } catch (e) {} }
    var ss = SpreadsheetApp.create('법인재고PSI_캐시 (웹앱용 · 지워도 다시 만들어짐)');
    var A = ss.getSheets()[0]; A.setName('agg');
    A.getRange(1, 1, 1, 7).setValues([['fileId', 'modified', 'parser', 'corp', 'dataYm', 'name', 'json']]);
    var S = ss.insertSheet('sku');
    S.getRange(1, 1, 1, 5).setValues([['fileId', 'modified', 'parser', 'seq', 'json']]);
    [A, S].forEach(function (s) { s.getRange('A:Z').setNumberFormat('@'); s.setFrozenRows(1); });
    p.setProperty('PSI_CACHE_ID', ss.getId());
    return ss;
  } finally { lock.releaseLock(); }
}

/* ───────────── 기타 ───────────── */

/** 로고 (내 드라이브 'Global scm.png') — 6시간 캐시, 없으면 글자 로고 */
function getAppLogo() {
  var cache = CacheService.getUserCache(), hit = cache.get('psi_logo');
  if (hit) return hit === '-' ? null : hit;
  var it = DriveApp.getFilesByName('Global scm.png'), best = null;
  while (it.hasNext()) { var f = it.next(); if (!best || f.getLastUpdated() > best.getLastUpdated()) best = f; }
  var b64 = best ? Utilities.base64Encode(best.getBlob().getBytes()) : null;
  try { cache.put('psi_logo', b64 || '-', 21600); } catch (e) {}
  return b64;
}

function hasAny_(s, keys) { for (var i = 0; i < keys.length; i++) if (s.indexOf(keys[i]) >= 0) return true; return false; }

/** 편집기에서 1회 실행: 권한 승인 + 목록 · 캐시 시트 확인 */
function checkPsi() {
  Object.keys(PSI.corps).forEach(function (c) {
    try { var l = listLedgers_(c, true); Logger.log('%s : 수불부 %s개 (최근 %s)', c, l.length, l[0] ? l[0].folderYm + ' ' + l[0].name : '-'); }
    catch (e) { Logger.log('%s : 실패 %s', c, e.message); }
  });
  Logger.log('캐시 시트: %s', cacheSs_().getUrl());
  var t = listLedgers_('태국')[0];
  if (t) { try { Logger.log('읽기 OK %s (%s bytes)', t.name, getFile('태국', t.id).b64.length); } catch (e) { Logger.log('읽기 실패 %s', e.message); } }
}
