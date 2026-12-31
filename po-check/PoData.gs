/**
 * 법인 PO 검증 탭 (Po.html) 서버 — 드라이브의 법인 재고수불부 · PO FCST 파일을 찾아 xlsx 바이트로 넘겨줌
 * 파싱·계산은 브라우저(Po.html, SheetJS)에서 함.
 *
 * 폴더 구조
 *   PO_CFG.root   : 04.1. 해외법인 재고수불 / "YY년 M월 법인 수불자료" 하위 폴더 / 법인별 수불부 (xlsx 또는 구글 시트)
 *   PO_CFG.poRoot : 04.1. 해외법인 재고수불 / 법인별 PO산출로직 / [태국법인]PRODUCT PO FCST -YYYYMM.xlsx
 */
var PO_CFG = {
  root: '12aO9tFGpglt-Hz2i0kHcsEiK1ENG56O1',
  poRoot: '1GDC9XMhIyRXNkrF3SUqM3WOEi9ACIjaq',
  corps: {
    '태국': { ledger: ['태국'], po: ['태국'] },
    '인니': { ledger: ['인니', '인도네시아'], po: ['인니', '인도네시아'] },
    '베트남': { ledger: ['베트남'], po: ['베트남'] }
  }
};

/** 탭 첫 화면: 법인별 수불부 월 목록 + PO 파일 목록 */
function getPoInit(corp) {
  var c = PO_CFG.corps[corp];
  if (!c) throw new Error('법인 설정 없음: ' + corp);
  var ledgers = [], pos = [], err = [];
  try {
    var it = DriveApp.getFolderById(PO_CFG.root).getFolders();
    while (it.hasNext()) {
      var f = it.next(), m = f.getName().match(/(\d{2})년\s*(\d{1,2})월/);
      if (!m) continue;
      var ym = '20' + m[1] + '-' + ('0' + m[2]).slice(-2);
      var fi = f.getFiles();
      while (fi.hasNext()) {
        var x = fi.next(), nm = x.getName();
        if (!hasAny_(nm, c.ledger) || !/수불/.test(nm)) continue;
        ledgers.push({ ym: ym, id: x.getId(), name: nm, url: x.getUrl() });
      }
    }
  } catch (e) { err.push('수불부 폴더: ' + e.message); }
  try {
    var pi = DriveApp.getFolderById(PO_CFG.poRoot).getFiles();
    while (pi.hasNext()) {
      var p = pi.next(), pn = p.getName();
      if (!hasAny_(pn, c.po)) continue;
      pos.push({ id: p.getId(), name: pn, url: p.getUrl(), t: p.getLastUpdated().getTime() });
    }
  } catch (e) { err.push('PO산출로직 폴더: ' + e.message); }
  ledgers.sort(function (a, b) { return a.ym < b.ym ? 1 : a.ym > b.ym ? -1 : 0; });
  pos.sort(function (a, b) { return b.t - a.t; });
  return { corp: corp, ledgers: ledgers, pos: pos, err: err,
           rootUrl: 'https://drive.google.com/drive/folders/' + PO_CFG.root,
           poUrl: 'https://drive.google.com/drive/folders/' + PO_CFG.poRoot };
}

/** 파일 1개를 xlsx base64 로
 *  DriveApp 으로 내용을 못 읽는 파일("액세스가 거부됨: DriveApp" — 다운로드 제한 · 보안 정책)이 있어서
 *  ① DriveApp → ② 시트 내보내기(xlsx) → ③ Drive API 다운로드 순서로 시도 */
function getPoFile(id) {
  var name = id, errs = [], bytes = null, isSheet = false;
  try { var f = DriveApp.getFileById(id); name = f.getName(); isSheet = f.getMimeType() === MimeType.GOOGLE_SHEETS;
        if (!isSheet) bytes = f.getBlob().getBytes(); }
  catch (e) { errs.push('DriveApp: ' + e.message); }
  if (!bytes) bytes = poFetch_('https://docs.google.com/spreadsheets/d/' + id + '/export?format=xlsx', '시트 내보내기', errs);
  if (!bytes && !isSheet) bytes = poFetch_('https://www.googleapis.com/drive/v3/files/' + id + '?alt=media&supportsAllDrives=true', 'Drive API', errs);
  if (!bytes) throw new Error('파일을 읽지 못했습니다: ' + name + ' — 드라이브에서 내려받아 [파일 선택]으로 첨부해 주세요. (' + errs.join(' / ') + ')');
  return { name: name, b64: Utilities.base64Encode(bytes) };
}

function poFetch_(url, label, errs) {
  try {
    var r = UrlFetchApp.fetch(url, { headers: { Authorization: 'Bearer ' + ScriptApp.getOAuthToken() }, muteHttpExceptions: true, followRedirects: true });
    var c = r.getResponseCode(), b = r.getContent();
    if (c === 200 && b.length > 4 && b[0] === 0x50 && b[1] === 0x4B) return b;   // xlsx(zip) 'PK' 확인 — 로그인 화면 HTML 이 오는 경우 거름
    errs.push(label + ': ' + c + (c === 200 ? ' (엑셀이 아닌 응답)' : ''));
  } catch (e) { errs.push(label + ': ' + e.message); }
  return null;
}

function hasAny_(s, keys) { for (var i = 0; i < keys.length; i++) if (s.indexOf(keys[i]) >= 0) return true; return false; }

/** 편집기에서 1회 실행: 드라이브 권한 승인 + 목록 확인 */
function checkPo() {
  var r = getPoInit('태국');
  Logger.log('수불부 %s개 (최근 %s) · PO 파일 %s개 (최근 %s) · 오류 %s',
    r.ledgers.length, r.ledgers[0] && r.ledgers[0].name, r.pos.length, r.pos[0] && r.pos[0].name, r.err.join(' / ') || '없음');
  r.ledgers.slice(0, 3).concat(r.pos.slice(0, 1)).forEach(function (x) {
    try { Logger.log('읽기 OK  %s (%s bytes)', x.name, getPoFile(x.id).b64.length); }
    catch (e) { Logger.log('읽기 실패  %s → %s', x.name, e.message); }
  });
}
