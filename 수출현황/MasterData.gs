/**
 * 해외법인 자재마스터 조회 — 서버
 * 드라이브 폴더의 국가별 자재마스터 엑셀을 찾아 xlsx 바이트(base64)로 넘겨줌. 읽기·필터는 브라우저(Master.html, SheetJS)에서 함.
 * 원본 파일은 읽기만 하고 수정하지 않음.
 *
 * MS_CFG.root : 08. 기준정보 / 해외법인별 자재마스터(26.09)
 *   새 달 폴더로 바뀌면 이 ID만 바꾸면 됨 (폴더 URL 의 folders/ 뒤 문자열)
 */
var MS_CFG = {
  root: '1rDIjXEUa41e7h8QpnhugXw0MR36hETwm',
  // 파일 이름 → 국가 (위에서부터 먼저 맞는 것)
  countries: [
    { c: '태국',  re: /태국|Thai/i },
    { c: '인니',  re: /인니|인도네시아|Indonesia/i },
    { c: '베트남', re: /베트남|Vietnam/i },
    { c: '말련',  re: /말련|말레이|Malaysia/i },
    { c: '미국',  re: /미국|USA|America/i },
    { c: '인도',  re: /India|인도법인|\(인도\)/i }
  ]
};

/** 첫 화면: 국가별 최신 마스터 파일 목록 */
function getMasterInit() {
  var files = [], err = [], folderName = '';
  try {
    var folder = DriveApp.getFolderById(MS_CFG.root);
    folderName = folder.getName();
    var it = folder.getFiles();
    while (it.hasNext()) {
      var f = it.next(), nm = f.getName();
      if (!/\.xls[xm]?$/i.test(nm) && f.getMimeType() !== MimeType.GOOGLE_SHEETS) continue;
      var c = msCountry_(nm);
      if (!c) continue;
      files.push({ country: c, id: f.getId(), name: nm, url: f.getUrl(), t: f.getLastUpdated().getTime() });
    }
  } catch (e) { err.push('자재마스터 폴더: ' + e.message); }
  // 국가별 최신 1개
  files.sort(function (a, b) { return b.t - a.t; });
  var seen = {}, list = [];
  files.forEach(function (x) { if (!seen[x.country]) { seen[x.country] = 1; list.push(x); } });
  var order = MS_CFG.countries.map(function (x) { return x.c; });
  list.sort(function (a, b) { return order.indexOf(a.country) - order.indexOf(b.country); });
  return { files: list, err: err, folderName: folderName,
           folderUrl: 'https://drive.google.com/drive/folders/' + MS_CFG.root };
}

function msCountry_(name) {
  for (var i = 0; i < MS_CFG.countries.length; i++) if (MS_CFG.countries[i].re.test(name)) return MS_CFG.countries[i].c;
  return '';
}

/** 파일 1개를 xlsx base64 로 — ① DriveApp → ② 시트 내보내기(xlsx) → ③ Drive API 다운로드 */
function getMasterFile(id) {
  var name = id, errs = [], bytes = null, isSheet = false;
  try { var f = DriveApp.getFileById(id); name = f.getName(); isSheet = f.getMimeType() === MimeType.GOOGLE_SHEETS;
        if (!isSheet) bytes = f.getBlob().getBytes(); }
  catch (e) { errs.push('DriveApp: ' + e.message); }
  if (!bytes) bytes = msFetch_('https://docs.google.com/spreadsheets/d/' + id + '/export?format=xlsx', '시트 내보내기', errs);
  if (!bytes && !isSheet) bytes = msFetch_('https://www.googleapis.com/drive/v3/files/' + id + '?alt=media&supportsAllDrives=true', 'Drive API', errs);
  if (!bytes) throw new Error('파일을 읽지 못했습니다: ' + name + ' — 드라이브에서 내려받아 [파일 첨부]로 열어 주세요. (' + errs.join(' / ') + ')');
  return { name: name, b64: Utilities.base64Encode(bytes) };
}

function msFetch_(url, label, errs) {
  try {
    var r = UrlFetchApp.fetch(url, { headers: { Authorization: 'Bearer ' + ScriptApp.getOAuthToken() }, muteHttpExceptions: true, followRedirects: true });
    var c = r.getResponseCode(), b = r.getContent();
    if (c === 200 && b.length > 4 && b[0] === 0x50 && b[1] === 0x4B) return b;   // xlsx(zip) 'PK' 확인
    errs.push(label + ': ' + c + (c === 200 ? ' (엑셀이 아닌 응답)' : ''));
  } catch (e) { errs.push(label + ': ' + e.message); }
  return null;
}

/** 편집기에서 1회 실행: 권한 승인 + 목록 · 읽기 확인 */
function checkMaster() {
  var r = getMasterInit();
  Logger.log('폴더 "%s" · 파일 %s개 · 오류 %s', r.folderName, r.files.length, r.err.join(' / ') || '없음');
  r.files.forEach(function (x) {
    try { Logger.log('읽기 OK  [%s] %s (%s bytes)', x.country, x.name, getMasterFile(x.id).b64.length); }
    catch (e) { Logger.log('읽기 실패  [%s] %s → %s', x.country, x.name, e.message); }
  });
}
