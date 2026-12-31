/**
 * FCST 검증·제시 탭 — 서버
 *   법인이 보내온 FCST(제품 PO FCST / 부품 / 필터)를 올리면 클라이언트가 파싱해 표로 보여주고,
 *   회전율이 2027 필달P 목표에 맞는지 검증 + 우리(HQ) 제시 PO를 산출한다.
 *   서버는 목표 회전월 테이블(법인×{제품,부품·필터}×월)과 법인 목록만 넘긴다.
 *   목표 산출 로직은 PoTargets.gs(PO_FILL_TURN / resolveFillTarget_)를 그대로 재사용.
 */
function getFcstInit() {
  // PO_FILL_TURN 이 있는 법인(태국·인니·베트남) + 기본값 법인(미국 등)
  var corps = [];
  try {
    var seen = {};
    if (typeof PO_FILL_TURN === 'object') {
      Object.keys(PO_FILL_TURN).forEach(function (k) { if (!seen[k]) { corps.push(k); seen[k] = 1; } });
    }
    if (typeof SOP_DEFAULT === 'object') {
      Object.keys(SOP_DEFAULT).forEach(function (k) { if (!seen[k]) { corps.push(k); seen[k] = 1; } });
    }
  } catch (e) {}
  if (!corps.length) corps = ['태국', '인니', '베트남'];

  // 목표 테이블: { corp: { prod:[12], pf:[12] } }  (없는 법인은 기본값 상수로 대체)
  var turn = {};
  corps.forEach(function (c) {
    var t = (typeof PO_FILL_TURN === 'object' && PO_FILL_TURN[c]) ? PO_FILL_TURN[c] : null;
    var def = (typeof SOP_DEFAULT === 'object' && SOP_DEFAULT[c]) ? SOP_DEFAULT[c] : 3.0;
    turn[c] = {
      prod: (t && t.prod) ? t.prod.slice() : fillArr_(def),
      pf: (t && t.pf) ? t.pf.slice() : fillArr_(def * 1.5)
    };
  });
  return { corps: corps.map(function (c) { return { corp: c }; }), turn: turn, defaults: (typeof SOP_DEFAULT === 'object' ? SOP_DEFAULT : {}) };
}

function fillArr_(v) {
  var a = []; for (var i = 0; i < 12; i++) a.push(Math.round((v || 3) * 10) / 10); return a;
}

/* ───────── 드라이브에서 FCST 가져오기 ─────────
 *   FCST 폴더(국가별 파일)에서 해당 법인의 "가장 최근 날짜" 파일을 찾아 xlsx 바이트(base64)로 돌려준다.
 *   클라이언트가 업로드와 동일한 파서로 파싱 → 업로드/드라이브 두 경로 공용.
 *   파일명 규칙: 태국=TH_… (제품/부품/필터 3파일), 인니=…_id.xlsx(PO·Forecast·PSI 탭 1파일).
 */
var FCST_DRIVE_FOLDER_ID = '1iVqdEgfoPFl8cNjivEz7B5e5brf6TwbV';

function fcstDriveMatch_(corp, name) {
  var n = String(name || ''), base = n.replace(/\.[^.]+$/, '');
  if (/^TH[_ ]/i.test(n) || /_th\b/i.test(base)) return corp === '태국';
  if (/^IN[_ ]/i.test(n) || /_id\b/i.test(base) || /\bid\b/i.test(base)) return corp === '인니' || corp === '인도네시아';
  if (/^VN[_ ]/i.test(n) || /_vn\b/i.test(base) || /vina/i.test(base)) return corp === '베트남';
  if (/^US[_ ]/i.test(n) || /_us\b/i.test(base)) return corp === '미국' || corp === '미국 방판';
  return false;
}
/** 파일명으로 양식 구분. 인니처럼 PO·FCST·PSI가 한 파일(탭 분리)이면 'all'(클라에서 통합 파서). */
function fcstDriveType_(name) {
  var n = String(name || '');
  if (/product|제품|po.?fcst/i.test(n)) return 'product';
  if (/part|consumable|부품/i.test(n)) return 'part';
  if (/filter|필터/i.test(n)) return 'filter';
  return 'all';
}
/** 파일명 속 날짜(YYYYMMDD 8자리 또는 YYYYMM 6자리) → 비교용 숫자. 없으면 0(→ 수정시각으로 비교). */
function fcstDriveDate_(name) {
  var m = String(name || '').match(/\d{6,8}/g); if (!m) return 0;
  var best = 0; m.forEach(function (s) { var v = s.length >= 8 ? +s.slice(0, 8) : +(s.slice(0, 6) + '31'); if (v > best) best = v; });
  return best;
}
/** 파일 바이트. 구글 시트면 xlsx 로 export, 업로드 xlsx 면 그대로. */
function fcstDriveBytes_(file) {
  if (file.getMimeType() === MimeType.GOOGLE_SHEETS) {
    var url = 'https://docs.google.com/spreadsheets/d/' + file.getId() + '/export?format=xlsx';
    return UrlFetchApp.fetch(url, { headers: { Authorization: 'Bearer ' + ScriptApp.getOAuthToken() }, muteHttpExceptions: true }).getBlob().getBytes();
  }
  return file.getBlob().getBytes();
}
function getFcstDrive(corp) {
  corp = corp || '태국';
  var folder;
  try { folder = DriveApp.getFolderById(FCST_DRIVE_FOLDER_ID); }
  catch (e) { return { error: 'FCST 드라이브 폴더를 열지 못했어요(공유·권한 확인).' }; }
  var it = folder.getFiles(), byType = {};
  while (it.hasNext()) {
    var f = it.next(), nm = f.getName();
    if (!/\.(xlsx|xls|xlsm)$/i.test(nm) && f.getMimeType() !== MimeType.GOOGLE_SHEETS) continue;
    if (!fcstDriveMatch_(corp, nm)) continue;
    var t = fcstDriveType_(nm), d = fcstDriveDate_(nm), u = f.getLastUpdated().getTime(), g = byType[t];
    if (!g || d > g.d || (d === g.d && u > g.u)) byType[t] = { file: f, name: nm, d: d, u: u };   // 양식별 최신 날짜 1개
  }
  var files = [];
  Object.keys(byType).forEach(function (t) {
    var g = byType[t];
    try { files.push({ name: g.name, type: t, b64: Utilities.base64Encode(fcstDriveBytes_(g.file)) }); }
    catch (e) { files.push({ name: g.name, type: t, error: e.message }); }
  });
  if (!files.length) return { error: corp + ' FCST 파일을 폴더에서 못 찾았어요(파일명 규칙: 태국 TH_… · 인니 …_id).' };
  return { corp: corp, folderUrl: 'https://drive.google.com/drive/folders/' + FCST_DRIVE_FOLDER_ID, files: files };
}
