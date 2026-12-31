/**
 * 글로벌SCM 주간 시황 웹앱
 * - 드라이브 폴더의 주차별 HTML(시황 슬라이드)을 보여주는 웹앱
 * - 배포: 실행 사용자 = 나, 액세스 = coway.com 도메인 사용자
 *
 * 파일 이름 규칙 (폴더에 올릴 때)
 *   시황_W44_2026-10-27.html
 */

// ===== 설정 =====
const FOLDER_ID = '여기에_드라이브_폴더_ID';           // 시황 파일을 모아둘 폴더 ID
const ADMINS = ['toytown72@coway.com'];                 // 올리기·메일 발송 가능한 사람
const MAIL_TO_DEFAULT = '';                             // 기본 수신자 (쉼표 구분). 비워두면 발송 화면에서 입력
const APP_TITLE = '글로벌SCM 주간 시황';

// ===== 웹앱 진입 =====
function doGet(e) {
  const t = HtmlService.createTemplateFromFile('Index');
  t.initialWeek = (e && e.parameter && e.parameter.w) || '';
  return t.evaluate()
    .setTitle(APP_TITLE)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

// ===== 조회 =====
function getInfo() {
  const me = Session.getActiveUser().getEmail();
  return { weeks: listWeeks_(), isAdmin: ADMINS.indexOf(me) >= 0, me: me, mailTo: MAIL_TO_DEFAULT };
}

function listWeeks_() {
  const folder = DriveApp.getFolderById(FOLDER_ID);
  const files = folder.getFiles();
  const html = [];
  while (files.hasNext()) {
    const f = files.next();
    const name = f.getName();
    const date = (name.match(/(\d{4}-\d{2}-\d{2})/) || [])[1] || '';
    if (/\.html?$/i.test(name)) {
      const wk = (name.match(/W(\d{1,2})/i) || [])[1] || '';
      html.push({ id: f.getId(), name: name, date: date, week: wk ? 'W' + wk : '',
                  label: (wk ? 'W' + wk + ' · ' : '') + (date || name), updated: f.getLastUpdated().getTime() });
    }
  }
  html.sort((a, b) => (b.date + b.name).localeCompare(a.date + a.name));
  return html;
}

/** 주차 HTML 내용 반환 (iframe srcdoc 용) */
function getWeekHtml(fileId) {
  const f = DriveApp.getFileById(fileId);
  if (f.getParents().next().getId() !== FOLDER_ID) throw new Error('허용되지 않은 파일입니다.');
  let s = f.getBlob().getDataAsString('UTF-8');
  if (!/^\s*<!doctype/i.test(s)) {
    s = '<!doctype html><html lang="ko"><head><meta charset="utf-8">' +
        '<meta name="viewport" content="width=device-width, initial-scale=1"></head><body>' + s + '</body></html>';
  }
  return s;
}

// ===== 관리자: 올리기 =====
function uploadWeek(payload) {
  assertAdmin_();
  const folder = DriveApp.getFolderById(FOLDER_ID);
  const out = [];
  (payload.files || []).forEach(p => {
    const bytes = Utilities.base64Decode(p.b64);
    if (!/\.html?$/i.test(p.name)) throw new Error('HTML 파일만 올릴 수 있습니다: ' + p.name);
    const mime = 'text/html';
    // 같은 이름이 있으면 휴지통으로 보내고 새로 저장 (덮어쓰기)
    const old = folder.getFilesByName(p.name);
    while (old.hasNext()) old.next().setTrashed(true);
    const f = folder.createFile(Utilities.newBlob(bytes, mime, p.name));
    out.push({ id: f.getId(), name: p.name });
  });
  return { saved: out, weeks: listWeeks_() };
}

// ===== 관리자: 메일 발송 =====
function sendWeekMail(fileId, to, note) {
  assertAdmin_();
  if (!to) throw new Error('수신자를 입력하세요.');
  const w = listWeeks_().filter(x => x.id === fileId)[0];
  if (!w) throw new Error('주차 파일을 찾을 수 없습니다.');
  const html = DriveApp.getFileById(fileId).getBlob().getDataAsString('UTF-8');
  const url = ScriptApp.getService().getUrl() + '?w=' + fileId;

  // 슬라이드의 '이번 주 핵심 5가지' 제목을 뽑아 메일 본문에 넣음
  const heads = [];
  const re = /<div class="h">([\s\S]*?)<\/div>/g; let m;
  while ((m = re.exec(html)) && heads.length < 5) heads.push(m[1].replace(/<[^>]+>/g, '').trim());
  const title = (html.match(/<title>([\s\S]*?)<\/title>/) || [])[1] || APP_TITLE;

  const body =
    '<div style="font-family:Malgun Gothic,Apple SD Gothic Neo,sans-serif;font-size:14px;color:#13233D;line-height:1.7">' +
    '<p>안녕하세요. 글로벌SCM팀입니다.<br>' + (w.week || '') + ' (' + w.date + ') 물류 시황을 공유드립니다.</p>' +
    (note ? '<p>' + escapeHtml_(note).replace(/\n/g, '<br>') + '</p>' : '') +
    '<div style="border-left:5px solid #FFC000;background:#E8F0FA;padding:12px 16px;margin:14px 0">' +
    '<b style="color:#0E2240">이번 주 핵심 5가지</b><ol style="margin:8px 0 0;padding-left:20px">' +
    heads.map(h => '<li>' + escapeHtml_(h) + '</li>').join('') + '</ol></div>' +
    '<p><a href="' + url + '" style="display:inline-block;background:#0B4DA2;color:#fff;padding:10px 18px;border-radius:999px;text-decoration:none;font-weight:700">시황 슬라이드 보기 ▶</a></p>' +
    '<p style="color:#5E6E86;font-size:12px">회사 Google 계정으로 로그인된 브라우저에서 열립니다.</p></div>';

  GmailApp.sendEmail(to, '[글로벌SCM] 주간 물류 시황 ' + (w.week || '') + ' (' + w.date + ')',
    '시황 슬라이드: ' + url, { htmlBody: body, name: '글로벌SCM팀' });
  return { ok: true, to: to, subject: title };
}

// ===== 유틸 =====
function assertAdmin_() {
  const me = Session.getActiveUser().getEmail();
  if (ADMINS.indexOf(me) < 0) throw new Error('권한이 없습니다: ' + me);
}
function escapeHtml_(s) {
  return String(s).replace(/[&<>"]/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]));
}
