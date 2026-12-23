// 출근 준비 · 개인 업무 일정 웹앱 (Google Apps Script)
// 업무 규칙은 Agents.md 참고 — 조회 전용, 메일 발송·일정 변경 없음

// 업무일정표 (수기 작성 파일). 웹앱 데이터 탭(숨김)도 이 파일에 만듦
// 이 시트는 소유자 본인만 씀 — 주소를 받은 다른 사람은 처음 열 때 자기 Drive에 업무일정표가 자동으로 만들어짐
const SCH_ID = '여기에_내_시트_ID';   // 그대로 두면 처음 여는 사람마다 자기 Drive에 업무일정표가 자동으로 만들어짐. 이미 쓰던 시트가 있으면 시트 주소의 /d/ 와 /edit 사이 글자
const TZ = 'Asia/Seoul';
const TAB_PERSONAL = '웹앱_개인일정';  // ID | 날짜 | 시간 | 제목 | 메모 | 중요도 | 완료 | 등록일시
const TAB_ARCHIVE = '웹앱_보관함';     // 날짜 | 생성일시 | 상태 | 소요(초) | 요약 | JSON
const TAB_DONE = '웹앱_완료';          // 날짜 | 항목키 | 체크일시
const HEAD = {};
HEAD[TAB_PERSONAL] = ['ID', '날짜', '시간', '제목', '메모', '중요도', '완료', '등록일시'];
HEAD[TAB_ARCHIVE] = ['날짜', '생성일시', '상태', '소요(초)', '요약', 'JSON'];
HEAD[TAB_DONE] = ['날짜', '항목키', '체크일시'];

const DEFAULTS = {
  calendarId: 'primary',  // primary = 내 기본 캘린더
  mailDays: 1,            // 어제 이후 메일
  mailMax: 6,             // 중요 메일 최대 건수
  driveSearch: true,      // 회의 준비 자료 Drive 검색
  showAlways: true,       // 상시 업무를 브리핑에 표시
  theme: 'classic',       // 디자인: classic | sky | mono | paper | aurora
  mode: 'system',         // system(기기 설정 따름) | light | dark
  mailKeys: '',           // 꼭 볼 키워드 (쉼표 구분) — 제목·본문에 있으면 무조건 중요 메일, 맨 위
  mailFrom: '',           // 꼭 볼 보낸 사람 (쉼표 구분, 이름·주소 일부) 예: hansol.com, glovis.net
  mailExclude: '',        // 제외 키워드 (쉼표 구분) — 제목·본문·보낸 사람에 있으면 뺌
  mailOnly: false         // true = 키워드·보낸 사람에 걸린 메일만 보기
};
// 요청 '문구'만 인정 (단어 하나로는 안 됨): "검토 부탁드립니다", "회신 바랍니다", "확인해 주세요", "please review" 등
// '공유드립니다'·'확인했습니다'·'필요'·'까지'·'please' 단독은 제외 — 안내 메일이 섞이지 않도록
const REQ_WORDS = new RegExp([
  '(요청|부탁|회신|검토|확인|송부|제출|공유|승인|결재|답변|피드백|회람|입력|작성|수정)\\s*(을|를)?\\s*(부탁|요청|바랍|주시|해\\s*주|해주|가능할까|가능하실까)',
  '(부탁|요청)\\s*드(립|려)', '회신\\s*(바|주|부탁)', '(확인|검토)\\s*후\\s*(회신|답변|연락)',
  'please\\s+(review|confirm|reply|respond|send|advise|check|share|submit|approve|provide|update|let\\s+me\\s+know)',
  'could\\s+you', 'would\\s+you\\s+please', 'kindly', 'action\\s+required', '\\basap\\b', '\\burgent'
].join('|'), 'i');
const SKIP_FROM = /no-?reply|noreply|newsletter|notification|mailer-daemon|알림/i;
const STOP_WORDS = ['회의', '미팅', 'meeting', '주간', '정기', '진행', '관련', '건', '및', '논의', '공유', '내부', '팀'];
const DOWS = '일월화수목금토';

function doGet() {
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('Smart Coway')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

// 시트 안([확장 프로그램 → Apps Script])에 넣은 경우: 시트 위쪽에 'Smart Coway' 메뉴 → 배포 없이 바로 열기
function onOpen() {
  SpreadsheetApp.getUi().createMenu('Smart Coway')
    .addItem('앱 열기', 'openApp')
    .addItem('평일 07:30 자동 브리핑 켜기', 'installMorningTrigger')
    .addToUi();
}
function openApp() {
  SpreadsheetApp.getUi().showModalDialog(
    HtmlService.createHtmlOutputFromFile('Index').setWidth(1180).setHeight(820), 'Smart Coway');
}

/* ===================== 공통 ===================== */
// 업무일정표는 사람마다 따로 — 주소 하나를 여러 명이 열어도(배포: 실행 = 웹 앱에 액세스하는 사용자) 각자 자기 시트를 씀
// 찾는 순서: ① 이 사람 계정에 기억된 시트 → ② SCH_ID 시트의 소유자 본인이면 그 시트 → ③ 코드가 들어 있는 시트(사본 만들기로 받은 경우)
//           → ④ 처음 여는 사람이면 내 Drive에 'Smart Coway 업무일정표'를 양식대로 새로 만듦
var SHEET_CREATED = false, SHEET_ID_CACHE = '';
function sheetId_() {
  if (SHEET_ID_CACHE) return SHEET_ID_CACHE;
  var up = PropertiesService.getUserProperties(), id = up.getProperty('SHEET_ID');
  if (id) { try { SpreadsheetApp.openById(id); return SHEET_ID_CACHE = id; } catch (e) { id = ''; } }   // 지운 시트면 다시 찾기
  var lock = LockService.getUserLock(); lock.waitLock(20000);
  try {
    id = up.getProperty('SHEET_ID');
    if (!id && isOwner_()) id = SCH_ID;
    if (!id) { var a = SpreadsheetApp.getActiveSpreadsheet(); if (a) id = a.getId(); }
    if (!id) { id = newSheet_().getId(); SHEET_CREATED = true; }
    up.setProperty('SHEET_ID', id);
  } finally { lock.releaseLock(); }
  return SHEET_ID_CACHE = id;
}
// 배포자 = 편집기에서 setMeAsOwner 를 실행한 사람, 또는 SCH_ID 시트의 Drive 소유자 본인
function isOwner_() {
  var me = Session.getActiveUser().getEmail(); if (!me) return false;
  if (PropertiesService.getScriptProperties().getProperty('OWNER') === me) return true;
  if (!/^[\w-]{30,}$/.test(SCH_ID)) return false;
  try { var o = DriveApp.getFileById(SCH_ID).getOwner(); return !!o && o.getEmail() === me; } catch (e) { return false; }
}
// 편집기에서 한 번 실행: 나를 배포자로 지정 (설정 탭 '사용 현황'이 보이게 됨). 편집 권한이 있는 사람만 실행 가능
function setMeAsOwner() {
  var me = Session.getActiveUser().getEmail();
  PropertiesService.getScriptProperties().setProperty('OWNER', me);
  Logger.log('배포자로 지정: ' + me);
}
// 편집기에서 실행: 사용 현황을 [실행 로그]에 표시
function showUsers() {
  var all = JSON.parse(PropertiesService.getScriptProperties().getProperty('USERS') || '{}'), keys = Object.keys(all);
  Logger.log('사용자 ' + keys.length + '명 (이 기능 배포 후부터 기록)');
  keys.sort(function (a, b) { return all[b].last.localeCompare(all[a].last); })
    .forEach(function (k) { Logger.log(k + ' | 처음 ' + all[k].first + ' | 마지막 ' + all[k].last + ' | ' + all[k].n + '회'); });
}

/* ===================== 사용 현황 ===================== */
// 누가 언제 앱을 열었는지만 기록 (이메일 · 처음 · 마지막 · 횟수). 메일·일정 내용은 남기지 않음
// 스크립트 속성은 이 앱을 쓰는 모든 사람이 같이 쓰는 저장소 — 목록은 배포자만 getUsers 로 볼 수 있음
function recordUse_() {
  var me = Session.getActiveUser().getEmail(); if (!me) return;
  var lock = LockService.getScriptLock(); if (!lock.tryLock(5000)) return;
  try {
    var sp = PropertiesService.getScriptProperties(), all = JSON.parse(sp.getProperty('USERS') || '{}'), now = fmt_(new Date(), 'yyyy-MM-dd HH:mm');
    var u = all[me] || { first: now, n: 0 }; u.last = now; u.n++; all[me] = u;
    sp.setProperty('USERS', JSON.stringify(all));
  } catch (e) {} finally { lock.releaseLock(); }
}
function getUsers() {
  if (!isOwner_()) throw new Error('사용 현황은 배포자만 볼 수 있어요.');
  var all = JSON.parse(PropertiesService.getScriptProperties().getProperty('USERS') || '{}');
  return Object.keys(all).map(function (k) { return { email: k, first: all[k].first, last: all[k].last, n: all[k].n }; })
    .sort(function (a, b) { return b.last.localeCompare(a.last); });
}

function ss_() { return SpreadsheetApp.openById(sheetId_()); }
function sheetUrl_() { return 'https://docs.google.com/spreadsheets/d/' + sheetId_() + '/edit'; }
// 처음 쓰는 사람용 업무일정표 (share/업무일정표_양식.csv 와 같은 내용)
function newSheet_() {
  var ss = SpreadsheetApp.create('Smart Coway 업무일정표'), sh = ss.getSheets()[0];
  var R = [['[업무] 업무 리스트 및 일정표'], [''],
    ['월 업무', '1', '2', '3', '4', '5'],
    ['1주차', '월간 비용 결재 기안', '유관부서 자료 공유', '분기 기안 작성'], ['2주차', '협력사 미팅 진행', '월간 보고 자료 작성'],
    ['3주차', '법인 회의', '자료 취합'], ['4주차', '월 마감 확인 요청', '다음 달 회의 일정 메일 발송'], [''],
    ['주간업무', '1', '2', '3'],
    ['월요일', '주간 계획 수립', '팀 주간보고 작성'], ['화요일', '지표 유관부서 공유'], ['수요일', '수요 점검 회의'],
    ['목요일', '데이터 전송'], ['금요일', '내부 미팅 진행'], [''],
    ['상시업무', '내용'], ['사업계획', '사업 계획 진행'], ['AI', '업무 효율화 진행'], [''],
    ['※ 예시 업무를 지우고 내 업무를 적어 주세요. 한 칸에 하나씩. ‘월 업무’ ‘주간업무’ ‘상시업무’ ‘1주차’ ‘월요일’ 글자는 그대로 두세요.']];
  sh.setName('업무일정표');
  R = R.map(function (r) { while (r.length < 6) r.push(''); return r; });
  sh.getRange(1, 1, R.length, 6).setNumberFormat('@').setValues(R).setVerticalAlignment('middle');
  sh.getRange('A1').setFontWeight('bold').setFontSize(13);
  [3, 9, 16].forEach(function (r) { sh.getRange(r, 1, 1, 6).setBackground('#EEF3FF').setFontWeight('bold').setFontColor('#1D4FD8'); });
  sh.getRange('A4:A7').setFontWeight('bold'); sh.getRange('A10:A14').setFontWeight('bold'); sh.getRange('A17:A18').setFontWeight('bold');
  sh.getRange(R.length, 1).setFontColor('#8A93A3');
  sh.setColumnWidth(1, 110); sh.setColumnWidths(2, 5, 190); sh.setFrozenRows(0);
  return ss;
}
function tab_(name) {
  var ss = ss_(), sh = ss.getSheetByName(name);
  if (!sh) {
    sh = ss.insertSheet(name);
    sh.getRange(1, 1, 1, HEAD[name].length).setValues([HEAD[name]]).setFontWeight('bold');
    sh.setFrozenRows(1);
    sh.hideSheet();   // 수기 일정표 화면을 어지럽히지 않도록 숨김
  }
  return sh;
}
function rows_(name) {
  var sh = tab_(name), n = sh.getLastRow();
  return n < 2 ? [] : sh.getRange(2, 1, n - 1, HEAD[name].length).getDisplayValues();
}
function fmt_(d, p) { return Utilities.formatDate(d, TZ, p || 'yyyy-MM-dd'); }
function day_(s) { return new Date(s + 'T00:00:00+09:00'); }
function addDays_(s, n) { return fmt_(new Date(day_(s).getTime() + n * 864e5)); }
function today_() { return fmt_(new Date()); }

// 주차 기준(Workbench 와 같음): 월~일 한 주, 그 주 목요일이 속한 달의 주차. 5주차는 4주차 업무 적용
// iw = ISO 주차(W01~W53, 같은 목요일 기준) — 공급계획 W 와 같은 번호
function weekInfo_(s) {
  var p = s.split('-').map(Number), dt = new Date(Date.UTC(p[0], p[1] - 1, p[2]));
  var dow = dt.getUTCDay(), thu = new Date(dt.getTime() + (3 - (dow + 6) % 7) * 864e5), ty = thu.getUTCFullYear();
  return { y: p[0], m: p[1], d: p[2], dow: dow, wm: thu.getUTCMonth() + 1, w: Math.ceil(thu.getUTCDate() / 7),
           iy: ty, iw: 1 + Math.floor((thu - Date.UTC(ty, 0, 1)) / 864e5 / 7) };
}
function monOf_(s) { return addDays_(s, -((weekInfo_(s).dow + 6) % 7)); }

function getSettings() {
  var raw = PropertiesService.getUserProperties().getProperty('settings');
  var s = JSON.parse(JSON.stringify(DEFAULTS));
  if (raw) { var o = JSON.parse(raw); Object.keys(s).forEach(function (k) { if (o[k] != null) s[k] = o[k]; }); }
  return s;
}
function saveSettings(o) {
  var s = getSettings();
  Object.keys(s).forEach(function (k) { if (o && o[k] != null) s[k] = o[k]; });
  s.mailDays = Math.max(1, Math.min(7, Number(s.mailDays) || 1));
  s.mailMax = Math.max(1, Math.min(20, Number(s.mailMax) || 6));
  if (['classic', 'sky', 'mono', 'paper', 'aurora'].indexOf(s.theme) < 0) s.theme = DEFAULTS.theme;
  if (['system', 'light', 'dark'].indexOf(s.mode) < 0) s.mode = DEFAULTS.mode;
  ['mailKeys', 'mailFrom', 'mailExclude'].forEach(function (k) { s[k] = keyList_(s[k]).join(', ').slice(0, 500); });
  s.mailOnly = s.mailOnly === true || s.mailOnly === 'true';
  PropertiesService.getUserProperties().setProperty('settings', JSON.stringify(s));
  return s;
}

/* ===================== 업무일정표 (수기 시트) ===================== */
// 구간 머리글: '월 업무'(1주차~4주차 행) / '주간업무'(월요일~금요일 행) / '상시업무'(분류 | 내용)
function getRoutine() {
  var ss = ss_(), out = { month: {}, week: {}, always: [], sheet: '', url: '' };
  var sheets = ss.getSheets().filter(function (sh) { return !sh.isSheetHidden(); });
  for (var i = 0; i < sheets.length; i++) {
    var V = sheets[i].getDataRange().getDisplayValues();
    if (!V.some(function (r) { return r.some(function (c) { return /^월\s*업무$|^주간\s*업무$|^상시\s*업무$/.test(c.trim()); }); })) continue;
    parseRoutine_(V, out);
    out.sheet = sheets[i].getName();
    out.url = 'https://docs.google.com/spreadsheets/d/' + ss.getId() + '/edit#gid=' + sheets[i].getSheetId();
    break;
  }
  if (!out.url) out.url = 'https://docs.google.com/spreadsheets/d/' + ss.getId() + '/edit';
  return out;
}
function parseRoutine_(V, out) {
  var mode = '';
  V.forEach(function (r) {
    var cells = r.map(function (c) { return String(c).trim(); }), i0 = cells.findIndex(function (c) { return c; });
    if (i0 < 0) return;
    var label = cells[i0].replace(/\s/g, ''), rest = cells.slice(i0 + 1).filter(String);
    if (/^월업무$/.test(label)) { mode = 'month'; return; }
    if (/^주간업무$/.test(label)) { mode = 'week'; return; }
    if (/^상시업무$/.test(label)) { mode = 'always'; return; }
    if (mode === 'month') {
      var w = label.match(/^(\d)주차?$/);
      if (w) out.month[w[1]] = rest;
    } else if (mode === 'week') {
      var d = label.match(/^([월화수목금토일])(요일)?$/);
      if (d) out.week[DOWS.indexOf(d[1])] = rest;
    } else if (mode === 'always' && rest.length) {
      out.always.push({ cat: cells[i0], text: rest.join(' · ') });
    }
  });
}
function routineFor_(R, s) {
  var I = weekInfo_(s), w = I.w > 4 ? 4 : I.w;
  return {
    week: I.wm + '월 ' + I.w + '주차' + (I.w > 4 ? ' (4주차 업무 적용)' : ''),
    month: (R.month[w] || []).map(function (t) { return { text: t, key: 'M|' + t }; }),
    day: (R.week[I.dow] || []).map(function (t) { return { text: t, key: 'D|' + t }; }),
    always: R.always.map(function (a) { return { text: a.text, cat: a.cat, key: 'A|' + a.text }; })
  };
}

/* ===================== 개인일정 ===================== */
function getPersonal(from, to) {
  return rows_(TAB_PERSONAL).filter(function (r) { return r[0] && r[1] >= from && r[1] <= to; })
    .map(function (r) { return { id: r[0], date: r[1], time: r[2], title: r[3], memo: r[4], level: r[5] || '보통', done: r[6] === 'Y' }; })
    .sort(function (a, b) { return (a.date + (a.time || '99')).localeCompare(b.date + (b.time || '99')); });
}
function savePersonal(it) {
  if (!it || !it.title || !/^\d{4}-\d{2}-\d{2}$/.test(it.date)) throw new Error('날짜와 제목을 입력해 주세요.');
  var sh = tab_(TAB_PERSONAL), lock = LockService.getUserLock(); lock.waitLock(10000);
  try {
    var vals = [it.date, it.time || '', it.title, it.memo || '', it.level || '보통', it.done ? 'Y' : ''];
    var r = it.id ? findRow_(sh, it.id) : 0;
    if (r) sh.getRange(r, 2, 1, 6).setNumberFormat('@').setValues([vals]);
    else {
      it.id = Utilities.getUuid().slice(0, 8);
      sh.appendRow([it.id].concat(vals).concat([fmt_(new Date(), 'yyyy-MM-dd HH:mm')]));
      sh.getRange(sh.getLastRow(), 2, 1, 2).setNumberFormat('@').setValues([[it.date, it.time || '']]);
    }
  } finally { lock.releaseLock(); }
  return it;
}
function deletePersonal(id) {
  var sh = tab_(TAB_PERSONAL), r = findRow_(sh, id);
  if (r) sh.deleteRow(r);
  return true;
}
function findRow_(sh, id) {
  var n = sh.getLastRow(); if (n < 2) return 0;
  var ids = sh.getRange(2, 1, n - 1, 1).getDisplayValues();
  for (var i = 0; i < ids.length; i++) if (ids[i][0] === String(id)) return i + 2;
  return 0;
}

// 일정 탭 · 주간: 한 주(월~금) 개인일정 + 요일 업무, 월 주차 업무는 주 단위로 한 번 (week.month)
function getWeek(s) {
  var mon = monOf_(s), R = getRoutine(), sun = addDays_(mon, 6);
  var P = getPersonal(mon, sun), done = doneMap_(mon, sun), wd = weekDone_(done), days = [], rt0 = routineFor_(R, mon);
  rt0.month.forEach(function (x) { x.done = !!wd[x.key]; });
  for (var i = 0; i < 5; i++) {
    var d = addDays_(mon, i), rt = routineFor_(R, d), dn = done[d] || {};
    rt.day.forEach(function (x) { x.done = !!dn[x.key]; });
    rt.month.forEach(function (x) { x.done = !!wd[x.key]; });
    days.push({ date: d, info: weekInfo_(d), week: rt.week, personal: P.filter(function (p) { return p.date === d; }),
                month: rt.month, day: rt.day });
  }
  return { mon: mon, info: weekInfo_(mon), week: { label: rt0.week, month: rt0.month }, days: days, always: R.always, sheetUrl: R.url };
}
// 일정 탭 · 월간: 그 달이 걸친 주(월요일 시작) 전부 — 주마다 월 주차 업무, 날짜마다 개인일정·요일 업무
function getMonth(s) {
  var p = s.split('-').map(Number), first = s.slice(0, 8) + '01';
  var last = Utilities.formatDate(new Date(Date.UTC(p[0], p[1], 0)), 'UTC', 'yyyy-MM-dd');
  var from = monOf_(first), to = addDays_(monOf_(last), 6), R = getRoutine();
  var P = getPersonal(from, to), done = doneMap_(from, to), weeks = [], days = {};
  for (var m = from; m <= to; m = addDays_(m, 7)) {
    var wdn = weekDone_(done, m), rt = routineFor_(R, m);
    weeks.push({ mon: m, info: weekInfo_(m), label: rt.week, month: rt.month.map(function (x) { x.done = !!wdn[x.key]; return x; }) });
    for (var i = 0; i < 7; i++) {
      var d = addDays_(m, i), dn = done[d] || {};
      days[d] = { personal: P.filter(function (q) { return q.date === d; }),
                  day: (R.week[weekInfo_(d).dow] || []).map(function (t) { return { text: t, key: 'D|' + t, done: !!dn['D|' + t] }; }) };
    }
  }
  return { first: first, weeks: weeks, days: days, always: R.always, sheetUrl: R.url };
}

/* ===================== 완료 체크 ===================== */
function doneMap_(from, to) {
  var m = {};
  rows_(TAB_DONE).forEach(function (r) { if (r[0] >= from && r[0] <= to) (m[r[0]] = m[r[0]] || {})[r[1]] = 1; });
  return m;
}
// 월 주차 업무(M|)는 주 단위 — 그 주(월~일) 어느 날에 체크했어도 완료
function weekDone_(done, mon) {
  var out = {};
  Object.keys(done).forEach(function (d) {
    if (mon && (d < mon || d > addDays_(mon, 6))) return;
    Object.keys(done[d]).forEach(function (k) { if (/^M\|/.test(k)) out[k] = 1; });
  });
  return out;
}
function setDone(date, key, on) {
  if (/^P\|/.test(key)) {   // 개인일정은 개인일정 탭의 '완료' 열
    var sh = tab_(TAB_PERSONAL), r = findRow_(sh, key.slice(2));
    if (r) sh.getRange(r, 7).setValue(on ? 'Y' : '');
    return on;
  }
  var t = tab_(TAB_DONE), n = t.getLastRow();
  var V = n < 2 ? [] : t.getRange(2, 1, n - 1, 2).getDisplayValues();
  // 월 주차 업무는 그 주 전체에서 지움 (다른 요일에 체크했던 것도 같이 해제)
  var a = date, b = date;
  if (/^M\|/.test(key)) { a = monOf_(date); b = addDays_(a, 6); }
  for (var i = V.length - 1; i >= 0; i--) if (V[i][0] >= a && V[i][0] <= b && V[i][1] === key) t.deleteRow(i + 2);
  if (on) {
    t.appendRow([date, key, fmt_(new Date(), 'yyyy-MM-dd HH:mm')]);
    t.getRange(t.getLastRow(), 1).setNumberFormat('@').setValue(date);
  }
  return on;
}

/* ===================== 브리핑 ===================== */
// 순서: 오늘 일정 → 중요 메일 → 우선순위 → 회의 준비 자료. 조회만 하고 아무것도 보내거나 바꾸지 않음
function makeBriefing(s) {
  s = s || today_();
  var t0 = Date.now(), S = getSettings(), B = { date: s, info: weekInfo_(s), errors: [], checks: [] };
  var R;
  try { R = getRoutine(); } catch (e) { R = { month: {}, week: {}, always: [] }; B.errors.push('업무일정표 조회 실패: ' + e.message); }
  B.routine = routineFor_(R, s);
  if (!S.showAlways) B.routine.always = [];
  B.personal = getPersonal(s, s);
  B.events = safe_(B, '캘린더', function () { return events_(s, S); }) || [];
  B.mails = safe_(B, 'Gmail', function () { return mails_(s, S); }) || [];
  B.prep = S.driveSearch ? (safe_(B, 'Drive', function () { return prep_(B.events); }) || []) : [];
  B.priorities = priorities_(B, s);
  B.checks = B.checks.concat(checks_(B, S));
  B.createdAt = fmt_(new Date(), 'yyyy-MM-dd HH:mm');
  B.seconds = Math.round((Date.now() - t0) / 1000);
  B.status = B.errors.length ? '일부 확인 필요' : (B.checks.length ? '일부 확인 필요' : '완료');
  B.summary = '일정 ' + (B.events.length + B.personal.length) + ' · 메일 ' + B.mails.length + ' · 우선순위 ' + B.priorities.length + ' · 자료 ' + countFiles_(B.prep);
  archive_(B);
  return B;
}
function safe_(B, name, f) {
  try { return f(); } catch (e) { B.errors.push(name + ' 조회 실패 — ' + e.message); B.checks.push(name + '를 조회하지 못했습니다. 내용이 없는 것이 아니라 확인이 필요합니다.'); return null; }
}
function countFiles_(prep) { return prep.reduce(function (n, p) { return n + p.files.length; }, 0); }

function events_(s, S) {
  var cal = S.calendarId && S.calendarId !== 'primary' ? CalendarApp.getCalendarById(S.calendarId) : CalendarApp.getDefaultCalendar();
  if (!cal) throw new Error('캘린더 ID를 찾을 수 없습니다: ' + S.calendarId);
  var st = day_(s), en = new Date(st.getTime() + 864e5);
  return cal.getEvents(st, en).filter(function (e) {
    try { return e.getMyStatus() !== CalendarApp.GuestStatus.NO; } catch (x) { return true; }
  }).map(function (e) {
    var desc = String(e.getDescription() || ''), loc = String(e.getLocation() || '');
    var link = ((desc + ' ' + loc).match(/https?:\/\/[^\s"<>]*(meet\.google|zoom\.|teams\.microsoft|webex)[^\s"<>]*/i) || [''])[0];
    return {
      id: e.getId(), title: e.getTitle() || '(제목 없음)', allDay: e.isAllDayEvent(),
      start: e.isAllDayEvent() ? '' : fmt_(e.getStartTime(), 'HH:mm'), end: e.isAllDayEvent() ? '' : fmt_(e.getEndTime(), 'HH:mm'),
      location: loc, link: link, guests: e.getGuestList().length, key: 'E|' + e.getId(),
      url: 'https://calendar.google.com/calendar/r/day/' + s.replace(/-/g, '/')
    };
  }).sort(function (a, b) { return (a.start || '00').localeCompare(b.start || '00'); });
}

// '선적, 부킹 ,ETD' → ['선적','부킹','ETD'] (쉼표·줄바꿈 구분, 중복 제거)
function keyList_(v) {
  var seen = {};
  return String(v || '').split(/[,\n]/).map(function (x) { return x.trim(); })
    .filter(function (x) { var k = x.toLowerCase(); if (!x || seen[k]) return false; seen[k] = 1; return true; });
}
// 대소문자·띄어쓰기 무시하고 포함 여부 (예: 'etd' = 'ETD', '부킹 번호' = '부킹번호')
function hits_(text, keys) {
  var t = String(text).toLowerCase().replace(/\s+/g, '');
  return keys.filter(function (k) { return t.indexOf(k.toLowerCase().replace(/\s+/g, '')) >= 0; });
}
function mails_(s, S) {
  var from = day_(addDays_(s, -S.mailDays)), to = new Date(day_(s).getTime() + 864e5);
  var base = 'in:inbox after:' + Math.floor(from / 1000) + ' before:' + Math.floor(to / 1000) + ' -category:promotions -category:social -category:forums';
  var keys = keyList_(S.mailKeys), froms = keyList_(S.mailFrom), excl = keyList_(S.mailExclude);
  var only = S.mailOnly && (keys.length || froms.length);
  var me = Session.getActiveUser().getEmail().toLowerCase();
  // 키워드 메일만 보기: Gmail 키워드 검색 + 일반 검색을 합쳐서 가져온 뒤 아래에서 직접 다시 확인 (Gmail 은 한글 단어 일부를 못 찾을 때가 있음)
  var threads = GmailApp.search(base, 0, only ? 60 : 40), seen = {};
  if (only) {
    var any = keys.map(function (k) { return '"' + k.replace(/"/g, '') + '"'; }).concat(froms.map(function (f) { return 'from:' + f.replace(/[\s"]/g, ''); }));
    threads = threads.concat(GmailApp.search(base + ' {' + any.join(' ') + '}', 0, 60));
  }
  var out = [];
  threads.forEach(function (th) {
    if (seen[th.getId()]) return; seen[th.getId()] = 1;
    var ms = th.getMessages(), m = null;
    for (var i = ms.length - 1; i >= 0; i--) { if (ms[i].getFrom().toLowerCase().indexOf(me) < 0 && ms[i].getDate() >= from) { m = ms[i]; break; } }
    if (!m) return;
    var sender = m.getFrom();
    var body = m.getPlainBody().replace(/\r/g, '').split(/\n-{2,}|\n>|\nOn .+wrote:|\n-----Original|\n보낸 사람:|\nFrom:/)[0];
    var text = th.getFirstMessageSubject() + ' ' + body.slice(0, 1500);
    if (hits_(text + ' ' + sender, excl).length) return;                        // 제외 키워드
    var kw = hits_(text, keys), fromHit = hits_(sender, froms);
    var pinned = kw.length > 0 || fromHit.length > 0;                            // 꼭 볼 메일 (자동 알림 주소여도 표시)
    if (only && !pinned) return;
    if (!pinned && SKIP_FROM.test(sender)) return;
    var toMe = (m.getTo() || '').toLowerCase().indexOf(me) >= 0;
    // 점수: 요청 문구 3 · 날짜가 적힌 마감 2 · 중요 표시 2 · 별표 2 · 안 읽음 1 · 받는 사람(To)에 나 1 → 3점 이상만 (꼭 볼 메일은 점수와 관계없이 표시)
    var req = REQ_WORDS.test(text), due = dueOf_(text, s);
    var score = (req ? 3 : 0) + (due ? 2 : 0) + (th.isImportant() ? 2 : 0) + (m.isStarred() ? 2 : 0) + (th.isUnread() ? 1 : 0) + (toMe ? 1 : 0);
    if (!pinned && score < 3) return;
    out.push({
      subject: th.getFirstMessageSubject() || '(제목 없음)', from: sender.replace(/<.*>/, '').replace(/"/g, '').trim(),
      time: fmt_(m.getDate(), 'M/d HH:mm'), snippet: body.replace(/\s+/g, ' ').trim().slice(0, 160),
      request: req, due: due, unread: th.isUnread(), score: score, pinned: pinned,
      keys: kw.concat(fromHit.map(function (f) { return '보낸 사람 ' + f; })),
      url: 'https://mail.google.com/mail/u/0/#all/' + th.getId(), key: 'G|' + th.getId()
    });
  });
  // 꼭 볼 메일이 먼저, 그다음 점수 순
  return out.sort(function (a, b) { return (b.pinned - a.pinned) || (b.score - a.score); }).slice(0, S.mailMax);
}
// 본문의 '10/30까지', '10월 30일 이내', '금일 중', '오늘까지', '내일까지', 'by EOD' 등 마감을 말하는 표현만 날짜로 (찾지 못하면 빈칸)
// '오늘 회의', '내일 출장', 'today' 처럼 마감이 아닌 말은 제외
function dueOf_(t, s) {
  var I = weekInfo_(s), m;
  if (/(금일|오늘)\s*(오전|오후)?\s*(중|까지|중으로|내로)|by\s+(today|EOD)|\bEOD\b|\bASAP\b/i.test(t)) return s;
  if (/(내일|익일)\s*(오전|오후)?\s*(중|까지|중으로|내로)|by\s+tomorrow/i.test(t)) return addDays_(s, 1);
  m = t.match(/(\d{1,2})\s*[\/.월]\s*(\d{1,2})\s*일?\s*(?:\([월화수목금토일]\))?\s*(?:오전|오후|\d{1,2}시)?\s*(?:까지|중으로|이내|내로|내에|마감)/);
  if (!m) m = t.match(/(?:by|due|마감|기한)\s*[:：]?\s*(\d{1,2})\s*[\/.월]\s*(\d{1,2})/i);
  if (!m) return '';
  var mo = +m[1], d = +m[2]; if (mo < 1 || mo > 12 || d < 1 || d > 31) return '';
  var y = I.y + (mo < I.m - 6 ? 1 : 0);
  return y + '-' + ('0' + mo).slice(-2) + '-' + ('0' + d).slice(-2);
}

function prep_(events) {
  return events.filter(function (e) { return !e.allDay; }).slice(0, 6).map(function (e) {
    var kws = e.title.replace(/[\[\]()（）<>【】"'·,\-_/|:]/g, ' ').split(/\s+/)
      .filter(function (w) { return w.length >= 2 && STOP_WORDS.indexOf(w.toLowerCase()) < 0; })
      .sort(function (a, b) { return b.length - a.length; }).slice(0, 2);
    var seen = {}, files = [];
    kws.forEach(function (kw) {
      if (files.length >= 3) return;
      var it = DriveApp.searchFiles('trashed = false and (title contains "' + kw.replace(/"/g, '') + '" or fullText contains "' + kw.replace(/"/g, '') + '")');
      while (it.hasNext() && files.length < 3) {
        var f = it.next(); if (seen[f.getId()]) continue; seen[f.getId()] = 1;
        files.push({ name: f.getName(), url: f.getUrl(), updated: fmt_(f.getLastUpdated(), 'M/d'), kw: kw });
      }
    });
    return { meeting: e.title, time: e.start, keywords: kws, files: files };
  });
}

// 우선순위(제안): 마감 임박 요청 → 시간 있는 회의(준비) → 중요 개인일정 → 정기 업무 → 나머지 요청
function priorities_(B, s) {
  var P = [];
  B.mails.filter(function (m) { return m.request && m.due && m.due <= addDays_(s, 1); }).forEach(function (m) {
    P.push({ text: '메일 회신·처리: ' + m.subject, why: (m.due === s ? '오늘' : m.due < s ? '기한 지남(' + m.due.slice(5) + ')' : '내일') + ' 마감 · ' + m.from, rank: m.due < s ? 0 : m.due === s ? 1 : 3, url: m.url, key: m.key });
  });
  B.events.filter(function (e) { return !e.allDay; }).forEach(function (e) {
    P.push({ text: e.start + ' ' + e.title + ' 준비', why: '회의 ' + e.start + '–' + e.end + (e.guests ? ' · 참석 ' + e.guests + '명' : ''), rank: 2, url: e.url, key: e.key });
  });
  B.personal.filter(function (p) { return !p.done; }).forEach(function (p) {
    P.push({ text: (p.time ? p.time + ' ' : '') + p.title, why: '개인일정 · 중요도 ' + p.level, rank: p.level === '높음' ? 1.5 : p.level === '보통' ? 4 : 6, key: 'P|' + p.id });
  });
  B.routine.month.forEach(function (r) { P.push({ text: r.text, why: B.routine.week + ' 정기 업무', rank: 3.5, key: r.key }); });
  B.routine.day.forEach(function (r) { P.push({ text: r.text, why: '매주 ' + DOWS[B.info.dow] + '요일 정기 업무', rank: 3.6, key: r.key }); });
  B.mails.filter(function (m) { return m.request && !(m.due && m.due <= addDays_(s, 1)); }).forEach(function (m) {
    P.push({ text: '메일 확인: ' + m.subject, why: (m.due ? m.due.slice(5).replace('-', '/') + ' 마감 · ' : '마감 미기재 · ') + m.from, rank: 5, url: m.url, key: m.key });
  });
  // 꼭 볼 키워드 메일: 요청이면 같은 단계 안에서 조금 앞으로, 요청이 아니어도 '확인'으로 목록에 올림
  P.forEach(function (p) { var m = B.mails.filter(function (x) { return x.key === p.key; })[0]; if (m && m.pinned) { p.rank -= 0.3; p.why += ' · #' + m.keys.join(' #'); } });
  B.mails.filter(function (m) { return m.pinned && !m.request; }).forEach(function (m) {
    P.push({ text: '메일 확인: ' + m.subject, why: '#' + m.keys.join(' #') + ' · ' + m.from + (m.due ? ' · ' + m.due.slice(5).replace('-', '/') + ' 마감' : ''), rank: 4.8, url: m.url, key: m.key });
  });
  return P.sort(function (a, b) { return a.rank - b.rank; }).map(function (p, i) { p.no = i + 1; return p; });
}

// 확인 필요: 조회 결과가 애매하거나 비어 있는 부분 (없다고 단정하지 않음)
function checks_(B, S) {
  var C = [];
  B.events.filter(function (e) { return !e.allDay && e.guests > 1 && !e.link && !e.location; }).forEach(function (e) {
    C.push(e.start + ' "' + e.title + '" — 장소·접속 링크가 일정에 없습니다. 확인 필요.');
  });
  B.mails.filter(function (m) { return m.request && !m.due; }).slice(0, 3).forEach(function (m) {
    C.push('"' + m.subject + '" — 요청이 있으나 마감일을 찾지 못했습니다. 회신 기한 확인 필요.');
  });
  if (S.driveSearch) B.prep.filter(function (p) { return !p.files.length; }).forEach(function (p) {
    C.push('"' + p.meeting + '" — Drive에서 관련 자료를 찾지 못했습니다(검색어: ' + (p.keywords.join(', ') || '없음') + '). 메일 첨부 확인 필요.');
  });
  return C;
}

/* ===================== 보관함 ===================== */
function archive_(B) {
  var sh = tab_(TAB_ARCHIVE), json = JSON.stringify(B);
  if (json.length > 49000) json = JSON.stringify(Object.assign({}, B, { mails: B.mails.map(function (m) { return Object.assign({}, m, { snippet: '' }); }) })).slice(0, 49000);
  sh.appendRow([B.date, B.createdAt, B.status, B.seconds, B.summary, json]);
  sh.getRange(sh.getLastRow(), 1, 1, 2).setNumberFormat('@').setValues([[B.date, B.createdAt]]);
}
function getArchive() {
  return rows_(TAB_ARCHIVE).map(function (r, i) { return { row: i + 2, date: r[0], createdAt: r[1], status: r[2], seconds: r[3], summary: r[4] }; })
    .reverse().slice(0, 100);
}
// 그 날짜의 가장 최근 브리핑 (없으면 null) — 완료 체크 상태를 덧붙여 돌려줌
function getBriefing(s, row) {
  var sh = tab_(TAB_ARCHIVE), V = rows_(TAB_ARCHIVE), B = null;
  if (row) { var r = V[row - 2]; if (r) B = JSON.parse(r[5]); }
  else for (var i = V.length - 1; i >= 0; i--) if (V[i][0] === s) { try { B = JSON.parse(V[i][5]); } catch (e) {} break; }
  if (!B) return null;
  var mon = monOf_(B.date), all = doneMap_(mon, addDays_(mon, 6)), dn = all[B.date] || {}, wd = weekDone_(all), P = {};
  getPersonal(B.date, B.date).forEach(function (p) { P[p.id] = p.done; });
  (B.priorities || []).forEach(function (p) { p.done = /^P\|/.test(p.key) ? !!P[p.key.slice(2)] : /^M\|/.test(p.key) ? !!wd[p.key] : !!dn[p.key]; });
  return B;
}
function deleteArchive(row) {
  var sh = tab_(TAB_ARCHIVE); if (row >= 2 && row <= sh.getLastRow()) sh.deleteRow(row);
  return true;
}

// 첫 화면에 필요한 값 한 번에
function boot() {
  var url = sheetUrl_();   // 처음 여는 사람이면 여기서 업무일정표가 만들어짐
  recordUse_();
  return { today: today_(), settings: getSettings(), email: Session.getActiveUser().getEmail(), sheetUrl: url,
           sheetCreated: SHEET_CREATED, morning: getMorning(), owner: isOwner_() };
}

// (선택) 평일 아침 07:30 자동 브리핑 — 편집기에서 한 번 실행
// 자동 브리핑은 사람마다 따로 켜고 끔 (트리거는 켠 사람 계정으로 실행되고, 그 사람 시트를 씀)
function getMorning() {
  return ScriptApp.getProjectTriggers().some(function (t) { return t.getHandlerFunction() === 'morningJob'; });
}
function setMorning(on) {
  sheetId_();   // 자동 실행 때 쓸 시트를 이 사람 계정에 기억
  ScriptApp.getProjectTriggers().forEach(function (t) { if (t.getHandlerFunction() === 'morningJob') ScriptApp.deleteTrigger(t); });
  if (on) ScriptApp.newTrigger('morningJob').timeBased().atHour(7).nearMinute(30).everyDays(1).inTimezone(TZ).create();
  return getMorning();
}
function installMorningTrigger() {
  setMorning(true);
  try { SpreadsheetApp.getActiveSpreadsheet().toast('평일 07:30에 브리핑이 자동으로 만들어져요.', 'Smart Coway', 6); } catch (e) {}
}
function morningJob() {
  var d = weekInfo_(today_()).dow;
  if (d >= 1 && d <= 5) makeBriefing(today_());
}
