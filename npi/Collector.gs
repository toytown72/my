/**
 * 신제품 분산 수집기 — 담당자(조현주·최성춘·김인수) 각자 계정에 설치하는 작은 스크립트.
 *   자기 Gmail 함을 신제품 조건으로 긁어, 판정은 하지 않고 '원문'만 공유 수집함 시트에 쌓는다.
 *   메인 앱(이한상 신제품 관제판)이 그 시트를 자기 메일함과 합쳐 판정한다.
 *
 *   설치(1회):
 *     1) 이 파일을 새 Apps Script 프로젝트에 붙여넣는다.
 *     2) 아래 COLLECT_SHEET_ID 에 이한상이 준 수집함 스프레드시트 ID 를 넣는다.
 *     3) collectInstall 을 ▶ 실행 → Gmail 읽기·시트 쓰기 권한을 승인한다(최초 1회).
 *        → 이후 1시간마다 자동으로 수집된다. 더 손댈 것 없음.
 *     · 김인수(업무 이동)처럼 과거 메일만 한 번 모으려면: COLLECT_FROM 을 더 과거로 바꾸고
 *       collectOnce 를 1회 실행(트리거 설치 불필요).
 */

var COLLECT_SHEET_ID = '1gnCh4GFWrTBCendj-5IE3q06v4knzblrDNaOK4iJE_g';   // 이한상이 npiSetupCollect 로 만들어 공유한 ID
var COLLECT_TAB = '수집함';
var COLLECT_FROM = '2026/08/15';     // 처음 수집 시작일(과거 백필). 김인수는 미국 과거분 위해 더 과거로.
var COLLECT_HEAD = ['메일ID', '날짜', '보낸사람', '수신', '참조', '제목', '본문요약', '첨부이름', '수집자', '수집시각'];
// 검색 조건 — 라벨이 없어도 걸리도록 제목·상태변경 안내 위주. 자기 라벨이 있으면 한 줄 더 넣어도 됨.
var COLLECT_QUERIES = [
  'subject:"프로젝트 상태 변경 안내" after:{after}',
  'subject:(킥오프 OR kick-off OR 양산점검회의 OR 양산인정회의 OR 파생개발의뢰서 OR 개발의뢰서 OR 착수서 OR 신제품 OR 출시) after:{after}'
  // , 'label:2.6-신제품 after:{after}'   // 자기 메일에 이 라벨을 쓰면 주석 해제
];

/* ── 1시간 트리거 설치(상시 담당자용) ── */
function collectInstall() {
  ScriptApp.getProjectTriggers().forEach(function (t) { if (t.getHandlerFunction() === 'collectRun') ScriptApp.deleteTrigger(t); });
  ScriptApp.newTrigger('collectRun').timeBased().everyHours(1).create();
  var r = collectRun();
  Logger.log('설치 완료 — 1시간마다 자동 수집. 첫 실행: %s', r);
  return r;
}
/* ── 과거분 1회만 수집(김인수용) — 트리거 없이 ── */
function collectOnce() { var r = collectRun(); Logger.log('1회 수집: %s', r); return r; }

/* ── 실제 수집: 자기 메일 → 수집함 append (중복은 메일ID로 거름) ── */
function collectRun() {
  if (/여기에/.test(COLLECT_SHEET_ID)) return 'COLLECT_SHEET_ID 를 먼저 넣어주세요.';
  var lock = LockService.getScriptLock();
  try { lock.waitLock(20000); } catch (e) {}
  try {
    var ss = SpreadsheetApp.openById(COLLECT_SHEET_ID);
    var sh = ss.getSheetByName(COLLECT_TAB);
    if (!sh) { sh = ss.getSheets()[0]; sh.setName(COLLECT_TAB); }
    if (sh.getLastRow() < 1) sh.getRange(1, 1, 1, COLLECT_HEAD.length).setValues([COLLECT_HEAD]);

    var seen = {}, last = sh.getLastRow();
    if (last >= 2) sh.getRange(2, 1, last - 1, 1).getValues().forEach(function (r) { if (r[0]) seen[String(r[0])] = 1; });

    var props = PropertiesService.getUserProperties();
    var lastScan = props.getProperty('COLLECT_LAST');
    var fromDate = new Date((lastScan || COLLECT_FROM).replace(/\//g, '-').replace(' ', 'T') + (lastScan ? '' : 'T00:00:00+09:00'));
    fromDate = new Date(fromDate.getTime() - 86400000);              // 하루 겹쳐 안전하게
    var after = Utilities.formatDate(fromDate, 'Asia/Seoul', 'yyyy/MM/dd');
    var me = (Session.getActiveUser().getEmail() || '').trim();
    var now = Utilities.formatDate(new Date(), 'Asia/Seoul', 'yyyy-MM-dd HH:mm');

    var add = [], have = {};
    COLLECT_QUERIES.forEach(function (q) {
      var query = q.replace('{after}', after);
      for (var start = 0; start < 2000; start += 100) {
        var ths = GmailApp.search(query, start, 100);
        ths.forEach(function (th) {
          th.getMessages().forEach(function (m) {
            var id = m.getId();
            if (have[id] || seen[id] || m.getDate() < fromDate) return;
            have[id] = 1;
            add.push([
              id,
              Utilities.formatDate(m.getDate(), 'Asia/Seoul', 'yyyy-MM-dd HH:mm'),
              m.getFrom(), m.getTo(), m.getCc(),
              String(m.getSubject() || '').trim(),
              collectCleanBody_(m.getPlainBody()),
              m.getAttachments({ includeInlineImages: false }).map(function (a) { return a.getName(); }).join('|'),
              me, now
            ]);
          });
        });
        if (ths.length < 100) break;
      }
    });

    if (add.length) sh.getRange(sh.getLastRow() + 1, 1, add.length, COLLECT_HEAD.length).setNumberFormat('@').setValues(add);
    props.setProperty('COLLECT_LAST', now);
    return '수집 ' + add.length + '건 추가 (수집자 ' + me + ')';
  } finally {
    try { lock.releaseLock(); } catch (e) {}
  }
}

/* 회신 인용부 자르고 6000자로 — 메인 앱 npiCleanBody_ 과 동일 규칙 */
function collectCleanBody_(b) {
  var t = String(b || '').replace(/\r/g, '');
  var cut = t.search(/\n.{0,80}(님이 작성:|wrote:)\s*\n|\n-{3,}\s*Original Message|\nFrom:\s.+\nSent:/i);
  if (cut > 200) t = t.slice(0, cut);
  t = t.split('\n').filter(function (l) { return !/^>/.test(l.trim()); }).join('\n');
  var conf = t.search(/Coway Confidential|이 메일은 지정된 수취인/);
  if (conf > 200) t = t.slice(0, conf);
  return t.slice(0, 6000);
}
