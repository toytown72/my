/* ═════════ [2026-11-18] 데이터 점검 — 자료가 제때 들어오고 웹앱이 제대로 가져오고 있는지 매일 확인, 문제 있으면 메일 알림 ═════════
 *  기준: 마지막으로 들어온(또는 처리된) 날부터 오늘까지 "영업일"(주말·공휴일 제외) 수가 한도를 넘으면 알림.
 *  확인 대상(HEALTH_ITEMS): 메일 자료(유구 출하 실적·출하계획·포워더 트래킹·부킹·인천·RTP·삼국간), 웹앱 작업(동기화·저장본), PO 파일, 자동 실행(트리거).
 *  실행: 매일 09시(setupHealthCheckTrigger 한 번) — 주말·공휴일엔 메일 안 보냄. 바로 확인: runHealthCheck(true) 또는 debugHealthCheck()
 *  결과: 스크립트 속성 HEALTH_LAST(JSON) → 웹앱 머리글에 "데이터 점검 N건" 표시 */
function healthTo_() { try { return ADMIN_EMAILS[0]; } catch (e) { return Session.getEffectiveUser().getEmail(); } }
const HEALTH_KR_HOLIDAY_CAL = 'ko.south_korea#holiday@group.v.calendar.google.com';
// 달력을 못 읽을 때 쓰는 공휴일 (대체공휴일 포함, 매년 확인 필요)
const HEALTH_HOLIDAYS = ['2026-01-01', '2026-02-16', '2026-02-17', '2026-02-18', '2026-03-02', '2026-05-05', '2026-05-25', '2026-06-03', '2026-08-17',
  '2026-09-24', '2026-09-25', '2026-09-28', '2026-10-05', '2026-10-09', '2026-12-25',
  '2027-01-01', '2027-02-08', '2027-02-09', '2027-03-01', '2027-05-05', '2027-05-13', '2027-08-16', '2027-09-14', '2027-09-15', '2027-09-16', '2027-10-04', '2027-10-11', '2027-12-27'];

/** 점검 항목 — limit = 허용 영업일. 메일 자료는 [보낸 사람·제목]으로 가장 최근 메일 날짜를 본다 */
const HEALTH_ITEMS = [
  { key: 'yugu_ship', name: '유구 출하 실적 (컨테이너 작업 넘버)', limit: 2, mail: 'from:(kk1111v@coway.com OR include3@coway.com) subject:("컨테이너 작업 넘버를 공유해 드립니다") has:attachment', run: 'importContainerTrackEmailNow', label: '컨테이너추적_처리완료_명재완' },
  { key: 'yugu_plan', name: '유구 출하계획 (차주일정 공유)', limit: 5, mail: 'from:(include3@coway.com) subject:("수출용 차주일정 공유") has:attachment', run: 'importFromEmailNow', label: '컨테이너배포_처리완료' },   // 앞부분만 같으면 처리됨으로 봄 (…_조성원님)
  { key: 'trk_hansol', name: '한솔 수출 트래킹', limit: 2, mail: 'from:(hansol.com OR 0226000061g@coway.com) subject:(Export Tracking) has:attachment', run: 'importTrackingReportsNow' },
  { key: 'trk_glovis', name: '현대글로비스 트래킹', limit: 2, mail: 'from:(young0@glovis.net OR haesolkim@glovis.net) subject:("Tracking report") has:attachment', run: 'importTrackingReportsNow' },
  { key: 'trk_lx', name: 'LX판토스 트래킹', limit: 3, mail: 'from:(minae.kim@lxpantos.com OR lxpantos.com) subject:("코웨이 Tracking Report") has:attachment', run: 'importTrackingReportsNow' },
  { key: 'trk_kci', name: 'KCI(말련) 트래킹', limit: 3, mail: 'from:(jiaying.lee@kc-intl.com) subject:(트랙킹) has:attachment', run: 'importTrackingReportsNow' },
  { key: 'booking', name: '부킹 메일 → [부킹스케줄]', limit: 3, sheet: { name: '부킹스케줄', col: '최신 메일' } },
  { key: 'incheon', name: '인천 출고계획 (주간)', limit: 6, mail: 'subject:(인천공장 수출용 제품 출고계획) has:attachment' },
  { key: 'rtp', name: 'RTP 생산계획 (Joyce)', limit: 12, mail: 'from:(joyce_0325@coway-china.com) subject:(RTP Production) has:attachment' },
  { key: 'po', name: 'PO 파일 (SAP)', limit: 5, file: 'PO' },
  { key: 'my_sync', name: '말련 Open PO 시트 동기화', limit: 1, prop: 'RUN_syncMalaysiaOpenPoSheet' },
  { key: 'snapshot', name: '웹앱 화면 저장본', limit: 1, prop: 'RUN_refreshWebSnapshots' },
  { key: 'trk_run', name: '트래킹·메일 가져오기 실행', limit: 1, prop: 'RUN_importTrackingReportsNow' }
];
/** 자동 실행이 꼭 있어야 하는 함수 */
const HEALTH_TRIGGERS = ['importTrackingReportsNow', 'importFromEmailNow', 'importContainerTrackEmailNow', 'refreshWebSnapshots', 'syncMalaysiaOpenPoSheet'];

/** 다른 함수가 끝날 때 부른다: 마지막 실행 시각 기록 */
function healthMark_(fn) {
  try { PropertiesService.getScriptProperties().setProperty('RUN_' + fn, Utilities.formatDate(new Date(), 'Asia/Seoul', 'yyyy-MM-dd HH:mm')); } catch (e) {}
}
var HEALTH_HOL_MEMO_ = null;
function healthHolidays_() {
  if (HEALTH_HOL_MEMO_) return HEALTH_HOL_MEMO_;
  const set = {};
  HEALTH_HOLIDAYS.forEach(d => { set[d] = 1; });
  try {
    const cal = CalendarApp.getCalendarById(HEALTH_KR_HOLIDAY_CAL);
    if (cal) {
      const now = new Date(), from = new Date(now.getTime() - 60 * 86400000);
      cal.getEvents(from, now).forEach(ev => { if (ev.isAllDayEvent()) set[Utilities.formatDate(ev.getAllDayStartDate(), 'Asia/Seoul', 'yyyy-MM-dd')] = 1; });
    }
  } catch (e) {}
  return (HEALTH_HOL_MEMO_ = set);
}
function healthIsBizDay_(d) {
  const w = Number(Utilities.formatDate(d, 'Asia/Seoul', 'u'));   // 1=월 … 7=일
  return w <= 5 && !healthHolidays_()[Utilities.formatDate(d, 'Asia/Seoul', 'yyyy-MM-dd')];
}
/** last(yyyy-MM-dd…) 다음 날부터 오늘까지의 영업일 수 */
function healthBizDaysSince_(last) {
  const m = String(last || '').match(/(\d{4})-(\d{2})-(\d{2})/);
  if (!m) return 999;
  let d = new Date(+m[1], +m[2] - 1, +m[3]);
  const today = new Date(); today.setHours(0, 0, 0, 0);
  let n = 0;
  for (let i = 0; i < 120 && d < today; i++) { d = new Date(d.getTime() + 86400000); if (healthIsBizDay_(d)) n++; }
  return n;
}
function healthLatestMail_(q) {
  const th = GmailApp.search(q + ' newer_than:60d', 0, 5);
  let best = null, bt = null;
  th.forEach(t => { const d = t.getLastMessageDate(); if (!best || d > best) { best = d; bt = t; } });
  healthLatestMail_.thread = bt;
  return best ? Utilities.formatDate(best, 'Asia/Seoul', 'yyyy-MM-dd HH:mm') : '';
}
/** 점검 실행 → { at, items:[{name,last,biz,limit,ok,note}], alerts:[…] } */
function runHealthCheck(sendMail) {
  const props = PropertiesService.getScriptProperties();
  const items = [];
  HEALTH_ITEMS.forEach(it => {
    let last = '', note = '';
    try {
      if (it.mail) {
        last = healthLatestMail_(it.mail);
        if (!last) note = '최근 60일 메일 없음';
        // 메일은 왔는데 웹앱 가져오기가 멈춘 경우
        if (it.label && last && healthLatestMail_.thread && healthBizDaysSince_(last) >= 1 && !healthLatestMail_.thread.getLabels().some(l => l.getName().indexOf(it.label) === 0))   // [2026-11-18] 라벨 이름 뒤에 "_조성원님" 등이 붙어도 처리됨
          note = '최신 메일(' + last + ')이 아직 웹앱에 처리되지 않음 — 보낸 사람·제목이 바뀌었는지 확인';
        else if (it.run && last) { const run = props.getProperty('RUN_' + it.run) || ''; if (run && run < last && healthBizDaysSince_(last) >= 1) note = '메일은 ' + last + ' 에 왔는데 가져오기 마지막 실행 ' + run; }
      } else if (it.sheet) {
        const sh = SpreadsheetApp.openById(SPREADSHEET_ID).getSheetByName(it.sheet.name);
        if (sh && sh.getLastRow() > 1) {
          const head = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0].map(String);
          const c = head.indexOf(it.sheet.col);
          if (c !== -1) last = sh.getRange(2, c + 1, sh.getLastRow() - 1, 1).getValues().map(r => r[0] instanceof Date ? Utilities.formatDate(r[0], 'Asia/Seoul', 'yyyy-MM-dd') : String(r[0])).sort().pop() || '';
        } else note = '탭 없음';
      } else if (it.file === 'PO') {
        last = Utilities.formatDate(DriveApp.getFileById(PO_SPREADSHEET_ID).getLastUpdated(), 'Asia/Seoul', 'yyyy-MM-dd HH:mm');
      } else if (it.prop) {
        last = props.getProperty(it.prop) || '';
        if (!last) note = '실행 기록 없음 (새 버전 배포 후 첫 실행 전일 수 있음)';
      }
    } catch (e) { note = '확인 오류: ' + e.message; }
    const biz = healthBizDaysSince_(last);
    const ok = !!last && biz <= it.limit && !/가져오기 마지막 실행|오류/.test(note);
    items.push({ key: it.key, name: it.name, last: last || '-', biz: last ? biz : '-', limit: it.limit, ok: ok, note: note });
  });
  // 자동 실행(트리거) 확인
  const have = {}; ScriptApp.getProjectTriggers().forEach(t => { have[t.getHandlerFunction()] = 1; });
  HEALTH_TRIGGERS.forEach(fn => { if (!have[fn]) items.push({ key: 'trg_' + fn, name: '자동 실행 없음: ' + fn, last: '-', biz: '-', limit: '-', ok: false, note: '해당 setup… 함수를 한 번 실행해야 함' }); });
  const alerts = items.filter(x => !x.ok);
  const res = { at: Utilities.formatDate(new Date(), 'Asia/Seoul', 'yyyy-MM-dd HH:mm'), items: items, alerts: alerts.map(a => a.name + (a.last !== '-' ? ' · 마지막 ' + a.last + ' (' + a.biz + '영업일, 한도 ' + a.limit + ')' : '') + (a.note ? ' · ' + a.note : '')) };
  props.setProperty('HEALTH_LAST', JSON.stringify(res));
  // 메일: 영업일에만, 같은 내용은 하루 한 번
  if (sendMail && alerts.length && healthIsBizDay_(new Date())) {
    const sig = Utilities.formatDate(new Date(), 'Asia/Seoul', 'yyyy-MM-dd') + '|' + res.alerts.join('|');
    if (props.getProperty('HEALTH_SENT_SIG') !== sig) {
      const rowsHtml = items.map(x => '<tr style="background:' + (x.ok ? '#fff' : '#FFF1F0') + '"><td style="padding:4px 8px">' + (x.ok ? '✅' : '⚠️') + '</td><td style="padding:4px 8px">' + x.name +
        '</td><td style="padding:4px 8px">' + x.last + '</td><td style="padding:4px 8px;text-align:center">' + x.biz + ' / ' + x.limit + '</td><td style="padding:4px 8px;color:#C00">' + (x.note || '') + '</td></tr>').join('');
      GmailApp.sendEmail(healthTo_(), '[수출현황 웹앱] 데이터 점검 알림 ' + alerts.length + '건 (' + res.at + ')', res.alerts.join('\n'), {
        htmlBody: '<p>아래 자료가 기준보다 오래 업데이트되지 않았거나 자동 실행이 빠졌습니다. (영업일 = 주말·공휴일 제외)</p>' +
          '<table style="border-collapse:collapse;font-size:13px" border="1"><tr style="background:#F2F4F7"><th></th><th>자료</th><th>마지막</th><th>영업일 / 한도</th><th>비고</th></tr>' + rowsHtml + '</table>',
        name: '수출현황 웹앱'
      });
      props.setProperty('HEALTH_SENT_SIG', sig);
    }
  }
  return res;
}
/** 트리거용 (매일 09시) */
function runHealthCheckDaily() { runHealthCheck(true); }
/** 처음 한 번 실행: 매일 09시 점검 */
function setupHealthCheckTrigger() {
  ScriptApp.getProjectTriggers().forEach(t => { if (t.getHandlerFunction() === 'runHealthCheckDaily') ScriptApp.deleteTrigger(t); });
  ScriptApp.newTrigger('runHealthCheckDaily').timeBased().everyDays(1).atHour(9).create();
  Logger.log('데이터 점검: 매일 09시 (주말·공휴일엔 메일 안 보냄) → ' + healthTo_());
}
/** 확인용: 메일은 보내지 않고 결과만 로그로 */
function debugHealthCheck() {
  const r = runHealthCheck(false);
  r.items.forEach(x => Logger.log((x.ok ? 'OK   ' : '경고 ') + x.name + ' · 마지막 ' + x.last + ' · ' + x.biz + '/' + x.limit + '영업일' + (x.note ? ' · ' + x.note : '')));
}
/** 웹앱용: 마지막 점검 결과 */
function getHealthLast_() {
  try { return JSON.parse(PropertiesService.getScriptProperties().getProperty('HEALTH_LAST') || 'null'); } catch (e) { return null; }
}
