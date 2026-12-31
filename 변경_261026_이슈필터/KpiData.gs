/* ===================== 포워더 KPI =====================
 * 데이터: "26년 수출 포워더사 KPI 점검결과" 시트의 'YY.MM' 이름 탭 (26.06, 26.08 …)
 * 매월: 기존 탭을 복제해 "26.10" 처럼 이름을 바꾸고 값만 바꾸면 웹앱에 자동 반영
 * 열: A 연 | B 월 | C 포워더명 | D 구분 | E KPI | F KPI 지표명 | G 산출 로직
 *     | H 전체 | I 실적 | J 예외 | K 준수율 | L 목표 | M 비중 | N 점수 | O 비고
 * 계산
 *   포워더 제출 준수율·포워더 제출 점수 = 시트 K열·N열 그대로
 *   점검 준수율 = MIN(1, (실적+예외)/전체)   ※ 전체가 숫자가 아니면(KPI_6 등) K열 값 사용
 *   점검 점수   = 점검 준수율 × 비중 × 100
 *   예외 미인정 준수율 = 실적/전체
 *   상태 = 목표 미달이거나, 비고에 "요청·확인·정정·필요·오류·오기" 가 있으면 "확인"
 *          단, 비고에 "완료" 가 있으면 비고는 처리된 것으로 보고 무시 (예: "정정 완료")
 */
const KPI_ID = '19040gYwU17774Op_1TSJmZlBlgrQb7uZsuZVg9sBz18';

var KPI_CFG = {
  tab: /^(\d{2})\.(\d{1,2})$/,
  check: /요청|확인|정정|필요|오류|오기/,
  done: /완료/,                                          // 비고에 이 글자가 있으면 처리 끝난 것으로 봄
  group: { 'KCI': '삼국발', 'LX판토스': '삼국발' },   // 그 외 = 환경가전
  names: {
    KPI_1: '적시 선복 확보 준수율', KPI_2: '해상운송 L/T 준수율', KPI_3: '컨테이너 관리 기준 준수율',
    KPI_4: '정산 청구 정확도', KPI_5: 'Daily Tracking Report 제출 준수율', KPI_6: 'Monthly KPI Report 제출 준수율'
  }
};

function kpiNum_(v){
  if (v === '' || v == null) return null;
  if (typeof v === 'number') return v;
  var s = String(v).replace(/,/g, '').trim();
  if (/%$/.test(s)) { var p = Number(s.slice(0, -1)); return isNaN(p) ? null : p / 100; }
  var n = Number(s); return isNaN(n) ? null : n;
}
function kpiText_(v){
  if (v instanceof Date) return Utilities.formatDate(v, 'Asia/Seoul', 'M월 d일');
  return String(v == null ? '' : v).trim();
}

function getKpiData(){
  var ss;
  try { ss = SpreadsheetApp.openById(KPI_ID); }
  catch (e) { throw new Error('포워더 KPI 점검결과 파일을 열 수 없습니다 (권한/ID 확인): ' + e.message); }
  var rows = [];
  ss.getSheets().forEach(function (sh) {
    var m = sh.getName().trim().match(KPI_CFG.tab); if (!m) return;
    var tabMonth = '20' + m[1] + '-' + ('0' + m[2]).slice(-2), V = sh.getDataRange().getValues();
    for (var i = 1; i < V.length; i++) {
      var r = V[i], fwd = kpiText_(r[2]);
      var kpi = kpiText_(r[4]).replace(/\s/g, '').replace(/^KPI?_?(\d)$/i, 'KPI_$1');
      if (!fwd || !/^KPI_\d$/.test(kpi)) continue;
      var year = kpiNum_(r[0]), mon = kpiNum_(r[1]);
      var month = year && mon ? year + '-' + ('0' + mon).slice(-2) : tabMonth;
      var total = kpiNum_(r[7]), comply = kpiNum_(r[8]), exc = kpiNum_(r[9]) || 0;
      var repRate = kpiNum_(r[10]), target = kpiNum_(r[11]) !== null ? kpiNum_(r[11]) : 0.9;
      var weight = Math.round((kpiNum_(r[12]) || 0) * 100);   // 30% → 30
      var repScore = kpiNum_(r[13]), note = kpiText_(r[14]);
      var rate, pure, excShare, non;
      if (total !== null && total > 0 && comply !== null) {
        rate = Math.min(1, (comply + exc) / total); pure = comply / total; excShare = exc / total;
        non = Math.max(0, total - comply - exc);
      } else {                                                   // KPI_6 (제출일) 등
        rate = repRate !== null ? repRate : 0; pure = rate; excShare = 0; non = rate >= 1 ? 0 : 1;
      }
      var meets = rate >= target;
      rows.push({
        month: month, forwarder: fwd, group: KPI_CFG.group[fwd] || '환경가전', kpi: kpi,
        kpi_name: kpiText_(r[5]).replace(/\d\)$/, '') || KPI_CFG.names[kpi],
        total: total !== null ? total : 1, comply: comply !== null ? comply : (rate >= 1 ? 1 : 0),
        exception: exc, noncomply: non, reported_rate: repRate, reported_score: repScore,
        target: target, weight: weight, coway_rate: rate, pure_rate: pure, exception_share: excShare,
        coway_score: Math.round(rate * weight * 100) / 100, meets_target: meets,
        status: ((KPI_CFG.check.test(note) && !KPI_CFG.done.test(note)) || !meets) ? '확인' : '정상', note: note, tab: sh.getName()
      });
    }
  });
  var months = {}; rows.forEach(function (r) { months[r.month] = 1; });
  return { rows: rows, months: Object.keys(months).sort(), sheetUrl: ss.getUrl(), rules: readKpiRules_(ss), issues: readIssues_(ss),
           updated: Utilities.formatDate(new Date(), 'Asia/Seoul', 'yyyy-MM-dd HH:mm') };
}

/* ===================== 포워더 이슈사항 (Gmail 자동 정리) =====================
 * 점검결과 시트 '이슈사항' 탭을 매일 다시 작성 (installIssueTrigger 를 한 번 실행하면 매일 07시 자동)
 *  - 포워더사 도메인과 주고받은 메일 중 '이슈성' 메일만: 정기·알림 메일(트래킹, 부킹 업데이트, 시황, KPI 제출·회의 안내 등) 제외,
 *    제목에 요청·문의·확인·지연·데미지·클레임·보관비 같은 단어가 있는 메일만
 *  - 같은 포워더의 같은 제목(RE/FW/UPDATE 접두어 제거)은 1줄로 합침 (월 = 처음 시작한 월)
 *  - 상태(자동): 마지막 메일에 완료·해결·종결·처리·반영·확정 등이 있으면 '해결',
 *                마지막 메일이 코웨이 발신이고 14일 넘게 회신이 없으면 '해결', 그 외 '진행'
 *  - 상태(수기)·비고(수기)에 직접 입력한 값은 다시 작성해도 유지되고, 상태(수기)가 자동 판정보다 우선
 *  - Tracking report, 캘린더 초대장 같은 정기·자동 메일은 제외 */
var ISSUE_CFG = {
  sheet: '이슈사항',
  since: '2026/06/01',
  forwarders: [
    { name: '한솔로지스틱스', domain: 'hansol.com' }, { name: '현대글로비스', domain: 'glovis.net' },
    { name: 'KCI', domain: 'kc-intl.com' }, { name: 'LX판토스', domain: 'lxpantos.com' }
  ],
  // 제외: 자동·정기·알림 메일
  skip: /tracking|트래킹|트랙킹|^(초대장|수락함|거절함|미정|업데이트된 초대장|취소된 일정)\s*:|자동\s*회신|부재|out of office|시황|뉴스레터|newsletter|market\s*(intelligence|report)|business\s*report|^(re-?send\s*\/\/\s*)?(update_|반영완료)|\bBK\.|선적\s*일정|ARR\s*:|사전알림|^CFM|KPI\s*(제출|실적|자료)|운영회의\s*일정|정기\s*회의\s*agenda|해상운임\s*조정|요율표|내륙운송료\s*파일|재고실사|산출\s*기준\s*통일/i,
  // 포함: 제목에 이슈성 단어가 있는 메일만
  issue: /요청|문의|확인|검토|지연|미선적|경위|damage|데미지|보험|클레임|claim|오정산|정정|롤오버|roll|보관비|보관료|D&D|demurrage|detention|협의|이슈|문제|누락|오류|긴급|urgent|pending|불가|취소|waive|변경|제안/i,
  done: /완료|해결|종결|처리\s*(되었|하였|했|완료)|반영\s*(되었|하였|했|완료)|마무리|확정/,
  staleDays: 14,
  cats: [
    ['KPI·회의', /KPI|회의|미팅|agenda|운영회의|MBR/i],
    ['운임·정산', /운임|요율|정산|인보이스|invoice|청구|할증|surcharge|보관료|보관비|부대비용|물류비|단가|D&D|demurrage|detention|비용/i],
    ['계약·입찰', /계약|부속합의서|입찰|비딩|RFP|NDA|선정/i],
    ['선적·운영', /선적|부킹|booking|선복|롤오버|roll|지연|delay|ETA|ETD|컨테이너|shipment|cargo|통관|창고/i]
  ],
  head: ['월', '포워더', '구분', '이슈 (메일 제목)', '최근 내용', '최초일', '최근일', '최근 발신', '메일 수',
         '상태(자동)', '상태(수기)', '상태', '비고(수기)', '메일', '이슈키', '스레드ID']
};
function issueSheet_(ss){ return ss.getSheetByName(ISSUE_CFG.sheet) || ss.insertSheet(ISSUE_CFG.sheet, 0); }
function issueText_(body){
  var t = String(body || '').split(/\r?\n/), out = [];
  for (var i = 0; i < t.length; i++) {
    var l = t[i].trim();
    if (/님이 작성:|wrote:|^-{2,}\s*(Original|Forwarded|전달된)|^(From|보낸\s*사람|보낸사람)\s*:/i.test(l)) break;   // 이전 메일 인용부터 제외
    if (!l || /^>/.test(l) || /^(안녕하|수신\s*:|발신\s*:|참조\s*:|감사합니다|감사드립니다)/.test(l)) continue;
    out.push(l);
  }
  return out.join(' ').replace(/\s+/g, ' ').slice(0, 160);
}
function updateForwarderIssues(){
  var ss = SpreadsheetApp.openById(KPI_ID), sh = issueSheet_(ss), tz = 'Asia/Seoul', now = new Date();
  var me = (Session.getActiveUser().getEmail() || '').toLowerCase();
  // 기존 수기 입력(상태·비고) 보존: 스레드ID 기준
  var keep = {}, V = sh.getDataRange().getValues(), H = (V[2] || []).map(String), cK = H.indexOf('이슈키'), cId = H.indexOf('스레드ID'), cS = H.indexOf('상태(수기)'), cN = H.indexOf('비고(수기)');
  for (var i = 3; i < V.length; i++) {
    var kv = { s: cS >= 0 ? V[i][cS] : '', n: cN >= 0 ? V[i][cN] : '' };
    if (!kv.s && !kv.n) continue;
    if (cK >= 0 && V[i][cK]) keep[V[i][cK]] = kv;
    if (cId >= 0 && V[i][cId]) keep[V[i][cId]] = kv;
  }
  var q = 'after:' + ISSUE_CFG.since + ' (' + ISSUE_CFG.forwarders.map(function (f) {
    return 'from:' + f.domain + ' OR to:' + f.domain + ' OR cc:' + f.domain; }).join(' OR ') + ')';
  var threads = [], start = 0, page;
  do { page = GmailApp.search(q, start, 100); threads = threads.concat(page); start += 100; } while (page.length === 100 && start < 500);
  // 같은 포워더 + 같은 제목(접두어 제거)은 1개 이슈로 합침
  function normSubj(x){
    return String(x || '').replace(/^\s*((re|fw|fwd|답장|전달)\s*:|update_[\d\/]+\s*:?|반영완료\s*\/\/|re-?send\s*\/\/|\(회신\)|\[?회신\]?\s*:)\s*/ig, '')
      .replace(/^\s*((re|fw|fwd)\s*:\s*)+/ig, '').replace(/\s+/g, ' ').trim();
  }
  var groups = {}, gOrder = [];
  threads.forEach(function (th) {
    var subj = normSubj(th.getFirstMessageSubject());
    if (!subj || ISSUE_CFG.skip.test(subj) || !ISSUE_CFG.issue.test(subj)) return;
    var msgs = th.getMessages(), people = msgs.map(function (m) { return [m.getFrom(), m.getTo(), m.getCc()].join(' ').toLowerCase(); }).join(' ');
    var fw = ISSUE_CFG.forwarders.filter(function (f) { return people.indexOf('@' + f.domain) >= 0; })[0];
    if (!fw) return;
    var key = fw.name + '|' + subj.toLowerCase(), g = groups[key];
    if (!g) { g = groups[key] = { fw: fw, subj: subj, key: key, first: null, last: null, lastMsg: null, count: 0, open: false, id: '' }; gOrder.push(key); }
    var first = msgs[0], last = msgs[msgs.length - 1];
    if (!g.first || first.getDate() < g.first) g.first = first.getDate();
    if (!g.last || last.getDate() > g.last) { g.last = last.getDate(); g.lastMsg = last; g.id = th.getId(); }
    g.count += msgs.length;
  });
  var rows = [];
  gOrder.forEach(function (key) {
    var g = groups[key], fw = g.fw, last = g.lastMsg, lastFrom = String(last.getFrom()).toLowerCase();
    var text = issueText_(last.getPlainBody()), days = (now - g.last) / 864e5;
    var fromCoway = /@coway\.com/.test(lastFrom) || (me && lastFrom.indexOf(me) >= 0);
    var auto = ISSUE_CFG.done.test(text) || (fromCoway && days >= ISSUE_CFG.staleDays) ? '해결' : '진행';
    var cat = (ISSUE_CFG.cats.filter(function (c) { return c[1].test(g.subj + ' ' + text); })[0] || ['기타'])[0];
    var k = keep[key] || keep[g.id] || {}, manual = String(k.s || '').trim();
    rows.push([Utilities.formatDate(g.first, tz, 'yyyy-MM'), fw.name, cat, g.subj, text,
               Utilities.formatDate(g.first, tz, 'yyyy-MM-dd'), Utilities.formatDate(g.last, tz, 'yyyy-MM-dd'),
               fromCoway ? '코웨이' : fw.name, g.count, auto, manual, manual || auto, k.n || '',
               '=HYPERLINK("https://mail.google.com/mail/u/0/#all/' + g.id + '","열기")', key, g.id]);
  });
  var order = ISSUE_CFG.forwarders.map(function (f) { return f.name; });
  rows.sort(function (a, b) { return a[0] < b[0] ? 1 : a[0] > b[0] ? -1 : order.indexOf(a[1]) - order.indexOf(b[1]) || (a[6] < b[6] ? 1 : -1); });
  // 시트 다시 작성
  sh.clear(); sh.clearConditionalFormatRules();
  var W = ISSUE_CFG.head.length, prog = rows.filter(function (r) { return r[11] === '진행'; }).length;
  sh.getRange(1, 1).setValue('■ 포워더사 이슈사항 (Gmail 자동 정리)').setFontWeight('bold').setFontSize(12);
  sh.getRange(2, 1).setValue('업데이트 ' + Utilities.formatDate(now, tz, 'yyyy-MM-dd HH:mm') + ' · 이슈 ' + rows.length + '건 (진행 ' + prog + ' / 해결 ' + (rows.length - prog) + ') · 검색 메일 스레드 ' + threads.length + '개 중 정기·알림 메일 제외' +
    ' · 상태(수기)에 해결/진행을 입력하면 자동 판정보다 우선하며, 상태(수기)·비고(수기)는 다음 업데이트 때도 유지됩니다.').setFontColor('#7C8A9A');
  sh.getRange(3, 1, 1, W).setValues([ISSUE_CFG.head]).setBackground('#0B4DA2').setFontColor('#FFFFFF').setFontWeight('bold').setHorizontalAlignment('center');
  if (rows.length) {
    sh.getRange(4, 1, rows.length, 1).setNumberFormat('@');
    sh.getRange(4, 6, rows.length, 2).setNumberFormat('@');
    sh.getRange(4, 1, rows.length, W).setValues(rows).setVerticalAlignment('top');
    sh.getRange(4, 5, rows.length, 1).setWrap(true);
    var rng = sh.getRange(4, 12, rows.length, 1);
    sh.setConditionalFormatRules([
      SpreadsheetApp.newConditionalFormatRule().whenTextEqualTo('진행').setBackground('#FFF4CC').setFontColor('#8A6500').setBold(true).setRanges([rng]).build(),
      SpreadsheetApp.newConditionalFormatRule().whenTextEqualTo('해결').setBackground('#EAF7EF').setFontColor('#1B7A3D').setBold(true).setRanges([rng]).build()]);
    sh.getRange(4, 11, rows.length, 1).setBackground('#FFFDF5');   // 수기 입력 칸 표시
    sh.getRange(4, 13, rows.length, 1).setBackground('#FFFDF5');
  }
  sh.setFrozenRows(3); sh.setColumnWidth(4, 320); sh.setColumnWidth(5, 420); sh.hideColumns(15, 2);
  return { rows: rows.length, progress: prog };
}
// 최초 1회 실행: 매일 07시에 updateForwarderIssues 자동 실행 (중복 트리거는 정리)
function installIssueTrigger(){
  ScriptApp.getProjectTriggers().forEach(function (t) { if (t.getHandlerFunction() === 'updateForwarderIssues') ScriptApp.deleteTrigger(t); });
  ScriptApp.newTrigger('updateForwarderIssues').timeBased().everyDays(1).atHour(7).inTimezone('Asia/Seoul').create();
  return updateForwarderIssues();
}
// 웹앱용: '이슈사항' 탭 읽기
function readIssues_(ss){
  var sh = ss.getSheetByName(ISSUE_CFG.sheet); if (!sh) return { rows: [], updated: '' };
  var V = sh.getDataRange().getValues(), H = (V[2] || []).map(String);
  if (H.indexOf('스레드ID') < 0) return { rows: [], updated: '' };
  function c(n){ return H.indexOf(n); }
  var rows = [];
  for (var i = 3; i < V.length; i++) {
    var r = V[i]; if (!r[c('이슈 (메일 제목)')]) continue;
    rows.push({ month: kpiText_(r[c('월')]), fwd: kpiText_(r[c('포워더')]), cat: kpiText_(r[c('구분')]), title: kpiText_(r[c('이슈 (메일 제목)')]),
                text: kpiText_(r[c('최근 내용')]), first: kpiText_(r[c('최초일')]), last: kpiText_(r[c('최근일')]), lastBy: kpiText_(r[c('최근 발신')]),
                count: r[c('메일 수')], status: kpiText_(r[c('상태')]), note: kpiText_(r[c('비고(수기)')]), id: kpiText_(r[c('스레드ID')]) });
  }
  return { rows: rows, updated: kpiText_(V[1] && V[1][0]).replace(/^업데이트\s*/, '').split(' · ')[0] };
}

/* '기준' 탭 (선택): 포워더와 맞춰야 할 기준을 직접 관리
 * 머리글: 항목 | 내용 | 포워더 | 상태 | 등록월   (상태가 완료/해결/종료면 웹앱에서 숨김, 등록월 예: 26.08)
 * 탭이 없으면 null → 웹앱은 기본 기준 문구를 표시 */
function readKpiRules_(ss){
  var sh = null;
  ss.getSheets().forEach(function (s) { if (!sh && /^기준$/.test(s.getName().replace(/\s/g, ''))) sh = s; });
  if (!sh) return null;
  var V = sh.getDataRange().getValues(), h = -1, H;
  for (var i = 0; i < Math.min(V.length, 10); i++) {
    H = V[i].map(function (x) { return String(x).replace(/\s/g, ''); });
    if (H.indexOf('항목') >= 0 && H.indexOf('내용') >= 0) { h = i; break; }
  }
  if (h < 0) return [];
  var c = { title: H.indexOf('항목'), text: H.indexOf('내용'), fwd: H.indexOf('포워더'), status: H.indexOf('상태'), from: H.indexOf('등록월') };
  var g = function (r, j) { return j < 0 ? '' : r[j]; }, out = [];
  for (var k = h + 1; k < V.length; k++) {
    var r = V[k], title = kpiText_(g(r, c.title)), text = kpiText_(g(r, c.text));
    if (!title && !text) continue;
    var fr = g(r, c.from), from = '';
    if (fr instanceof Date) from = Utilities.formatDate(fr, 'Asia/Seoul', 'yyyy-MM');
    else { var m = String(fr).match(/(\d{2,4})\D+(\d{1,2})/); if (m) from = (m[1].length === 2 ? '20' + m[1] : m[1]) + '-' + ('0' + m[2]).slice(-2); }
    out.push({ title: title, text: text, fwd: kpiText_(g(r, c.fwd)), status: kpiText_(g(r, c.status)), from: from });
  }
  return out;
}

// Apps Script 편집기에서 실행 → [실행 로그]에서 월별 행 수 확인
function checkKpi(){
  var d = getKpiData(), cnt = {};
  d.rows.forEach(function (r) { cnt[r.month] = (cnt[r.month] || 0) + 1; });
  Logger.log('읽은 월: ' + JSON.stringify(cnt));
}
