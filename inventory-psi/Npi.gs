/**
 * [신제품] 탭 — 태국·인니·베트남·몽골·대만 신제품 개발 단계 관리 (재고·PSI 웹앱에 합침)
 *   Npi.gs       : 설정 · 데이터 시트 읽기/쓰기 · 화면에서 부르는 함수 (getNpiData · saveNpiProject · resolveNpiEvent · refreshNpiNow)
 *   NpiMail.gs   : 메일 읽기 → 프로젝트 찾기 → 단계·날짜 판정 → [이벤트]
 *   NpiSheet.gs  : 팀 점검 시트("수출향 신제품 출시 점검") 가져오기 · 첫 프로젝트 목록
 *   NpiApp.html  : 화면 (단계 보드 · 상세 · 확인 대기함 · 출시 순서)
 *
 * 처음 한 번: 편집기에서 setupNpi 실행 → 데이터 시트 생성 · 첫 프로젝트 22건 · 팀 시트 가져오기 · 메일 읽기 · 트리거(07·13·18시)
 */

const NPI_CFG = {
  // 관리 대상 법인 (코드 → 이름 · 메일/시트에서 찾는 말). 말련·미국 등을 넣으려면 여기에 한 줄 추가
  countries: {
    TH: { name: '태국',   re: /태국|thai/i },
    ID: { name: '인니',   re: /인니|인도네시아|indonesia/i },
    VN: { name: '베트남', re: /베트남|vietnam|越南/i },
    MN: { name: '몽골',   re: /몽골|mongol/i },
    TW: { name: '대만',   re: /대만|taiwan/i },
    MY: { name: '말련',   re: /말련|말레이|malaysia/i },
    IN: { name: '인도',   re: /인도(?!네시아)|인디아|india/i },   // '인도네시아'(인니)와 안 겹치게
    // 미국은 FOB·자재마스터처럼 3법인(방판·시판·네코아). 채널 표기 없는 '미국'은 셋 다 걸려
    //   등록 프로젝트는 자동 매칭, 미등록은 확인 대기함에서 법인 지정. 네코아는 단독으로도 인식.
    USB: { name: '미국 방판', re: /미국|USA|북미|방판/i },
    USC: { name: '미국 시판', re: /미국|USA|북미|시판/i },
    USN: { name: '네코아',    re: /미국|USA|북미|네코아|NECOA/i }
  },
  teamSheetId: '1w1oWU1cRwDSjwui8x8UBKduEN3rTuajZscxMXDdWAUs',   // 수출향(법인/시판 거래선) 신제품 출시 점검 (이지은님)
  mailQueries: [                                                // {after} 자리에 마지막 읽은 날짜가 들어감
    'label:2.6-신제품 after:{after}',
    'subject:"프로젝트 상태 변경 안내" after:{after}',
    'subject:(킥오프 OR kick-off OR 양산점검회의 OR 양산인정회의 OR 파생개발의뢰서 OR 착수서) after:{after}'
  ],
  firstScanFrom: '2026/08/15',   // 처음 읽을 때 시작일 (글로벌SCM팀 이동일)
  staleDays: 30,
  triggerHours: [7, 13, 18],
  // 분산 수집 — 담당자(조현주·최성춘 등)가 자기 메일함을 긁어 공유 '수집함' 시트에 원문을 쌓으면
  //   메인 앱이 자기 메일함과 합쳐 판정. 남의 메일 본문은 직접 못 열어서 원문을 시트로 받아옴.
  //   아래 ID는 이한상이 수집함 스프레드시트를 만들어 담당자에게 '편집' 공유한 뒤 그 ID를 넣는다(비우면 미사용).
  collectSheetId: '1gnCh4GFWrTBCendj-5IE3q06v4knzblrDNaOK4iJE_g',
  collectTab: '수집함'
};
// 분산 수집함 열 (수집기 Collector.gs 와 동일해야 함)
const COLLECT_COLS = ['msgId|메일ID', 'date|날짜', 'from|보낸사람', 'to|수신', 'cc|참조', 'subject|제목', 'body|본문요약', 'atts|첨부이름', 'by|수집자', 'at|수집시각'];

const NPI_STAGES = ['발의', '킥오프', '착수', '개발·인증', 'LPP·사전점검', '양산인정', '초도생산', '선적', '출시'];
const NPI_CHECKS = [['ck_plan', '초도 판매계획'], ['ck_supply', '초도 공급계획'], ['ck_fob', 'FOB 확정'], ['ck_sys', 'SYS 판매계획 입력'],
                    ['ck_ltm', '장납기 발주 (M-2)'], ['ck_mpa', '양산인정회의 (M-1)'], ['ck_first', '초도생산']];

// 시트 머리글 (key|머리글). 화면·코드는 key 로 다룸
const PROJ_COLS = [
  'id|ID', 'country|법인', 'group|제품군', 'name|프로젝트명', 'code|모델코드', 'mat|자재코드', 'pjt|과제번호', 'grade|등급',
  'stage|단계(0~8)', 'stageAt|단계 변경일', 'status|상태', 'launch|출시목표', 'launchFirst|출시목표(최초)', 'launchHist|출시목표 변경이력',
  'mpa|양산인정일', 'firstProd|초도생산', 'qty|초도수량', 'fob|FOB(USD)', 'factory|생산처', 'spec|스펙', 'pm|상품기획 담당',
  'cft|CFT 그룹메일', 'alias|찾는 말(쉼표)', 'ck_plan|초도 판매계획', 'ck_supply|초도 공급계획', 'ck_fob|FOB 확정', 'ck_sys|SYS 판매계획',
  'ck_ltm|장납기 발주', 'ck_mpa|양산인정회의', 'ck_first|초도생산 완료', 'next|다음 할 일', 'memo|메모', 'locked|수기고정(항목)', 'lastNews|마지막 소식', 'updatedAt|수정일'
];
const EVT_COLS = [
  'id|이벤트ID', 'msgId|메일ID', 'threadId|스레드ID', 'date|날짜', 'from|보낸사람', 'subject|제목', 'projectId|프로젝트ID',
  'field|항목', 'oldVal|이전값', 'newVal|새값', 'evidence|근거', 'src|출처', 'state|상태', 'doneAt|처리일'
];
// 항목(field) — stage · launch · firstProd · mpa 는 값 변경, mail · fob 는 기록용, assign 은 프로젝트 지정 필요

/* ───────── 데이터 시트 ───────── */
// 실제 데이터 시트 고정 ID — "법인 신제품 관제판_데이터"(프로젝트·이벤트). 이걸로만 열어요.
var NPI_SS_ID_FIXED = '1EpttSiePRU_XLNyPLKoIU5mRc254vOM4_cm5-_CEEtU';
function npiSs_() {
  // 예전엔 openById 일시 실패 시 빈 시트를 새로 만들어 연결이 끊겼어요. 이제는 고정 ID로만 열고,
  // 저장된 속성이 다르면 자동으로 되돌려요(빈 시트 자동 생성 금지).
  const props = PropertiesService.getScriptProperties();
  if (props.getProperty('NPI_SS_ID') !== NPI_SS_ID_FIXED) props.setProperty('NPI_SS_ID', NPI_SS_ID_FIXED);
  try { return SpreadsheetApp.openById(NPI_SS_ID_FIXED); }
  catch (e) { throw new Error('신제품 데이터 시트를 열 수 없어요 (' + NPI_SS_ID_FIXED + '): ' + (e && e.message || e)); }
}
function npiSheet_(name, cols) {
  const ss = npiSs_();
  let sh = ss.getSheetByName(name);
  if (!sh) {
    sh = ss.insertSheet(name);
    sh.getRange(1, 1, 1, cols.length).setValues([cols.map(c => c.split('|')[1])]).setFontWeight('bold').setBackground('#DDEFEA');
    sh.setFrozenRows(1);
    const blank = ss.getSheetByName('Sheet1') || ss.getSheetByName('시트1');
    if (blank && ss.getSheets().length > 1 && blank.getLastRow() === 0) ss.deleteSheet(blank);
  }
  return sh;
}
function npiRead_(name, cols) {
  const sh = npiSheet_(name, cols), n = sh.getLastRow();
  if (n < 2) return [];
  const keys = cols.map(c => c.split('|')[0]);
  return sh.getRange(2, 1, n - 1, cols.length).getValues().map(r => {
    const o = {};
    keys.forEach((k, i) => { const v = r[i]; o[k] = v instanceof Date ? npiYmd_(v) : (v === null ? '' : v); });
    return o;
  }).filter(o => String(o.id).trim());
}
function npiWrite_(name, cols, rows) {
  const sh = npiSheet_(name, cols), keys = cols.map(c => c.split('|')[0]);
  const n = sh.getLastRow();
  if (n > 1) sh.getRange(2, 1, n - 1, cols.length).clearContent();
  if (rows.length) sh.getRange(2, 1, rows.length, cols.length).setNumberFormat('@')
    .setValues(rows.map(o => keys.map(k => o[k] === undefined || o[k] === null ? '' : String(o[k]))));
}
const npiProjects_ = () => npiRead_('프로젝트', PROJ_COLS);
const npiEvents_ = () => npiRead_('이벤트', EVT_COLS);
const npiSaveProjects_ = rows => npiWrite_('프로젝트', PROJ_COLS, rows);
const npiSaveEvents_ = rows => npiWrite_('이벤트', EVT_COLS, rows.slice().sort((a, b) => String(b.date).localeCompare(String(a.date))));

function npiYmd_(d) { return Utilities.formatDate(d instanceof Date ? d : new Date(d), 'Asia/Seoul', 'yyyy-MM-dd'); }
function npiNow_() { return Utilities.formatDate(new Date(), 'Asia/Seoul', 'yyyy-MM-dd HH:mm'); }
function npiNewId_(prefix) { return prefix + Utilities.formatDate(new Date(), 'Asia/Seoul', 'yyMMdd') + '-' + Utilities.getUuid().slice(0, 8); }
function npiLocked_(p, field) { return String(p.locked || '').split(/[,\s]+/).indexOf(field) !== -1; }

/** 프로젝트 값 하나 바꾸기 (출시목표는 이력도 남김) */
function npiApply_(p, field, val, when) {
  if (field === 'stage') {
    const s = Number(val);
    if (!(s > Number(p.stage || 0)) && String(p.stage) !== '') return false;   // 단계는 올라가기만
    p.stage = s; p.stageAt = when || npiYmd_(new Date());
  } else if (field === 'launch') {
    if (String(p.launch) === String(val)) return false;
    if (!p.launchFirst) p.launchFirst = p.launch || val;
    p.launchHist = (p.launchHist ? p.launchHist + ' → ' : (p.launch ? p.launch + ' → ' : '')) + val;
    p.launch = val;
  } else {
    if (String(p[field]) === String(val)) return false;
    p[field] = val;
  }
  p.updatedAt = npiNow_();
  return true;
}

/* ───────── 화면에서 부르는 함수 ───────── */
function getNpiData() {
  const props = PropertiesService.getScriptProperties();
  return JSON.stringify({
    projects: npiProjects_(),
    events: npiEvents_(),
    stages: NPI_STAGES, checks: NPI_CHECKS,
    countries: Object.keys(NPI_CFG.countries).reduce((o, k) => (o[k] = NPI_CFG.countries[k].name, o), {}),
    staleDays: NPI_CFG.staleDays,
    lastScan: props.getProperty('NPI_LAST_SCAN') || '',
    lastScanMsg: props.getProperty('NPI_LAST_SCAN_MSG') || '',
    ssUrl: npiSs_().getUrl(),
    today: npiYmd_(new Date())
  });
}

/** 상세 화면에서 저장 — 손으로 바꾼 칸은 수기고정에 자동 추가 (메일이 덮어쓰지 않게) */
function saveNpiProject(json) {
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const inp = JSON.parse(json), rows = npiProjects_();
    let p = rows.find(r => r.id === inp.id);
    if (!p) { p = { id: npiNewId_('P'), stage: 0, status: '진행' }; rows.push(p); }
    const auto = ['stage', 'launch', 'firstProd', 'mpa'];
    const locked = String(('locked' in inp ? inp.locked : p.locked) || '').split(/[,\s]+/).filter(Boolean);
    PROJ_COLS.map(c => c.split('|')[0]).forEach(k => {
      if (k === 'id' || k === 'locked' || k === 'lastNews' || k === 'updatedAt' || !(k in inp)) return;
      const was = p[k] === undefined || p[k] === null ? '' : String(p[k]), now = inp[k] === undefined || inp[k] === null ? '' : String(inp[k]);
      if (was === now) return;
      if (k === 'launch') npiApply_(p, 'launch', now);
      else if (k === 'stage') { p.stage = Number(now); p.stageAt = npiYmd_(new Date()); }
      else p[k] = now;
      if (auto.indexOf(k) !== -1 && locked.indexOf(k) === -1) locked.push(k);
    });
    p.locked = locked.join(',');
    p.updatedAt = npiNow_();
    npiSaveProjects_(rows);
    return p.id;
  } finally { lock.releaseLock(); }
}

/** 확인 대기함: action = apply | ignore | assign(projectId) | create(새 프로젝트) */
function resolveNpiEvent(eventId, action, projectId) {
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const evs = npiEvents_(), projs = npiProjects_();
    const e = evs.find(x => x.id === eventId);
    if (!e) throw new Error('이벤트를 찾지 못했습니다: ' + eventId);
    if (action === 'ignore') { e.state = '무시'; }
    else if (action === 'apply') {
      const p = projs.find(x => x.id === e.projectId);
      if (!p) throw new Error('프로젝트가 지정되지 않았습니다.');
      npiApply_(p, e.field, e.newVal, String(e.date).slice(0, 10));
      e.state = '반영';
    } else if (action === 'assign' || action === 'create') {
      let p = projs.find(x => x.id === projectId);
      if (action === 'create') {
        const c = Object.keys(NPI_CFG.countries).find(k => NPI_CFG.countries[k].re.test(e.subject)) || '';
        p = { id: npiNewId_('P'), country: c, name: String(e.newVal || e.subject).slice(0, 40), stage: 0, status: '진행', alias: '', updatedAt: npiNow_() };
        projs.push(p);
      }
      if (!p) throw new Error('프로젝트를 고르세요.');
      e.projectId = p.id; e.field = 'mail'; e.state = '반영';
      // 같은 메일을 이 프로젝트 기준으로 다시 판정 (단계·날짜 제안)
      const more = npiJudgeForProject_(e, p);
      more.forEach(x => evs.push(x));
      if (!p.lastNews || String(e.date) > p.lastNews) p.lastNews = String(e.date).slice(0, 10);
      // 같은 과제(과제번호 P##### 또는 같은 모델코드)의 나머지 대기도 함께 반영 + 과제 정보 보강(이후 자동 매칭)
      const RE_CODE = /\b[A-Z]{2,5}-\d{3,4}[A-Z]{0,2}\b/g;
      const codesOf = t => String(t || '').toUpperCase().match(RE_CODE) || [];
      const pjtNo = (String(e.subject || '').match(/\bP\d{4,6}\b/) || [])[0];
      const keyCodes = codesOf(e.subject);
      if (pjtNo && !String(p.pjt || '').trim()) { p.pjt = pjtNo; p.updatedAt = npiNow_(); }
      keyCodes.forEach(c => {                       // 모델코드를 찾는말에 보강 → 다음부터 자동 매칭
        if (npiNorm_(String(p.code || '') + ',' + String(p.alias || '')).indexOf(npiNorm_(c)) === -1) {
          p.alias = (p.alias ? p.alias + ',' : '') + c; p.updatedAt = npiNow_();
        }
      });
      evs.forEach(s => {
        if (s === e || s.field !== 'assign' || s.state !== '대기') return;
        const sameP = pjtNo && (String(s.subject || '').match(/\bP\d{4,6}\b/) || [])[0] === pjtNo;
        const sameCode = keyCodes.length && codesOf(s.subject).some(c => keyCodes.indexOf(c) !== -1);
        if (sameP || sameCode) { s.projectId = p.id; s.field = 'mail'; s.state = '반영'; s.doneAt = npiNow_(); }
      });
    }
    e.doneAt = npiNow_();
    npiSaveEvents_(evs); npiSaveProjects_(projs);
    return true;
  } finally { lock.releaseLock(); }
}

function refreshNpiNow() {
  const r1 = importTeamSheet();
  const r2 = scanNpiMails();
  return r1 + ' / ' + r2;
}

/* ───────── 처음 한 번 ───────── */
function setupNpi() {
  npiSheet_('프로젝트', PROJ_COLS); npiSheet_('이벤트', EVT_COLS);
  if (!npiProjects_().length) { npiSaveProjects_(npiSeedProjects_()); Logger.log('첫 프로젝트 ' + npiSeedProjects_().length + '건 입력'); }
  Logger.log(importTeamSheet());
  Logger.log(scanNpiMails());
  setupNpiTriggers();
  Logger.log('데이터 시트: ' + npiSs_().getUrl());
}
function setupNpiTriggers() {
  ScriptApp.getProjectTriggers().filter(t => t.getHandlerFunction() === 'npiScheduled').forEach(t => ScriptApp.deleteTrigger(t));
  NPI_CFG.triggerHours.forEach(h => ScriptApp.newTrigger('npiScheduled').timeBased().atHour(h).everyDays(1).inTimezone('Asia/Seoul').create());
  Logger.log('트리거: 매일 ' + NPI_CFG.triggerHours.join('·') + '시');
}
function npiScheduled() { refreshNpiNow(); }

/* ── 편집기에서 1회: 확인 대기(프로젝트 지정)에 쌓인 미국·말련 신제품을 과제로 자동 등록 ──
 *   같은 과제번호(P#####)·제품명은 하나로 묶어 과제 1건 생성, 나머지 대기건은 그 과제로 반영.
 *   국내향은 제외. 미국은 채널 표기가 없으면 방판(USB) 기본 → 상세에서 시판/네코아로 조정.
 *   다시 돌려도 이미 반영된 건은 건너뜀(중복 생성 없음). 대상 법인은 WANT 정규식에 추가. */
function npiCreatePendingOverseas() {
  const lock = LockService.getScriptLock(); lock.waitLock(30000);
  try {
    const WANT = /미국|USA|말련|말레이|malaysia/i;     // 등록할 법인(원하면 여기에 추가)
    const DOMESTIC = /국내향|내수|국내\s*출시/;         // 제외할 국내향
    const evs = npiEvents_(), projs = npiProjects_();
    const groups = {};
    evs.forEach(e => {
      if (e.field !== 'assign' || e.state !== '대기') return;
      const subj = String(e.subject || '');
      // 제품개발시스템 상태변경(sys) 메일만 과제로 — 회의·알림·요청·사람이름 등 비제품 메일은 제외
      const sys = subj.match(/\[(.+?)\]\s*프로젝트\s*상태\s*변경\s*안내\s*-\s*(P\d{4,6})/);
      if (!sys || !WANT.test(subj) || DOMESTIC.test(subj)) return;
      const country = (npiCountriesIn_(subj)[0]) || '';           // 미국향 → USB(방판) 기본
      const pjt = sys[2];
      const prod = String(sys[1]).replace(/.*?향\s*/, '').trim() || sys[1];   // "미국향 엘리트P" → "엘리트P"
      const key = country + '|' + pjt;
      (groups[key] = groups[key] || { country: country, name: prod, pjt: pjt, evs: [] }).evs.push(e);
    });
    let made = 0, linked = 0;
    Object.keys(groups).forEach(k => {
      const g = groups[k];
      let p = projs.find(x => (g.pjt && x.pjt === g.pjt) || (x.country === g.country && npiNorm_(x.name) === npiNorm_(g.name)));
      if (!p) {
        p = { id: npiNewId_('P'), country: g.country, name: String(g.name).slice(0, 40), pjt: g.pjt,
              stage: 0, status: '진행', alias: g.name, memo: '확인대기 자동등록(채널 확인)', updatedAt: npiNow_() };
        projs.push(p); made++;
      } else if (g.pjt && !p.pjt) { p.pjt = g.pjt; }
      // 대표(최신) 1건만 원문 재판정해 단계·날짜 반영 — 나머지는 반영 처리(속도)
      g.evs.slice().sort((a, b) => String(b.date).localeCompare(String(a.date))).forEach((e, i) => {
        if (i === 0) { try { npiJudgeForProject_(e, p).forEach(x => evs.push(x)); } catch (err) { /* 원문 못 열면 단계 0 유지 */ } }
        e.projectId = p.id; e.field = 'mail'; e.state = '반영'; e.doneAt = npiNow_();
        linked++;
      });
      if (!p.lastNews) p.lastNews = npiYmd_(new Date());
    });
    npiSaveEvents_(evs); npiSaveProjects_(projs);
    const msg = '해외 신제품 자동등록 — 과제 ' + made + '건 생성 · 대기 ' + linked + '건 반영';
    Logger.log(msg); return msg;
  } finally { lock.releaseLock(); }
}

/* ── 편집기에서 1회: 확인 대기(프로젝트 지정) 중 국내향·대상 아님(관리 법인이 제목에 전혀 없음) 건을 무시 처리 ──
 *   미국·태국·베트남 등 관리 법인이 제목에 잡히는 건은 그대로 둠. */
function npiCleanupPendingNoise() {
  const lock = LockService.getScriptLock(); lock.waitLock(30000);
  try {
    const evs = npiEvents_();
    let n = 0;
    evs.forEach(e => {
      if (e.field !== 'assign' || e.state !== '대기') return;
      const subj = String(e.subject || '');
      if (/국내향|내수/.test(subj) || !npiCountriesIn_(subj).length) { e.state = '무시'; e.doneAt = npiNow_(); n++; }
    });
    npiSaveEvents_(evs);
    const msg = '확인대기 노이즈 정리 — ' + n + '건 무시 처리';
    Logger.log(msg); return msg;
  } finally { lock.releaseLock(); }
}

/* ── 편집기에서 1회: 자동등록(확인대기)으로 잘못 생긴 쓰레기 과제 정리 ──
 *   memo 가 '확인대기 자동등록'인데 과제번호(P#####)가 비어 있으면 = 제품개발시스템 메일이 아니라
 *   회의·알림·요청·사람이름에서 잘못 만들어진 것 → 과제 삭제 + 해당 이벤트 무시 처리.
 *   팀 점검 시트에서 온 실제 제품(모델코드 있음·memo 없음)과 sys 과제(과제번호 있음)는 그대로 둠. */
function npiRemoveAutoJunk() {
  const lock = LockService.getScriptLock(); lock.waitLock(30000);
  try {
    const projs = npiProjects_(), evs = npiEvents_();
    const kill = {};
    const keep = projs.filter(p => {
      const auto = String(p.memo || '').indexOf('확인대기 자동등록') !== -1;
      const noPjt = !String(p.pjt || '').trim();
      if (auto && noPjt) { kill[p.id] = 1; return false; }
      return true;
    });
    let ne = 0;
    evs.forEach(e => { if (kill[e.projectId]) { e.state = '무시'; e.projectId = ''; e.doneAt = npiNow_(); ne++; } });
    npiSaveProjects_(keep); npiSaveEvents_(evs);
    const msg = '자동등록 쓰레기 정리 — 과제 ' + Object.keys(kill).length + '건 삭제 · 이벤트 ' + ne + '건 무시';
    Logger.log(msg); return msg;
  } finally { lock.releaseLock(); }
}

/* ── 편집기에서 1회: 확인 대기함 종합 재정리 ──
 *   (1) 채널 보정 : 미국 계열(USB/USC/USN) 중 시판 제품군(뉴마이티·Airmega·Magnum) → 미국 시판(USC)
 *   (2) 대기 정리 : 제품개발시스템(sys) 메일을 과제번호(P#####)로 묶어
 *                   - 같은 과제·같은 제품의 기존 과제가 있으면 거기에 연결(중복 제거) + 찾는말·과제번호 보강
 *                   - 없으면 새 과제 1건 생성, 단계는 제목의 (A → B) 전이에서 바로 반영
 *   (3) 국내향·대상 아님(관리 법인 없음) 대기는 무시 처리
 *   ※ 회의·요청 등 비(非)제품 메일은 건드리지 않고 대기로 남겨 수기 판단.
 *   ※ '북미향'도 미국으로 인식하도록 NPI_CFG 에 북미 추가됨 → 이 함수 전에 Npi.gs 전체 교체·저장 필요. */
function npiReconcile() {
  const lock = LockService.getScriptLock(); lock.waitLock(120000);
  try {
    const DOMESTIC = /국내향|내수|국내\s*출시/;
    const SIPAN = /뉴마이티|airmega|에어메가|magnum/i;        // 미국 시판 제품군
    const SYS = /\[(.+?)\]\s*프로젝트\s*상태\s*변경\s*안내\s*-\s*(P\d{4,6})(?:\s*\(([^→]*)→\s*([^)]*)\))?/;
    const sameCtry = (a, b) => a === b || (/^US/.test(a) && /^US/.test(b));
    const projs = npiProjects_(), evs = npiEvents_();

    // (1) 미국 채널 보정
    let rechan = 0;
    projs.forEach(p => {
      if (/^US/.test(String(p.country)) && SIPAN.test(String(p.name)) && p.country !== 'USC') {
        p.country = 'USC'; p.updatedAt = npiNow_(); rechan++;
      }
    });

    // (2)(3) 확인 대기 정리
    const groups = {};
    let ignored = 0;
    evs.forEach(e => {
      if (e.field !== 'assign' || e.state !== '대기') return;
      const subj = String(e.subject || '');
      const cty = npiCountriesIn_(subj);
      if (DOMESTIC.test(subj) || !cty.length) { e.state = '무시'; e.doneAt = npiNow_(); ignored++; return; }
      const m = subj.match(SYS);
      if (!m) return;                                        // 비제품 메일은 대기 유지
      const pjt = m[2];
      const prod = String(m[1]).replace(/.*?향\s*/, '').trim() || m[1];
      const to = (m[4] || '').trim();
      const g = groups[pjt] = groups[pjt] || { country: cty[0], name: prod, pjt: pjt, evs: [], toDate: '', to: '' };
      g.evs.push(e);
      if (to && String(e.date) >= g.toDate) { g.toDate = String(e.date); g.to = to; }
    });

    let made = 0, linked = 0;
    Object.keys(groups).forEach(k => {
      const g = groups[k];
      let p = projs.find(x =>
        (String(x.pjt || '').trim() && String(x.pjt) === g.pjt) ||
        (sameCtry(String(x.country), g.country) && npiNorm_(x.name) === npiNorm_(g.name)));
      if (!p) {
        p = { id: npiNewId_('P'), country: g.country, name: String(g.name).slice(0, 40), pjt: g.pjt,
              stage: 0, status: '진행', alias: g.name, memo: '확인대기 자동등록(채널 확인)', updatedAt: npiNow_() };
        projs.push(p); made++;
      } else {
        if (!String(p.pjt || '').trim()) p.pjt = g.pjt;
        const al = String(p.alias || '');
        if (npiNorm_(al).indexOf(npiNorm_(g.name)) === -1) p.alias = al ? al + ',' + g.name : g.name;
      }
      // 단계: 제목의 (A → B) 전이에서 바로 반영 (원문 재열람 없이)
      if (g.to) {
        const st = npiSysStage_(g.to);
        if (st !== null && st > Number(p.stage || 0)) { p.stage = st; p.stageAt = String(g.toDate).slice(0, 10); p.updatedAt = npiNow_(); }
      }
      g.evs.forEach(e => { e.projectId = p.id; e.field = 'mail'; e.state = '반영'; e.doneAt = npiNow_(); linked++; });
      if (!p.lastNews) p.lastNews = npiYmd_(new Date());
    });

    npiSaveEvents_(evs); npiSaveProjects_(projs);
    const msg = '확인대기 재정리 — 시판전환 ' + rechan + ' · 과제생성 ' + made + ' · 대기연결 ' + linked + ' · 무시(국내·대상외) ' + ignored;
    Logger.log(msg); return msg;
  } finally { lock.releaseLock(); }
}
