/**
 * 법인 신제품 관제판 — 단독 웹앱 (다른 Apps Script 프로젝트와 별도)
 *   Code.gs    : 웹앱 진입 · 설정 · 데이터 시트 읽기/쓰기 · 화면에서 부르는 함수
 *   Mail.gs    : 메일 읽기 → 프로젝트 찾기 → 단계·날짜 판정 → [이벤트]
 *   Sheet.gs   : 팀 점검 시트("수출향 신제품 출시 점검") 가져오기 · 첫 프로젝트 목록
 *   Index.html : 화면 (보드 · 상세 · 확인 대기함)
 *
 * 처음 한 번: setupNpi 실행 → 데이터 시트 생성 · 첫 프로젝트 22건 · 팀 시트 가져오기 · 메일 읽기 · 트리거(07·13·18시)
 */

const NPI_CFG = {
  title: '법인 신제품 관제판',
  // 관리 대상 법인 (코드 → 이름 · 메일/시트에서 찾는 말). 말련·미국 등을 넣으려면 여기에 한 줄 추가
  countries: {
    TH: { name: '태국',   re: /태국|thai/i },
    ID: { name: '인니',   re: /인니|인도네시아|indonesia/i },
    VN: { name: '베트남', re: /베트남|vietnam|越南/i },
    MN: { name: '몽골',   re: /몽골|mongol/i },
    TW: { name: '대만',   re: /대만|taiwan/i }
  },
  teamSheetId: '1w1oWU1cRwDSjwui8x8UBKduEN3rTuajZscxMXDdWAUs',   // 수출향(법인/시판 거래선) 신제품 출시 점검 (이지은님)
  mailQueries: [                                                // {after} 자리에 마지막 읽은 날짜가 들어감
    'label:2.6-신제품 after:{after}',
    'subject:"프로젝트 상태 변경 안내" after:{after}',
    'subject:(킥오프 OR kick-off OR 양산점검회의 OR 양산인정회의 OR 파생개발의뢰서 OR 착수서) after:{after}'
  ],
  firstScanFrom: '2026/08/15',   // 처음 읽을 때 시작일 (글로벌SCM팀 이동일)
  staleDays: 30,
  triggerHours: [7, 13, 18]
};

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

/* ───────── 웹앱 ───────── */
function doGet() {
  return HtmlService.createTemplateFromFile('Index').evaluate()
    .setTitle(NPI_CFG.title)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}
function include(name) {
  try { return HtmlService.createHtmlOutputFromFile(name).getContent(); }
  catch (e) { return '<div style="margin:24px;padding:12px;border-radius:10px;background:#FBE4E1;color:#C8372D">HTML 파일 "' + name + '" 이(가) 없습니다.</div>'; }
}

/* ───────── 데이터 시트 ───────── */
function npiSs_() {
  const props = PropertiesService.getScriptProperties();
  let id = props.getProperty('NPI_SS_ID');
  if (id) { try { return SpreadsheetApp.openById(id); } catch (e) { /* 지워졌으면 새로 */ } }
  const ss = SpreadsheetApp.create('법인 신제품 관제판_데이터');
  props.setProperty('NPI_SS_ID', ss.getId());
  return ss;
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
