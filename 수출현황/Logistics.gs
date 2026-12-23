/**
 * 물류비·물동량 탭 (Logistics.gs)
 * ─────────────────────────────────────────────────────────────
 * Code.gs와 같은 Apps Script 프로젝트에 "새 스크립트 파일"로 추가한다.
 * (Code.gs의 getTrackingRecords_, isoWeekNumberOf_, TRACKING_SOURCES 등을 그대로 사용)
 *
 * 화면 페이지 3개 (Looker "해상 물류" 대시보드와 같은 구성):
 *   🚢 해상 물류 현황          — 물동량 파일 기준: 수출입 물동량/물류비 도넛 + 전월대비, 월별 Trend,
 *                               법인(판매채널) 별 월별 물동량·물류비 표
 *   📑 POL - POD 별 수출입 물동량 — 사업군 → POL → POD 별 물동량(FEU)·물류비(백만원)
 *   💲 요율                     — 물동량 파일 [해상운임요율] 탭: 년·분기·월 + 포트별 요율표
 *   📈 SCFI                    — SCFI 시트의 종합/미서안/미동안/동남아
 *   필터: 기준년월 · 사업군 · 판매채널 (POL-POD 화면은 POL · POD 추가)
 *
 * [통합] 탭: 트래킹 파일(tracking form_2026)의 LX판토스·KCI·현대글로비스·한솔(글로벌SCM/해외개발/조달구매)
 *            6개 탭을 [통합] 양식대로 자동으로 합쳐 넣는다 → syncTongFromTracking()
 *
 * 처음 한 번: debugTongSync() 실행 → 6개 탭의 어떤 열이 [통합] 어느 열로 들어가는지 확인
 *            setupTongSyncTrigger() 실행 → 트래킹 파일이 바뀔 때마다 + 1시간마다 [통합] 자동 갱신
 *            debugLogisticsSources() 실행 → 로그에서 각 시트 열을 제대로 찾았는지 확인
 *            debugScfiFetch() → setupScfiTrigger() 실행 → 매일 18시 SSE 웹사이트에서 SCFI를 받아
 *            SCFI 파일 맨 위에 새 발표일을 추가(updateScfiFromWeb)
 *            setupDailyLogisticsTrigger() 실행 → 매일 07:45 ATA 누적 자동 갱신
 */

const LOGI_SPREADSHEET_ID = '1I6L8aHCMu7NyDL3kAIDz4uuepp9ruzh_bciz--XfKWo'; // 물류비·물동량 파일
const SCFI_SPREADSHEET_ID = '1S3AAPq0dL0X_xPyy3--Fz4K-1wSiPbhDz93C2sM_1BE'; // SCFI 지수 파일

// 웹앱이 물동량 파일 안에 직접 만들어 관리하는 탭(없으면 자동 생성)
const LOGI_ATA_SHEET = 'ATA_누적';          // 컨테이너별 ATA 기록 — 트래킹 파일에서 빠져도 남는다
const LOGI_COST_INPUT_SHEET = '웹앱_물류비입력'; // 웹앱 화면에서 입력한 물류비
const LOGI_FCST_SHEET = 'FCST';             // 버전 | 법인 | 년월 | 제품코드 | 수량
const LOGI_LOAD_SHEET = '적재기준';          // 제품코드 | 컨테이너당 적재수량(40FT)
const LOGI_MANAGED_SHEETS = [LOGI_ATA_SHEET, LOGI_COST_INPUT_SHEET, LOGI_FCST_SHEET, LOGI_LOAD_SHEET];

const LOGI_ATA_FORWARDERS = ['한솔', '현대글로비스'];   // ATA 집계 대상 포워더(TRACKING_SOURCES의 label)

const LOGI_ATA_HEADER = ['키', '포워더', '팀', '컨테이너', 'H/BL', 'Booking', 'POL', 'POD', '법인', '구분',
  'ATA', '년', '월', '주차', '최초반영', '최종갱신'];
const LOGI_COST_INPUT_HEADER = ['년월', '법인', '구분', '컨테이너수', '물류비', '비고', '입력일시'];

/** POD(도착항) → 법인. 위에서부터 먼저 맞는 규칙을 쓴다. 필요하면 여기만 고치면 된다. */
const POD_ENTITY_RULES = [
  [/BUSAN|INCHEON|GWANGYANG|PYEONGTAEK|KOREA/, '한국(수입)'],
  [/KLANG|PASIR|PENANG|KOTA KINA|KUCHING|MALAYSIA/, '말레이시아'],
  [/LAEM CHABANG|BANGKOK|THAILAND/, '태국'],
  [/LONG BEACH|LOS ANGELES|NEW YORK|NEWARK|HOUSTON|DALLAS|SAVANNAH|USA/, '미국'],
  [/TORONTO|VANCOUVER|CANADA/, '캐나다'],
  [/HAIPHONG|HO CHI MINH|CAI MEP|VIETNAM/, '베트남'],
  [/JAKARTA|SURABAYA|INDONESIA/, '인도네시아'],
  [/NHAVA|MUNDRA|CHENNAI|INDIA/, '인도'],
  [/TOKYO|YOKOHAMA|OSAKA|JAPAN/, '일본'],
  [/SHANGHAI|NINGBO|QINGDAO|SHEKOU|YANTIAN|NANSHA|XIAMEN|ZHONGSHAN|LELIU|YANTAI|CHINA|HONG KONG/, '중국'],
  [/FELIXSTOWE|SOUTHAMPTON|ROTTERDAM/, '유럽'],
  [/SYDNEY|MELBOURNE|AUSTRALIA/, '호주']
];

// "MY - PORT KLANG"처럼 국가코드가 앞에 붙은 표기(Looker/물동량 파일 형식)
const POD_COUNTRY_CODE = {
  KR: '한국(수입)', MY: '말레이시아', TH: '태국', US: '미국', CA: '캐나다', VN: '베트남', ID: '인도네시아',
  IN: '인도', JP: '일본', CN: '중국', HK: '중국', NL: '유럽', UK: '유럽', GB: '유럽', DE: '유럽', AU: '호주'
};

// 한글 항구·국가 표기 (트래킹 양식마다 다름)
const POD_ENTITY_RULES_KO = [
  [/클랑|켈랑|페낭|파시르|파시구당|쿠칭|코타|말레이|말련/, '말레이시아'],
  [/램차방|람차방|렘차방|방콕|태국/, '태국'],
  [/롱비치|뉴욕|미국/, '미국'], [/하이퐁|호치민|베트남/, '베트남'], [/자카르타|인도네시아|인니/, '인도네시아'],
  [/나바|첸나이|문드라|인도/, '인도']   // 인도네시아는 바로 위 규칙이 먼저 잡음
];

function entityOfPod_(pod) {
  const p = String(pod || '').trim().toUpperCase();
  for (let i = 0; i < POD_ENTITY_RULES_KO.length; i++) if (POD_ENTITY_RULES_KO[i][0].test(p)) return POD_ENTITY_RULES_KO[i][1];
  // "MY - PORT KLANG" 형식 또는 UN/LOCODE(MYPKG, THLCH)
  const cc = p.match(/^([A-Z]{2})\s*-/) || p.match(/^([A-Z]{2})\s?[A-Z0-9]{3}$/);
  if (cc && POD_COUNTRY_CODE[cc[1]]) return POD_COUNTRY_CODE[cc[1]];
  for (let i = 0; i < POD_ENTITY_RULES.length; i++) if (POD_ENTITY_RULES[i][0].test(p)) return POD_ENTITY_RULES[i][1];
  return p ? '기타(' + String(pod).trim() + ')' : '미지정';
}

// ── 날짜/숫자 파서 ───────────────────────────────────────────────
function logiParseDate_(v) {
  if (v instanceof Date) return isNaN(v.getTime()) ? null : v;
  if (v === '' || v === null || v === undefined) return null;
  if (typeof v === 'number' && v > 20000 && v < 80000) {           // 시트 날짜 일련번호
    return new Date(Math.round((v - 25569) * 86400000));
  }
  const s = String(v).trim();
  let m = s.match(/^(\d{4})[-.\/년\s]+(\d{1,2})[-.\/월\s]+(\d{1,2})/);
  if (m) return new Date(+m[1], +m[2] - 1, +m[3]);
  m = s.match(/^(\d{2})[-.\/](\d{1,2})[-.\/](\d{1,2})$/);
  if (m) return new Date(2000 + +m[1], +m[2] - 1, +m[3]);
  m = s.match(/^(\d{4})(\d{2})(\d{2})$/);
  if (m) return new Date(+m[1], +m[2] - 1, +m[3]);
  const d = new Date(s);
  return (!isNaN(d.getTime()) && d.getFullYear() >= 2000) ? d : null;
}

/** 년월 → 'yyyy-MM' (2024-01, 2024.1, 2024년 1월, 202401, 24.01, 날짜 등) */
const LOGI_EN_MONTHS = ['JAN', 'FEB', 'MAR', 'APR', 'MAY', 'JUN', 'JUL', 'AUG', 'SEP', 'OCT', 'NOV', 'DEC'];
/** "OCT", "Oct-26", "2026 OCT", "OCT'26", "October 2026" → 'yyyy-MM' (연도 없으면 defYear) */
function logiYmEn_(s, defYear) {
  const m = String(s || '').trim().toUpperCase().match(/^(?:(\d{2,4})\s*[-.\/' ]?\s*)?(JAN|FEB|MAR|APR|MAY|JUN|JUL|AUG|SEP|OCT|NOV|DEC)[A-Z]*\.?(?:\s*[-.\/' ]?\s*(\d{2,4}))?$/);
  if (!m) return '';
  const yRaw = m[1] || m[3];
  const y = yRaw ? Number(yRaw.length === 2 ? '20' + yRaw : yRaw) : defYear;
  return y ? y + '-' + ('0' + (LOGI_EN_MONTHS.indexOf(m[2]) + 1)).slice(-2) : '';
}

function logiYm_(v) {
  if (v instanceof Date) return Utilities.formatDate(v, 'Asia/Seoul', 'yyyy-MM');
  const s = String(v == null ? '' : v).trim();
  if (!s) return '';
  const en = logiYmEn_(s, new Date().getFullYear());
  if (en) return en;
  let m = s.match(/^(\d{4})\s*[-.\/년]\s*(\d{1,2})/);
  if (m) return m[1] + '-' + ('0' + m[2]).slice(-2);
  m = s.match(/^(\d{4})(\d{2})$/);
  if (m) return m[1] + '-' + m[2];
  m = s.match(/^(\d{2})[-.\/](\d{1,2})$/);
  if (m) return '20' + m[1] + '-' + ('0' + m[2]).slice(-2);
  const d = logiParseDate_(v);
  return d ? Utilities.formatDate(d, 'Asia/Seoul', 'yyyy-MM') : '';
}

function logiNum_(v) {
  if (typeof v === 'number') return v;
  const s = String(v == null ? '' : v).replace(/[,₩$\s원]/g, '');
  if (s === '' || s === '-') return null;
  const n = Number(s);
  return isNaN(n) ? null : n;
}

function logiNorm_(s) { return String(s || '').replace(/[\r\n]+/g, ' ').replace(/\s+/g, ' ').trim().toUpperCase(); }

/**
 * 헤더 행 자동 탐지. roles = { 역할: 정규식 } 중 required가 모두 잡히는 첫 행(앞 20행 안)을 헤더로 본다.
 * 반환: { rowIdx, col: {역할: 열번호} } 또는 null
 */
function logiFindHeader_(values, roles, required) {
  const maxRow = Math.min(values.length, 20);
  for (let r = 0; r < maxRow; r++) {
    const col = {}, used = {};
    // 역할 순서대로(앞쪽 역할 우선) 아직 안 쓴 열 중 처음 맞는 열을 배정 — "컨테이너 비용"은 cost로 감
    Object.keys(roles).forEach(role => {
      for (let c = 0; c < values[r].length; c++) {
        if (used[c]) continue;
        const label = logiNorm_(values[r][c]);
        if (label && roles[role].test(label)) { col[role] = c; used[c] = true; break; }
      }
    });
    if (required.every(k => col[k] !== undefined)) return { rowIdx: r, col: col };
  }
  return null;
}

// ── 관리 탭 준비 ────────────────────────────────────────────────
function logiEnsureSheet_(ss, name, header) {
  let sh = ss.getSheetByName(name);
  if (!sh) {
    sh = ss.insertSheet(name);
    sh.getRange(1, 1, 1, header.length).setValues([header]).setFontWeight('bold').setBackground('#EEF2F6');
    sh.setFrozenRows(1);
  }
  return sh;
}

function logiEnsureManagedSheets_(ss) {
  logiEnsureSheet_(ss, LOGI_ATA_SHEET, LOGI_ATA_HEADER);
  logiEnsureSheet_(ss, LOGI_COST_INPUT_SHEET, LOGI_COST_INPUT_HEADER);
  logiEnsureSheet_(ss, LOGI_FCST_SHEET, ['버전', '법인', '년월', '제품코드', '수량']);
  logiEnsureSheet_(ss, LOGI_LOAD_SHEET, ['제품코드', '컨테이너당적재수량']);
}

// ── ① ATA 누적: 한솔·현대글로비스 트래킹 → ATA_누적 탭 upsert ─────────
function syncAtaLedgerNow() {
  const ss = SpreadsheetApp.openById(LOGI_SPREADSHEET_ID);
  logiEnsureManagedSheets_(ss);
  const sh = ss.getSheetByName(LOGI_ATA_SHEET);
  const now = Utilities.formatDate(new Date(), 'Asia/Seoul', 'yyyy-MM-dd HH:mm');

  const lastRow = sh.getLastRow();
  const body = lastRow > 1 ? sh.getRange(2, 1, lastRow - 1, LOGI_ATA_HEADER.length).getValues() : [];
  const idx = {};
  body.forEach((r, i) => { if (r[0]) idx[String(r[0])] = i; });

  const recs = getTrackingRecords_().filter(t => LOGI_ATA_FORWARDERS.indexOf(t.forwarder) !== -1);
  let added = 0, updated = 0, noAta = 0;
  const newRows = [];
  recs.forEach(t => {
    const ata = logiParseDate_(t.ata);
    if (!ata || !t.cntr) { noAta++; return; }
    // 같은 컨테이너 번호가 다른 항차에 재사용되므로 H/BL(없으면 Booking)까지 키에 포함
    const ref = String(t.hbl || t.booking || t.mbl || '').trim();
    const key = t.forwarder + '|' + t.cntr + '|' + ref;
    const ent = entityOfPod_(t.pod);
    const div = (ent === '한국(수입)' || t.team === '상품구매팀') ? '수입' : '수출';
    const ataStr = Utilities.formatDate(ata, 'Asia/Seoul', 'yyyy-MM-dd');
    const row = [key, t.forwarder, t.team || '', t.cntr, t.hbl || '', t.booking || '', t.pol || '', t.pod || '',
      ent, div, ataStr, ata.getFullYear(), ata.getMonth() + 1, isoWeekNumberOf_(ata), now, now];
    if (idx[key] === -1) return;                      // 트래킹 파일에 같은 컨테이너가 두 번 → 이번에 이미 추가함
    if (key in idx) {
      const old = body[idx[key]];
      row[14] = old[14] || now;                       // 최초반영일 유지
      const changed = row.slice(1, 14).some((v, i) => String(v) !== String(old[i + 1] instanceof Date
        ? Utilities.formatDate(old[i + 1], 'Asia/Seoul', 'yyyy-MM-dd') : old[i + 1]));
      if (changed) { body[idx[key]] = row; updated++; }
    } else {
      idx[key] = -1;
      newRows.push(row);
      added++;
    }
  });

  if (updated && body.length) sh.getRange(2, 1, body.length, LOGI_ATA_HEADER.length).setValues(body);
  if (newRows.length) sh.getRange(sh.getLastRow() + 1, 1, newRows.length, LOGI_ATA_HEADER.length).setValues(newRows);
  sh.getRange(2, 11, Math.max(sh.getLastRow() - 1, 1), 1).setNumberFormat('yyyy-mm-dd');
  return { added: added, updated: updated, noAta: noAta,
    message: 'ATA 누적: 신규 ' + added + '건 / 갱신 ' + updated + '건 (ATA 미입력 ' + noAta + '건은 도착 전이라 제외)' };
}

function readAtaLedger_(ss) {
  const sh = ss.getSheetByName(LOGI_ATA_SHEET);
  if (!sh || sh.getLastRow() < 2) return [];
  return sh.getRange(2, 1, sh.getLastRow() - 1, LOGI_ATA_HEADER.length).getValues()
    .filter(r => r[0])
    .map(r => {
      const d = logiParseDate_(r[10]);
      return {
        fwd: r[1], team: r[2], cntr: r[3], pol: r[6], pod: r[7], ent: r[8], div: r[9],
        date: d ? Utilities.formatDate(d, 'Asia/Seoul', 'yyyy-MM-dd') : '',
        y: d ? d.getFullYear() : Number(r[11]), m: d ? d.getMonth() + 1 : Number(r[12]), w: Number(r[13])
      };
    })
    .filter(r => r.y);
}

// ── ①-2 트래킹 파일 → 물동량 파일 [통합] 탭 자동 집계 ─────────
// 실행 시점: Code.gs의 importTrackingReportsNow()(메일 → 트래킹 반영, 매일 07·18시) 직후
const LOGI_TONG_SHEET = '통합';
// 트래킹 파일 — 기본은 Code.gs의 TRACKING_SPREADSHEET_ID(웹앱 "원본 ▾ → 트래킹 레포트"). 다른 파일이면 ID만 바꾸면 됨.
// (Code.gs의 TRACKING_SPREADSHEET_ID와 같은 파일. Apps Script 파일 읽는 순서에 따라 Code.gs 값이 아직 없을 수 있어 직접 적음)
const LOGI_TRACKING_SRC_ID = '1NxGS7EOkbu7NX9-vXzbzIRqgV4rwYA1112_Mxa7GvAs';
// 끌어올 탭: 정확한 이름이 없으면 정규식으로 찾는다. (한솔_상품구매팀 = 수입은 제외)
const LOGI_TONG_SOURCES = [
  { sheet: 'LX판토스_Tracking Report', re: /LX|판토스/i, fwd: 'LX판토스', team: '' },
  { sheet: 'KCI_말련', re: /KCI/i, fwd: 'KCI', team: '말련' },
  { sheet: '현대글로비스_수출(글로벌SCM팀)', re: /글로비스/, fwd: '현대글로비스', team: '글로벌SCM팀' },
  { sheet: '한솔_Tracking_수출(글로벌SCM팀)', re: /한솔.*수출.*(글로벌|SCM)/i, fwd: '한솔', team: '글로벌SCM팀' },
  { sheet: '한솔_Tracking_수출(해외개발팀)', re: /한솔.*수출.*해외/, fwd: '한솔', team: '해외개발팀' },
  { sheet: '한솔_Tracking_수출(조달구매팀)', re: /한솔.*수출.*조달/, fwd: '한솔', team: '조달구매팀' }
];

/** 헤더 비교용: Code.gs normalizeHeaderLabel_(CNTR 표기 통일) 후 공백·기호 제거 ("H/BL No." = "HBL NO") */
function logiHdrKey_(s) {
  const n = (typeof normalizeHeaderLabel_ === 'function') ? normalizeHeaderLabel_(s) : String(s || '').toUpperCase();
  return n.replace(/[^0-9A-Z가-힣]/g, '');
}
function logiFindTongHeader_(v) {
  for (let i = 0; i < Math.min(v.length, 30); i++) {
    for (let c = 0; c < v[i].length; c++) if (logiHdrKey_(v[i][c]) === 'CNTRNO') return i;
  }
  return -1;
}
function logiCellStr_(x) {
  return x instanceof Date ? Utilities.formatDate(x, 'Asia/Seoul', 'yyyy-MM-dd') : String(x == null ? '' : x).trim();
}

// ── [통합] 자동 채우기 (2026-11 개편) ─────────────────────────────
// [통합] 한 줄 = 컨테이너 1대(J열 = 1). 포워더 취합 파일(Tracking Form_2026)의 6개 탭에서 매일 불러와 붙인다.
//   · 10월(ATD 출발월)부터: 같은 "출발월·포워더·POL·POD·규격" 묶음의 [통합] 대수가 트래킹보다 적으면 모자란 만큼 줄 추가
//     (이미 있는 줄은 지우거나 고치지 않음 → 여러 번 돌려도 같은 결과)
//   · P열 Ocean 단가 = [해상운임요율] 탭의 ATD 해당 월 단가(USD)
//   · Q열 Inland 단가 = [내륙운임 요율] 탭에서 출하처(상차지) → POL 항구(하차지) 구간, ATD 해당 월 기간 단가(KRW)
//   · 9월부터 기존 줄의 P·Q도 매일 새 기준으로 다시 맞춤: 요율표에 값이 있으면 그 값으로(다르면 덮어씀),
//     요율표에 없으면 기존 값 유지. 해외 출하 줄의 Q(도착지 내륙비 등)와 수식 칸은 건드리지 않음
//   · 8월까지 줄은 줄 추가·단가 모두 하지 않음 (기존 값 그대로 유지)
const LOGI_TONG_AUTO_FROM = '2026-09';     // 새 조건 시작 달: 줄 추가 (8월까지는 수기 값 유지)
const LOGI_TONG_PRICE_FROM = '2026-09';    // 새 조건 시작 달: P·Q 단가를 요율표 기준으로 맞춤
const LOGI_TONG_AUTO_ENABLED = true;       // 메일 반영(07·18시) 직후 + 매일 08·19시 자동
const LOGI_TONG_AUTO_COLOR = '#EEF6FF';    // 자동으로 추가한 줄 배경
const LOGI_INLAND_SHEET_RE = /내륙/;
// 출하처(트래킹 Factory Name·출하공장) → 내륙운임 요율 상차지 이름
const INLAND_ORIGIN_ALIAS = { '공주': '유구', '광주(DH)': '광주', '광주DH': '광주' };
// 내륙운임은 국내 출하분(출하처가 [내륙운임 요율] 상차지에 있는 경우)만 발생.
// POL → 하차지: 부산은 북미향(POD 미국·캐나다)이면 부산북항, 그 외 부산신항 / 인천은 인천신항 / 광양·평택은 그대로
const INLAND_TERMINALS = { BUSAN: ['부산신항'], INCHEON: ['인천신항'], KWANGYANG: ['광양항'], GWANGYANG: ['광양항'], PYEONGTAEK: ['평택항'] };
const INLAND_TERMINAL_US = { BUSAN: ['부산북항'] };   // POD가 미국·캐나다인 경우
const INLAND_NORTH_AMERICA = ['미국', '캐나다'];

// 항구 비교용 이름: 국가코드 접두어·쉼표 뒤 국가명·"PORT/OF" 단어·띄어쓰기를 빼고, 다른 철자·코드는 한 이름으로
const TONG_PORT_ALIAS = {
  KELANG: 'KLANG', PORTKLANG: 'KLANG', WESTPORT: 'KLANG', NORTHPORT: 'KLANG', MYPKG: 'KLANG', MYWSP: 'KLANG', MYNTP: 'KLANG',
  MYPEN: 'PENANG', MYPGU: 'PASIRGUDANG', MYTPP: 'TANJUNGPELEPAS', MYKCH: 'KUCHING', MYBKI: 'KOTAKINABALU',
  THLCH: 'LAEMCHABANG', THBKK: 'BANGKOK', USLGB: 'LONGBEACH', USLAX: 'LOSANGELES', USNYC: 'NEWYORK', CATOR: 'TORONTO', CAVAN: 'VANCOUVER',
  KRPUS: 'BUSAN', PUSAN: 'BUSAN', KRINC: 'INCHEON', CNTAO: 'QINGDAO', CNSHA: 'SHANGHAI', CNSHK: 'SHEKOU', CNXMN: 'XIAMEN', CNZSN: 'ZHONGSHAN',
  VNHPH: 'HAIPHONG', VNSGN: 'HOCHIMINH', HOCHIMINHCITY: 'HOCHIMINH', IDJKT: 'JAKARTA', INNSA: 'NHAVASHEVA', NAVISHAVA: 'NHAVASHEVA', NAVASHEVA: 'NHAVASHEVA',
  GWANGYANG: 'KWANGYANG', KRKAN: 'KWANGYANG', KRKWA: 'KWANGYANG', KRPTK: 'PYEONGTAEK', PYONGTAEK: 'PYEONGTAEK'
};
// 요율표에 한글로 적어도 같은 항구로 (예: POL "광양", "평택")
const TONG_PORT_KO = { '광양': 'KWANGYANG', '평택': 'PYEONGTAEK', '부산': 'BUSAN', '인천': 'INCHEON' };
// 해상운임: 요율표에 이 POD 행이 없으면 같은 요율을 쓰는 항구 (LA = 롱비치 요율)
const SEA_POD_SAME_RATE = { LOSANGELES: 'LONGBEACH' };
// 해상운임: 한국 항구에서 해외로 나가는데 그 POL 요율이 없으면 부산 → 인천 요율 순서로 사용
const SEA_KR_POLS = ['BUSAN', 'INCHEON', 'KWANGYANG', 'PYEONGTAEK', 'ULSAN', 'MASAN', 'DANGJIN', 'POHANG', 'MOKPO', 'GUNSAN', 'DAESAN'];
const SEA_KR_POL_FALLBACK = ['BUSAN', 'INCHEON'];
function tongNormPort_(s) {
  const ko = Object.keys(TONG_PORT_KO).find(w => String(s || '').trim().indexOf(w) === 0);
  if (ko) return TONG_PORT_KO[ko];
  const k = String(s || '').toUpperCase().replace(/\(.*?\)/g, ' ').replace(/^[A-Z]{2}\s*-\s*/, '').split(',')[0]
    .replace(/\b(PORT|OF|THE)\b/g, ' ').replace(/[^A-Z0-9]/g, '');
  return TONG_PORT_ALIAS[k] || k;
}
function tongNormSize_(s) { const m = String(s || '').match(/(20|40|45)/); return m ? m[1] : String(s || '').trim().toUpperCase(); }
function tongNoSpace_(s) { return String(s || '').replace(/\s/g, '').toUpperCase(); }
function tongOrigin_(s) { const t = String(s || '').replace(/\s/g, ''); return INLAND_ORIGIN_ALIAS[t] || t; }

/** [통합] 머리글·열 위치 */
function tongCols_(v) {
  const h = logiFindHeader_(v, COST_ROLES, ['ym']);
  if (!h) return null;
  const hdr = v[h.rowIdx].map(x => String(x == null ? '' : x).replace(/\s+/g, ' ').trim());
  let width = hdr.findIndex((x, i) => i > 0 && !x); if (width === -1) width = hdr.length;   // 첫 빈 머리글 앞까지 (Z·AA 요약표 제외)
  const col = re => hdr.findIndex((x, i) => i < width && re.test(x));
  const C = { src: col(/^원본월/), key: col(/^PODPOL/i), fwd: col(/^포워더/), div: col(/^구분$/), year: col(/^YEAR$/i), month: col(/^MONTH$/i),
    pol: col(/^POL$/i), pod: col(/^POD$/i), size: col(/CNTR\s*TYPE|규격/i), qty: col(/^물량$/), atd: col(/^ATD$/i), ata: col(/^ATA$/i),
    big: col(/^대분류/), mid: col(/^중분류/), nation: col(/^국가명/), pu: col(/^Ocean\s*단가/i), qu: col(/^Inland\s*단가/i),
    pa: col(/^Ocean\s*금액/i), qa: col(/^Inland\s*금액/i), ta: col(/^Total\s*금액/i), origin: col(/^출하처/), note: col(/^비고/),
    sur: col(/^할증료/) };
  const ymOfRow = r => { const y = Number(r[C.year]), m = Number(r[C.month]); return (y > 2000 && m >= 1 && m <= 12) ? y + '-' + ('0' + m).slice(-2) : ''; };
  return { h: h, hdr: hdr, width: width, C: C, body: v.slice(h.rowIdx + 1), ymOfRow: ymOfRow };
}

/** [해상운임요율] 탭(readRates_) → (포워더, POL, POD, 규격, ATD월, 구분) 로 USD 단가 찾기 */
function seaLookupFactory_(R) {
  const kc = R.keyCols || [];
  const idx = re => kc.findIndex(c => re.test(c));
  const podI = R.portIdx, polI = idx(/^POL/i), divI = idx(/^구분/), payI = idx(/지불주체/);
  const fwdCols = kc.map((c, i) => ({ i: i, yy: (c.match(/\((\d{2})년\)/) || [])[1] || '' })).filter(x => /포워더/.test(kc[x.i]));
  const groups = {};
  (R.records || []).forEach(r => { const k = JSON.stringify(r.keys); (groups[k] = groups[k] || { keys: r.keys, recs: [] }).recs.push(r); });
  const list = Object.keys(groups).map(k => {
    const g = groups[k];
    return { g: g, pod: podI !== -1 ? tongNormPort_(g.keys[podI]) : '', pols: polI !== -1 ? String(g.keys[polI] || '').split(/[\/,]/).map(tongNormPort_).filter(Boolean) : [] };
  });
  const look = function (fwd, pol, pod, size, ym, div) {
    const f = tongNoSpace_(fwd), d = String(div || ''), yy = ym.slice(2, 4);
    let best = null;
    list.forEach(x => {
      if (x.pod !== pod || (x.pols.length && x.pols.indexOf(pol) === -1)) return;
      let rec = null;   // 그 달 단가, 없으면 그 전 가장 최근 달
      x.g.recs.forEach(r => { if (tongNormSize_(r.item) !== size || !r.from || r.from > ym) return; if (!rec || r.from > rec.from) rec = r; });
      if (!rec) return;
      const fc = fwdCols.find(c => c.yy === yy) || fwdCols[fwdCols.length - 1];
      const rf = fc ? tongNoSpace_(x.g.keys[fc.i]) : '';
      const kind = (divI !== -1 ? x.g.keys[divI] : '') + ' ' + (payI !== -1 ? x.g.keys[payI] : '');
      let score = (rf && f && (rf.indexOf(f) !== -1 || f.indexOf(rf) !== -1)) ? 4 : 0;
      if (/조달/.test(d)) score += /조달|CKD/.test(kind) ? 2 : -2;
      else if (/해외/.test(d)) score += /해외|시판/.test(kind) ? 2 : -2;
      else score += /법인향/.test(kind) ? 2 : (/CKD|조달|시판/.test(kind) ? -2 : 0);
      if (rec.from === ym) score += 1;
      if (!best || score > best.score || (score === best.score && rec.from > best.rec.from)) best = { score: score, rec: rec };
    });
    return best ? { val: best.rec.val, ym: best.rec.from } : null;
  };
  const lookPod = (fwd, pol, pod, size, ym, div) =>
    look(fwd, pol, pod, size, ym, div) || (SEA_POD_SAME_RATE[pod] ? look(fwd, pol, SEA_POD_SAME_RATE[pod], size, ym, div) : null);
  return function (fwd, pol, pod, size, ym, div) {
    const hit = lookPod(fwd, pol, pod, size, ym, div);
    if (hit || SEA_KR_POLS.indexOf(pol) === -1) return hit;
    // [2026-11-06] 한국 출발(광양·평택 등)인데 그 POL 요율이 없으면 부산/인천 요율을 쓴다
    for (let i = 0; i < SEA_KR_POL_FALLBACK.length; i++) {
      if (SEA_KR_POL_FALLBACK[i] === pol) continue;
      const fb = lookPod(fwd, SEA_KR_POL_FALLBACK[i], pod, size, ym, div);
      if (fb) return Object.assign({ viaPol: SEA_KR_POL_FALLBACK[i] }, fb);
    }
    return null;
  };
}

/** [내륙운임 요율] 탭: 상차지(A) · 하차지(B) · 기간별(2026.08~10월 / 2026.11월~) 20ft·40ft */
function readInlandRates_(ss) {
  const sh = ss.getSheets().find(s => LOGI_INLAND_SHEET_RE.test(s.getName()));
  if (!sh || sh.getLastRow() < 3) return { recs: [], origins: {}, sheet: sh ? sh.getName() : '' };
  const v = sh.getRange(1, 1, sh.getLastRow(), sh.getLastColumn()).getValues();
  const lbl = x => String(x == null ? '' : x).replace(/\s+/g, ' ').trim();
  const sizeOf = x => { const m = lbl(x).match(/(20|40|45)\s*(ft|FT|')/); return m ? m[1] : ''; };
  const sRow = v.findIndex(r => r.filter(x => sizeOf(x)).length >= 2);
  if (sRow === -1) return { recs: [], origins: {}, sheet: sh.getName() };
  const parsePer = x => {
    const m = lbl(x).match(/(20\d{2})\s*\.\s*(\d{1,2})\s*월?\s*(~\s*(?:(20\d{2})\s*\.\s*)?(\d{1,2})?\s*월?)?/);
    if (!m) return null;
    const from = m[1] + '-' + ('0' + m[2]).slice(-2);
    return [from, m[3] ? (m[5] ? (m[4] || m[1]) + '-' + ('0' + m[5]).slice(-2) : '') : from];
  };
  const per = []; let cur = null;
  for (let c = 0; c < v[sRow].length; c++) {
    for (let r = sRow - 1; r >= Math.max(0, sRow - 3); r--) { const p = parsePer(v[r][c]); if (p) { cur = p; break; } }
    per[c] = cur;
  }
  const keyCols = v[sRow].map((x, c) => (!sizeOf(x) && lbl(x)) ? c : -1).filter(c => c !== -1);
  const oc = keyCols[0] === undefined ? 0 : keyCols[0], tc = keyCols[1] === undefined ? 1 : keyCols[1];
  const recs = [], origins = {};
  v.slice(sRow + 1).forEach(r => {
    const o = tongOrigin_(r[oc]), t = lbl(r[tc]);
    if (!o || !t) return;
    origins[o] = 1;
    r.forEach((x, c) => {
      const s = sizeOf(v[sRow][c]), n = logiNum_(x);
      if (!s || n === null || !per[c]) return;
      recs.push({ origin: o, term: t, size: s, from: per[c][0], to: per[c][1], val: n });
    });
  });
  return { recs: recs, origins: origins, sheet: sh.getName() };
}
function inlandLookupFactory_(IR) {
  return function (origin, pol, size, ym, podRaw) {
    const o = tongOrigin_(origin), p = tongNormPort_(pol);
    if (!IR.origins[o]) return null;                                   // 해외 출하 → 내륙운임 없음
    const us = podRaw && INLAND_NORTH_AMERICA.indexOf(channelOfPod_(podRaw)) !== -1;
    const terms = ((us && INLAND_TERMINAL_US[p]) || INLAND_TERMINALS[p] || []).slice();
    for (let i = 0; i < terms.length; i++) {
      let best = null;
      IR.recs.forEach(r => {
        if (r.origin !== o || r.term !== terms[i] || r.size !== size) return;
        if ((r.from && r.from > ym) || (r.to && r.to < ym)) return;
        if (!best || r.from >= best.from) best = r;
      });
      if (best) return { val: best.val, term: terms[i] };
    }
    return null;
  };
}

/** 화면 경고용: 9월~ 줄 중 해상 단가(P)나 한국 출하 내륙 단가(Q)가 빈 줄 → 묶음 목록 */
function tongMissingRates_(ss) {
  const sh = ss.getSheetByName(LOGI_TONG_SHEET);
  if (!sh) return [];
  const t = tongCols_(sh.getRange(1, 1, sh.getLastRow(), sh.getLastColumn()).getValues());
  if (!t || t.C.pu === -1) return [];
  const C = t.C, IR = readInlandRates_(ss), out = {};
  t.body.forEach(r => {
    const ym = t.ymOfRow(r);
    if (!ym || ym < LOGI_TONG_PRICE_FROM || !(logiNum_(r[C.qty]) > 0)) return;
    const blank = c => c !== -1 && (r[c] === '' || r[c] === null);
    const o = C.origin !== -1 ? tongOrigin_(r[C.origin]) : '';
    const kinds = [];
    if (blank(C.pu) && !/LCL/i.test(String(r[C.size] || ''))) kinds.push('해상');   // LCL은 단가가 없음 → 금액만 (경고 제외)
    if (blank(C.qu) && IR.origins[o]) kinds.push('내륙');
    kinds.forEach(kind => {
      const k = [kind, String(r[C.fwd]).trim(), kind === '내륙' ? o : '', String(r[C.pol]).trim(), String(r[C.pod]).trim(), String(r[C.size]).trim()].join('|');
      const x = out[k] = out[k] || { kind: kind, fwd: String(r[C.fwd]).trim(), origin: kind === '내륙' ? o : '', pol: String(r[C.pol]).trim(),
        pod: String(r[C.pod]).trim(), size: String(r[C.size]).trim(), months: [], rows: 0 };
      x.rows++;
      if (x.months.indexOf(ym) === -1) x.months.push(ym);
    });
  });
  return Object.keys(out).map(k => out[k]);
}

/** 트리거·메일 반영 후 자동 호출 (LOGI_TONG_AUTO_ENABLED가 true일 때만 씀) */
function syncTongFromTracking() {
  if (!LOGI_TONG_AUTO_ENABLED) return { message: '[통합] 자동 채우기 꺼짐 — Logistics.gs의 LOGI_TONG_AUTO_ENABLED = true' };
  return tongAutoFill_(false);
}
/** 시트에 쓰지 않고 무엇이 바뀔지만 로그로 */
function previewTongFromTracking() { return tongAutoFill_(true); }
/** 지금 바로 한 번 채움 */
function runTongFromTrackingNow() { return tongAutoFill_(false); }

function tongAutoFill_(dryRun) {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(1000)) return { message: '[통합] 자동 채우기: 다른 작업이 실행 중이라 건너뜀' };
  try {
    const L = s => Logger.log(s);
    const ssL = SpreadsheetApp.openById(LOGI_SPREADSHEET_ID);
    const dst = ssL.getSheetByName(LOGI_TONG_SHEET);
    if (!dst) throw new Error('[통합] 탭 없음');
    const t = tongCols_(dst.getRange(1, 1, dst.getLastRow(), dst.getLastColumn()).getValues());
    if (!t) throw new Error('[통합] 머리글을 못 찾음');
    const h = t.h, width = t.width, C = t.C, body = t.body, ymOfRow = t.ymOfRow;
    const miss = ['fwd', 'div', 'year', 'month', 'pol', 'pod', 'size', 'qty'].filter(k => C[k] === -1);
    if (miss.length) throw new Error('[통합] 열을 못 찾음: ' + miss.join(', '));
    const sheetRow = i => h.rowIdx + 2 + i;
    const isData = r => String(r[C.fwd] || '').trim() !== '' || (r[C.qty] !== '' && r[C.qty] !== null);
    const top = o => o ? Object.keys(o).sort((a, b) => o[b] - o[a])[0] || '' : '';
    const addTo = (m, k, val) => { if (!k || !val) return; m[k] = m[k] || {}; m[k][val] = (m[k][val] || 0) + 1; };

    // 요율표
    const seaOf = seaLookupFactory_(readRates_(ssL, []));
    const IR = readInlandRates_(ssL);

    // [통합]에 이미 쓰인 표기 · 경로별 대분류/중분류/국가명 · 내륙 하차지 학습
    const disp = { pol: {}, pod: {}, size: {} }, divOf = {}, routeMid = {}, routeBig = {}, podNation = {};
    body.forEach(r => {
      if (!isData(r)) return;
      const fw = String(r[C.fwd]).trim();
      addTo(disp.pol, tongNormPort_(r[C.pol]), String(r[C.pol]).trim());
      addTo(disp.pod, tongNormPort_(r[C.pod]), String(r[C.pod]).trim());
      addTo(disp.size, tongNormSize_(r[C.size]), String(r[C.size]).trim());
      addTo(divOf, fw, String(r[C.div]).trim());
      const rk = fw + '|' + tongNormPort_(r[C.pol]) + '|' + tongNormPort_(r[C.pod]);
      if (C.mid !== -1) addTo(routeMid, rk, String(r[C.mid] || '').trim());
      if (C.big !== -1) addTo(routeBig, rk, String(r[C.big] || '').trim());
      if (C.nation !== -1) addTo(podNation, tongNormPort_(r[C.pod]), String(r[C.nation] || '').trim());
    });
    const inlandOf = inlandLookupFactory_(IR);
    const divFor = (fwd, team) => {
      const opts = divOf[fwd] ? Object.keys(divOf[fwd]) : [];
      if (team) { const hit = opts.find(d => d.indexOf(team) !== -1); return hit || fwd + '(' + team + ')'; }
      return opts.indexOf(fwd) !== -1 ? fwd : (top(divOf[fwd]) || fwd);
    };

    // ① 트래킹 → 컨테이너 목록 (ATD 출발월 10월~)
    const srcSs = SpreadsheetApp.openById(LOGI_TRACKING_SRC_ID);
    const sheets = srcSs.getSheets(), used = {}, perSrc = [], conts = [], lclAmts = [];
    LOGI_TONG_SOURCES.forEach(src => {
      const sh = srcSs.getSheetByName(src.sheet) || sheets.find(s => !used[s.getName()] && src.re.test(s.getName()) && !/수입|상품구매/.test(s.getName()));
      if (!sh) { perSrc.push(src.sheet + ': 탭 없음'); return; }
      used[sh.getName()] = true;
      const sv = sh.getRange(1, 1, Math.max(sh.getLastRow(), 1), Math.max(sh.getLastColumn(), 1)).getValues();
      const sHead = logiFindTongHeader_(sv);
      if (sHead === -1) { perSrc.push(sh.getName() + ': CNTR NO. 헤더 없음'); return; }
      const raw = sv[sHead].map(x => String(x == null ? '' : x).replace(/\s+/g, ' ').trim().toUpperCase());
      const k = sv[sHead].map(logiHdrKey_);
      const first = re => raw.findIndex(x => re.test(x));
      const sc = { cntr: k.indexOf('CNTRNO'), lead: first(/^LADING/), pol: first(/^POL$/), pod: first(/^POD$/), atd: first(/^ATD/), ata: first(/^ATA/),
        type: first(/^(CNTR\s*TYPE|TYPE|SIZE|규격)/), ref: first(/^H\/?BL/), origin: first(/^(FACTORY|출하공장|출하처)/) };
      // 규격: TYPE 열이 없으면 "20' (Basic)" "40' (Basic)" "40'HC (Basic)" 칸 중 값이 있는 칸
      const sizeCols = raw.map((x, c) => /^(20|40|45)\s*'?\s*(HC|FT)?\s*\(BASIC\)/.test(x) ? { c: c, s: tongNormSize_(x) } : null).filter(Boolean);
      const lclCol = first(/^LCL\s*\(BASIC\)/);
      const fwd = src.fwd, div = divFor(fwd, /한솔/.test(fwd) ? src.team : '');
      let cur = null, n = 0;
      const seen = {};
      for (let r = sHead + 1; r < sv.length; r++) {
        const row = sv[r];
        const lead = sc.lead !== -1 ? row[sc.lead] : row[sc.cntr];
        if (lead !== '' && lead !== null) cur = row;
        const cn = String(row[sc.cntr] || '').trim().toUpperCase();
        if (!cur) continue;
        const pick = c => c === -1 ? '' : ((row[c] !== '' && row[c] !== null) ? row[c] : cur[c]);
        if (lclCol !== -1 && logiNum_(row[lclCol]) > 0 && !sizeCols.some(x => logiNum_(row[x.c]) > 0)) {   // LCL은 컨테이너가 아님 (컨테이너 번호가 없어도 읽음)
          // [2026-11-06] LCL은 요율표가 없고 트래킹의 "LCL (Basic)" 칸에 그 건의 운임이 적혀 있음 → [통합] LCL 줄 단가로 씀
          const la = logiParseDate_(pick(sc.atd));
          if (la) lclAmts.push({ fwd: fwd, pol: tongNormPort_(pick(sc.pol)), pod: tongNormPort_(pick(sc.pod)),
            day: Utilities.formatDate(la, 'Asia/Seoul', 'yyyy-MM-dd'), ym: Utilities.formatDate(la, 'Asia/Seoul', 'yyyy-MM'), amt: logiNum_(row[lclCol]) });
          continue;
        }
        // [2026-12-03] 컨테이너 번호 없이 들어온 선적 건(한솔 해외개발팀 시트 양식) — 그 건에 컨테이너 줄이 하나도 없으면
        //   "20'/40' (Shipping)" 칸(없으면 Basic 칸)의 대수만큼 센다
        let sizesNoCntr = null;
        if (!cn) {
          if (row !== cur || !/해외개발|조달구매/.test(src.team || '')) continue;   // 한솔이 컨테이너 번호 열을 뺀 시트에만 (다른 탭 숫자는 그대로)
          let hasCntr = false;
          for (let r2 = r + 1; r2 < sv.length; r2++) {
            const ld = sc.lead !== -1 ? sv[r2][sc.lead] : '';
            if (ld !== '' && ld !== null) break;
            if (String(sv[r2][sc.cntr] || '').trim()) { hasCntr = true; break; }
          }
          if (hasCntr) continue;
          const shipCols = raw.map((x, c) => /^(20|40|45)\s*'?\s*(HC|FT)?\s*\(SHIPPING\)/.test(x) ? { c: c, s: tongNormSize_(x) } : null).filter(Boolean);
          const cnt = cols => cols.map(x => ({ s: x.s, n: Math.round(logiNum_(row[x.c]) || 0) })).filter(x => x.n > 0);
          sizesNoCntr = cnt(shipCols);
          if (!sizesNoCntr.length) sizesNoCntr = cnt(sizeCols);
          if (!sizesNoCntr.length) continue;
        }
        const atd = logiParseDate_(pick(sc.atd));
        if (!atd) continue;                                                    // 아직 출항 전
        const ym = Utilities.formatDate(atd, 'Asia/Seoul', 'yyyy-MM');
        if (ym < LOGI_TONG_AUTO_FROM) continue;
        const refNo = String(pick(sc.ref) || '').trim().toUpperCase() || String(pick(first(/^BOOKING/)) || pick(first(/^M\/?BL/)) || '').trim().toUpperCase();
        const ata = logiParseDate_(pick(sc.ata));
        const base = { ym: ym, fwd: fwd, div: div, pol: tongNormPort_(pick(sc.pol)), pod: tongNormPort_(pick(sc.pod)),
          rawPol: String(pick(sc.pol) || '').trim().replace(/^[A-Z]{2}\s*-\s*/, ''), rawPod: String(pick(sc.pod) || '').trim().replace(/^[A-Z]{2}\s*-\s*/, ''),
          atd: atd, ata: ata, origin: String(pick(sc.origin) || '').trim(), team: src.team };
        if (sizesNoCntr) {
          const dk = '번호없음|' + refNo;
          if (!refNo || seen[dk]) continue;
          seen[dk] = 1;
          sizesNoCntr.forEach(x => { for (let q = 0; q < x.n; q++) { conts.push(Object.assign({ size: x.s }, base)); n++; } });
          continue;
        }
        const dk = cn + '|' + String(pick(sc.ref) || '').trim().toUpperCase();
        if (seen[dk]) continue;
        seen[dk] = 1;
        let size = sc.type !== -1 ? tongNormSize_(pick(sc.type)) : '';
        if (!/^(20|40|45)$/.test(size)) { const hit = sizeCols.find(x => logiNum_(row[x.c]) > 0) || sizeCols.find(x => logiNum_(cur[x.c]) > 0); size = hit ? hit.s : '40'; }
        conts.push(Object.assign({ size: size }, base));
        n++;
      }
      perSrc.push('[' + sh.getName() + '] → 포워더 "' + fwd + '" · 구분 "' + div + '" · ' + LOGI_TONG_AUTO_FROM + '~ 출항 ' + n + '대' +
        (sc.atd === -1 ? ' ⚠ ATD 열 없음' : '') + (sc.origin === -1 ? ' · 출하처 열 없음' : ''));
    });

    // ② 묶음별로 [통합]에 모자란 대수만 추가
    const gk = (ym, fwd, pol, pod, size) => [ym, fwd, pol, pod, size].join('|');
    const have = {};
    body.forEach(r => {
      if (!isData(r)) return;
      const ym = ymOfRow(r);
      if (!ym || ym < LOGI_TONG_AUTO_FROM) return;
      const k = gk(ym, String(r[C.fwd]).trim(), tongNormPort_(r[C.pol]), tongNormPort_(r[C.pod]), tongNormSize_(r[C.size]));
      have[k] = (have[k] || 0) + (logiNum_(r[C.qty]) || 0);
    });
    const byKey = {};
    conts.forEach(c => { const k = gk(c.ym, c.fwd, c.pol, c.pod, c.size); (byKey[k] = byKey[k] || []).push(c); });
    const adds = [];
    Object.keys(byKey).forEach(k => {
      const list = byKey[k].sort((a, b) => a.atd - b.atd), need = list.length - (have[k] || 0);
      if (need > 0) list.slice(list.length - need).forEach(c => adds.push(c));
    });
    adds.sort((a, b) => a.atd - b.atd);

    // 새 줄 단가
    const priceOf = c => {
      const s = seaOf(c.fwd, c.pol, c.pod, c.size, c.ym, c.div);
      const i = inlandOf(c.origin, c.pol, c.size, c.ym, c.rawPod);
      return { p: s ? s.val : null, pYm: s ? s.ym : '', q: i ? i.val : null, term: i ? i.term : '', inlandNeeded: !!IR.origins[tongOrigin_(c.origin)] };
    };

    // ③ 9월~ 기존 줄의 P·Q를 요율표 기준으로 맞춤 (요율표에 값이 있을 때만, 해외 출하 Q는 제외)
    //    P·Q가 수식이어도(예: 지워진 '물동량 X 물류비(9월)' 탭을 가리켜 #REF!) 요율표 값으로 바꿈
    const fills = [];
    if (C.pu !== -1 || C.qu !== -1) {
      const fP = C.pu !== -1 ? dst.getRange(h.rowIdx + 2, C.pu + 1, Math.max(body.length, 1), 1).getFormulas() : [];
      const fQ = C.qu !== -1 ? dst.getRange(h.rowIdx + 2, C.qu + 1, Math.max(body.length, 1), 1).getFormulas() : [];
      const dYm = x => { const d = logiParseDate_(x); return d ? Utilities.formatDate(d, 'Asia/Seoul', 'yyyy-MM') : ''; };
      const fA = C.pa !== -1 ? dst.getRange(h.rowIdx + 2, C.pa + 1, Math.max(body.length, 1), 1).getFormulas() : [];
      // [2026-11-06] LCL은 요율(단가)이 없다 → P는 비워 두고, 가격이 나오면 그 금액을 Ocean 금액(물류비)에 그대로 넣는다.
      //   금액 출처: 트래킹 "LCL (Basic)" 운임 — 같은 포워더·POL·POD에서 ATD 같은 날(없으면 같은 달·같은 금액)
      //   Ocean 금액에 이미 값(직접 입력)이 있으면 손대지 않음
      const lclAmount = (r, i, fw, pol, pod, ym) => {
        const r2 = n => Math.round(n * 100) / 100;
        const sameF = x => { const a = tongNoSpace_(x.fwd), b = tongNoSpace_(fw); return !b || a.indexOf(b) !== -1 || b.indexOf(a) !== -1; };
        const cand = lclAmts.filter(x => x.pol === pol && x.pod === pod && sameF(x));
        const d = logiParseDate_(C.atd !== -1 ? r[C.atd] : '');
        const day = d ? Utilities.formatDate(d, 'Asia/Seoul', 'yyyy-MM-dd') : '';
        const onDay = day ? cand.filter(x => x.day === day) : [];
        if (onDay.length) return { val: r2(onDay.reduce((s, x) => s + x.amt, 0)), how: '트래킹 LCL ' + day };
        const inYm = cand.filter(x => x.ym === ym);
        if (inYm.length && inYm.every(x => x.amt === inYm[0].amt)) return { val: r2(inYm[0].amt), how: '트래킹 LCL ' + ym };
        return null;
      };
      body.forEach((r, i) => {
        if (!(logiNum_(r[C.qty]) > 0)) return;
        if (C.note !== -1 && String(r[C.note] || '').indexOf(TONG_BILL_MARK) !== -1) return;   // 포워더 청구 금액으로 확정된 줄은 요율표로 덮어쓰지 않음
        const pF = !!(fP[i] && fP[i][0]), qF = !!(fQ[i] && fQ[i][0]);
        let ym = ymOfRow(r), pOnly = false;
        if (!ym || ym < LOGI_TONG_PRICE_FROM) {
          // 원본월(A)이 9월~인데 ATD가 그 전 달이거나 비어 있는 줄(YEAR 1900 등): P가 깨진 수식/빈칸일 때만 채움 (값이 있으면 기존 값 유지)
          const am = C.src !== -1 ? String(r[C.src] || '').match(/(\d{1,2})\s*월/) : null;
          const pBlankOrF = C.pu !== -1 && (pF || r[C.pu] === '' || r[C.pu] === null || logiNum_(r[C.pu]) === null);
          if (!am || !pBlankOrF) return;
          const y = Number(r[C.year]) > 2000 ? Number(r[C.year]) : Number((dYm(C.ata !== -1 ? r[C.ata] : '') || LOGI_TONG_PRICE_FROM).slice(0, 4));
          const srcYm = y + '-' + ('0' + am[1]).slice(-2);
          if (srcYm < LOGI_TONG_PRICE_FROM) return;
          ym = ym || dYm(C.atd !== -1 ? r[C.atd] : '') || dYm(C.ata !== -1 ? r[C.ata] : '') || srcYm;   // 요율 달 = ATD월 (없으면 ATA월 → 원본월)
          pOnly = true;
        }
        const pOk = C.pu !== -1, qOk = C.qu !== -1 && !pOnly;
        const fw = String(r[C.fwd]).trim(), pol = tongNormPort_(r[C.pol]), pod = tongNormPort_(r[C.pod]), size = tongNormSize_(r[C.size]);
        const isLcl = /LCL/i.test(String(r[C.size] || ''));
        const s = (!pOk || isLcl) ? null : seaOf(fw, pol, pod, size, ym, String(r[C.div] || ''));
        let newA = null, aHow = '';
        if (isLcl && C.pa !== -1) {
          const aF = !!(fA[i] && fA[i][0]), curA = logiNum_(r[C.pa]);
          if (aF || !(curA > 0)) { const la = lclAmount(r, i, fw, pol, pod, ym); if (la && (aF || la.val !== curA)) { newA = la.val; aHow = la.how; } }
        }
        const q = qOk && C.origin !== -1 ? inlandOf(r[C.origin], pol, size, ym, r[C.pod]) : null;   // 국내 출하만 값이 나옴
        const curP = pF ? null : logiNum_(r[C.pu]), curQ = C.qu !== -1 && !qF ? logiNum_(r[C.qu]) : null;   // 수식 칸은 값으로 바꿔야 하므로 항상 변경 대상
        // 요율표에 없는 구간인데 P가 깨진 수식(#REF!)이면 수식을 지워 빈칸으로 (금액 열 #REF! 방지, 요율 추가 후 다음 실행 때 채워짐)
        const newP = s ? ((pF || s.val !== curP) ? s.val : null) : (pF ? '' : null), newQ = q && (qF || q.val !== curQ) ? q.val : null;
        if (newP !== null || newQ !== null || newA !== null) fills.push({ i: i, p: newP, q: newQ, a: newA, oldP: curP, oldQ: curQ,
          label: [ym, fw, String(r[C.pol]).trim() + ' → ' + String(r[C.pod]).trim(), String(r[C.size]).trim(), C.origin !== -1 ? r[C.origin] : ''].join(' · ') +
            (s && s.viaPol ? ' (' + s.viaPol + ' 요율 사용)' : '') + (aHow ? ' (LCL 금액 · ' + aHow + ')' : '') });
      });
    }

    // 로그
    L((dryRun ? '[미리보기 — 시트에 쓰지 않음] ' : '[반영 완료] ') + '[통합] 자동 채우기 — 줄 추가 ' + LOGI_TONG_AUTO_FROM + '~ · 단가 새 기준 ' + LOGI_TONG_PRICE_FROM + '~ (ATD 기준, 그 전 달은 기존 값 유지)');
    L('   요율표: 해상 [' + LOGI_RATE_SHEET + '] · 내륙 [' + IR.sheet + '] ' + IR.recs.length + '개 단가 (국내 출하만 · 부산 미국·캐나다향=북항, 그 외=신항)');
    perSrc.forEach(x => L('   · ' + x));
    const byM = {}; conts.forEach(c => { byM[c.ym + ' ' + c.fwd] = (byM[c.ym + ' ' + c.fwd] || 0) + 1; });
    L('   트래킹 월·포워더별 대수: ' + JSON.stringify(byM));
    let noP = 0, noQ = 0;
    const addSum = {};
    adds.forEach(c => {
      const pr = priceOf(c); if (pr.p === null) noP++; if (pr.q === null && pr.inlandNeeded) noQ++;
      const k = [c.ym, c.fwd, c.rawPol + ' → ' + c.rawPod, c.size + "'", c.origin].join(' · ');
      addSum[k] = addSum[k] || { n: 0, pr: pr }; addSum[k].n++;
    });
    L('   ▶ 새 줄 ' + adds.length + '줄 (컨테이너 1대 = 1줄) · 기존 줄 단가 변경 ' + fills.length + '줄');
    Object.keys(addSum).slice(0, 60).forEach(k => {
      const x = addSum[k];
      L('     추가 ' + k + ' : ' + x.n + '대 · 해상 ' + (x.pr.p !== null ? '$' + x.pr.p + (x.pr.pYm !== k.slice(0, 7) ? '(' + x.pr.pYm + ' 요율)' : '') : '⚠없음') +
        ' · 내륙 ' + (x.pr.q !== null ? x.pr.q.toLocaleString() + '(' + x.pr.term + ')' : (x.pr.inlandNeeded ? '⚠없음' : '해당 없음')));
    });
    if (Object.keys(addSum).length > 60) L('     … 외 ' + (Object.keys(addSum).length - 60) + '묶음');
    fills.slice(0, 40).forEach(f => L('     단가 ' + sheetRow(f.i) + '행 ' + f.label + ' : ' +
      (f.p === '' ? '해상 요율 없음 → 깨진 수식 지움(빈칸)' : f.p !== null ? '해상 ' + (f.oldP === null ? '(빈칸)' : '$' + f.oldP) + ' → $' + f.p : '') +
      (f.q !== null ? ' 내륙 ' + (f.oldQ === null ? '(빈칸)' : f.oldQ.toLocaleString()) + ' → ' + f.q.toLocaleString() : '') +
      (f.a !== null && f.a !== undefined ? ' Ocean 금액(LCL) → USD ' + f.a.toLocaleString() : '')));
    if (fills.length > 40) L('     … 외 ' + (fills.length - 40) + '줄');

    // 쓰기
    if (!dryRun) {
      // 단가 쓰기: 바뀌는 첫 줄~끝 줄 구간을 한 번에. 안 바뀌는 칸은 원래 수식/값 그대로 다시 씀
      [['p', C.pu], ['q', C.qu], ['a', C.pa]].forEach(pair => {
        const key = pair[0], col = pair[1];
        const ch = fills.filter(f => f[key] !== null && f[key] !== undefined);
        if (col === -1 || !ch.length) return;
        const i0 = Math.min.apply(null, ch.map(f => f.i)), i1 = Math.max.apply(null, ch.map(f => f.i));
        const rng = dst.getRange(sheetRow(i0), col + 1, i1 - i0 + 1, 1);
        const fs = rng.getFormulas(), vs = rng.getValues();
        const out = vs.map((r, k) => [fs[k][0] ? fs[k][0] : r[0]]);
        ch.forEach(f => { out[f.i - i0][0] = f[key]; });
        rng.setValues(out);
      });
      if (adds.length) {
        let tIdx = -1;
        for (let i = body.length - 1; i >= 0; i--) if (isData(body[i])) { tIdx = i; break; }
        const tFormulas = dst.getRange(sheetRow(tIdx), 1, 1, width).getFormulasR1C1()[0];
        [C.pu, C.qu, C.origin].forEach(c => { if (c !== -1) tFormulas[c] = ''; });   // 단가·출하처는 값으로 (수식 복사 안 함)
        const startRow = sheetRow(tIdx) + 1;
        const values = adds.map(c => {
          const out = new Array(width).fill('');
          const put = (col, val) => { if (col !== -1 && !tFormulas[col]) out[col] = val; };
          const rk = c.fwd + '|' + c.pol + '|' + c.pod, m = +c.ym.slice(5);
          const polD = top(disp.pol[c.pol]) || c.rawPol, podD = top(disp.pod[c.pod]) || c.rawPod;
          put(C.src, m + '월'); put(C.key, podD + polD + c.fwd); put(C.fwd, c.fwd); put(C.div, c.div);
          put(C.year, +c.ym.slice(0, 4)); put(C.month, m); put(C.pol, polD); put(C.pod, podD);
          put(C.size, top(disp.size[c.size]) || (c.size + "'")); put(C.qty, 1);
          put(C.atd, c.atd); put(C.ata, c.ata || '');
          const podCh = channelOfPod_(c.rawPod || c.pod);
          let big = top(routeBig[rk]), mid = top(routeMid[rk]);
          if (!big) big = (LOGI_BIG_APPLIANCE_FWD_RE.test(c.fwd) && LOGI_BIG_APPLIANCE_CH.indexOf(podCh) !== -1) ? LOGI_HOMECARE_BIZ : '환경가전';
          if (!mid) mid = LOGI_POD_CH_OVERRIDE[podCh] || (big === LOGI_HOMECARE_BIZ ? podCh + ' HC' : (LOGI_CH_MAIN_COUNTRY.indexOf(podCh) !== -1 ? podCh : '기타 시판'));
          put(C.big, big); put(C.mid, mid); put(C.nation, top(podNation[c.pod]) || podCh);
          const pr = priceOf(c);
          if (pr.p !== null) put(C.pu, pr.p);
          if (pr.q !== null) put(C.qu, pr.q);
          put(C.origin, c.origin);
          return out;
        });
        dst.getRange(startRow, 1, values.length, width).setValues(values);
        tFormulas.forEach((f, col) => { if (f) dst.getRange(startRow, col + 1, values.length, 1).setFormulaR1C1(f); });   // 금액 등 수식 열은 위 줄 수식 그대로
        dst.getRange(startRow, 1, values.length, width).setBackground(LOGI_TONG_AUTO_COLOR);
      }
    }
    const msg = '[통합] 자동 채우기' + (dryRun ? '(미리보기)' : '') + ': 새 줄 ' + adds.length + ' · 단가 변경 ' + fills.length +
      (noP ? ' · 해상 단가 없는 새 줄 ' + noP : '') + (noQ ? ' · 내륙 단가 없는 새 줄 ' + noQ : '');
    L(msg);
    return { added: adds.length, filled: fills.length, message: msg };
  } finally {
    lock.releaseLock();
  }
}

/**
 * 점검용(시트에 쓰지 않음): 어느 달 물량이 [통합]·화면까지 오는지 단계별로 추적한다.
 *   ① 포워더 메일   — 포워더별 가장 최근 트래킹 메일 날짜·첨부 (Code.gs TRACKING_SOURCES 검색 조건 그대로)
 *   ② 트래킹 파일   — 6개 탭에서 그 달(Lading Month, 없으면 ETD/ATD) 컨테이너 수
 *   ③ [통합] 탭     — 그 달 컨테이너가 [통합]에 들어와 있는지, 빠진 컨테이너 예시
 *   ④ 화면 집계     — readCostRows_가 그 달로 읽은 줄 수·물량
 * 실행: Apps Script에서 debugTongMonth 선택 후 ▶ (기본 = 이번 달). 다른 달은 debugTongMonthOf('2026-09')처럼.
 */
function debugTongMonth() { debugTongMonthOf(Utilities.formatDate(new Date(), 'Asia/Seoul', 'yyyy-MM')); }

function debugTongMonthOf(ym) {
  const year = Number(ym.slice(0, 4));
  const L = s => Logger.log(s);
  const ymOfRow = (row, cols) => {
    for (let i = 0; i < cols.length; i++) { const y = logiYmWithYear_(row[cols[i]], year); if (y) return y; }
    return '';
  };
  L('════════ ' + ym + ' 물량 점검 ════════');

  // ① 메일
  L('① 포워더 메일 (가장 최근 엑셀 첨부 메일)');
  if (typeof TRACKING_SOURCES !== 'undefined') TRACKING_SOURCES.forEach(src => {
    if (src.id === 'hansol_import') return;
    try {
      const q = 'from:(' + src.fromQuery + ') subject:(' + src.subjectHas + ') has:attachment (filename:xlsx OR filename:xls OR filename:xlsm)';
      let f = findLatestMessageWithAttachment_(GmailApp.search(q, 0, 20));
      if (src.fallbackQuery) {
        const alt = findLatestMessageWithAttachment_(GmailApp.search(src.fallbackQuery, 0, 20));
        if (alt && (!f || alt.message.getDate() > f.message.getDate())) f = alt;
      }
      if (!f) { L('   ✗ ' + src.label + '[' + src.id + ']: 조건에 맞는 메일 없음 — 발신자/제목이 바뀌었거나 첨부가 링크로 옴'); return; }
      const age = Math.floor((Date.now() - f.message.getDate().getTime()) / 86400000);
      L('   ' + (age > 7 ? '⚠' : '✓') + ' ' + src.label + '[' + src.id + ']: ' + Utilities.formatDate(f.message.getDate(), 'Asia/Seoul', 'yyyy-MM-dd HH:mm') +
        ' (' + age + '일 전) "' + f.message.getSubject() + '" · 첨부 ' + f.attachments.map(a => a.getName()).join(', '));
    } catch (e) { L('   ✗ ' + src.label + ': 검색 오류 ' + e.message); }
  });

  // ② 트래킹 파일
  L('② 트래킹 파일 탭별 ' + ym + ' 컨테이너');
  const srcSs = SpreadsheetApp.openById(LOGI_TRACKING_SRC_ID);
  try { L('   파일 "' + srcSs.getName() + '" 마지막 수정 ' + Utilities.formatDate(DriveApp.getFileById(LOGI_TRACKING_SRC_ID).getLastUpdated(), 'Asia/Seoul', 'yyyy-MM-dd HH:mm')); } catch (e) {}
  const trackCntr = {};
  LOGI_TONG_SOURCES.forEach(src => {
    const sh = srcSs.getSheetByName(src.sheet) || srcSs.getSheets().find(s => src.re.test(s.getName()) && !/수입|상품구매/.test(s.getName()));
    if (!sh) { L('   ✗ ' + src.sheet + ': 탭 없음'); return; }
    const sv = sh.getRange(1, 1, Math.max(sh.getLastRow(), 1), Math.max(sh.getLastColumn(), 1)).getValues();
    const hr = logiFindTongHeader_(sv);
    if (hr === -1) { L('   ✗ [' + sh.getName() + ']: CNTR NO. 헤더 없음'); return; }
    const k = sv[hr].map(logiHdrKey_);
    const cC = k.indexOf('CNTRNO');
    const dateCols = ['LADINGMONTH', 'ETD', 'ATD'].map(x => k.indexOf(x)).filter(c => c !== -1);
    let cur = null, n = 0, months = {}, sample = '';
    for (let r = hr + 1; r < sv.length; r++) {
      const row = sv[r];
      if (dateCols.some(c => row[c] !== '' && row[c] !== null)) cur = row;
      const cn = String(row[cC] || '').trim();
      if (!cn) continue;
      const y = ymOfRow(row, dateCols) || (cur ? ymOfRow(cur, dateCols) : '');
      months[y || '(년월 없음)'] = (months[y || '(년월 없음)'] || 0) + 1;
      if (y === ym) { n++; trackCntr[cn.toUpperCase()] = sh.getName(); }
      if (!sample && cur && dateCols.length) sample = JSON.stringify(cur[dateCols[0]]);
    }
    const recent = Object.keys(months).sort().slice(-4).map(m => m + ':' + months[m]).join(', ');
    L('   ' + (n ? '✓' : '⚠') + ' [' + sh.getName() + '] ' + ym + ' 컨테이너 ' + n + '대 · 최근 월 분포 ' + recent + ' · 년월 열 원문 예 ' + sample);
  });

  // ③ [통합]
  L('③ [통합] 탭');
  const ss = SpreadsheetApp.openById(LOGI_SPREADSHEET_ID);
  const tong = ss.getSheetByName(LOGI_TONG_SHEET);
  if (!tong) { L('   ✗ [통합] 탭 없음'); return; }
  const tv = tong.getRange(1, 1, Math.max(tong.getLastRow(), 1), Math.max(tong.getLastColumn(), 1)).getValues();
  const th = logiFindTongHeader_(tv);
  if (th === -1) { L('   ✗ [통합]에서 CNTR NO. 헤더를 못 찾음'); return; }
  const tk = tv[th].map(logiHdrKey_), tC = tk.indexOf('CNTRNO');
  const inTong = {};
  tv.slice(th + 1).forEach(r => { const c = String(r[tC] || '').trim().toUpperCase(); if (c) inTong[c] = 1; });
  const missing = Object.keys(trackCntr).filter(c => !inTong[c]);
  L('   트래킹 ' + ym + ' 컨테이너 ' + Object.keys(trackCntr).length + '대 중 [통합]에 있음 ' + (Object.keys(trackCntr).length - missing.length) + '대, 없음 ' + missing.length + '대' +
    (missing.length ? ' (예: ' + missing.slice(0, 5).map(c => c + '@' + trackCntr[c]).join(', ') + ') → syncTongFromTracking() 실행 필요' : ''));

  // ④ 화면 집계
  L('④ 화면 집계 (readCostRows_)');
  const w = [], dg = [];
  const rows = readCostRows_(ss, w, dg).filter(r => r.ym === ym);
  const feu = rows.reduce((s, r) => s + r.cntr, 0);
  L('   ' + ym + ' 줄 ' + rows.length + '개 · 물량 ' + Math.round(feu * 100) / 100 + ' FEU · 물류비 ' + Math.round(rows.reduce((s, r) => s + r.cost, 0) * 100) / 100 + ' 백만원');
  dg.forEach(x => L('   [' + x.sheet + '] 읽은 줄 ' + x.rows + ' · 년월 못 읽어 빠진 줄 ' + (x.noYm || 0) + ' · 열 ' + JSON.stringify(x.cols)));
  w.forEach(x => L('   ⚠ ' + x));
  L('════════ 판정 ════════');
  L(!Object.keys(trackCntr).length ? '→ ②에서 막힘: 트래킹 파일에 ' + ym + ' 컨테이너가 없음. ①의 메일 날짜를 보고 메일 반영(importTrackingReportsNow)부터 확인'
    : missing.length ? '→ ③에서 막힘: [통합]으로 안 넘어옴. syncTongFromTracking() 실행 후 다시 점검'
    : !rows.length ? '→ ④에서 막힘: [통합]에는 있는데 화면이 못 읽음(위 "년월 못 읽어 빠진 줄"/열 인식 확인)'
    : '→ 단계별로 정상. 화면에 안 보이면 새 버전 배포 여부 확인');
}

/**
 * 점검용(시트에 쓰지 않음): [통합]에서 어떤 국가명(중분류) 줄이 화면에 어떻게 잡히는지 한 줄씩 보여준다.
 * 실행: debugChannel (기본 '기타 시판') — 다른 이름은 debugChannelOf('미국 방판')처럼.
 */
function debugChannel() { debugChannelOf('기타 시판'); }

function debugChannelOf(name) {
  const diag = [];
  diag.trace = new RegExp(String(name).replace(/\s/g, '').replace(/[.*+?^${}()|[\]\\]/g, '\\$&'), 'i');
  const w = [];
  const rows = readCostRows_(SpreadsheetApp.openById(LOGI_SPREADSHEET_ID), w, diag);
  const tr = diag.traced || [];
  Logger.log('[통합]에서 "' + name + '" 글자가 들어간 줄 ' + tr.length + '개');
  const byYm = {};
  tr.forEach(t => {
    if (t.ok) { const k = t.ym + ' → 국가명 "' + t.ch + '" / ' + t.biz; byYm[k] = byYm[k] || { n: 0, q: 0 }; byYm[k].n++; byYm[k].q += t.물량 || 0; }
  });
  Object.keys(byYm).sort().forEach(k => Logger.log('   ✓ ' + k + ' : ' + byYm[k].n + '줄, 물량 ' + Math.round(byYm[k].q * 100) / 100));
  const dropped = tr.filter(t => !t.ok);
  if (dropped.length) {
    Logger.log('   ✗ 화면에서 빠진 줄 ' + dropped.length + '개:');
    dropped.slice(0, 20).forEach(t => Logger.log('      시트 ' + t.sheetRow + '행 — ' + t.drop));
  }
  const shown = {};
  rows.filter(r => r.ch === name).forEach(r => { shown[r.ym] = (shown[r.ym] || 0) + r.cntr; });
  Logger.log('화면 국가명 "' + name + '" 월별 물량: ' + JSON.stringify(shown));
}

/**
 * 검산용(시트에 쓰지 않음): 8·9월 국가명별 FEU·물류비를 세 가지로 나란히 비교한다.
 *   화면      = 웹앱이 실제로 보여주는 값(readCostRows_)
 *   원본 검산 = [통합] 셀을 그대로 더한 값: Σ J열 물량, Σ P×J(해상), Σ Q×J(내륙)
 *               → J·Lading Month가 비어 있는 줄은 넣지 않음(화면은 컨테이너 1대·ETD로 보정해서 넣음)
 *   Looker    = 처음 받은 Looker "해상 물류" 화면(2025년) 값. 2025년일 때만 비교
 * 실행: debugCheckMonths (데이터가 있는 가장 최근 해의 8·9월). 다른 달은 debugCheckMonthsOf(['2025-08','2025-09']).
 */
const LOOKER_REF_2025 = {   // [FEU, 물류비 백만원] (FEU = 대수 × 규격 환산) — Looker "법인 별 수출입 물동량/물류비" 표
  '2025-08': { '말련': [173, 290], '미국 시판': [24, 70], '미국 방판': [6, 19], '태국': [63, 95], '인니': [10, 19], '베트남': [0, 0],
    '기타 시판': [59, 51], '말련 HC': [108, 183], '태국 HC': [15, 15], '전체': [457, 742] },
  '2025-09': { '말련': [185, 325], '미국 시판': [6, 22], '미국 방판': [12, 35], '태국': [94, 142], '인니': [17, 32], '베트남': [4, 7],
    '기타 시판': [94, 81], '말련 HC': [70, 127], '태국 HC': [11, 9], '전체': [491, 779] }
};

function debugCheckMonths() {
  const rows = readCostRows_(SpreadsheetApp.openById(LOGI_SPREADSHEET_ID), [], []);
  const years = {};
  rows.forEach(r => { if (r.m === 8 || r.m === 9) years[r.y] = 1; });
  const y = Object.keys(years).sort().pop() || String(new Date().getFullYear());
  debugCheckMonthsOf([y + '-08', y + '-09']);
}

function debugCheckMonthsOf(yms) {
  const ss = SpreadsheetApp.openById(LOGI_SPREADSHEET_ID);
  const r2 = x => Math.round(x * 100) / 100;
  const L = s => Logger.log(s);

  // ── 화면 값
  const scr = {};
  readCostRows_(ss, [], []).forEach(r => {
    if (yms.indexOf(r.ym) === -1) return;
    const k = r.ym + '|' + r.ch, t = scr[k] = scr[k] || { f: 0, c: 0, s: 0, i: 0 };
    t.f += r.cntr; t.c += r.cost; t.s += r.sea; t.i += r.inland;
  });

  // ── 원본 검산: [통합] 셀 그대로
  const sh = ss.getSheetByName(LOGI_TONG_SHEET);
  const v = sh.getRange(1, 1, sh.getLastRow(), sh.getLastColumn()).getValues();
  const h = logiFindHeader_(v, COST_ROLES, ['ym']);
  const midCol = v[h.rowIdx].findIndex(x => /중분류/.test(String(x || '')));
  const tq = logiColIdx_(LOGI_TONG_COL.qty), tp = logiColIdx_(LOGI_TONG_COL.seaUnit), ti = logiColIdx_(LOGI_TONG_COL.inlandUnit);
  const tsz = logiColIdx_(LOGI_TONG_COL.size);
  const year = logiYearOfSheet_(sh.getName(), v.slice(0, h.rowIdx));
  const hdr = v[h.rowIdx].map(logiNorm_);
  const cSeaAmt = hdr.findIndex(x => LOGI_TONG_AMT.sea.test(x)), cInAmt = hdr.findIndex(x => LOGI_TONG_AMT.inland.test(x)), cTotAmt = hdr.findIndex(x => LOGI_TONG_AMT.total.test(x));
  const cAtd = hdr.findIndex(x => /^ATD/.test(x)), cYear = h.col.year;
  let yearMismatch = 0; const yearMismatchEx = [];
  const won = u => (Math.abs(u) >= LOGI_KRW_UNIT_MIN ? u : u * LOGI_TONG_FX);
  const raw = {};
  let skippedNoQty = 0, skippedNoYm = 0;
  const cDate = logiTongDateCol_(v[h.rowIdx]);
  const noDateByMonth = {};
  for (let r = h.rowIdx + 1; r < v.length; r++) {
    const row = v[r];
    const q = logiNum_(row[tq]);
    const ym = logiTongRowYm_(row, cDate, h.col.ym, h.col.year, year);   // 화면과 같은 기준(ATD)
    if (ym === null) {   // 출항 전: MONTH 열 기준 몇 월분인지만 기록
      const my = logiTongRowYm_(row, -1, h.col.ym, h.col.year, year);
      if (my && yms.indexOf(my) !== -1) noDateByMonth[my] = (noDateByMonth[my] || 0) + (q || 0);
      continue;
    }
    if (q === null) { if (ym && yms.indexOf(ym) !== -1) skippedNoQty++; continue; }
    if (!ym) { skippedNoYm++; continue; }
    if (yms.indexOf(ym) === -1) continue;
    const ch = midCol !== -1 && String(row[midCol] || '').trim() ? logiCanonCh_(row[midCol]) : '(중분류 빈칸)';
    const k = ym + '|' + ch, t = raw[k] = raw[k] || { f: 0, c: 0, s: 0, i: 0 };
    const su = logiNum_(row[tp]), iu = logiNum_(row[ti]);
    let s = su !== null ? won(su) * q / 1e6 : 0, i = iu !== null ? won(iu) * q / 1e6 : 0;
    if (cSeaAmt !== -1 || cInAmt !== -1) { s = (logiNum_(row[cSeaAmt]) || 0) / 1e6; i = (logiNum_(row[cInAmt]) || 0) / 1e6; }
    if (cAtd !== -1 && cYear !== undefined) {
      const ad = logiParseDate_(row[cAtd]);
      if (ad && Number(row[cYear]) && ad.getFullYear() !== Number(row[cYear]) && Math.abs(ad.getMonth() + 1 - Number(String(ym).slice(5))) < 2) {
        yearMismatch++; if (yearMismatchEx.length < 5) yearMismatchEx.push((r + 1) + '행 YEAR ' + row[cYear] + ' / ATD ' + Utilities.formatDate(ad, 'Asia/Seoul', 'yyyy-MM-dd'));
      }
    }
    t.n = (t.n || 0) + q; t.f += q * logiFeuFactor_(row[tsz]); t.s += s; t.i += i; t.c += s + i;
  }

  L('환율 ' + LOGI_TONG_FX + ' (단가 ' + LOGI_KRW_UNIT_MIN.toLocaleString() + ' 이상은 원화로 보고 환율 미적용) · 물류비 단위 백만원');
  yms.forEach(ym => {
    const ref = LOOKER_REF_2025[ym];
    const chs = {};
    Object.keys(scr).concat(Object.keys(raw)).forEach(k => { if (k.indexOf(ym + '|') === 0) chs[k.slice(ym.length + 1)] = 1; });
    if (ref) Object.keys(ref).forEach(c => { if (c !== '전체') chs[c] = 1; });
    const order = Object.keys(chs).sort((a, b) => lgRankCh_(a) - lgRankCh_(b) || a.localeCompare(b, 'ko'));
    L('════════ ' + ym + ' ════════');
    L('국가명 | 대수(J) | FEU 화면 / 원본 검산' + (ref ? ' / Looker' : '') + ' | 물류비 화면 / 원본 검산' + (ref ? ' / Looker' : '') + ' | 화면 해상+내륙');
    const tot = { sf: 0, rf: 0, sc: 0, rc: 0, n: 0 };
    order.forEach(c => {
      const a = scr[ym + '|' + c] || { f: 0, c: 0, s: 0, i: 0 }, b = raw[ym + '|' + c] || { f: 0, c: 0 };
      const lk = ref && ref[c];
      tot.sf += a.f; tot.rf += b.f; tot.sc += a.c; tot.rc += b.c; tot.n += b.n || 0;
      const mark = (Math.abs(a.f - b.f) > 0.01 || Math.abs(a.c - b.c) > 0.01) ? ' ⚠화면≠원본' : '';
      const mark2 = lk && Math.abs(a.f - lk[0]) > 0.5 ? ' ⚠Looker와 FEU 차이 ' + r2(a.f - lk[0]) : '';
      L('  ' + c + ' | ' + r2(b.n || 0) + '대 | ' + r2(a.f) + ' / ' + r2(b.f) + (ref ? ' / ' + (lk ? lk[0] : '-') : '') +
        ' | ' + r2(a.c) + ' / ' + r2(b.c) + (ref ? ' / ' + (lk ? lk[1] : '-') : '') +
        ' | ' + r2(a.s) + '+' + r2(a.i) + mark + mark2);
    });
    L('  전체 | ' + r2(tot.n) + '대 | ' + r2(tot.sf) + ' / ' + r2(tot.rf) + (ref ? ' / ' + ref['전체'][0] : '') + ' | ' + r2(tot.sc) + ' / ' + r2(tot.rc) + (ref ? ' / ' + ref['전체'][1] : ''));
  });
  // 시트 자체 요약표(Z "월별 물량" / AA "물량합")와 대조
  const cMon = hdr.findIndex(x => /월별\s*물량/.test(x)), cSum = hdr.findIndex(x => /물량합/.test(x));
  if (cMon !== -1 && cSum !== -1) {
    const sheetSum = {};
    v.slice(h.rowIdx + 1).forEach(row => { const mm = String(row[cMon] || '').match(/^(\d{1,2})\s*월$/); if (mm) sheetSum[+mm[1]] = logiNum_(row[cSum]); });
    yms.forEach(ym => {
      const mo = +ym.slice(5), mine = Object.keys(raw).filter(k => k.indexOf(ym + '|') === 0).reduce((a, k) => a + (raw[k].n || 0), 0);
      L('시트 요약표(MONTH 기준일 수 있음) ' + mo + '월 물량합 ' + (sheetSum[mo] === undefined ? '-' : sheetSum[mo]) + ' vs 원본 검산 대수 ' + r2(mine) +
        (sheetSum[mo] !== undefined && Math.abs(sheetSum[mo] - mine) > 0.01 ? ' ⚠ 차이 ' + r2(mine - sheetSum[mo]) + ' (요약표는 연도 구분 없이 MONTH만 셀 수 있음)' : ' ✓'));
    });
  }
  if (yearMismatch) L('⚠ YEAR 열과 ATD 연도가 다른 줄 ' + yearMismatch + '개 (예: ' + yearMismatchEx.join(', ') + ') → 이 줄은 YEAR 기준 다른 해로 집계됨');
  if (cDate !== -1) L('년월 기준 = ATD(출항일). 아직 ATD가 없어 뺀 물량(MONTH 열 기준 월): ' + JSON.stringify(noDateByMonth) + ' — 출항하면 그 달로 들어감');
  L('원본 검산에서 뺀 줄: J열 물량 빈칸 ' + skippedNoQty + '줄(화면은 컨테이너 1대로 셈) · Lading Month 못 읽음 ' + skippedNoYm + '줄(화면은 ETD로 보정)');
  L('※ 화면 = 원본이면 계산식은 정확. 차이가 나면 ⚠ 줄이 위 보정(J 빈칸·ETD) 때문인지 확인. Looker와의 차이는 원본 데이터 자체 차이.');
}
function lgPrevYmGs_(ym) { const y = +ym.slice(0, 4), m = +ym.slice(5, 7); return m === 1 ? (y - 1) + '-12' : y + '-' + ('0' + (m - 1)).slice(-2); }
function lgRankCh_(c) { const i = LOGI_CH_CANON.indexOf(c); return i === -1 ? 99 : i; }

/**
 * [통합] 중분류 빈칸 채우기.
 *   1) previewTongMidBlanks() — 시트에 쓰지 않고 "몇 행을 무엇으로 채울지"만 로그로 보여줌 (먼저 실행)
 *   2) fillTongMidBlanks()    — 실제로 채움. 채운 칸은 연노랑 배경 + 메모("자동 채움: 근거")로 표시 → 나중에 확인·수정 가능
 * 채우는 근거(위에서부터 먼저 맞는 것):
 *   ① 같은 POL→POD 경로의 기존 중분류 중 80% 이상이 같은 값이면 그 값
 *   ② 같은 POD의 기존 중분류 중 80% 이상이 같은 값이면 그 값
 *   ③ POD 국가: 말련·태국·인니·베트남은 그 이름(KCI·LX판토스로 말련·태국 가는 건은 "말련 HC"/"태국 HC"),
 *      그 외 나라는 "기타 시판"
 *   미국행은 E열 담당자: 이은별 = 미국 방판, 정아현 = 미국 시판 (그 외 담당자면 비워두고 로그에 따로 보여줌)
 */
const LOGI_MID_FILL_SHARE = 0.8;
const LOGI_MID_FILL_COLOR = '#FFF4CC';

function previewTongMidBlanks() { return tongMidBlanks_(true); }
function fillTongMidBlanks() { return tongMidBlanks_(false); }

function tongMidBlanks_(dryRun) {
  const sh = SpreadsheetApp.openById(LOGI_SPREADSHEET_ID).getSheetByName(LOGI_TONG_SHEET);
  if (!sh) throw new Error('[통합] 탭 없음');
  const v = sh.getRange(1, 1, sh.getLastRow(), sh.getLastColumn()).getValues();
  const h = logiFindHeader_(v, COST_ROLES, ['ym']);
  if (!h) throw new Error('[통합] 헤더를 못 찾음');
  const midCol = v[h.rowIdx].findIndex(x => /중분류/.test(String(x || '')));
  if (midCol === -1) throw new Error('[통합]에 "중분류" 열이 없음');
  const cPol = h.col.pol, cPod = h.col.pod, cFwd = logiColIdx_(LOGI_TONG_COL.fwd), cQty = logiColIdx_(LOGI_TONG_COL.qty);
  const cell = (row, c) => c === undefined || c === -1 ? '' : String(row[c] == null ? '' : row[c]).trim().toUpperCase();

  // 기존 중분류 분포: 경로별 / POD별
  const byRoute = {}, byPod = {};
  const add = (m, k, val) => { if (!k) return; m[k] = m[k] || {}; m[k][val] = (m[k][val] || 0) + 1; };
  v.slice(h.rowIdx + 1).forEach(row => {
    const mid = String(row[midCol] || '').trim();
    if (!mid) return;
    const canon = logiCanonCh_(mid);
    add(byRoute, cell(row, cPol) + '>' + cell(row, cPod), canon);
    add(byPod, cell(row, cPod), canon);
  });
  const pick = m => {
    if (!m) return null;
    const tot = Object.keys(m).reduce((s, k) => s + m[k], 0);
    const top = Object.keys(m).sort((a, b) => m[b] - m[a])[0];
    return { val: top, share: m[top] / tot, mix: Object.keys(m).map(k => k + ' ' + m[k]).join(', ') };
  };

  const fills = [], undecided = [], summary = {};
  for (let r = h.rowIdx + 1; r < v.length; r++) {
    const row = v[r];
    if (String(row[midCol] || '').trim()) continue;
    const pod = cell(row, cPod);
    // 데이터가 없는 줄(물량·POD 모두 빈칸)은 건너뜀
    if (!pod && (row[cQty] === '' || row[cQty] === null)) continue;
    let val = '', why = '';
    const rt = pick(byRoute[cell(row, cPol) + '>' + pod]);
    const pd = pick(byPod[pod]);
    const podCh = pod ? channelOfPod_(pod) : '';
    const usByOwner = podCh === '미국' ? logiUsChByOwner_(row[logiColIdx_(LOGI_US_OWNER_COL)]) : '';
    if (LOGI_POD_CH_OVERRIDE[podCh]) { val = LOGI_POD_CH_OVERRIDE[podCh]; why = podCh + '행은 ' + val; }
    else if (usByOwner) { val = usByOwner; why = 'E열 담당자 ' + String(row[logiColIdx_(LOGI_US_OWNER_COL)]).trim(); }
    else if (rt && rt.share >= LOGI_MID_FILL_SHARE) { val = rt.val; why = '같은 경로 ' + Math.round(rt.share * 100) + '%'; }
    else if (pd && pd.share >= LOGI_MID_FILL_SHARE) { val = pd.val; why = '같은 POD ' + Math.round(pd.share * 100) + '%'; }
    else {
      const ch = pod ? channelOfPod_(pod) : '';
      const big = LOGI_BIG_APPLIANCE_FWD_RE.test(cell(row, cFwd));
      if (ch === '미국' || !pod) {
        undecided.push((r + 1) + '행 ' + (pod || '(POD 빈칸)') + ' · E열 "' + String(row[logiColIdx_(LOGI_US_OWNER_COL)] || '').trim() + '"' + (rt ? ' · 같은 경로 기존값: ' + rt.mix : pd ? ' · 같은 POD 기존값: ' + pd.mix : ''));
        continue;
      }
      if (LOGI_BIG_APPLIANCE_CH.indexOf(ch) !== -1 && big) { val = ch + ' HC'; why = 'POD 국가 + 포워더(KCI/LX) → 홈케어'; }
      else if (LOGI_CH_MAIN_COUNTRY.indexOf(ch) !== -1) { val = ch; why = 'POD 국가'; }
      else { val = '기타 시판'; why = 'POD 국가(' + ch + ') → 기타 시판'; }
    }
    fills.push({ r: r + 1, val: val, why: why, pod: pod });
    summary[val] = (summary[val] || 0) + 1;
  }

  Logger.log((dryRun ? '[미리보기 — 시트에 쓰지 않음] ' : '[채움 완료] ') + '중분류 빈칸 ' + (fills.length + undecided.length) + '행 중 채움 ' +
    fills.length + '행 · 못 정함 ' + undecided.length + '행');
  Logger.log('채울 값별 행 수: ' + JSON.stringify(summary));
  fills.slice(0, 60).forEach(f => Logger.log('   ' + f.r + '행 ' + f.pod + ' → "' + f.val + '" (' + f.why + ')'));
  if (fills.length > 60) Logger.log('   … 외 ' + (fills.length - 60) + '행');
  if (undecided.length) {
    Logger.log('직접 입력이 필요한 행(시판/방판 등 판단 불가):');
    undecided.slice(0, 60).forEach(u => Logger.log('   ' + u));
  }

  if (!dryRun && fills.length) {
    const colLetter = c => { let s = ''; c++; while (c) { const m = (c - 1) % 26; s = String.fromCharCode(65 + m) + s; c = Math.floor((c - 1) / 26); } return s; };
    const L = colLetter(midCol);
    fills.forEach(f => {
      const rg = sh.getRange(L + f.r);
      rg.setValue(f.val).setBackground(LOGI_MID_FILL_COLOR).setNote('자동 채움: ' + f.why + ' (' + Utilities.formatDate(new Date(), 'Asia/Seoul', 'yyyy-MM-dd') + ')');
    });
  }
  return { filled: dryRun ? 0 : fills.length, planned: fills.length, undecided: undecided.length };
}

/**
 * 점검용(시트에 쓰지 않음): "포트별 요약"(조성원 원장)과 "물류비·물동량"([통합])의 말련 컨테이너 수를 맞춰본다.
 *   A. 포트별 요약   — 원장 일자 탭(작업일) 기준, 말련 5개 포트 c20+c40+기타 (화면과 같은 계산)
 *   B. 명재완 파일   — 같은 기간 실제 작업한 말련 컨테이너 번호 (원장과 컨테이너 단위로 대조하는 기준)
 *   C. [통합]        — POD 말레이시아, Lading Month(없으면 ETD) 기준, 대수(J)·환경가전/홈케어·POL별
 *   D. 컨테이너 대조 — B의 컨테이너가 [통합]에 있는지, 있으면 몇 월로 잡혔는지
 * 실행: debugCompareMalaysia (지난달) 또는 debugCompareMalaysiaOf('2026-09')
 */
function debugCompareMalaysia() {
  const d = new Date(); d.setDate(1); d.setMonth(d.getMonth() - 1);
  debugCompareMalaysiaOf(Utilities.formatDate(d, 'Asia/Seoul', 'yyyy-MM'));
}

function debugCompareMalaysiaOf(ym) {
  const L = s => Logger.log(s);
  const y = +ym.slice(0, 4), m = +ym.slice(5, 7);
  const k0 = y * 10000 + m * 100, k1 = k0 + 99;
  const isMy = p => /^말련/.test(String(p || '')) || /MALAYSIA|KLANG|PENANG|PASIR|KUCHING|KOTA/i.test(String(p || ''));
  L('════════ ' + ym + ' 말련 컨테이너 대조 ════════');

  // A. 포트별 요약 (원장)
  const led = getLedger();
  const byPort = {}; let aTot = 0;
  led.rows.filter(r => r.dateKey >= k0 && r.dateKey <= k1 && isMy(r.port)).forEach(r => {
    const n = r.c20 + r.c40 + r.etc;
    byPort[r.port] = (byPort[r.port] || 0) + n; aTot += n;
  });
  L('A. 포트별 요약(원장, 작업일 기준) 합계 ' + aTot + '대 · ' + JSON.stringify(byPort));

  // B. 명재완 파일 실제 작업 컨테이너
  const parts = led.containerParts || getContainerPartIndex_();
  const bCntr = {};
  parts.forEach(p => {
    const dk = dateKeyOf(p.date);
    if (dk < k0 || dk > k1 || !p.cntr || !isMy(p.port)) return;
    bCntr[String(p.cntr).toUpperCase()] = p.date;
  });
  L('B. 명재완 파일(실제 작업) 말련 컨테이너 ' + Object.keys(bCntr).length + '대 (번호 기준, 중복 제거)');

  // C. [통합]
  const ss = SpreadsheetApp.openById(LOGI_SPREADSHEET_ID);
  const sh = ss.getSheetByName(LOGI_TONG_SHEET);
  const v = sh.getRange(1, 1, sh.getLastRow(), sh.getLastColumn()).getValues();
  const h = logiFindHeader_(v, COST_ROLES, ['ym']);
  const tq = logiColIdx_(LOGI_TONG_COL.qty);
  const year = logiYearOfSheet_(sh.getName(), v.slice(0, h.rowIdx));
  const cntrCol = h.col.cntrNo;
  const tongYmOf = {};   // 컨테이너 → [통합]에서 잡힌 년월
  let cTot = 0, noDateMy = 0; const byPol = {};
  const dateColMy = logiTongDateCol_(v[h.rowIdx]);
  for (let r = h.rowIdx + 1; r < v.length; r++) {
    const row = v[r];
    const pod = h.col.pod !== undefined ? String(row[h.col.pod] || '') : '';
    if (!isMy(pod) && channelOfPod_(pod) !== '말련') continue;
    const ymR = logiTongRowYm_(row, dateColMy, h.col.ym, h.col.year, year);   // ATD 기준 (null = 출항 전)
    if (ymR === null) { const my = logiTongRowYm_(row, -1, h.col.ym, h.col.year, year); if (my === ym) noDateMy += logiNum_(row[tq]) || 0; continue; }
    const cn = cntrCol !== undefined ? String(row[cntrCol] || '').trim().toUpperCase() : '';
    if (cn) tongYmOf[cn] = ymR || '(년월 없음)';
    if (ymR !== ym) continue;
    const q = logiNum_(row[tq]); const n = q === null ? (cn ? 1 : 0) : q;
    cTot += n;
    const pol = h.col.pol !== undefined ? String(row[h.col.pol] || '').trim() || '(POL 빈칸)' : '-';
    byPol[pol] = (byPol[pol] || 0) + n;
  }
  L('C. [통합] POD 말레이시아·ATD ' + ym + ' 대수 합계 ' + cTot + '대 · POL별 ' + JSON.stringify(byPol) +
    (noDateMy ? ' · (MONTH는 ' + ym + '인데 아직 ATD 없는 ' + noDateMy + '대 제외)' : ''));
  L('   ※ 명재완 = 공장 작업일, [통합] = ATD(출항일) → 월말(25일 이후) 작업분은 다음 달 출항으로 넘어갈 수 있음');
  L('   ※ 원장(A·B)은 유구공장(한국) 출하만 → [통합]의 중국·베트남 등 다른 POL 물량(주로 말련 HC)은 원장에 없음');

  // D. 컨테이너 단위 대조 (B 기준) — [통합]에 컨테이너 번호 열이 있어야 가능
  if (cntrCol === undefined) {
    const krTot = Object.keys(byPol).filter(p => /BUSAN|INCHEON|KR|부산|인천|GWANGYANG|PYEONGTAEK/i.test(p)).reduce((a, p) => a + byPol[p], 0);
    const late = Object.keys(bCntr).filter(c => { const mm = String(bCntr[c]).match(/(\d+)일$/); return mm && +mm[1] >= 25; }).length;
    const prevYm = lgPrevYmGs_(ym);
    const pk0 = +prevYm.slice(0, 4) * 10000 + +prevYm.slice(5, 7) * 100;
    const prevLate = {}; parts.forEach(p => { const dk = dateKeyOf(p.date); if (dk >= pk0 + 25 && dk <= pk0 + 31 && p.cntr && isMy(p.port)) prevLate[String(p.cntr).toUpperCase()] = 1; });
    L('D. [통합]에 컨테이너 번호(CNTR NO.) 열이 없어 컨테이너 단위 대조는 불가 → 대수로 비교');
    L('   명재완 ' + ym + ' 작업 ' + Object.keys(bCntr).length + '대 vs [통합] 한국 출발·ATD ' + ym + ' ' + krTot + '대 (차이 ' + (Object.keys(bCntr).length - krTot) + ')');
    L('   월 경계로 설명 가능한 범위: 이번 달 25일 이후 작업 ' + late + '대(다음 달 출항 가능) · 지난달 25일 이후 작업 ' + Object.keys(prevLate).length + '대(이번 달 출항 가능)');
    L('   → 차이가 이 범위를 크게 넘으면 [통합]에 입력되지 않은 컨테이너가 있는 것 (트래킹 메일 → [통합] 자동 추가가 아직 안 되는 상태)');
    L('════════ 요약: 원장 ' + aTot + '대 vs [통합] ' + cTot + '대 (차이 ' + (aTot - cTot) + ') ════════');
    return;
  }
  const inSame = [], inOther = {}, notIn = [];
  Object.keys(bCntr).forEach(cn => {
    const t = tongYmOf[cn];
    if (!t) notIn.push(cn + '(' + bCntr[cn] + ')');
    else if (t === ym) inSame.push(cn);
    else { inOther[t] = inOther[t] || []; inOther[t].push(cn + '(' + bCntr[cn] + ')'); }
  });
  L('D. 명재완 ' + ym + ' 작업 컨테이너 ' + Object.keys(bCntr).length + '대 중');
  L('   · [통합]에서도 ' + ym + ' : ' + inSame.length + '대');
  Object.keys(inOther).sort().forEach(t => L('   · [통합]에서는 ' + t + '로 잡힘 : ' + inOther[t].length + '대 (예: ' + inOther[t].slice(0, 5).join(', ') + ') ← 작업일과 선적월 차이'));
  L('   · [통합]에 아예 없음 : ' + notIn.length + '대' + (notIn.length ? ' (예: ' + notIn.slice(0, 8).join(', ') + ') ← 트래킹 메일에 아직 없거나 [통합] 누락' : ''));
  const bSet = {}; Object.keys(bCntr).forEach(c => { bSet[c] = 1; });
  const tongOnly = Object.keys(tongYmOf).filter(c => tongYmOf[c] === ym && !bSet[c]);
  L('   · 반대로 [통합] ' + ym + '에만 있는 컨테이너 : ' + tongOnly.length + '대 (예: ' + tongOnly.slice(0, 8).join(', ') + ') ← 다른 POL(중국 등)·이전 달 작업분');
  L('════════ 요약: 원장 ' + aTot + '대 vs [통합] ' + cTot + '대 (차이 ' + (aTot - cTot) + ') ════════');
}

/**
 * 역산(시트에 쓰지 않음): 보고서 표(2026년 8·9월)를 [통합]으로 다시 만들어 보고, 어떤 계산 기준이 보고서와 맞는지 찾는다.
 *   조합 = 월 기준(MONTH 열 / ATD 출항 / ATA 도착) × 물량(대수 / FEU 환산) × 물류비(T Total / X 운임+할증료)
 *   → 오차가 작은 순으로 순위, 1등 조합은 보고서와 나란히 표로 출력
 * 실행: debugReverseReport
 */
const REPORT_2026 = {   // [물동량, 물류비(백만원)] — null = 보고서에 "–"
  '2026-08': { '환경가전|말련': [128, 363], '환경가전|미국 시판': [136, 1007], '환경가전|미국 방판': [null, 171], '환경가전|태국': [93, 258],
    '환경가전|인니': [31, 81], '환경가전|베트남': [4, 11], '환경가전|기타 시판': [17, 50], '홈케어|말련': [17, 274], '홈케어|태국': [1, 51], '계': [426, 2339] },
  '2026-09': { '환경가전|말련': [242, 203], '환경가전|미국 시판': [129, 1148], '환경가전|미국 방판': [null, 260], '환경가전|태국': [79, 150],
    '환경가전|인니': [26, 12], '환경가전|베트남': [3, 0], '환경가전|기타 시판': [13, 280], '홈케어|말련': [75, 146], '홈케어|태국': [13, 19], '계': [578, 2218] }
};

function debugReverseReport() {
  const ss = SpreadsheetApp.openById(LOGI_SPREADSHEET_ID);
  const L = s => Logger.log(s);
  const r0 = x => Math.round(x);
  const keyOf = r => r.biz + '|' + String(r.ch).replace(/\s*HC$/, '');
  const cats = Object.keys(REPORT_2026['2026-08']).filter(k => k !== '계');
  const combos = [];
  ['MONTH', 'ATD', 'ATA'].forEach(basis => ['count', 'feu'].forEach(vol => ['T', 'X'].forEach(cost => combos.push({ basis: basis, vol: vol, cost: cost }))));

  const results = combos.map(opt => {
    const diag = []; diag.opt = opt;
    const agg = {};
    readCostRows_(ss, [], diag).forEach(r => {
      if (!REPORT_2026[r.ym]) return;
      const k = r.ym + '|' + (cats.indexOf(keyOf(r)) !== -1 ? keyOf(r) : '보고서에 없는 구분(' + keyOf(r) + ')');
      const t = agg[k] = agg[k] || [0, 0];
      t[0] += r.cntr; t[1] += r.cost;
    });
    let errF = 0, errC = 0;
    Object.keys(REPORT_2026).forEach(ym => cats.forEach(c => {
      const rep = REPORT_2026[ym][c], mine = agg[ym + '|' + c] || [0, 0];
      if (rep[0] !== null) errF += Math.abs(mine[0] - rep[0]);
      errC += Math.abs(mine[1] - rep[1]);
    }));
    return { opt: opt, agg: agg, errF: errF, errC: errC };
  });

  L('════════ 조합별 오차 (8·9월 합, 작을수록 보고서와 비슷) ════════');
  results.slice().sort((a, b) => a.errF - b.errF).forEach((x, i) => {
    L((i + 1) + '. 월=' + x.opt.basis + ' · 물량=' + (x.opt.vol === 'feu' ? 'FEU(20\'=0.5)' : '대수') + ' · 물류비=' + (x.opt.cost === 'X' ? 'X 운임+할증료' : 'T Total') +
      ' → 물동량 오차 ' + r0(x.errF) + ' · 물류비 오차 ' + r0(x.errC) + '백만원');
  });

  const bestF = results.slice().sort((a, b) => a.errF - b.errF)[0];
  const bestC = results.slice().sort((a, b) => a.errC - b.errC)[0];
  [['물동량이 가장 잘 맞는 조합', bestF], ['물류비가 가장 잘 맞는 조합', bestC]].forEach(pair => {
    const x = pair[1];
    L('════════ ' + pair[0] + ': 월=' + x.opt.basis + ' · 물량=' + x.opt.vol + ' · 물류비=' + x.opt.cost + ' ════════');
    L('구분 | 8월 물동량 보고서/웹앱 | 9월 물동량 보고서/웹앱 | 8월 물류비 보고서/웹앱 | 9월 물류비 보고서/웹앱');
    cats.concat(['계']).forEach(c => {
      const cell = (ym, i) => {
        const rep = REPORT_2026[ym][c][i];
        const mine = c === '계' ? Object.keys(x.agg).filter(k => k.indexOf(ym + '|') === 0).reduce((a, k) => a + x.agg[k][i], 0) : (x.agg[ym + '|' + c] || [0, 0])[i];
        const d = rep === null ? '' : (Math.abs(mine - rep) > Math.max(2, rep * 0.05) ? ' ⚠' : ' ✓');
        return (rep === null ? '–' : rep) + '/' + r0(mine) + d;
      };
      L('  ' + c.replace('|', ' ') + ' | ' + cell('2026-08', 0) + ' | ' + cell('2026-09', 0) + ' | ' + cell('2026-08', 1) + ' | ' + cell('2026-09', 1));
    });
    Object.keys(x.agg).filter(k => k.indexOf('보고서에 없는') !== -1).forEach(k => L('  (참고) ' + k + ' : 물동량 ' + r0(x.agg[k][0]) + ' · 물류비 ' + r0(x.agg[k][1])));
  });
  L('※ ⚠ = 5% 넘게 차이. 모든 조합에서 같은 구분이 크게 다르면 기준 문제가 아니라 [통합]에 그 달 데이터가 빠진 것(예: 9월 말련)');
}

/** 처음 한 번 실행: [통합] 자동 채우기를 매일 08시·19시에 (메일 반영 07·18시 직후에도 같이 돔) */
function setupTongSyncTrigger() {
  ScriptApp.getProjectTriggers().forEach(t => { if (t.getHandlerFunction() === 'syncTongFromTracking') ScriptApp.deleteTrigger(t); });
  ScriptApp.newTrigger('syncTongFromTracking').timeBased().everyDays(1).atHour(8).create();
  ScriptApp.newTrigger('syncTongFromTracking').timeBased().everyDays(1).atHour(19).create();
  Logger.log('[통합] 자동 채우기 트리거 등록: 매일 08시, 19시');
}

/** 예전 이름 호환: [통합] 자동 집계 미리보기 */
function debugTongSync() { previewTongFromTracking(); }

// ── ② 물동량·물류비: 물동량 파일의 "통합(1~9월)" 탭 ─────────────────
// 이름이 "통합"으로 시작하는 탭이 있으면 그 탭만 읽는다(월별 탭과 같이 읽으면 두 번 더해지므로).
// 없으면 예전처럼 모든 탭을 자동 탐지. 웹앱 입력 탭은 항상 함께 읽는다.
const LOGI_MAIN_SHEET_RE = /^통합/;

// [통합] 탭은 열 위치가 정해져 있다: J = 물량, P = 해상운임 단가, Q = 내륙운임 단가 → 금액 = 단가 × 물량
// [통합] 양식(2026-10 확인): A 원본월 · B PODPOL구분 · C 포워더 · D 구분 · E YEAR · F MONTH · G POL · H POD ·
// I CNTR TYPE · J 물량 · K ATD · L ATA · M 대분류 · N 중분류 · O 국가명 · P Ocean 단가 · Q Inland 단가 ·
// R Ocean 금액 · S Inland 금액 · T Total 금액 · … · Z 월별 물량 · AA 물량합
const LOGI_TONG_COL = { size: 'I', qty: 'J', fwd: 'C', seaUnit: 'P', inlandUnit: 'Q' };
// 물동량x물류비는 ATD(출항일) 기준: [통합] 줄의 년월 = K열 ATD의 년월 (명재완님 작업 컨테이너와 맞춰 보기 쉬움).
// ATD가 빈 줄(아직 출항 전)은 'exclude' = 집계에서 뺌 / 'month' = YEAR·MONTH 열로 대신
const LOGI_TONG_NO_DATE = 'exclude';
function logiTongDateCol_(headerRow) { return headerRow.findIndex(x => /^ATD(\s|$|\()/.test(logiNorm_(x))); }
/** [통합] 한 줄의 년월: ATD 기준. null = ATD 없음(출항 전, 제외) · '' = 년월을 못 읽음 */
function logiTongRowYm_(row, dateCol, ymCol, yearCol, defYear) {
  if (dateCol !== -1) {
    const d = logiParseDate_(row[dateCol]);
    if (d) return Utilities.formatDate(d, 'Asia/Seoul', 'yyyy-MM');
    if (LOGI_TONG_NO_DATE === 'exclude') return null;
  }
  const y = yearCol !== undefined && Number(row[yearCol]) > 2000 ? Number(row[yearCol]) : defYear;
  return ymCol === undefined ? '' : logiYmWithYear_(row[ymCol], y);
}
// 금액 열(시트가 이미 계산한 원화 금액) — 있으면 단가×물량 대신 이 값을 쓴다
const LOGI_TONG_AMT = { sea: /^OCEAN\s*금액/i, inland: /^INLAND\s*금액/i, total: /^TOTAL\s*금액/i };
// 물동량(FEU) = J열 대수 × 규격 환산(20피트 0.5, 40·45피트 1). 물류비 = 단가 × J열 대수(환산 안 함)
function logiFeuFactor_(size) { return /(^|\D)20(\D|$)/.test(String(size || '')) ? 0.5 : 1; }
// 단가 통화 → 원 환율. 단가가 원화면 1, 달러면 사업계획 환율(예: 1400)로 바꾼다. 화면에는 백만원으로 표시.
const LOGI_KRW_UNIT_MIN = 100000;   // 이 값 이상인 단가는 원화로 간주(환율 미적용)
const LOGI_TONG_FX = 1343;   // 사업계획 환율(원/USD) — 단가가 USD 기준
// 사업군: KCI·LX판토스(M열 포워더)로 태국·말련(POD)에 가는 건 = 홈케어, 그 외 전부 = 환경가전.
// 홈케어 판매채널은 Looker와 같이 "말련 HC", "태국 HC"로 표시한다.
// 판매채널은 POD 국가로 나눈다(말련/태국 …).
const LOGI_HOMECARE_BIZ = '홈케어';
const LOGI_BIG_APPLIANCE_FWD_RE = /KCI|KC\s*[-.]?\s*INT|케이씨|LX|엘엑스|판토스|PANTOS/i;
const LOGI_BIG_APPLIANCE_CH = ['말련', '태국'];
const LOGI_FWD_HDR_RE = /(포워더|FORWARDER|FWD|운송사|업체|출처|원본|SOURCE)/;
// 포워더 열이 비었거나 없을 때 줄 전체 글자에서 찾는 기준(컨테이너·부킹 번호 속 "LX" 오인 방지용으로 좁게)
const LOGI_BIG_APPLIANCE_ROW_RE = /KCI|KC\s*[-.]?\s*INT|케이씨|엘엑스|판토스|PANTOS|(^|[^A-Z0-9])LX([^A-Z0-9]|$)/i;
const ENT_TO_CHANNEL = { '말레이시아': '말련', '인도네시아': '인니' };
function logiColIdx_(letter) { return String(letter).toUpperCase().split('').reduce((n, ch) => n * 26 + ch.charCodeAt(0) - 64, 0) - 1; }
function channelOfPod_(pod) { const e = entityOfPod_(pod); return ENT_TO_CHANNEL[e] || e; }
// 화면의 국가명(중분류) 이름 — 띄어쓰기만 다른 값('기타시판', '기타  시판')은 이 이름으로 합친다
const LOGI_CH_CANON = ['말련', '미국 시판', '미국 방판', 'NECOA', '태국', '인니', '베트남', '인도', '기타 시판', '말련 HC', '태국 HC'];
// 중분류가 빈 줄: POD 국가가 아래 목록이 아니면 Looker처럼 "기타 시판"으로 묶는다
const LOGI_CH_MAIN_COUNTRY = ['말련', '태국', '인니', '베트남', '인도', '미국'];   // 인도 = 인도법인(물량 적어도 따로 표시)
// POD 국가 → 국가명 강제 지정: 중분류에 뭐라고 적혀 있든 이 나라로 가는 건은 이 국가명으로 본다
const LOGI_POD_CH_OVERRIDE = { '캐나다': '미국 시판' };
// 미국행: [통합] E열 담당자로 시판/방판을 나눈다 (중분류보다 우선)
const LOGI_US_OWNER_COL = 'E';
const LOGI_US_OWNER_CH = { '이은별': '미국 방판', '정아현': '미국 시판' };
function logiUsChByOwner_(owner) {
  const t = String(owner || '').replace(/\s/g, '');
  const k = Object.keys(LOGI_US_OWNER_CH).find(n => t.indexOf(n) !== -1);
  return k ? LOGI_US_OWNER_CH[k] : '';
}
// 중분류 표기 → 국가명 (같은 뜻 다른 이름)
const LOGI_CH_ALIAS = { '캐나다': '미국 시판', '캐나다시판': '미국 시판', 'CANADA': '미국 시판' };
function logiCanonCh_(s) {
  const t0 = String(s || '').replace(/\s+/g, ' ').trim();
  const t = LOGI_CH_ALIAS[t0.replace(/\s/g, '').toUpperCase()] || LOGI_CH_ALIAS[t0.replace(/\s/g, '')] || t0;
  const k = t.replace(/\s/g, '').toUpperCase();
  const hit = LOGI_CH_CANON.find(c => c.replace(/\s/g, '').toUpperCase() === k);
  return hit || t;
}

// 역할 순서 = 우선순위. 앞 역할이 먼저 열을 차지한다(예: "해상 물류비"는 seaCost가 먼저 가져감).
const COST_ROLES = {
  ym: /^(기준년월|년월|기준월|선적월|출하월|출항월|LADING\s*MONTH|월|기간|YM|MONTH|선적일|출항일|ETD|ATD|B\/L\s*DATE|DATE|일자)/,
  year: /^(연도|년도|년|YEAR)$/,
  biz: /(사업군|사업부|BU\b|BUSINESS)/,
  pol: /^(POL|선적항|출발항)(\s|\(|$)/,
  pod: /^(POD|도착항|도착지|양하항)(\s|\(|$)/,   // "PODPOL구분"(POD+POL+포워더 붙인 키)은 POD 아님
  ch: /(판매채널|채널|CHANNEL)/,                  // 해상 물류 화면의 "판매채널"(말련, 미국 시판, 말련 HC …)
  ent: /(법인|CDC|국가|ENTITY|SUBSIDIARY)/,
  div: /(^구분|수출입|수출\/수입|^EXPORT|^IMPORT)/,
  seaCost: /해상\s*(운임|운송비|물류비|비용|금액)|OCEAN\s*FREIGHT|SEA\s*FREIGHT/,
  inland: /내륙\s*(운송비|운임|물류비|비용|금액)|INLAND|TRUCKING|DRAYAGE/,
  // 합계 열은 이름이 분명할 때만(해상운임·내륙운송비 외의 아무 "비용" 열을 합계로 오인하지 않도록)
  cost: /(총\s*물류비|물류비\s*(합계|계)|^물류비$|^물류비\s*\(|합계\s*금액|TOTAL\s*COST)/,
  costAny: /(물류비|비용|금액|운임|COST|AMOUNT|FREIGHT)/,
  feu: /(FEU|물동량)/,
  cntrNo: /^(CNTR|CONTAINER|CTNR|컨테이너)\s*\.?\s*(NO|NUMBER|#|번호)/,
  ctype: /^(CNTR\s*TYPE|CONTAINER\s*TYPE|TYPE|SIZE|규격|컨테이너\s*(타입|규격|종류))/,
  cntr: /(컨테이너\s*(수|대수)|^TEU|대수|수량|VOLUME|^QTY)/
};
const COST_TOTAL_ROW_RE = /^(합계|소계|총계|계|TOTAL|SUB\s*TOTAL|GRAND\s*TOTAL)$/i;

/** "1월", "01월", 1 처럼 연도 없이 월만 있을 때 연도를 붙인다 (연도 열 → 탭 이름의 "25년" → 올해) */
function logiYmWithYear_(v, year) {
  const s = String(v == null ? '' : v).trim();
  let m = s.match(/^(\d{1,2})\s*월$/);
  if (!m && typeof v === 'number' && v >= 1 && v <= 12 && Math.floor(v) === v) m = [s, String(v)];
  if (m) return year + '-' + ('0' + m[1]).slice(-2);
  const en = logiYmEn_(s, year);
  if (en) return en;
  return logiYm_(v);
}
/** 연도 열이 없을 때: 탭 이름 → 헤더 위 제목 줄(예: "2025년 해상물류 통합")에서 "2025"/"25년"을 찾고, 없으면 올해 */
function logiYearOfSheet_(name, titleRows) {
  const texts = [name].concat((titleRows || []).map(r => r.join(' ')));
  for (let i = 0; i < texts.length; i++) {
    const m = String(texts[i]).match(/(20\d{2})\s*년?|(\d{2})\s*년/);
    if (m) return Number(m[1] || ('20' + m[2]));
  }
  return new Date().getFullYear();
}

function readCostRows_(ss, warnings, diag) {
  const out = [];
  // 점검용 옵션(역산 함수에서만 사용): basis 'ATD'(기본)|'ATA'|'MONTH' · vol 'feu'(기본)|'count' · cost 'T'(기본)|'X'
  const opt = (diag && diag.opt) || {};
  const all = ss.getSheets();
  const main = all.filter(sh => LOGI_MAIN_SHEET_RE.test(sh.getName().trim()));
  const targets = (main.length ? main : all.filter(sh => LOGI_MANAGED_SHEETS.indexOf(sh.getName()) === -1 && !/요율/.test(sh.getName())))
    .concat(all.filter(sh => sh.getName() === LOGI_COST_INPUT_SHEET));
  targets.forEach(sh => {
    const name = sh.getName();
    const lastRow = sh.getLastRow(), lastCol = sh.getLastColumn();
    if (lastRow < 2 || lastCol < 2) return;
    const v = sh.getRange(1, 1, lastRow, lastCol).getValues();
    const h = logiFindHeader_(v, COST_ROLES, ['ym']);
    // 물류비 = 합계 열이 있으면 그 값, 없으면 해상운임 + 내륙운송비, 둘 다 없으면 이름에 비용/운임이 든 첫 열
    const hasSplit = h && (h.col.seaCost !== undefined || h.col.inland !== undefined);
    const costCol = h ? (h.col.cost !== undefined ? h.col.cost : (hasSplit ? undefined : h.col.costAny)) : undefined;
    const volCol = h ? (h.col.feu !== undefined ? h.col.feu : h.col.cntr) : undefined;
    if (!h || (!LOGI_MAIN_SHEET_RE.test(name.trim()) && costCol === undefined && !hasSplit && volCol === undefined && h.col.cntrNo === undefined)) {
      if (name !== LOGI_COST_INPUT_SHEET) warnings.push('물동량 파일 [' + name + '] 탭: 년월 열 + 물동량/물류비 열을 못 찾아 건너뜀');
      if (diag) diag.push({ sheet: name, header: null });
      return;
    }
    const sheetYear = logiYearOfSheet_(name, v.slice(0, h.rowIdx));
    const isTong = LOGI_MAIN_SHEET_RE.test(name.trim());
    const tq = logiColIdx_(LOGI_TONG_COL.qty), tp = logiColIdx_(LOGI_TONG_COL.seaUnit), ti = logiColIdx_(LOGI_TONG_COL.inlandUnit);
    const tsz = logiColIdx_(LOGI_TONG_COL.size);
    const tOwner = logiColIdx_(LOGI_US_OWNER_COL);
    const amtCol = k => isTong ? v[h.rowIdx].findIndex(x => LOGI_TONG_AMT[k].test(logiNorm_(x))) : -1;
    const tSeaAmt = amtCol('sea'), tInlandAmt = amtCol('inland'), tTotalAmt = amtCol('total');
    const tDate = !isTong || opt.basis === 'MONTH' ? -1
      : opt.basis === 'ATA' ? v[h.rowIdx].findIndex(x => /^ATA(\s|$|\()/.test(logiNorm_(x))) : logiTongDateCol_(v[h.rowIdx]);
    const tX = isTong ? v[h.rowIdx].findIndex(x => /운임\s*\+\s*할증료/.test(String(x || ''))) : -1;
    let noDate = 0;
    // 포워더: [통합]은 M열 고정, 다른 탭은 헤더 이름(포워더/출처 …)으로 찾음
    const fwdCols = isTong ? [logiColIdx_(LOGI_TONG_COL.fwd)]
      : v[h.rowIdx].map((x, c) => LOGI_FWD_HDR_RE.test(logiNorm_(x)) ? c : -1).filter(c => c !== -1);
    const fwdCol = fwdCols.length ? fwdCols[0] : -1;
    const bizStat = {};
    // 화면의 "국가명" 필터 값 = [통합] 중분류 열 (비어 있으면 POD 국가로 대신)
    const midCol = isTong ? v[h.rowIdx].findIndex(x => /중분류/.test(String(x || ''))) : -1;
    // POD가 비었거나 낯선 표기일 때 말련·태국을 찾아볼 다른 열들
    const countryCols = isTong ? v[h.rowIdx].map((x, c) => /(중분류|국가|법인|도착|DEST|COUNTRY|FINAL)/i.test(String(x || '')) ? c : -1)
      .filter(c => c !== -1) : [];
    const fwdSeen = {}, bigCountry = {};
    const ymAltCols = v[h.rowIdx].map((x, c) => /^(ETD|ATD|선적일|출항일|ON\s*BOARD|B\/L\s*DATE)/i.test(logiNorm_(x)) && c !== h.col.ym ? c : -1).filter(c => c !== -1);
    let qtyGuessed = 0, amtFromSheet = 0;
    // [통합]에 대분류(또는 사업군) 열이 있으면 그 값을 사업군으로 먼저 쓴다
    const bigCatCol = isTong ? v[h.rowIdx].findIndex(x => /대분류/.test(String(x || ''))) : -1;
    const bizCol = bigCatCol !== -1 ? bigCatCol : (h.col.biz !== undefined ? h.col.biz : -1);
    let n = 0, noYm = 0, carry = null;
    const blockCols = ['ym', 'year', 'biz', 'ch', 'ent', 'div', 'pol', 'pod'].filter(k => h.col[k] !== undefined).map(k => h.col[k]);
    const trace = diag && diag.trace;
    for (let r = h.rowIdx + 1; r < v.length; r++) {
      let row = v[r];
      const tr = (trace && isTong && trace.test(v[r].map(x => String(x)).join('|').replace(/\s/g, ''))) ? { sheetRow: r + 1 } : null;
      if (tr) diag.traced = diag.traced || [];
      if (tr) diag.traced.push(tr);
      // 트래킹 양식: B/L 첫 줄에만 년월·POL·POD가 있고 아래 줄은 컨테이너 번호만 → 첫 줄 값을 이어 씀
      const hasCntrNo = h.col.cntrNo !== undefined && String(row[h.col.cntrNo] || '').trim() !== '';
      if (h.col.ym !== undefined && String(row[h.col.ym]).trim() !== '') carry = row;
      else if (carry && hasCntrNo) { row = row.slice(); blockCols.forEach(c => { if (row[c] === '' || row[c] === null) row[c] = carry[c]; }); }
      if (row.some(c => typeof c === 'string' && COST_TOTAL_ROW_RE.test(c.replace(/\s+/g, ' ').trim()))) { if (tr) tr.drop = '합계/소계 줄로 보고 제외'; continue; }   // 합계/소계 줄
      const year = h.col.year !== undefined && Number(row[h.col.year]) > 2000 ? Number(row[h.col.year]) : sheetYear;
      let ym = logiYmWithYear_(row[h.col.ym], year);
      for (let i = 0; !ym && i < ymAltCols.length; i++) ym = logiYmWithYear_(row[ymAltCols[i]], year);
      if (tDate !== -1) {   // [통합]: ATD(출항일) 기준
        const dy = logiTongRowYm_(row, tDate, h.col.ym, h.col.year, year);
        if (dy === null) { noDate++; if (tr) tr.drop = 'ATD 없음(출항 전) → 제외'; continue; }
        ym = dy;
      }
      let sea = h.col.seaCost !== undefined ? logiNum_(row[h.col.seaCost]) : null;
      let inland = h.col.inland !== undefined ? logiNum_(row[h.col.inland]) : null;
      let cost = costCol !== undefined ? logiNum_(row[costCol]) : null;
      if (cost === null && (sea !== null || inland !== null)) cost = (sea || 0) + (inland || 0);
      let cntr = volCol !== undefined ? logiNum_(row[volCol]) : null;
      if (isTong) {
        // [통합]: J열 = 컨테이너 대수 (빈칸이면 컨테이너 번호가 있는 줄 = 1대)
        let qty = logiNum_(row[tq]);
        if (qty === null && hasCntrNo) { qty = 1; qtyGuessed++; }
        // 물동량(FEU) = 대수 × I열 규격 환산(20피트 0.5, 40피트 1)
        cntr = qty === null ? null : (opt.vol === 'count' ? qty : qty * logiFeuFactor_(row[tsz]));
        const su = logiNum_(row[tp]), iu = logiNum_(row[ti]);
        // 단가는 컨테이너 1대당 → 금액 = 단가 × 대수. 단가가 10만 이상이면 원화(환율 안 곱함), 미만이면 USD × 사업계획 환율
        const won = u => (Math.abs(u) >= LOGI_KRW_UNIT_MIN ? u : u * LOGI_TONG_FX);
        sea = (su !== null && qty !== null) ? won(su) * qty / 1e6 : null;
        inland = (iu !== null && qty !== null) ? won(iu) * qty / 1e6 : null;
        cost = (sea !== null || inland !== null) ? (sea || 0) + (inland || 0) : null;
        // 시트에 Ocean/Inland/Total 금액(원)이 있으면 그 값을 우선 (시트의 환율·할인 등이 그대로 반영됨)
        const ra = tSeaAmt !== -1 ? logiNum_(row[tSeaAmt]) : null, ia = tInlandAmt !== -1 ? logiNum_(row[tInlandAmt]) : null;
        const ta = tTotalAmt !== -1 ? logiNum_(row[tTotalAmt]) : null;
        if (ra !== null || ia !== null || ta !== null) {
          sea = (ra || 0) / 1e6; inland = (ia || 0) / 1e6;
          cost = ta !== null ? ta / 1e6 : sea + inland;
          if (opt.cost === 'X' && tX !== -1 && logiNum_(row[tX]) !== null) cost = logiNum_(row[tX]) / 1e6;   // 운임+할증료
          amtFromSheet++;
        }
      } else if (cntr === null && volCol === undefined && hasCntrNo) {
        // FEU 열이 없으면 컨테이너 1줄 = 1대: 20피트는 0.5 FEU, 그 외(40/45피트)는 1 FEU
        const t = h.col.ctype !== undefined ? String(row[h.col.ctype] || '') : '';
        cntr = /(^|\D)20/.test(t) ? 0.5 : 1;
      }
      if (cost === null && cntr === null) { if (tr) tr.drop = 'J열 물량·P/Q 단가가 모두 비어 있음(컨테이너 번호도 없음)'; continue; }
      if (!ym) { noYm++; if (tr) tr.drop = '년월을 못 읽음 (Lading Month 원문: ' + JSON.stringify(row[h.col.ym]) + ')'; continue; }
      const divRaw = h.col.div !== undefined ? String(row[h.col.div] || '') : '';
      const pol = h.col.pol !== undefined ? String(row[h.col.pol] || '').trim() : '';
      const pod = h.col.pod !== undefined ? String(row[h.col.pod] || '').trim() : '';
      const ent = h.col.ent !== undefined ? (String(row[h.col.ent] || '').trim() || '미지정')
        : (pod ? entityOfPod_(pod) : '전체');                    // 법인 열이 없으면 POD로 판단
      const isImport = divRaw ? /수입|IMPORT/i.test(divRaw) : /^KR\s*-|BUSAN|INCHEON|GWANGYANG|KWANGYANG/i.test(pod);
      let ch = h.col.ch !== undefined ? (String(row[h.col.ch] || '').trim() || ent) : ent;   // 판매채널 열이 없으면 법인으로 대신
      let biz = h.col.biz !== undefined ? (String(row[h.col.biz] || '').trim() || '미지정') : '미지정';
      if (isTong) {
        const fwdText = fwdCols.map(c => String(row[c] || '')).join(' ').trim();
        // M열이 비어 있을 때만 줄 전체 글자에서 KCI/판토스를 찾는다
        const isBigFwd = fwdText ? LOGI_BIG_APPLIANCE_FWD_RE.test(fwdText)
          : LOGI_BIG_APPLIANCE_ROW_RE.test(row.filter(c => typeof c === 'string').join(' '));
        if (pod) ch = channelOfPod_(pod);
        else if (h.col.ent !== undefined && row[h.col.ent]) ch = channelOfPod_(row[h.col.ent]);
        if (LOGI_BIG_APPLIANCE_CH.indexOf(ch) === -1) {
          for (let i = 0; i < countryCols.length; i++) {
            const c2 = String(row[countryCols[i]] || '').trim();
            const alt = c2 ? channelOfPod_(c2) : '';
            if (LOGI_BIG_APPLIANCE_CH.indexOf(alt) !== -1) { ch = alt; break; }
          }
        }
        biz = (isBigFwd && LOGI_BIG_APPLIANCE_CH.indexOf(ch) !== -1) ? LOGI_HOMECARE_BIZ : '환경가전';
        const fk = fwdText || '(빈칸)';
        fwdSeen[fk] = (fwdSeen[fk] || 0) + 1;
        if (isBigFwd) { const ck = (pod || '(POD 빈칸)') + '→' + ch; bigCountry[ck] = (bigCountry[ck] || 0) + 1; }
        const mid = midCol !== -1 ? String(row[midCol] || '').trim() : '';
        const bizRaw = bizCol !== -1 ? String(row[bizCol] || '').trim() : '';
        if (/홈케어|HOME\s*CARE|(^|[^A-Z])HC([^A-Z]|$)/i.test(bizRaw)) biz = LOGI_HOMECARE_BIZ;
        else if (/환경/.test(bizRaw)) biz = '환경가전';
        else if (/홈케어|(^|[^A-Z])HC([^A-Z]|$)/i.test(mid)) biz = LOGI_HOMECARE_BIZ;
        if (biz === LOGI_HOMECARE_BIZ && !/HC/i.test(ch)) ch += ' HC';
        if (mid) {
          ch = logiCanonCh_(mid);
          if (LOGI_CH_CANON.indexOf(ch) === -1) ch = '기타 시판';   // Looker 목록에 없는 값은 기타 시판으로 묶음
        } else if (!/ HC$/.test(ch) && LOGI_CH_MAIN_COUNTRY.indexOf(ch) === -1) ch = '기타 시판';   // 중분류 빈칸: 주요국 외 = 기타 시판
        const podCountry = pod ? channelOfPod_(pod) : '';
        if (LOGI_POD_CH_OVERRIDE[podCountry]) ch = LOGI_POD_CH_OVERRIDE[podCountry];   // 캐나다행 = 미국 시판 (중분류보다 우선)
        else if (podCountry === '미국' || /^미국/.test(ch)) {
          const us = logiUsChByOwner_(row[tOwner]);                                  // E열 이은별 = 방판, 정아현 = 시판
          if (us) ch = us;
        }
        const sk = (fwdText || '(포워더 빈칸)') + ' → ' + ch + ' = ' + biz;
        bizStat[sk] = (bizStat[sk] || 0) + 1;
      }
      if (tr) Object.assign(tr, { ok: true, ym: ym, ch: ch, biz: biz, 물량: cntr, 물류비: cost, pod: pod });
      out.push({
        ym: ym, y: +ym.slice(0, 4), m: +ym.slice(5, 7),
        ent: ent, div: isImport ? '수입' : '수출', ch: ch, biz: biz,
        pol: pol || '-', pod: pod || '-',
        cost: cost || 0, sea: sea || 0, inland: inland || 0, cntr: cntr || 0, src: name
      });
      n++;
    }
    const colNames = {};
    Object.keys(h.col).forEach(k => { colNames[k] = String(v[h.rowIdx][h.col[k]]).replace(/\s+/g, ' ').trim(); });
    if (isTong) {
      colNames['규격(I)'] = String(v[h.rowIdx][tsz] || ''); colNames['대수(J)'] = String(v[h.rowIdx][tq] || '');
      colNames['년월 기준'] = tDate !== -1 ? 'ATD(' + v[h.rowIdx][tDate] + ') — 출항 전 제외 ' + noDate + '줄' : 'YEAR·MONTH';
      colNames['금액'] = tSeaAmt !== -1 ? '시트 금액 열 사용(' + [tSeaAmt, tInlandAmt, tTotalAmt].map(c => c === -1 ? '-' : String(v[h.rowIdx][c])).join(' / ') + ') ' + amtFromSheet + '줄' : '단가×대수×환율'; colNames['해상운임단가(P)'] = String(v[h.rowIdx][tp] || '');
      colNames['내륙운임단가(Q)'] = String(v[h.rowIdx][ti] || ''); colNames['포워더(M)'] = String(v[h.rowIdx][fwdCol] || '');
      colNames['국가명(중분류)'] = midCol !== -1 ? String(v[h.rowIdx][midCol]) : '(중분류 열 없음 — POD 국가로 대신)';
    }
    if (diag) diag.push({ sheet: name, headerRow: h.rowIdx + 1, cols: colNames, rows: n, noYm: noYm, bizStat: isTong ? bizStat : null });
    if (isTong && n && !Object.keys(bizStat).some(k => k.slice(-LOGI_HOMECARE_BIZ.length) === LOGI_HOMECARE_BIZ)) {
      const top = o => Object.keys(o).sort((a, b) => o[b] - o[a]).slice(0, 8).map(k => k + '(' + o[k] + ')').join(', ');
      warnings.push('[통합] 탭: 홈케어로 분류된 건이 0건. ' + (bizCol !== -1 ? '"' + v[h.rowIdx][bizCol] + '" 열에도 홈케어 값 없음. ' : '대분류/사업군 열 없음. ') +
        'M열(' + String(v[h.rowIdx][fwdCol] || '제목 없음') + ') 값: ' + top(fwdSeen) +
        (Object.keys(bigCountry).length ? ' · KCI/LX판토스 줄의 POD→국가: ' + top(bigCountry) + ' (말련·태국이 아니라서 환경가전)'
          : ' · M열에서 KCI/LX판토스를 하나도 못 찾음'));
    }
    if (isTong && n && noYm) warnings.push('[통합] 탭: 년월(Lading Month/ETD)을 못 읽어 빠진 줄 ' + noYm + '건 — debugTongMonth() 로그에서 예시 확인');
    if (isTong && qtyGuessed) colNames['물량 빈칸→컨테이너 수로 계산'] = qtyGuessed + '줄';
    if (!n && name !== LOGI_COST_INPUT_SHEET) warnings.push('물동량 파일 [' + name + '] 탭: ' + (h.rowIdx + 1) + '행을 헤더로 인식(' +
      JSON.stringify(colNames) + ')했지만 읽힌 행이 0건' + (noYm ? ' — 년월 값을 해석 못한 행 ' + noYm + '건' : ''));
  });
  return out;
}

/** 웹앱 화면에서 물류비 1건 입력/수정 (같은 년월+법인+구분이면 덮어씀) */
function saveCostEntry(e) {
  const ym = logiYm_(e.ym);
  if (!ym || !e.ent) throw new Error('년월과 법인은 필수입니다.');
  const ss = SpreadsheetApp.openById(LOGI_SPREADSHEET_ID);
  const sh = logiEnsureSheet_(ss, LOGI_COST_INPUT_SHEET, LOGI_COST_INPUT_HEADER);
  const row = [ym, String(e.ent).trim(), e.div === '수입' ? '수입' : '수출', logiNum_(e.cntr) || 0,
    logiNum_(e.cost) || 0, e.note || '', Utilities.formatDate(new Date(), 'Asia/Seoul', 'yyyy-MM-dd HH:mm')];
  const last = sh.getLastRow();
  if (last > 1) {
    const v = sh.getRange(2, 1, last - 1, 3).getValues();
    for (let i = 0; i < v.length; i++) {
      if (logiYm_(v[i][0]) === row[0] && String(v[i][1]).trim() === row[1] && String(v[i][2]) === row[2]) {
        sh.getRange(i + 2, 1, 1, row.length).setValues([row]);
        sh.getRange(i + 2, 1).setNumberFormat('@');
        return { message: ym + ' ' + row[1] + ' ' + row[2] + ' 물류비를 수정했습니다.' };
      }
    }
  }
  sh.getRange(last + 1, 1).setNumberFormat('@');
  sh.getRange(last + 1, 1, 1, row.length).setValues([row]);
  return { message: ym + ' ' + row[1] + ' ' + row[2] + ' 물류비를 추가했습니다.' };
}

// ── ③-1 SCFI 자동 수집: 상해항운교역소(SSE) 웹사이트 → SCFI 파일 맨 위(헤더 바로 아래)에 추가 ─────
// SSE는 매주 금요일 오후에 SCFI를 발표한다. 이 API는 이번 주(currentDate)와 지난 발표(lastDate) 값을 준다.
// 2026-10 확인: 공개 API는 종합지수만 값이 있고 항로별(미서안·미동안·동남아)은 비어 있다 → 값이 오면 같이 채움.
const LOGI_SCFI_API_URL = 'https://en.sse.net.cn/currentIndex?indexName=scfi';
// SSE 항로 이름(lineName_EN) → SCFI 시트 열 역할(SCFI_ROLES의 comp/usw/use/sea)
const LOGI_SCFI_API_LINES = {
  comp: /Comprehensive|Composite/i,
  usw: /USWC|West\s*Coast/i,
  use: /USEC|East\s*Coast/i,
  sea: /Southeast\s*Asia|Singapore/i
};

function fetchScfiFromWeb_() {
  const res = UrlFetchApp.fetch(LOGI_SCFI_API_URL, { muteHttpExceptions: true, headers: { 'User-Agent': 'Mozilla/5.0' } });
  if (res.getResponseCode() !== 200) throw new Error('SSE 응답 ' + res.getResponseCode());
  const j = JSON.parse(res.getContentText());
  const d = j && j.data;
  if (!d || !d.lineDataList) throw new Error('SSE 응답 형식이 바뀜: ' + res.getContentText().slice(0, 200));
  const cur = { date: d.currentDate }, prev = { date: d.lastDate };
  d.lineDataList.forEach(it => {
    const name = (it.properties && it.properties.lineName_EN) || '';
    const isComp = it.dataItemTypeName === 'SCFI_T';
    Object.keys(LOGI_SCFI_API_LINES).forEach(k => {
      if (k === 'comp' ? !(isComp || LOGI_SCFI_API_LINES.comp.test(name)) : !LOGI_SCFI_API_LINES[k].test(name)) return;
      if (cur[k] === undefined && it.currentContent !== null && it.currentContent !== undefined) cur[k] = Math.round(Number(it.currentContent) * 100) / 100;
      if (prev[k] === undefined && it.lastContent !== null && it.lastContent !== undefined) prev[k] = Math.round(Number(it.lastContent) * 100) / 100;
    });
  });
  return [prev, cur];   // 오래된 것 → 최신 순 (위로 쌓을 때 이 순서로 넣으면 최신이 맨 위)
}

/** SCFI 파일에 아직 없는 발표일이면 헤더 바로 아래에 새 줄로 추가(기존 값은 아래로 밀림). 이미 있으면 빈 칸만 채움. */
function updateScfiFromWeb() {
  const recs = fetchScfiFromWeb_();
  const ss = SpreadsheetApp.openById(SCFI_SPREADSHEET_ID);
  // 날짜 + 종합지수 열이 있는 첫 탭을 대상으로
  let sh = null, h = null;
  ss.getSheets().some(s => {
    if (s.getLastRow() < 1 || s.getLastColumn() < 2) return false;
    const v = s.getRange(1, 1, Math.min(s.getLastRow(), 20), s.getLastColumn()).getValues();
    const hh = logiFindHeader_(v, SCFI_ROLES, ['date', 'comp']);
    if (hh) { sh = s; h = hh; return true; }
    return false;
  });
  if (!sh) throw new Error('SCFI 파일에서 날짜·종합지수 열이 있는 탭을 못 찾음 (debugLogisticsSources로 확인)');

  const headRow = h.rowIdx + 1, lastCol = sh.getLastColumn();
  const lastRow = sh.getLastRow();
  const body = lastRow > headRow ? sh.getRange(headRow + 1, 1, lastRow - headRow, lastCol).getValues() : [];
  const rowOfDate = {};
  body.forEach((r, i) => {
    const dt = logiParseDate_(r[h.col.date]);
    if (dt) rowOfDate[Utilities.formatDate(dt, 'Asia/Seoul', 'yyyy-MM-dd')] = headRow + 1 + i;
  });
  // 기존 날짜 열이 텍스트("2026.10.09")면 같은 모양으로, 날짜 값이면 날짜로 쓴다
  const sample = body.length ? body[0][h.col.date] : null;
  const asText = sample !== null && !(sample instanceof Date) && String(sample).trim() !== '';
  const textSep = asText ? (String(sample).match(/\d{4}(\D)\d/) || [, '-'])[1] : '-';

  const added = [], filled = [];
  recs.forEach(rec => {
    if (!rec.date || rec.comp === undefined) return;
    const keys = Object.keys(LOGI_SCFI_API_LINES).filter(k => h.col[k] !== undefined && rec[k] !== undefined);
    if (rowOfDate[rec.date]) {
      // 이미 있는 발표일: 빈 칸만 채움(손으로 넣은 값은 그대로)
      const r = rowOfDate[rec.date];
      keys.forEach(k => {
        const cell = sh.getRange(r, h.col[k] + 1);
        if (cell.getValue() === '' || cell.getValue() === null) { cell.setValue(rec[k]); filled.push(rec.date + ' ' + k); }
      });
      return;
    }
    sh.insertRowAfter(headRow);
    const newR = headRow + 1;
    if (sh.getLastRow() > newR) {   // 아래(기존 데이터) 줄 서식을 새 줄에 복사 — 헤더 서식이 따라오지 않게
      sh.getRange(newR + 1, 1, 1, lastCol).copyTo(sh.getRange(newR, 1, 1, lastCol), SpreadsheetApp.CopyPasteType.PASTE_FORMAT, false);
    }
    const p = rec.date.split('-');
    sh.getRange(newR, h.col.date + 1).setValue(asText ? p.join(textSep) : new Date(+p[0], +p[1] - 1, +p[2]));
    keys.forEach(k => sh.getRange(newR, h.col[k] + 1).setValue(rec[k]));
    Object.keys(rowOfDate).forEach(d => { rowOfDate[d]++; });
    rowOfDate[rec.date] = newR;
    added.push(rec.date + ' 종합 ' + rec.comp + (keys.length > 1 ? ' (+' + (keys.length - 1) + '개 항로)' : ''));
  });
  PropertiesService.getScriptProperties().setProperty('SCFI_LAST_FETCH', String(Date.now()));
  const msg = 'SCFI 자동 수집(' + sh.getName() + '): ' + (added.length ? '추가 ' + added.join(', ') : '새 발표 없음') +
    (filled.length ? ' · 빈 칸 채움 ' + filled.length + '개' : '');
  Logger.log(msg);
  return { added: added.length, message: msg };
}

/** 화면을 열 때: 마지막 수집 후 6시간이 지났으면 한 번 더 확인 (실패해도 화면은 그대로 뜸) */
function updateScfiIfStale_() {
  const last = Number(PropertiesService.getScriptProperties().getProperty('SCFI_LAST_FETCH') || 0);
  if (Date.now() - last < 6 * 3600 * 1000) return '';
  return updateScfiFromWeb().message;
}

/** 처음 한 번 실행: 매일 18시에 SCFI 확인 (금요일 발표분은 그날 저녁 반영, 이미 있으면 아무것도 안 함) */
function setupScfiTrigger() {
  ScriptApp.getProjectTriggers().forEach(t => {
    if (t.getHandlerFunction() === 'updateScfiFromWeb') ScriptApp.deleteTrigger(t);
  });
  ScriptApp.newTrigger('updateScfiFromWeb').timeBased().everyDays(1).atHour(18).create();
}

/** 확인용(시트에 쓰지 않음): SSE에서 받은 값과 SCFI 시트 열 인식 결과를 로그로 */
function debugScfiFetch() {
  Logger.log('SSE에서 받은 값(오래된 것 → 최신): ' + JSON.stringify(fetchScfiFromWeb_()));
  const ss = SpreadsheetApp.openById(SCFI_SPREADSHEET_ID);
  ss.getSheets().forEach(s => {
    if (s.getLastRow() < 1 || s.getLastColumn() < 2) return;
    const v = s.getRange(1, 1, Math.min(s.getLastRow(), 20), s.getLastColumn()).getValues();
    const hh = logiFindHeader_(v, SCFI_ROLES, ['date', 'comp']);
    Logger.log('탭 [' + s.getName() + '] → ' + (hh ? (hh.rowIdx + 1) + '행 헤더, 열 ' + JSON.stringify(hh.col) +
      ' · 그 아래 첫 줄: ' + JSON.stringify(v[hh.rowIdx + 1] || []) : '날짜·종합지수 헤더 못 찾음'));
  });
}

// ── ③ SCFI ─────────────────────────────────────────────────────
const SCFI_ROLES = {
  date: /(일자|날짜|기준일|발표일|DATE|주차|WEEK|기간)/,
  usw: /(미서|USWC|WEST\s*COAST|US\s*WEST|미주\s*서|LA\b)/,
  use: /(미동|USEC|EAST\s*COAST|US\s*EAST|미주\s*동|NY\b)/,
  sea: /(동남아|SOUTH\s*EAST|SOUTHEAST|SINGAPORE|싱가포르|SEA\b)/,
  comp: /(종합|COMPOSITE|^SCFI$|SCFI\s*지수|INDEX|전체)/
};

function readScfi_(warnings) {
  const out = {}, skipped = [];
  let ss;
  try { ss = SpreadsheetApp.openById(SCFI_SPREADSHEET_ID); }
  catch (e) { warnings.push('SCFI 파일을 열 수 없음(공유 권한 확인): ' + e.message); return []; }
  ss.getSheets().forEach(sh => {
    const lastRow = sh.getLastRow(), lastCol = sh.getLastColumn();
    if (lastRow < 2 || lastCol < 2) return;
    const v = sh.getRange(1, 1, lastRow, lastCol).getValues();
    const h = logiFindHeader_(v, SCFI_ROLES, ['date']);
    if (!h || ['comp', 'usw', 'use', 'sea'].every(k => h.col[k] === undefined)) {
      // [2026-11-06] 차트·요약용 탭(예: [SCFI월별차트])은 원래 데이터가 아니므로 조용히 건너뜀.
      //   SCFI를 한 건도 못 읽었을 때만 맨 끝에서 경고한다.
      skipped.push(sh.getName());
      return;
    }
    for (let r = h.rowIdx + 1; r < v.length; r++) {
      const d = logiParseDate_(v[r][h.col.date]);
      if (!d) continue;
      const key = Utilities.formatDate(d, 'Asia/Seoul', 'yyyy-MM-dd');
      const rec = out[key] || { date: key, y: d.getFullYear(), m: d.getMonth() + 1, w: isoWeekNumberOf_(d) };
      ['comp', 'usw', 'use', 'sea'].forEach(k => {
        if (h.col[k] === undefined) return;
        const n = logiNum_(v[r][h.col[k]]);
        if (n !== null) rec[k] = n;
      });
      out[key] = rec;
    }
  });
  if (!Object.keys(out).length && skipped.length) {
    warnings.push('SCFI 파일에서 날짜/항로 열이 있는 탭을 찾지 못함 (확인한 탭: ' + skipped.join(', ') + ')');
  }
  return Object.keys(out).sort().map(k => out[k]);
}

// ── ④ FCST → 필요 컨테이너 자동 계산 ────────────────────────────
function readFcstContainers_(ss, warnings) {
  const fSh = ss.getSheetByName(LOGI_FCST_SHEET), lSh = ss.getSheetByName(LOGI_LOAD_SHEET);
  if (!fSh || fSh.getLastRow() < 2) return { versions: [], rows: [], unmatched: [] };
  const lv = lSh && lSh.getLastRow() > 1 ? lSh.getRange(1, 1, lSh.getLastRow(), lSh.getLastColumn()).getValues() : [];
  const lh = lv.length ? logiFindHeader_(lv, { code: /(제품코드|자재코드|모델|CODE)/, load: /(적재|컨테이너당|LOAD|PCS)/ }, ['code', 'load']) : null;
  const loadMap = {};
  if (lh) for (let r = lh.rowIdx + 1; r < lv.length; r++) {
    const c = String(lv[r][lh.col.code] || '').trim(), n = logiNum_(lv[r][lh.col.load]);
    if (c && n) loadMap[c] = n;
  }

  const fv = fSh.getRange(1, 1, fSh.getLastRow(), fSh.getLastColumn()).getValues();
  const fh = logiFindHeader_(fv, {
    ver: /(버전|기준|작성|VERSION)/, ent: /(법인|CDC|ENTITY)/, ym: /(년월|월|MONTH)/,
    code: /(제품코드|자재코드|모델|CODE)/, qty: /(수량|QTY)/
  }, ['ent', 'ym', 'code', 'qty']);
  if (!fh) { warnings.push('FCST 탭: 법인/년월/제품코드/수량 열을 못 찾음'); return { versions: [], rows: [], unmatched: [] }; }

  const agg = {}, unmatched = {}, verSet = {};
  for (let r = fh.rowIdx + 1; r < fv.length; r++) {
    const row = fv[r];
    const verRaw = fh.col.ver !== undefined ? row[fh.col.ver] : '기본';
    const ver = verRaw instanceof Date ? Utilities.formatDate(verRaw, 'Asia/Seoul', 'yyyy-MM-dd') : String(verRaw || '기본').trim();
    const ent = String(row[fh.col.ent] || '').trim(), ym = logiYm_(row[fh.col.ym]);
    const code = String(row[fh.col.code] || '').trim(), qty = logiNum_(row[fh.col.qty]);
    if (!ent || !ym || !code || !qty) continue;
    verSet[ver] = true;
    const load = loadMap[code];
    if (!load) { unmatched[code] = (unmatched[code] || 0) + qty; continue; }
    const k = ver + '|' + ent + '|' + ym;
    agg[k] = (agg[k] || 0) + qty / load;
  }
  const versions = Object.keys(verSet).sort().reverse();   // 최신 버전이 앞
  const latest = versions[0], prev = versions[1];
  const cells = {};
  Object.keys(agg).forEach(k => {
    const p = k.split('|'), ck = p[1] + '|' + p[2];
    cells[ck] = cells[ck] || { ent: p[1], ym: p[2], latest: 0, prev: 0 };
    if (p[0] === latest) cells[ck].latest = Math.ceil(agg[k]);
    if (p[0] === prev) cells[ck].prev = Math.ceil(agg[k]);
  });
  return {
    versions: versions.slice(0, 2),
    rows: Object.keys(cells).map(k => cells[k]).sort((a, b) => a.ym.localeCompare(b.ym) || a.ent.localeCompare(b.ent)),
    unmatched: Object.keys(unmatched).slice(0, 30)
  };
}

// ── ④-2 해상운임요율: 물동량 파일 [해상운임요율] 탭 → 화면 "요율" 페이지 ─────────────────
// 탭 양식을 헤더로 알아서 판단한다.
//  · 목록형: 한 줄 = 요율 하나. 적용시작/종료일, 적용기간("2026-01-01 ~ 2026-03-31"), 년월, 연도+분기 열 중 있는 것으로 기간을 잡음.
//            숫자 열(20FT, 40FT, 해상운임 …) = 요율 항목, 글자 열(포워더, POL, POD …) = 구분 열
//  · 가로형: 헤더에 월/분기가 나열(2026-01, 1월, 1Q, 1분기 …) → 각 칸이 그 기간의 요율.
//            "규격/항목" 같은 열이 있으면 그 값이 요율 항목 이름이 됨
//  · 병합 셀(위 칸에만 포트명) → 빈 구분 칸은 위 줄 값을 이어 씀
// 화면에는 월 단위 레코드 { keys, item, from:'yyyy-MM', to:'yyyy-MM'|'' , val } 로 보낸다.
const LOGI_RATE_SHEET = '해상운임요율';
const RATE_HDR = {
  port: /^(POD|도착항|도착지|양하항|DEST|PORT\s*OF\s*DIS|포트|항구|PORT$)/i,
  portLoose: /(POD|PORT|포트|항구|도착|국가|지역|CDC|법인)/i,
  from: /(적용\s*시작|시작일|유효\s*시작|VALID\s*FROM|EFFECTIVE|^FROM$|적용일)/i,
  to: /(적용\s*종료|종료일|만료|유효\s*종료|VALID\s*(TO|UNTIL)|^TO$|EXPIR)/i,
  period: /(적용\s*기간|유효\s*기간|^기간$|PERIOD|VALIDITY)/i,
  ym: /^(년월|적용월|기준월|기준년월|월|MONTH|YM)$/i,
  year: /^(적용|기준)?\s*(연도|년도|년|YEAR)(\s*\(.*\))?$/i,
  quarter: /^(분기|QUARTER|QTR|Q)$/i,
  item: /(규격|SIZE|TYPE|항목|구분|CNTR|컨테이너)/i,
  note: /(비고|메모|REMARK|NOTE)/i
};

/** "2026-01", "26년 1월", 202601, 날짜 → 'yyyy-MM' / "1월"(연도 없음) → defYear 사용 */
function rateYm_(v, defYear) {
  if (v === '' || v === null || v === undefined) return '';
  const s = String(v).trim();
  let m = s.match(/^(\d{2})\s*년\s*(\d{1,2})\s*월$/);
  if (m) return '20' + m[1] + '-' + ('0' + m[2]).slice(-2);
  m = s.match(/^(\d{1,2})\s*월$/);
  if (m && defYear) return defYear + '-' + ('0' + m[1]).slice(-2);
  return logiYm_(v);
}
/** "1Q", "Q1", "1분기", "2026 3Q", "26년 2분기" → [시작월, 종료월] */
function rateQuarter_(v, defYear) {
  const s = String(v == null ? '' : v).trim().toUpperCase();
  const m = s.match(/^(?:(\d{2,4})\s*년?\s*)?(?:Q\s*([1-4])|([1-4])\s*(?:Q|분기))$/);
  if (!m) return null;
  let y = m[1] ? Number(m[1].length === 2 ? '20' + m[1] : m[1]) : defYear;
  if (!y) return null;
  const q = Number(m[2] || m[3]);
  return [y + '-' + ('0' + (q * 3 - 2)).slice(-2), y + '-' + ('0' + q * 3).slice(-2)];
}
/** 연도만 있는 값(2023, '2023', '2023년', '23년', 'FY2023') → [그 해 1월, 12월] 또는 null */
function rateYearRange_(v) {
  if (typeof v === 'number' && v >= 2000 && v <= 2100 && Math.floor(v) === v) return [v + '-01', v + '-12'];
  const s = String(v == null ? '' : v).trim();
  let m = s.match(/^(?:FY\s*)?(20\d{2})\s*년?(?:도)?$/i);
  if (m) return [m[1] + '-01', m[1] + '-12'];
  m = s.match(/^(\d{2})\s*년(?:도)?$/);
  if (m) return ['20' + m[1] + '-01', '20' + m[1] + '-12'];
  return null;
}

/** 헤더 칸이 기간(연도/월/분기)인지: [from, to] 또는 null */
function rateHeaderPeriod_(v, defYear) {
  if (v instanceof Date) { const ym = logiYm_(v); return [ym, ym]; }
  const yr = rateYearRange_(v);
  if (yr) return yr;
  const s = String(v == null ? '' : v).trim();
  if (!s) return null;
  const q = rateQuarter_(s, defYear);
  if (q) return q;
  if (/^(\d{4}[-.\/년\s]+\d{1,2}|\d{6}|\d{2}\s*년\s*\d{1,2}\s*월|\d{1,2}\s*월)/.test(s) && !/[A-Z가-힣]{3,}/i.test(s.replace(/[년월]/g, ''))) {
    const ym = rateYm_(s, defYear);
    if (ym) return [ym, ym];
  }
  return null;
}

function readRates_(ss, warnings) {
  const empty = { records: [], keyCols: [], items: [], portIdx: -1, sheet: '', mode: '' };
  const sh = ss.getSheetByName(LOGI_RATE_SHEET) || ss.getSheets().find(s => /요율/.test(s.getName()));
  if (!sh) { warnings.push('물동량 파일에 [' + LOGI_RATE_SHEET + '] 탭이 없음 — 요율 화면이 비어 있습니다'); return empty; }
  const lastRow = sh.getLastRow(), lastCol = sh.getLastColumn();
  if (lastRow < 2 || lastCol < 2) return Object.assign(empty, { sheet: sh.getName() });
  const v = sh.getRange(1, 1, lastRow, lastCol).getValues();
  const defYear = logiYearOfSheet_(sh.getName(), v.slice(0, 5));
  const lbl = x => String(x == null ? '' : x).replace(/[\r\n]+/g, ' ').replace(/\s+/g, ' ').trim();

  // 헤더 행: 앞 15행 중 포트 열이 있는 행. 머리글 이름(POD·포트·항구)이 정확히 있는 행을 우선하고,
  // 숫자가 많은 줄(= 데이터 줄, 'PORT KLANG' 같은 값 때문에 잘못 잡히던 경우)은 감점
  let hr = -1, best = -Infinity;
  for (let r = 0; r < Math.min(v.length, 15); r++) {
    const cells = v[r].map(lbl);
    const strict = cells.some(c => RATE_HDR.port.test(c));
    if (!strict && !cells.some(c => RATE_HDR.portLoose.test(c))) continue;
    const nums = v[r].filter(x => typeof x === 'number' || (x !== '' && x !== null && /^[\d,.\s]+$/.test(String(x)))).length;
    const texts = cells.filter(c => c && !/^[\d,.\s]+$/.test(c)).length;
    const score = (strict ? 100 : 0) + texts - nums * 0.5;
    if (score > best) { best = score; hr = r; }
  }
  if (hr === -1) { warnings.push('[' + sh.getName() + '] 탭: 포트(POD/포트/항구) 열이 있는 헤더 행을 못 찾음'); return Object.assign(empty, { sheet: sh.getName() }); }
  let H = v[hr].map(lbl);

  // ── 두 줄 머리글(년월 + 규격): 위 줄 "23년 4월"(병합) · 아래 줄 20'/40' → 칸마다 그 달·그 규격 단가 (해상운임요율 양식) ──
  // 년월 칸: "26년 9월" · "2026년 9월" · "25년 4월 ~6월" · "25년 10~12월" · "26.09" · 날짜(시트가 날짜로 바꾼 경우) → [시작, 끝]
  //   2026-11 보강: 물결표 변형(～ ∼ 〜), 연도 생략("4월~6월" → 왼쪽 칸의 연도), 분기(25년 2분기·2Q), 반기(상/하반기),
  //   "25.04~06" 범위까지 읽는다. 연도 생략 칸은 왼쪽에서 마지막으로 읽은 연도(lastY)를 쓴다.
  let lastY = null;
  const ymSpan = x => {
    const p2 = n => ('0' + n).slice(-2), yy = y => (String(y).length === 2 ? '20' + y : String(y));
    const okM = n => n >= 1 && n <= 12;
    if (x instanceof Date && !isNaN(x)) { const k = Utilities.formatDate(x, 'Asia/Seoul', 'yyyy-MM'); lastY = k.slice(0, 4); return [k, k]; }
    if (typeof x === 'number') return null;
    const t = lbl(x).replace(/[～∼〜—–]/g, '~').replace(/\s*~\s*/g, '~');
    if (!t) return null;
    const span = (y, a, ey, b) => {   // y년 a월 ~ (ey년) b월
      if (!y || !okM(a) || (b && !okM(b))) return null;
      lastY = y;
      const f = y + '-' + p2(a);
      if (!b) return [f, f];
      const y2 = ey || (b < a ? String(+y + 1) : y);
      return [f, y2 + '-' + p2(b)];
    };
    let m = t.match(/^(\d{2}|\d{4})\s*[.\/-]\s*(\d{1,2})(?:~(?:(\d{2}|\d{4})\s*[.\/-]\s*)?(\d{1,2}))?$/);   // 26.09 · 25.04~06 · 25.04~25.06
    if (m) return span(yy(m[1]), +m[2], m[3] && yy(m[3]), m[4] && +m[4]);
    m = t.match(/^(?:(\d{2}|\d{4})\s*년\s*)?(\d{1,2})\s*월?(?:~(?:(\d{2}|\d{4})\s*년\s*)?(\d{1,2})\s*월?)?$/);   // 26년 9월 · 4월~6월 · 25년 10~12월
    if (m && /[년월]/.test(t)) return span(m[1] ? yy(m[1]) : lastY, +m[2], m[3] && yy(m[3]), m[4] && +m[4]);
    m = t.match(/^(?:(\d{2}|\d{4})\s*년?\s*)?([1-4])\s*(?:분기|Q)$/i);   // 25년 2분기 · 2Q
    if (m) return span(m[1] ? yy(m[1]) : lastY, +m[2] * 3 - 2, null, +m[2] * 3);
    m = t.match(/^(?:(\d{2}|\d{4})\s*년\s*)?(상|하)반기$/);
    if (m) return span(m[1] ? yy(m[1]) : lastY, m[2] === '상' ? 1 : 7, null, m[2] === '상' ? 6 : 12);
    return null;
  };
  const ymCell = x => { const s = ymSpan(x); return s ? s[0] : ''; };
  // 규격 칸: 20' · 40’ · 40HC · 20GP · 40FT · 그냥 "20"(글자) 모두
  const szCell = x => typeof x !== 'number' && /^(20|40|45)\s*(['’′`]|FT|FEET|HC|HQ|GP|DC|DV|RF|RH)?\S*$/i.test(lbl(x)) && lbl(x).length <= 8;
  const colA1 = c => { let s = ''; c++; while (c > 0) { const r = (c - 1) % 26; s = String.fromCharCode(65 + r) + s; c = Math.floor((c - 1) / 26); } return s; };
  const cntIn = (r, f) => (r >= 0 && r < v.length) ? v[r].filter(f).length : 0;
  let pRow = -1, sRow = -1;
  [[hr, hr + 1], [hr - 1, hr]].some(p => { if (cntIn(p[0], ymCell) >= 4 && cntIn(p[1], szCell) >= 4) { pRow = p[0]; sRow = p[1]; return true; } return false; });
  if (pRow !== -1) {
    const per = [], badHdr = [];
    let curYm = null;
    lastY = null;
    v[pRow].forEach((x, c) => {
      const y = ymSpan(x);
      if (y) curYm = y;
      else if (lbl(x)) {
        curYm = null;
        // "전월 比" · 증감 · 비고 같은 계산 열은 년월이 아니므로 경고하지 않음
        if (szCell(v[sRow][c]) && !/(比|대비|증감|차이|비고|합계|평균|변동)/.test(lbl(x))) badHdr.push('"' + lbl(x) + '"(' + colA1(c) + '열)');
      }
      per[c] = szCell(v[sRow][c]) ? curYm : null;
    });
    if (badHdr.length) warnings.push('[' + sh.getName() + '] 탭 ' + (pRow + 1) + '행의 년월 머리글 ' + badHdr.length + '개를 못 읽어 그 열 요율이 빈칸으로 보입니다: ' +
      badHdr.slice(0, 8).join(', ') + (badHdr.length > 8 ? ' 외' : '') + ' → "26년 9월" · "25년 4월~6월" 형식으로 바꿔주세요');
    const firstPer = per.findIndex(Boolean);
    const lab = c => { const lo = lbl(v[sRow][c]), up = lbl(v[pRow][c]); return (/^\(.*\)$/.test(up) && lo) ? lo + up : (lo || up); };
    const dataRows = v.slice(sRow + 1).filter(r => r.some(x => x !== '' && x !== null));
    const isNumV = x => x !== '' && x !== null && logiNum_(x) !== null;
    const keyIdx = [];
    for (let c = 0; c < firstPer; c++) {
      const L2 = lab(c);
      if (!L2 || RATE_HDR.note.test(L2)) continue;
      const vals = dataRows.map(r => r[c]).filter(x => x !== '' && x !== null);
      if (!vals.length || vals.filter(isNumV).length / vals.length >= 0.6) continue;   // 빈 열·숫자 열(예상물동량 등)은 구분에서 뺌
      keyIdx.push(c);
    }
    const kcols = keyIdx.map(lab);
    const recs = [], badVal = [];
    // 숫자 앞뒤 글자(USD, 원, $, 괄호 메모 등)는 떼고 첫 숫자를 읽는다 — "USD 1,500" · "1,500(DTHC 별도)"
    const rateNum = x => {
      const n = logiNum_(x);
      if (n !== null) return n;
      const m = String(x == null ? '' : x).replace(/,/g, '').match(/-?\d+(?:\.\d+)?/);
      return m ? Number(m[0]) : null;
    };
    // 세로 병합된 구분 칸(포워더·POL 등)은 첫 줄에만 값 → 빈칸이면 위 줄 값을 이어 쓴다
    const prevKey = {};
    v.forEach((r, ri) => {
      if (ri <= sRow || !r.some(x => x !== '' && x !== null)) return;
      const keys = keyIdx.map(k => { const s = lbl(r[k]); if (s) prevKey[k] = s; return s || prevKey[k] || ''; });
      per.forEach((sp, c) => {
        if (!sp) return;
        const n = rateNum(r[c]);
        if (n === null) { if (lbl(r[c]) && lbl(r[c]) !== '-') badVal.push(colA1(c) + (ri + 1) + '="' + lbl(r[c]) + '"'); return; }
        if (n === 0) return;
        recs.push({ keys: keys, item: tongNormSize_(lbl(v[sRow][c])) + "'", from: sp[0], to: sp[1], val: n });
      });
    });
    if (badVal.length) warnings.push('[' + sh.getName() + '] 탭 요율 칸 ' + badVal.length + '개가 숫자가 아니라 빈칸으로 보입니다: ' +
      badVal.slice(0, 6).join(', ') + (badVal.length > 6 ? ' 외' : ''));
    let pIdx = kcols.findIndex(k => RATE_HDR.port.test(k));
    if (pIdx === -1) pIdx = kcols.findIndex(k => RATE_HDR.portLoose.test(k));
    const its = []; recs.forEach(r => { if (its.indexOf(r.item) === -1) its.push(r.item); });
    return { records: recs, keyCols: kcols, items: its.sort(), portIdx: pIdx, sheet: sh.getName(), mode: '가로형(위 줄 년월 · 아래 줄 규격)',
      headerRows: [pRow + 1, sRow + 1], url: 'https://docs.google.com/spreadsheets/d/' + ss.getId() + '/edit#gid=' + sh.getSheetId() };
  }

  // ── 두 줄 머리글: 위 줄 = 연도(병합 셀이라 첫 칸에만 값), 아래 줄 = 월(1월·1·JAN) ──
  //    연도를 오른쪽으로 이어 붙여 각 월 칸을 "그 해 그 달"로 본다. 연도가 머리글 위 줄에 있는 경우도 같음.
  const EN = ['JAN', 'FEB', 'MAR', 'APR', 'MAY', 'JUN', 'JUL', 'AUG', 'SEP', 'OCT', 'NOV', 'DEC'];
  const monthOf = x => {
    if (typeof x === 'number') return (x >= 1 && x <= 12 && Math.floor(x) === x) ? x : null;
    if (x instanceof Date) return null;
    const s = lbl(x).toUpperCase();
    const m = s.match(/^(\d{1,2})\s*월?$/);
    if (m) return (+m[1] >= 1 && +m[1] <= 12) ? +m[1] : null;
    const e = EN.indexOf(s.slice(0, 3));
    return (e !== -1 && /^[A-Z]{3}[A-Z]*\.?$/.test(s)) ? e + 1 : null;
  };
  const yearOf = x => { const r = rateYearRange_(x); return r ? +r[0].slice(0, 4) : null; };
  // 아래 줄 기간 칸 수: 월(1월·1·JAN) 또는 분기(1Q·1분기)
  const nMonths = r => (r >= 0 && r < v.length) ? v[r].filter(x => monthOf(x) || rateQuarter_(x, 2000)).length : 0;
  const nYears = r => (r >= 0 && r < v.length) ? v[r].filter(x => yearOf(x)).length : 0;
  let yRow = -1, mRow = -1;
  if (nYears(hr) >= 1 && nMonths(hr + 1) >= 2) { yRow = hr; mRow = hr + 1; }
  else if (nMonths(hr) >= 2 && nYears(hr - 1) >= 1) { yRow = hr - 1; mRow = hr; }
  let dataStart = hr + 1, perCols;
  if (yRow !== -1) {
    dataStart = Math.max(yRow, mRow) + 1;
    const other = yRow === hr ? mRow : yRow;
    H = v[hr].map((x, c) => lbl(x) || lbl(v[other][c]));   // 세로 병합된 구분 열 이름은 다른 줄에서
    let yr = null;
    perCols = [];
    v[yRow].forEach((x, c) => {
      const y = yearOf(x);
      if (y) yr = y;
      if (!yr) return;
      const m = monthOf(v[mRow][c]);
      if (m) { const ym = yr + '-' + ('0' + m).slice(-2); perCols.push({ c: c, p: [ym, ym] }); return; }
      const q = rateQuarter_(v[mRow][c], yr);
      if (q) perCols.push({ c: c, p: q });
    });
  } else {
    // 가로형 판단(한 줄 머리글): 헤더에 기간 칸이 2개 이상
    perCols = H.map((h, c) => ({ c: c, p: rateHeaderPeriod_(v[hr][c], defYear) })).filter(x => x.p);
  }
  const findCol = re => H.findIndex(h => h && re.test(h));
  let portCol = findCol(RATE_HDR.port);
  if (portCol === -1) portCol = findCol(RATE_HDR.portLoose);
  const data = v.slice(dataStart).filter(r => r.some(x => x !== '' && x !== null));
  const isNum = x => x !== '' && x !== null && logiNum_(x) !== null;
  const records = [];
  let keyColIdx, items = [];

  if (perCols.length >= 2) {
    // ── 가로형 ──
    const firstPer = Math.min.apply(null, perCols.map(x => x.c));
    const itemCol = H.findIndex((h, c) => c < firstPer && c !== portCol && RATE_HDR.item.test(h));
    keyColIdx = H.map((h, c) => c).filter(c => c < firstPer && c !== itemCol && H[c] && !RATE_HDR.note.test(H[c]));
    const carry = {};
    data.forEach(row => {
      keyColIdx.forEach(c => { if (row[c] === '' || row[c] === null) row[c] = carry[c] || ''; else carry[c] = row[c]; });
      if (itemCol !== -1) { if (row[itemCol] === '' || row[itemCol] === null) row[itemCol] = carry.item || ''; else carry.item = row[itemCol]; }
      const item = itemCol !== -1 ? lbl(row[itemCol]) || '요율' : '요율';
      perCols.forEach(pc => {
        if (!isNum(row[pc.c])) return;
        records.push({ keys: keyColIdx.map(c => lbl(row[c])), item: item, from: pc.p[0], to: pc.p[1], val: logiNum_(row[pc.c]) });
      });
    });
  } else {
    // ── 목록형 ──
    const cFrom = findCol(RATE_HDR.from), cTo = findCol(RATE_HDR.to), cPer = findCol(RATE_HDR.period);
    const cYm = findCol(RATE_HDR.ym), cYear = findCol(RATE_HDR.year), cQ = findCol(RATE_HDR.quarter);
    const periodCols = [cFrom, cTo, cPer, cYm, cYear, cQ].filter(c => c !== -1);
    if (!periodCols.length) warnings.push('[' + sh.getName() + '] 탭: 적용기간/년월/연도 열을 못 찾아 모든 요율을 "기간 제한 없음"으로 봅니다');
    // 숫자 칸이 60% 이상인 열 = 요율 항목, 나머지 글자 열 = 구분 열
    const rateColIdx = [], kc = [];
    H.forEach((h, c) => {
      if (!h || periodCols.indexOf(c) !== -1 || RATE_HDR.note.test(h)) return;
      const vals = data.map(r => r[c]).filter(x => x !== '' && x !== null);
      const numShare = vals.length ? vals.filter(isNum).length / vals.length : 0;
      if (c !== portCol && vals.length && numShare >= 0.6) rateColIdx.push(c); else kc.push(c);
    });
    keyColIdx = kc;
    items = rateColIdx.map(c => H[c]);
    const carry = {};
    // 연도별로 표를 아래로 이어 붙인 경우: "2023년 해상운임" 같은 제목 줄의 연도 (첫 블록 제목은 머리글 위에 있음)
    const firstTitle = v.slice(0, hr).map(r => r.filter(x => x !== '' && x !== null).join(' ')).join(' ').match(/(20\d{2})\s*년?|(\d{2})\s*년/);
    let blockYear = firstTitle ? Number(firstTitle[1] || '20' + firstTitle[2]) : null;
    data.forEach(row => {
      const filled = row.filter(x => x !== '' && x !== null);
      const yrTitle = filled.length <= 3 && !rateColIdx.some(c => isNum(row[c])) &&
        filled.map(x => String(x)).join(' ').match(/(20\d{2})\s*년?|(\d{2})\s*년/);
      if (yrTitle) { blockYear = Number(yrTitle[1] || '20' + yrTitle[2]); return; }
      if (row.filter((x, c) => H[c] && lbl(x) === H[c]).length >= 2) return;   // 블록마다 반복되는 머리글 줄
      // 병합 셀 대비 빈 칸은 위 줄 값을 이어 쓰되, 적용종료일 빈칸은 "계속 유효"라는 뜻이라 잇지 않는다
      keyColIdx.concat(periodCols).forEach(c => {
        if (c === cTo) return;
        if (row[c] === '' || row[c] === null) row[c] = carry[c] || ''; else carry[c] = row[c];
      });
      let from = '', to = '';
      const fy = cFrom !== -1 ? rateYearRange_(row[cFrom]) : null;
      if (fy) { from = fy[0]; to = fy[1]; }
      else if (cFrom !== -1) from = rateYm_(row[cFrom], defYear);
      if (cTo !== -1) { const ty = rateYearRange_(row[cTo]); to = ty ? ty[1] : (rateYm_(row[cTo], defYear) || to); }
      const py = !from && cPer !== -1 ? rateYearRange_(row[cPer]) : null;
      if (py) { from = py[0]; to = py[1]; }
      if (!from && cPer !== -1) {
        const parts = String(row[cPer] instanceof Date ? logiYm_(row[cPer]) : row[cPer] || '').split(/\s*[~∼–]\s*|\s+-\s+/);
        const q = rateQuarter_(parts[0], defYear);
        if (q) { from = q[0]; to = q[1]; }
        else { from = rateYm_(parts[0], defYear); to = parts[1] ? rateYm_(parts[1], defYear) : ''; }
      }
      if (!from && cYm !== -1) { const yy = rateYearRange_(row[cYm]); if (yy) { from = yy[0]; to = yy[1]; } else from = to = rateYm_(row[cYm], defYear); }
      const yv = cYear !== -1 ? rateYearRange_(row[cYear]) : null;
      if (!from && yv) {
        const y = +yv[0].slice(0, 4);
        const q = cQ !== -1 ? rateQuarter_(row[cQ], y) : null;
        if (q) { from = q[0]; to = q[1]; } else { from = y + '-01'; to = y + '-12'; }
      }
      if (!from && blockYear) { from = blockYear + '-01'; to = blockYear + '-12'; }
      rateColIdx.forEach(c => {
        if (!isNum(row[c])) return;
        records.push({ keys: keyColIdx.map(k => lbl(row[k])), item: H[c], from: from, to: to, val: logiNum_(row[c]) });
      });
    });
  }
  const itemSet = items.slice();
  records.forEach(r => { if (itemSet.indexOf(r.item) === -1) itemSet.push(r.item); });
  const noPeriod = records.filter(r => !r.from).length;
  if (noPeriod) warnings.push('[' + sh.getName() + '] 탭: 적용 연도/기간을 못 읽은 요율 ' + noPeriod + '건(전체 ' + records.length +
    '건) → 이 요율은 모든 기간에 같은 값으로 보입니다. debugRates() 로그로 탭 모양 확인 필요');
  return {
    records: records,
    keyCols: keyColIdx.map(c => H[c]),
    items: itemSet,
    portIdx: keyColIdx.indexOf(portCol),
    sheet: sh.getName(),
    mode: perCols.length >= 2 ? (yRow !== -1 ? '가로형(위 줄 연도 · 아래 줄 월/분기)' : '가로형(헤더=기간)') : '목록형',
    headerRows: yRow !== -1 ? [Math.min(yRow, mRow) + 1, Math.max(yRow, mRow) + 1] : [hr + 1],
    url: 'https://docs.google.com/spreadsheets/d/' + ss.getId() + '/edit#gid=' + sh.getSheetId()
  };
}

/** 확인용: 요율 탭을 어떻게 읽었는지 로그로 */
function debugRates() {
  const w = [];
  const r = readRates_(SpreadsheetApp.openById(LOGI_SPREADSHEET_ID), w);
  Logger.log('탭 [' + r.sheet + '] · ' + r.mode + ' · 구분 열 ' + JSON.stringify(r.keyCols) + ' (포트 = ' + (r.keyCols[r.portIdx] || '못 찾음') + ')' +
    ' · 요율 항목 ' + JSON.stringify(r.items) + ' · 레코드 ' + r.records.length + '건');
  Logger.log('머리글 줄: ' + JSON.stringify(r.headerRows) + ' · 기간 범위: ' + (r.records.length ? r.records.map(x => x.from).filter(Boolean).sort()[0] + ' ~ ' +
    r.records.map(x => x.to || x.from).filter(Boolean).sort().pop() : '-') + ' · 기간 없는 요율 ' + r.records.filter(x => !x.from).length + '건');
  const sh = SpreadsheetApp.openById(LOGI_SPREADSHEET_ID).getSheetByName(r.sheet);
  if (sh) sh.getRange(1, 1, Math.min(sh.getLastRow(), 5), Math.min(sh.getLastColumn(), 16)).getValues()
    .forEach((row, i) => Logger.log('   원문 ' + (i + 1) + '행: ' + JSON.stringify(row)));
  r.records.slice(0, 10).forEach(x => Logger.log('   ' + JSON.stringify(x)));
  if (w.length) Logger.log('경고: ' + JSON.stringify(w));
}

// ── 화면용 데이터 한 번에 ────────────────────────────────────────
function getLogisticsDashboard() {
  // [2026-11-06] 저장본(Code.gs refreshWebSnapshots)이 있으면 바로 보냄 — 없으면 직접 계산해 저장
  const snap = (typeof snapLoad_ === 'function') ? snapLoad_('logi') : null;
  // [2026-11-09] 예전 형식 저장본(실제 지급 데이터 actualSea 없음)이면 쓰지 않고 새로 만든다
  if (snap && snap.indexOf('"actualSea"') !== -1) return snap;
  // 날짜(Date) 등이 섞여도 웹앱 전달이 실패하지 않도록 JSON 문자열로 보낸다
  const fresh = JSON.stringify(buildLogisticsDashboard_());
  try { if (typeof snapSave_ === 'function') snapSave_('logi', fresh); } catch (e) { Logger.log('물류비 저장본 저장 실패: ' + e); }
  return fresh;
}

function buildLogisticsDashboard_() {
  const warnings = [];
  const ss = SpreadsheetApp.openById(LOGI_SPREADSHEET_ID);
  let syncMsg = '';
  try { syncMsg = syncAtaLedgerNow().message; } catch (e) { warnings.push('ATA 누적 갱신 실패: ' + e.message); }
  try { const m = updateScfiIfStale_(); if (m) syncMsg += ' · ' + m; } catch (e) { warnings.push('SCFI 자동 수집 실패: ' + e.message); }
  const costDiag = [];
  const costs = readCostRows_(ss, warnings, costDiag);
  // Looker 표기와 맞추기 위해 물류비는 "백만원"으로 표시. 시트 값이 원 단위(큰 숫자)면 자동 환산.
  const nz = costs.map(r => Math.abs(r.cost)).filter(v => v > 0).sort((a, b) => a - b);
  const median = nz.length ? nz[Math.floor(nz.length / 2)] : 0;
  let costUnitNote = '백만원';
  if (median >= 100000) {
    costs.forEach(r => { r.cost = r.cost / 1e6; r.sea = r.sea / 1e6; r.inland = r.inland / 1e6; });
    costUnitNote = '백만원 (시트 원 단위를 자동 환산)';
  }
  return {
    costUnitNote: costUnitNote,
    costDiag: costDiag,
    containers: readAtaLedger_(ss),
    costs: costs,
    scfi: readScfi_(warnings),
    missingRates: (function () { try { return tongMissingRates_(ss); } catch (e) { return []; } })(),
    actualSea: (function () { try { return tongActualSea_(ss); } catch (e) { warnings.push('실제 해상운임(할증료 포함) 집계 실패: ' + e.message); return []; } })(),
    rates: (function () { try { return readRates_(ss, warnings); } catch (e) { warnings.push('요율 탭 읽기 실패: ' + e.message); return { records: [], keyCols: [], items: [], portIdx: -1 }; } })(),
    fcst: readFcstContainers_(ss, warnings),
    warnings: warnings,
    syncMsg: syncMsg,
    logiUrl: 'https://docs.google.com/spreadsheets/d/' + LOGI_SPREADSHEET_ID + '/edit' +
      (ss.getSheetByName(LOGI_TONG_SHEET) ? '#gid=' + ss.getSheetByName(LOGI_TONG_SHEET).getSheetId() : ''),
    scfiUrl: 'https://docs.google.com/spreadsheets/d/' + SCFI_SPREADSHEET_ID + '/edit',
    generatedAt: Utilities.formatDate(new Date(), 'Asia/Seoul', 'yyyy-MM-dd HH:mm')
  };
}

/** 화면에 안 나올 때 실행: 단계별로 몇 건을 읽었는지, 어디서 실패하는지 로그로 보여준다 */
function debugLogisticsDashboard() {
  const t0 = Date.now();
  try {
    const d = buildLogisticsDashboard_();
    Logger.log('ATA 누적 갱신: ' + (d.syncMsg || '(메시지 없음)'));
    Logger.log('컨테이너(ATA 누적) ' + d.containers.length + '건 · 연도 분포 ' + JSON.stringify(countBy_(d.containers, 'y')));
    Logger.log('물류비 행 ' + d.costs.length + '건 · 연도 분포 ' + JSON.stringify(countBy_(d.costs, 'y')) +
      ' · 사업군 ' + JSON.stringify(countBy_(d.costs, 'biz')) + ' · 판매채널 ' + JSON.stringify(countBy_(d.costs, 'ch')) +
      ' · 단위 ' + d.costUnitNote);
    if (d.costs.length) Logger.log('물류비 첫 행 예시: ' + JSON.stringify(d.costs[0]));
    (d.costDiag || []).forEach(x => Logger.log('읽은 탭 [' + x.sheet + '] ' + (x.cols ? x.headerRow + '행 헤더 · 열 ' + JSON.stringify(x.cols) +
      ' · ' + x.rows + '행 읽음' + (x.noYm ? ' · 년월 해석 실패 ' + x.noYm + '행' : '') : '헤더 못 찾음')));
    (d.costDiag || []).filter(x => x.bizStat).forEach(x => Logger.log('사업군 판정 [' + x.sheet + '] (포워더 → 판매채널 = 사업군 : 줄 수)\n' +
      Object.keys(x.bizStat).sort().map(k => '   ' + k + ' : ' + x.bizStat[k]).join('\n')));
    Logger.log('년월별 물동량(FEU) ' + JSON.stringify(sumBy_(d.costs, 'ym', 'cntr')));
    Logger.log('년월별 물류비(백만원) ' + JSON.stringify(sumBy_(d.costs, 'ym', 'cost')));
    Logger.log('SCFI ' + d.scfi.length + '주 · 첫 ' + JSON.stringify(d.scfi[0] || null) + ' · 마지막 ' + JSON.stringify(d.scfi[d.scfi.length - 1] || null));
    Logger.log('FCST 버전 ' + JSON.stringify(d.fcst.versions) + ' · 행 ' + d.fcst.rows.length);
    Logger.log('경고 ' + d.warnings.length + '건: ' + JSON.stringify(d.warnings));
    Logger.log('전송 크기 ' + Math.round(JSON.stringify(d).length / 1024) + 'KB · 소요 ' + ((Date.now() - t0) / 1000).toFixed(1) + '초');
  } catch (e) {
    Logger.log('실패: ' + e.message + '\n' + e.stack);
  }
}
function sumBy_(arr, k, f) { const o = {}; arr.forEach(r => { o[r[k]] = Math.round(((o[r[k]] || 0) + r[f]) * 100) / 100; }); return o; }
function countBy_(arr, k) { const o = {}; arr.forEach(r => { o[r[k]] = (o[r[k]] || 0) + 1; }); return o; }

function setupDailyLogisticsTrigger() {
  ScriptApp.getProjectTriggers().forEach(t => {
    if (t.getHandlerFunction() === 'syncAtaLedgerNow') ScriptApp.deleteTrigger(t);
  });
  ScriptApp.newTrigger('syncAtaLedgerNow').timeBased().everyDays(1).atHour(7).nearMinute(45).create();
}

/** 처음 한 번 실행: 두 파일의 탭·헤더를 어떻게 인식했는지 로그로 보여준다 */
function debugLogisticsSources() {
  [['물동량 파일', LOGI_SPREADSHEET_ID, COST_ROLES], ['SCFI 파일', SCFI_SPREADSHEET_ID, SCFI_ROLES]].forEach(src => {
    Logger.log('════════ ' + src[0] + ' ════════');
    let ss;
    try { ss = SpreadsheetApp.openById(src[1]); } catch (e) { Logger.log('열 수 없음: ' + e); return; }
    ss.getSheets().forEach(sh => {
      const lastRow = sh.getLastRow(), lastCol = sh.getLastColumn();
      Logger.log('── 탭 [' + sh.getName() + '] ' + lastRow + '행 × ' + lastCol + '열');
      if (lastRow < 1 || lastCol < 1) return;
      const v = sh.getRange(1, 1, Math.min(lastRow, 6), lastCol).getValues();
      v.forEach((r, i) => Logger.log('   ' + (i + 1) + '행: ' + JSON.stringify(r.slice(0, 15))));
      const full = sh.getRange(1, 1, Math.min(lastRow, 20), lastCol).getValues();
      const h = logiFindHeader_(full, src[2], [src[2] === SCFI_ROLES ? 'date' : 'ym']);
      Logger.log('   → 인식 결과: ' + (h ? (h.rowIdx + 1) + '행을 헤더로, 열 = ' + JSON.stringify(h.col) : '헤더 못 찾음'));
    });
  });
}

/**
 * 확인용(시트에 쓰지 않음): 물동량X물류비 파일의 탭 목록과 [통합]·해상운임 요율·내륙운임 요율 탭의 앞부분,
 * 포워더 취합(트래킹) 파일의 탭별 머리글을 로그로 출력한다. 양식이 바뀌었을 때 이 로그를 보고 맞춘다.
 */
function dumpLogiLayout() {
  const L = s => Logger.log(s);
  const cut = row => JSON.stringify(row.map(x => x instanceof Date ? Utilities.formatDate(x, 'Asia/Seoul', 'yyyy-MM-dd') : x)
    .slice(0, 30)).slice(0, 900);
  const ss = SpreadsheetApp.openById(LOGI_SPREADSHEET_ID);
  L('════ 물동량X물류비 파일 탭: ' + JSON.stringify(ss.getSheets().map(s => s.getName() + '(' + s.getLastRow() + '행×' + s.getLastColumn() + '열)')));
  ss.getSheets().filter(s => /통합|요율/.test(s.getName())).forEach(sh => {
    const n = /통합/.test(sh.getName()) ? 4 : 8;
    L('──── [' + sh.getName() + '] 앞 ' + n + '행');
    if (sh.getLastRow() < 1) return;
    const v = sh.getRange(1, 1, Math.min(sh.getLastRow(), n), Math.min(sh.getLastColumn(), 40)).getValues();
    v.forEach((row, i) => L('   ' + (i + 1) + '행: ' + cut(row)));
    if (/통합/.test(sh.getName())) {
      const f = sh.getRange(2, 1, 1, Math.min(sh.getLastColumn(), 40)).getFormulas()[0];
      L('   2행 수식 있는 열: ' + JSON.stringify(f.map((x, c) => x ? String.fromCharCode(65 + (c % 26)) + (c >= 26 ? '+' : '') + ':' + x.slice(0, 60) : '').filter(Boolean)));
      L('   마지막 3행: ');
      sh.getRange(Math.max(2, sh.getLastRow() - 2), 1, Math.min(3, sh.getLastRow() - 1), Math.min(sh.getLastColumn(), 40)).getValues().forEach(r => L('      ' + cut(r)));
    }
  });
  const trk = SpreadsheetApp.openById(LOGI_TRACKING_SRC_ID);
  L('════ 포워더 취합 파일 "' + trk.getName() + '" 탭');
  trk.getSheets().forEach(sh => {
    if (sh.getLastRow() < 1) return;
    const v = sh.getRange(1, 1, Math.min(sh.getLastRow(), 6), Math.min(sh.getLastColumn(), 40)).getValues();
    const hr = logiFindTongHeader_(v);
    L('   [' + sh.getName() + '] ' + sh.getLastRow() + '행 · 머리글 ' + (hr === -1 ? '(CNTR NO. 없음) 1행: ' + cut(v[0]) : (hr + 1) + '행: ' + cut(v[hr]) + ' · 다음 행: ' + cut(v[hr + 1] || [])));
  });
}


/* ═════════ [2026-11-09] 포워더 월 물류비 청구 파일 → [통합] 실제 금액으로 수정 ═════════
 *  한솔 "Tracking Form_COWAY_YYMM_해상물류비_한솔로지스틱스.xlsx" (메일 "[코웨이] N월 해상 물류비 (Tracking Report 기준)")
 *  청구 파일 한 줄 = 부킹(인보이스) 1건 · 20'/40'/LCL (Shipping) 대수 · Logistics Cost Information:
 *    EX.RATE · Ocean Freight(USD) · Ocean Freight(KRW) · Shipping Surcharges(KRW) · Inland Haulage Charges(KRW) · Total(KRW)
 *  [통합]은 컨테이너 1대 = 1줄이고 컨테이너 번호가 없음 → ATD 날짜+POL+POD+규격으로 맞추고, 남는 줄은 같은 달 POL+POD+규격으로
 *  고치는 칸 (맞춘 줄만):
 *    P Ocean 단가  = 해상 USD ÷ 대수          → R Ocean 금액(=P×$AA$12 연간 고정 환율 수식) 그대로
 *    Q Inland 단가 = 내륙 KRW ÷ 대수          → S·T 수식 그대로
 *    W 할증료(총액) = 할증료 KRW ÷ 청구 환율 ÷ 대수 (USD) · X 운임+할증료 = T + W×$AA$12
 *    LCL 줄          = R Ocean 금액에 해상 USD×$AA$12 (LCL은 단가 없음)
 *    비고           = "청구확정 한솔 2026-10 · BK …"  ← 이 표시가 있는 줄은 자동 채우기(요율표 단가)가 다시 덮어쓰지 않음
 *  사용: previewHansolBill('2026-10') 로 로그 확인 → applyHansolBill('2026-10') 로 반영 (인자 없으면 지난달) */
const TONG_BILL_MARK = '청구확정';
const BILL_SOURCES = {
  '한솔': { fwd: '한솔', query: 'from:(hansol.com) subject:(해상 물류비) has:attachment' }
};
function previewHansolBill(ym) { return applyForwarderBill_('한솔', ym, true); }
function applyHansolBill(ym) { return applyForwarderBill_('한솔', ym, false); }

function billPrevYm_() { const d = new Date(); d.setDate(1); d.setMonth(d.getMonth() - 1); return Utilities.formatDate(d, 'Asia/Seoul', 'yyyy-MM'); }

/** 메일에서 그 달 청구 파일(xlsx) 찾기 → 표 값 */
function billReadAttachment_(src, ym) {
  const yymm = ym.slice(2, 4) + ym.slice(5, 7), mon = Number(ym.slice(5, 7));
  const threads = GmailApp.search(src.query + ' newer_than:200d', 0, 30);
  const cands = [];
  threads.forEach(t => t.getMessages().forEach(m => m.getAttachments().forEach(a => {
    const n = String(a.getName() || '');
    if (!/\.xls[xm]?$/i.test(n)) return;
    const hit = n.indexOf(yymm) !== -1 || new RegExp('(^|\\D)' + mon + '\\s*월').test(m.getSubject());
    if (hit) cands.push({ m: m, a: a, name: n, date: m.getDate() });
  })));
  if (!cands.length) throw new Error(src.fwd + ' ' + ym + ' 청구 파일 메일을 못 찾음 (검색: ' + src.query + ', 파일명에 ' + yymm + ' 또는 제목에 ' + mon + '월)');
  cands.sort((a, b) => b.date - a.date);
  const c = cands[0];
  const tmp = Drive.Files.create({ name: 'tmp_bill_' + Date.now(), mimeType: MimeType.GOOGLE_SHEETS }, excelBlob_(c.a));
  try {
    const ss = SpreadsheetApp.openById(tmp.id);
    for (const sh of ss.getSheets()) {
      if (sh.getLastRow() < 2) continue;
      const v = sh.getRange(1, 1, sh.getLastRow(), sh.getLastColumn()).getValues();
      if (logiFindTongHeader_(v) !== -1) return { v: v, file: c.name, mail: Utilities.formatDate(c.date, 'Asia/Seoul', 'yyyy-MM-dd'), sheet: sh.getName() };
    }
    throw new Error('청구 파일에서 CNTR NO. 머리글이 있는 탭을 못 찾음: ' + c.name);
  } finally { Drive.Files.remove(tmp.id); }
}

/** 청구 표 → 부킹 줄 목록 */
function billParse_(v, ym) {
  const hi = logiFindTongHeader_(v);
  const raw = v[hi].map(x => String(x == null ? '' : x).replace(/\s+/g, ' ').trim().toUpperCase());
  const f = re => raw.findIndex(x => re.test(x));
  const c = { lead: f(/^LADING/), pol: f(/^POL$/), pod: f(/^POD$/), atd: f(/^ATD/), bk: f(/^BOOKING/), inv: f(/^INVOICE/), fac: f(/^FACTORY/),
    s20: f(/^20.*SHIPPING/), s40: f(/^40.*SHIPPING/), lcl: f(/^LCL.*SHIPPING/), rate: f(/^EX\.?\s*RATE/),
    usd: f(/OCEAN\s*FREIGHT.*USD/), okrw: f(/OCEAN\s*FREIGHT.*KRW/), sur: f(/SURCHARGE/), inl: f(/INLAND/), tot: f(/^TOTAL/) };
  ['pol', 'pod', 'atd', 'usd', 'inl'].forEach(k => { if (c[k] === -1) throw new Error('청구 파일 열을 못 찾음: ' + k + ' (머리글: ' + raw.filter(Boolean).join(' | ') + ')'); });
  const n = x => logiNum_(x) || 0, out = [];
  for (let r = hi + 1; r < v.length; r++) {
    const row = v[r];
    const usd = n(row[c.usd]), inl = n(row[c.inl]), sur = c.sur !== -1 ? n(row[c.sur]) : 0;
    if (!usd && !inl && !sur) continue;                       // 금액 없는 줄(같은 부킹의 다음 컨테이너 줄 등)
    const d = logiParseDate_(row[c.atd]);
    let rowYm = d ? Utilities.formatDate(d, 'Asia/Seoul', 'yyyy-MM') : '';
    if (!rowYm && c.lead !== -1) { const m = String(row[c.lead]).match(/(\d{2})\.(\d{1,2})/); if (m) rowYm = '20' + m[1] + '-' + ('0' + m[2]).slice(-2); }
    const k20 = c.s20 !== -1 ? n(row[c.s20]) : 0, k40 = c.s40 !== -1 ? n(row[c.s40]) : 0, kl = c.lcl !== -1 ? n(row[c.lcl]) : 0;
    const rate = c.rate !== -1 ? n(row[c.rate]) : 0;
    const base = { ym: rowYm, day: d ? Utilities.formatDate(d, 'Asia/Seoul', 'yyyy-MM-dd') : '', pol: tongNormPort_(row[c.pol]), pod: tongNormPort_(row[c.pod]),
      rawPol: String(row[c.pol] || '').trim(), rawPod: String(row[c.pod] || '').trim(), bk: c.bk !== -1 ? String(row[c.bk] || '').trim() : '',
      rate: rate, total: c.tot !== -1 ? n(row[c.tot]) : 0, sheetRow: r + 1 };
    const cnt = k20 + k40;
    if (cnt > 0) {
      // 20'·40'가 한 줄에 같이 있으면 대수 비율로 나눔
      [['20', k20], ['40', k40]].forEach(p => {
        if (!p[1]) return;
        const share = p[1] / cnt;
        out.push(Object.assign({}, base, { size: p[0], n: p[1], usd: usd * share, inl: inl * share, sur: sur * share }));
      });
    } else if (kl > 0 || usd || inl) {
      out.push(Object.assign({}, base, { size: 'LCL', n: 1, usd: usd, inl: inl, sur: sur }));
    }
  }
  return out.filter(b => !ym || b.ym === ym);
}

function applyForwarderBill_(fwdKey, ym, dryRun) {
  ym = ym || billPrevYm_();
  const src = BILL_SOURCES[fwdKey];
  const L = s => Logger.log(s);
  const file = billReadAttachment_(src, ym);
  const bills = billParse_(file.v, ym);
  const r2 = x => Math.round(x * 100) / 100, r0 = x => Math.round(x);

  const ss = SpreadsheetApp.openById(LOGI_SPREADSHEET_ID), dst = ss.getSheetByName(LOGI_TONG_SHEET);
  const all = dst.getRange(1, 1, dst.getLastRow(), dst.getLastColumn()).getValues();
  const t = tongCols_(all);
  const C = t.C, hdr = t.hdr, sheetRow = i => t.h.rowIdx + 2 + i;
  const col = re => hdr.findIndex(x => re.test(x));
  const cNote = col(/^비고/), cSur = col(/^할증료/), cX = col(/^운임\s*\+\s*할증료/), cT = C.ta;
  const rateRef = '$AA$12';   // [통합] Ocean 적용환율(연간 고정)
  const isLcl = r => /LCL/i.test(String(r[C.size] || ''));
  const sizeOf = r => isLcl(r) ? 'LCL' : tongNormSize_(r[C.size]);

  // [통합] 그 달 그 포워더 줄
  const rows = [];
  t.body.forEach((r, i) => {
    if (t.ymOfRow(r) !== ym || String(r[C.fwd] || '').indexOf(src.fwd) === -1 || !(logiNum_(r[C.qty]) > 0)) return;
    const d = C.atd !== -1 ? logiParseDate_(r[C.atd]) : null;
    rows.push({ i: i, day: d ? Utilities.formatDate(d, 'Asia/Seoul', 'yyyy-MM-dd') : '', pol: tongNormPort_(r[C.pol]), pod: tongNormPort_(r[C.pod]), size: sizeOf(r), r: r });
  });

  // 청구 → 컨테이너 1대 단위 칸
  const slots = [];
  bills.forEach(b => { for (let k = 0; k < b.n; k++) slots.push({ b: b, used: false }); });
  const take = (row, exact) => {
    const s = slots.find(x => !x.used && x.b.pol === row.pol && x.b.pod === row.pod && x.b.size === row.size && (!exact || x.b.day === row.day));
    if (s) s.used = true;
    return s;
  };
  const match = {};
  rows.forEach(row => { const s = take(row, true); if (s) match[row.i] = { s: s, how: 'ATD' }; });
  rows.forEach(row => { if (match[row.i]) return; const s = take(row, false); if (s) match[row.i] = { s: s, how: '같은 달' }; });

  // 바꿀 값
  const ch = [];
  let before = 0, after = 0, billTot = 0;
  const AA = logiNum_(all[11] && all[11][26]) || 0;   // AA12 값(로그 비교용)
  bills.forEach(b => { billTot += b.total || 0; });
  rows.forEach(row => {
    const m = match[row.i], r = row.r;
    before += (logiNum_(r[C.ta]) || 0) + (cSur !== -1 ? (logiNum_(r[cSur]) || 0) * AA : 0);
    if (!m) return;
    const b = m.s.b, n = b.n;
    const p = row.size === 'LCL' ? null : r2(b.usd / n);
    const q = r0(b.inl / n);
    const w = b.sur && b.rate ? r2(b.sur / b.rate / n) : (b.sur ? r2(b.sur / (AA || 1) / n) : 0);
    after += (row.size === 'LCL' ? r2(b.usd / n) * AA : p * AA) + q + w * AA;
    ch.push({ i: row.i, p: p, q: q, w: w, lclUsd: row.size === 'LCL' ? r2(b.usd / n) : null, how: m.how,
      note: TONG_BILL_MARK + ' ' + src.fwd + ' ' + ym + (b.bk ? ' · BK ' + b.bk : '') + (m.how !== 'ATD' ? ' · ' + m.how + ' 매칭' : ''),
      old: { p: logiNum_(r[C.pu]), q: logiNum_(r[C.qu]) }, label: [row.day, String(r[C.pol]).trim() + '→' + String(r[C.pod]).trim(), String(r[C.size]).trim()].join(' ') });
  });
  const leftSlots = slots.filter(s => !s.used), leftRows = rows.filter(r => !match[r.i]);

  // 로그
  L((dryRun ? '[미리보기 — 시트에 쓰지 않음] ' : '[반영] ') + src.fwd + ' ' + ym + ' 청구 → [통합]  · 파일 ' + file.file + ' (메일 ' + file.mail + ', 탭 ' + file.sheet + ')');
  L('   청구 파일: 부킹 ' + bills.length + '줄 · 컨테이너 ' + slots.length + '대 · Total ' + r0(billTot).toLocaleString() + '원');
  L('   [통합] ' + ym + ' ' + src.fwd + ' 줄: ' + rows.length + '줄 → 맞춤 ' + ch.length + '줄 (ATD 같은 날 ' + ch.filter(x => x.how === 'ATD').length + ' · 같은 달 ' + ch.filter(x => x.how !== 'ATD').length + ')');
  L('   합계(연간 고정환율 ' + AA + ' 기준): 수정 전 ' + r0(before).toLocaleString() + '원 → 수정 후 ' + r0(after + leftRows.reduce((s, x) => s + (logiNum_(x.r[C.ta]) || 0), 0)).toLocaleString() + '원' +
    '  (청구 파일 Total은 부킹별 청구 환율 기준 ' + r0(billTot).toLocaleString() + '원)');
  const grp = {};
  ch.forEach(x => { const k = x.label.slice(11) + ' | 해상 $' + (x.p === null ? 'LCL ' + x.lclUsd : x.p) + ' · 내륙 ' + x.q.toLocaleString() + (x.w ? ' · 할증 $' + x.w : '') + ' (전 $' + x.old.p + ' / ' + (x.old.q || 0).toLocaleString() + ')'; grp[k] = (grp[k] || 0) + 1; });
  Object.keys(grp).slice(0, 80).forEach(k => L('     ' + k + ' : ' + grp[k] + '줄'));
  if (leftRows.length) {
    const g = {}; leftRows.forEach(x => { const k = x.day + ' ' + x.r[C.pol] + '→' + x.r[C.pod] + ' ' + x.r[C.size]; g[k] = (g[k] || 0) + 1; });
    L('   ⚠ 청구 파일에 없는 [통합] 줄 ' + leftRows.length + '줄 (그대로 둠): ' + Object.keys(g).map(k => k + ' ×' + g[k]).join(' / '));
  }
  if (leftSlots.length) {
    const g = {}; leftSlots.forEach(x => { const k = x.b.day + ' ' + x.b.rawPol + '→' + x.b.rawPod + ' ' + x.b.size + (x.b.bk ? ' BK ' + x.b.bk : ''); g[k] = (g[k] || 0) + 1; });
    L('   ⚠ [통합]에 줄이 없는 청구 컨테이너 ' + leftSlots.length + '대 (추가 안 함 — 트래킹/ATD 확인): ' + Object.keys(g).map(k => k + ' ×' + g[k]).join(' / '));
  }

  if (!dryRun && ch.length) {
    const i0 = Math.min.apply(null, ch.map(x => x.i)), i1 = Math.max.apply(null, ch.map(x => x.i)), nRows = i1 - i0 + 1;
    const putCol = (c, fn) => {
      if (c === -1) return;
      const rng = dst.getRange(sheetRow(i0), c + 1, nRows, 1);
      const fs = rng.getFormulas(), vs = rng.getValues();
      const out = vs.map((r, k) => [fs[k][0] ? fs[k][0] : r[0]]);
      ch.forEach(x => { const val = fn(x, sheetRow(x.i)); if (val !== undefined) out[x.i - i0][0] = val; });
      rng.setValues(out);
    };
    const A1 = (c, row) => { let s = '', n = c + 1; while (n) { const m = (n - 1) % 26; s = String.fromCharCode(65 + m) + s; n = Math.floor((n - 1) / 26); } return s + row; };
    putCol(C.pu, x => x.p === null ? '' : x.p);
    putCol(C.qu, x => x.q);
    putCol(C.pa, x => x.lclUsd !== null ? '=' + x.lclUsd + '*' + rateRef : undefined);
    putCol(cSur, x => x.w || '');
    putCol(cX, (x, row) => (cT !== -1 && cSur !== -1) ? '=' + A1(cT, row) + '+' + A1(cSur, row) + '*' + rateRef : undefined);
    putCol(cNote, x => x.note);
  }
  const msg = src.fwd + ' ' + ym + ' 청구 반영' + (dryRun ? '(미리보기)' : '') + ': [통합] ' + ch.length + '/' + rows.length + '줄 수정' +
    (leftRows.length ? ' · 청구에 없는 줄 ' + leftRows.length : '') + (leftSlots.length ? ' · [통합]에 없는 청구 ' + leftSlots.length + '대' : '');
  L(msg);
  return { message: msg, changed: ch.length };
}


/** [2026-11-09] "우리 운임 vs 시장" 그래프용 — [통합] 탭에서 실제로 낸 해상운임(P Ocean 단가) + 할증료(W, USD)를
 *  POL·POD·규격·월(YEAR/MONTH)별로 대수 가중 합계. 화면에서 항로를 골라 (P+W)/대수 = 1대당 실제 지급액을 그린다.
 *  할증료 칸이 글자(예: "할증료 미확인")인 줄은 unk 로 따로 센다. LCL 은 제외. */
function tongActualSea_(ss) {
  const sh = ss.getSheetByName(LOGI_TONG_SHEET);
  if (!sh) return [];
  const T = tongCols_(sh.getDataRange().getValues());
  if (!T || T.C.pu === -1 || T.C.pod === -1 || T.C.size === -1) return [];
  const C = Object.assign({}, T.C, { sur: T.hdr.findIndex(x => /^할증료/.test(x)) }), agg = {};   // 할증료 열은 머리글 전체에서 (청구 반영 코드와 같은 방식)
  const num = v => { if (typeof v === 'number') return v; const s = String(v == null ? '' : v).replace(/[$,\s]/g, ''); return s === '' || isNaN(Number(s)) ? null : Number(s); };
  T.body.forEach(r => {
    const ym = T.ymOfRow(r); if (!ym) return;
    const sz = String(r[C.size] || '').toUpperCase();
    const size = /^20/.test(sz) ? 20 : /^40|HC|HQ/.test(sz) ? 40 : 0;
    if (!size) return;
    const p = num(r[C.pu]); if (p === null || p <= 0) return;
    const n = C.qty !== -1 ? (num(r[C.qty]) || 1) : 1;
    const pol = C.pol !== -1 ? String(r[C.pol] || '').trim() : '', pod = String(r[C.pod] || '').trim();
    const k = [pol, pod, size, ym].join('|');
    const a = agg[k] = agg[k] || { pol: pol, pod: pod, size: size, ym: ym, n: 0, p: 0, w: 0, wn: 0, unk: 0 };
    a.n += n; a.p += p * n;
    if (C.sur !== -1) {
      const raw = r[C.sur], w = num(raw);
      if (w !== null) { a.w += w * n; if (w > 0) a.wn += n; }
      else if (String(raw || '').trim()) a.unk += n;
    }
  });
  return Object.keys(agg).map(k => agg[k]);
}

/** 확인용: "실제 지급(운임+할증료)" 선이 안 나올 때 — ① [통합] 집계 결과 ② 화면 저장본에 들어 있는지 */
function debugActualSea() {
  const ss = SpreadsheetApp.openById(LOGI_SPREADSHEET_ID);
  const list = tongActualSea_(ss);
  Logger.log('① [통합] 집계: ' + list.length + '묶음 (POL·POD·규격·월)');
  [['동남아 PORT KLANG', /PORT\s*KLANG/i], ['미서안 LONG BEACH', /LONG\s*BEACH/i], ['미동안 NEW YORK', /NEW\s*YORK/i]].forEach(p => {
    const rows = list.filter(a => p[1].test(a.pod) && a.size === 40).sort((a, b) => a.ym.localeCompare(b.ym));
    Logger.log('   ' + p[0] + ' 40FT: ' + (rows.length ? rows.slice(-8).map(a => a.ym.slice(2) + ' 해상$' + Math.round(a.p / a.n) + '+할증$' + Math.round(a.w / a.n) + '(' + a.n + '대' + (a.unk ? ',미확인' + a.unk : '') + ')').join(' · ') : '없음'));
  });
  const snap = (typeof snapLoad_ === 'function') ? snapLoad_('logi') : null;
  const has = snap ? /"actualSea"\s*:\s*\[/.test(snap) : false;
  Logger.log('② 화면 저장본(물류비): ' + (snap ? (has ? '실제 지급 데이터 있음 ✅' : '실제 지급 데이터 없음 ❌ → 업데이트 버튼(또는 refreshWebSnapshots 실행)으로 저장본을 다시 만들어야 함') : '저장본 없음'));
}
