// "원장" 스프레드시트 — 조성원[유구생산팀] 파일 전용(아래 LEDGER_MAIL_* 설정 참고). 아직
// 출항 전, 앞으로 나가야 할 컨테이너를 포워더에 부킹 요청하기 위한 "미래 구간" 데이터라
// getLedger()(포트별 요약/원장)가 여기서만 읽는다. 명재완님 파일은 여기 안 들어간다 —
// 명재완님 파일은 별도의 CONTAINER_SPREADSHEET(아래 getOrCreateContainerTrackSpreadsheet_())로
// 완전히 분리돼 있다(컨테이너 추적의 "제품 조회" 전용). 자세한 배경은 아래 설정 블록 주석 참고.
const SPREADSHEET_ID = '1ahbBJp9Vknb8U4GCE4Sos2Pvhe0qwpyebudyPQ0SB0E';
const DATE_RE = /^\d+월\d+일$/;   // 일자 시트만 (7월4W 등 주차 시트 제외)

const LEDGER_ANOMALY_SHEET = '⚠규격확인필요';

const ALIAS = {
  '말렌 켈랑': '말련 켈랑', '레벳 657E': '레빗 657E', '레벳 658W': '레빗 658W',
  'WS-J': '일본 WS-J', '일본': '일본 WS-J', '태국법인': '태국 법인',
  '캐나다 시판 CA': '캐나다 시판'
};

const PORT_WHITELIST = [
  '말련 켈랑', '말련 쿠칭', '말련 코타', '말련 파시구당', '말련 페낭',
  '미국 네코아', '미국 방판 LA', '미국 방판 NY', '미국 시판 LA', '미국 시판 NY',
  '베트남 하이퐁', '베트남 호치민',
  '인도 법인', '인도네시아 법인',
  '캐나다', '태국 법인', 'NECO'
];

/** [2026-12-28] 포트 글자 비교용 — 띄어쓰기·대소문자 무시 ("미국시판LA" = "미국 시판 LA") */
function portPlain_(s) { return String(s == null ? '' : s).replace(/[\s\u200b]+/g, '').toUpperCase(); }
function matchPortWhitelist(cleanedPortText) {
  const t = portPlain_(cleanedPortText);
  for (let i = 0; i < PORT_WHITELIST.length; i++) {
    if (t.indexOf(portPlain_(PORT_WHITELIST[i])) !== -1) return PORT_WHITELIST[i];
  }
  return null;
}

const LEDGER_MAIL_SENDER = 'include3@coway.com';
const LEDGER_MAIL_SUBJECT_HAS = '수출용 차주일정 공유';
const LEDGER_MAIL_TARGET_SHEET = '컨테이너 작업방식 배포용';
// [2026-11-18] Gmail 라벨 이름이 "컨테이너배포_처리완료_조성원님"으로 바뀌어 있음(메일 135개). 예전 이름 라벨은 빈 채로 다시 만들어져 있었다
const LEDGER_MAIL_PROCESSED_LABEL = '컨테이너배포_처리완료_조성원님';

const CONTAINER_MAIL_SENDER = 'kk1111v@coway.com OR include3@coway.com';   // [2026-11-18] 명재완님 부재 시 조성원님이 보냄 (11/17·10/29)
const CONTAINER_MAIL_SUBJECT_HAS = '컨테이너 작업 넘버를 공유해 드립니다';
const CONTAINER_MAIL_TARGET_SHEET = '컨테이너 작업방식 배포용';
const CONTAINER_MAIL_PROCESSED_LABEL = '컨테이너추적_처리완료_명재완';
const INC_MAIL_PROCESSED_LABEL = '인천공장 출하';   // [2026-12-16] 박명환님 인천 출고계획 메일 (사용자가 쓰던 라벨)
/** [2026-12-16] 반영한 메일 = 라벨 붙이고 받은편지함에서 빼기 (사용자: 조성원·명재완·박명환님 메일은 받은편지함에 두지 말 것) */
function mailFileAway_(thread, label) {
  try { if (label) thread.addLabel(label); thread.moveToArchive(); } catch (e) { Logger.log('메일 라벨 이동 실패: ' + e.message); }
}
/** 검색된 스레드 중 이미 처리완료 라벨이 붙었는데 받은편지함에 남은 것 → 보관 */
function mailArchiveLabeled_(threads, labelName) {
  threads.forEach(t => { try { if (t.isInInbox() && t.getLabels().some(l => l.getName() === labelName)) t.moveToArchive(); } catch (e) {} });
}

const PO_SPREADSHEET_ID = '1lGmuFv0guPpUlJfFp1QEzqfUxWkNFZxsllmJDMn8aco';

/** 수량 칸이 날짜 서식(예: 2000 → 1905-06-22, 0 → 1899-12-30)이어도 원래 숫자로 되돌린다 */
function qtyNum_(v) {
  if (v instanceof Date) {
    const base = Date.UTC(1899, 11, 30);
    const u = Date.UTC(v.getFullYear(), v.getMonth(), v.getDate());
    return Math.round((u - base) / 86400000);
  }
  return Number(String(v == null ? '' : v).replace(/,/g, '')) || 0;
}

function getPoIndex_() {
  try {
    const ss = SpreadsheetApp.openById(PO_SPREADSHEET_ID);
    const sh = ss.getSheets()[0];
    const lastRow = sh.getLastRow(), lastCol = sh.getLastColumn();
    if (lastRow < 2 || lastCol < 1) return [];
    const v = sheetValsMemo_(sh);   // getPoIndex_ · getMalaysiaPoRows_ 가 같은 탭을 한 번만 읽음
    const header = v[0].map(h => String(h).trim());
    const col = {};
    header.forEach((h, i) => { col[h] = i; });
    const need = ['S/O No.', '판매오더 품목', '제품코드', 'PO 번호', '요청수량', '출고수량'];
    if (need.some(k => !(k in col))) return [];

    const agg = {};
    for (let r = 1; r < v.length; r++) {
      const row = v[r];
      const so = String(row[col['S/O No.']] || '').trim();
      const code = String(row[col['제품코드']] || '').trim();
      if (!so || !code) continue;
      const key = so + '||' + code;
      if (!agg[key]) agg[key] = { so: so, code: code, po: new Set(), poQty: 0, shippedQty: 0 };
      const po = String(row[col['PO 번호']] || '').trim();
      if (po) agg[key].po.add(po);
      agg[key].poQty += qtyNum_(row[col['요청수량']]);
      agg[key].shippedQty += qtyNum_(row[col['출고수량']]);
    }

    return Object.keys(agg).map(k => {
      const e = agg[k];
      return { so: e.so, code: e.code, po: Array.from(e.po).join(', '), poQty: e.poQty, shippedQty: e.shippedQty };
    });
  } catch (e) {
    Logger.log('getPoIndex_ 오류: ' + e);
    return [];
  }
}

function debugPoSheetHeaders() {
  try {
    const ss = SpreadsheetApp.openById(PO_SPREADSHEET_ID);
    const sh = ss.getSheets()[0];
    Logger.log('탭 이름: ' + sh.getName() + ' / 마지막 행: ' + sh.getLastRow() + ' / 마지막 열: ' + sh.getLastColumn());
    if (sh.getLastRow() < 1) { Logger.log('데이터가 없습니다.'); return; }
    const header = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0];
    Logger.log('헤더: ' + JSON.stringify(header));
    const need = ['S/O No.', '판매오더 품목', '제품코드', 'PO 번호', '요청수량', '출고수량'];
    need.forEach(k => Logger.log('  "' + k + '" 있음? ' + (header.indexOf(k) !== -1 ? 'O' : 'X (getPoIndex_가 못 찾음)')));
  } catch (e) {
    Logger.log('스프레드시트를 열 수 없습니다: ' + e + ' (PO_SPREADSHEET_ID 공유 설정에서 이 Apps Script를 실행하는' +
      ' 계정에 최소 "뷰어" 권한이 있는지 확인할 것)');
  }
}

const CDC_MAP = { PN: 'Penang', KK: 'Kotakina Balu', KL: 'Kelang', JB: 'Pasir Gudang', KC: 'Kuching' };
const PO_CDC_RE = /^MY([A-Z]{2})\d{6}/;

/** PO 진행 단계용 날짜 열 이름(정규식). PO 파일 머리글이 다르면 여기만 고치면 된다 — debugPoFlowColumns()로 확인 */
const PO_FLOW_COLS = {
  poInput: /^(PO\s*(입력|등록|생성|접수)\s*일|PO\s*일자|발주\s*일|오더\s*(생성|입력)\s*일)/,
  prodReq: /생산\s*(요청|의뢰)\s*(일|일자)?/,
  delivReq: /납품\s*요청\s*(일|일자)?/
};
function debugPoFlowColumns() {
  const sh = SpreadsheetApp.openById(PO_SPREADSHEET_ID).getSheets()[0];
  const header = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0].map(h => String(h).trim());
  Object.keys(PO_FLOW_COLS).forEach(k => {
    const i = header.findIndex(h => PO_FLOW_COLS[k].test(h));
    Logger.log(k + ' → ' + (i === -1 ? '못 찾음 (머리글: ' + JSON.stringify(header) + ')' : (i + 1) + '열 "' + header[i] + '"'));
  });
}

/** allCountries = true 이면 수출국 전체(웹앱 생산현황), 아니면 말레이시아만(말련 Open PO 시트 동기화) */
function getMalaysiaPoRows_(allCountries) {
  try {
    const ss = SpreadsheetApp.openById(PO_SPREADSHEET_ID);
    const sh = ss.getSheets()[0];
    const lastRow = sh.getLastRow(), lastCol = sh.getLastColumn();
    if (lastRow < 2 || lastCol < 1) return [];
    const v = sheetValsMemo_(sh);   // getPoIndex_ · getMalaysiaPoRows_ 가 같은 탭을 한 번만 읽음
    const header = v[0].map(h => String(h).trim());
    const col = {};
    header.forEach((h, i) => { col[h] = i; });
    const need = ['S/O No.', '판매오더 품목', '제품코드', '제품명', 'PO 번호', '요청수량', 'SO생성일', '생산종료일', '수출국', '납품예정일(업체)'];
    if (need.some(k => !(k in col))) return [];

    const fmtDate = d => (d instanceof Date) ? Utilities.formatDate(d, 'Asia/Seoul', 'yyyy-MM-dd') : (d ? String(d).trim() : '');
    // [2026-11-06] PO 진행 단계(컨테이너 추적 > PO 검색)용 날짜 열 — 열 이름이 조금 달라도 찾는다. 없으면 빈칸
    const findCol = re => header.findIndex(h => re.test(h));
    const cPoIn = findCol(PO_FLOW_COLS.poInput), cReq = findCol(PO_FLOW_COLS.prodReq);
    // [2026-11-12] 바이어(거래선) = PO 파일 I열 "바이어명" (머리글로 찾고, 없으면 I열)
    let cBuyer = findCol(/^바이어\s*명?$/); if (cBuyer === -1) cBuyer = 8;
    let cDeliv = findCol(PO_FLOW_COLS.delivReq);
    // [2026-11-16] 플랜트(2000 유구 · 2001 인천 · 2002 포천 · 2003 해외공장) · 공급업체(실 공급업체명 → 없으면 추천공급업체)
    const cPlant = findCol(/^플랜트$/), cSup = findCol(/^실\s*공급업체명$/), cRec = findCol(/^추천\s*공급업체$/);
    const cRealProd = findCol(/^실\s*생산일$/), cChgProd = findCol(/^변경\s*생산일$/);
    if (cDeliv === -1) cDeliv = col['납품예정일(업체)'];

    const agg = {};
    for (let r = 1; r < v.length; r++) {
      const row = v[r];
      const country = String(row[col['수출국']] || '').trim();
      if (!allCountries && country.indexOf('말레이시아') === -1) continue;
      if (!country) continue;
      const so = String(row[col['S/O No.']] || '').trim();
      const code = String(row[col['제품코드']] || '').trim();
      const po = String(row[col['PO 번호']] || '').trim();
      if (!so || !code) continue;
      const key = so + '||' + code + '||' + po;
      if (!agg[key]) {
        // [2026-11-17] 생산종료일 = SAP 실생산일(실제) → 변경생산일(바뀐 계획) → 생산종료일(계획). 1899·1900 같은 빈 날짜는 무시
        const realDate = c => { const s = c === -1 || c === undefined ? '' : fmtDate(row[c]); return /^(19\d\d|18\d\d)/.test(s) ? '' : s; };
        const prodEndAt = code.charAt(0) === '3'
          ? realDate(col['납품예정일(업체)'])
          : (realDate(cRealProd) || realDate(cChgProd) || realDate(col['생산종료일']));
        agg[key] = {
          so: so, code: code, po: po, country: country, buyer: String(row[cBuyer] || '').trim(),
          plant: cPlant !== -1 ? String(row[cPlant] || '').trim() : '',
          supplier: String((cSup !== -1 && row[cSup]) || (cRec !== -1 && row[cRec]) || '').trim(), name: String(row[col['제품명']] || '').trim(), poQty: 0,
          soCreatedAt: fmtDate(row[col['SO생성일']]), prodEndAt: prodEndAt,
          poInputAt: cPoIn !== -1 ? fmtDate(row[cPoIn]) : '', prodReqAt: cReq !== -1 ? fmtDate(row[cReq]) : '',
          deliveryAt: cDeliv !== undefined && cDeliv !== -1 ? fmtDate(row[cDeliv]) : '', prodEndRaw: fmtDate(row[col['생산종료일']])
        };
      }
      agg[key].poQty += qtyNum_(row[col['요청수량']]);
      if ('출고수량' in col) agg[key].sapOut = (agg[key].sapOut || 0) + qtyNum_(row[col['출고수량']]);   // [2026-11-17] SAP 출고수량(누적)
    }

    return Object.keys(agg).map(k => {
      const e = agg[k];
      const m = e.po.match(PO_CDC_RE);
      const cdcCode = m ? m[1] : '';
      const poMonth = e.soCreatedAt ? String(e.soCreatedAt.split('-')[1]) : '';
      return {
        so: e.so, code: e.code, name: e.name, po: e.po, poQty: e.poQty, sapOut: e.sapOut || 0, buyer: e.buyer, plant: e.plant, supplier: e.supplier,
        soCreatedAt: e.soCreatedAt, prodEndAt: e.prodEndAt,
        poInputAt: e.poInputAt, prodReqAt: e.prodReqAt, deliveryAt: e.deliveryAt, prodEndRaw: e.prodEndRaw,
        // CDC: 말련은 PO 번호 앞자리(MYPN…)로 지점, 그 외 나라는 수출국 이름 그대로
        country: e.country, cdc: e.country.indexOf('말레이시아') !== -1 ? (CDC_MAP[cdcCode] || cdcCode || '말련') : e.country, poMonth: poMonth
      };
    });
  } catch (e) {
    Logger.log('getMalaysiaPoRows_ 오류: ' + e);
    return [];
  }
}

function getLedgerShipmentIndex_() {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const idx = {};

  const dateSheets = ss.getSheets().filter(sh => DATE_RE.test(sh.getName()));
  dateSheets.sort((a, b) => dateKeyOf(a.getName()) - dateKeyOf(b.getName()));

  dateSheets.forEach(sh => {
    const lastRow = sh.getLastRow(), lastCol = sh.getLastColumn();
    if (lastRow < 2 || lastCol < 1) return;
    const v = sh.getRange(1, 1, lastRow, lastCol).getValues();
    const n = v.length;

    let i = 0;
    while (i < n) {
      if (String(v[i][0]).trim() === '플랜트') {
        let start = i + 1, end = start;
        while (end < n) {
          const blank = v[end].slice(0, 7).every(x => x === '' || x === null || x === undefined);
          if (blank) break;
          end++;
        }
        end--;

        let curShipDate = '';
        for (let rr = start; rr <= end; rr++) {
          const row = v[rr];
          const c = row[2];
          if (c !== '' && c !== null && c !== undefined) {
            curShipDate = (c instanceof Date) ? Utilities.formatDate(c, 'Asia/Seoul', 'yyyy-MM-dd') : String(c).trim();
          }
          const code = row[6], so = row[12];
          if (code !== '' && code !== null && code !== undefined && so !== '' && so !== null && so !== undefined) {
            const key = String(so).trim() + '||' + String(code).trim();
            const qtyRaw = row[9];
            const qty = (qtyRaw === '' || qtyRaw === null || qtyRaw === undefined || isNaN(Number(qtyRaw))) ? 0 : Number(qtyRaw);
            if (!idx[key]) idx[key] = { shippedQty: 0, lastShipDate: '' };
            idx[key].shippedQty += qty;
            if (curShipDate) idx[key].lastShipDate = curShipDate;
          }
        }
        i = end + 1;
      } else {
        i++;
      }
    }
  });

  return idx;
}

function getContainerTrackTodayShipmentIndex_() {
  const idx = {};
  const todayName = Utilities.formatDate(new Date(), 'Asia/Seoul', 'M월d일');
  const ss = getOrCreateContainerTrackSpreadsheet_();
  const sh = ss.getSheets().find(s => s.getName() === todayName);
  if (!sh) return idx;

  const lastRow = sh.getLastRow(), lastCol = sh.getLastColumn();
  if (lastRow < 2 || lastCol < 1) return idx;
  const v = sh.getRange(1, 1, lastRow, lastCol).getValues();
  const n = v.length;

  let i = 0;
  while (i < n) {
    if (String(v[i][0]).trim() === '플랜트') {
      let start = i + 1, end = start;
      while (end < n) {
        const blank = v[end].slice(0, 7).every(x => x === '' || x === null || x === undefined);
        if (blank) break;
        end++;
      }
      end--;

      let curShipDate = '';
      for (let rr = start; rr <= end; rr++) {
        const row = v[rr];
        const c = row[2];
        if (c !== '' && c !== null && c !== undefined) {
          curShipDate = (c instanceof Date) ? Utilities.formatDate(c, 'Asia/Seoul', 'yyyy-MM-dd') : String(c).trim();
        }
        const code = row[6], so = row[12];
        if (code !== '' && code !== null && code !== undefined && so !== '' && so !== null && so !== undefined) {
          const key = String(so).trim() + '||' + String(code).trim();
          const qtyRaw = row[9];
          const qty = (qtyRaw === '' || qtyRaw === null || qtyRaw === undefined || isNaN(Number(qtyRaw))) ? 0 : Number(qtyRaw);
          if (!idx[key]) idx[key] = { shippedQty: 0, lastShipDate: '' };
          idx[key].shippedQty += qty;
          if (curShipDate) idx[key].lastShipDate = curShipDate;
        }
      }
      i = end + 1;
    } else {
      i++;
    }
  }
  return idx;
}

/**
 * [2026-10 변경] 생산현황 출하수량/출하일의 출처를 날짜로 나눈다.
 *   - 과거 ~ 오늘(일자 시트 날짜 ≤ 오늘): 명재완님 파일(실제 컨테이너 작업 = 출하 실적)
 *   - 내일 이후(일자 시트 날짜 > 오늘): 조성원님 원장(출하 계획)
 * 반환: { 'SO||제품코드': { actualQty, actualDate, planQty, planDate } }
 */
function getSplitShipmentIndex_() {
  const todayKey = dateKeyOf(new Date());
  const idx = {}, ents = {};
  const fmt = d => Utilities.formatDate(d, 'Asia/Seoul', 'yyyy-MM-dd');
  const todayYmd = fmt(new Date());

  function addFromSheet(sh, kind) {
    const v = sheetValsMemo_(sh);   // 부품 인덱스·원장 화면이 이미 읽은 탭이면 다시 읽지 않음
    if (v.length < 2) return 0;
    let added = 0;
    const sheetDate = parseSheetDate(sh.getName());
    const n = v.length;
    let i = 0;
    while (i < n) {
      if (String(v[i][0]).trim() !== '플랜트') { i++; continue; }
      let start = i + 1, end = start;
      while (end < n && !v[end].slice(0, 7).every(x => x === '' || x === null || x === undefined)) end++;
      end--;
      let curShipDate = '', curCntr = '', curType = '', curPort = '';
      for (let rr = start; rr <= end; rr++) {
        const row = v[rr];
        const c = row[2];
        if (String(row[3] || '').trim()) curPort = String(row[3]).trim();   // [2026-11-18] D열 포트 ("말련 켈랑", "말련 코타" …)
        if (c !== '' && c !== null && c !== undefined) curShipDate = shipCellDate_(c, sheetDate ? fmt(sheetDate) : '');
        // 컨테이너 시작 줄(B열 규격)이면 컨테이너 번호를 새로 잡는다 (앞 컨테이너 번호를 물려받지 않게)
        if (String(row[1] || '').trim()) {
          curType = normCntrType_(row[1]).type; curCntr = '';
          for (let cc = 0; cc < row.length; cc++) { const sv = String(row[cc] || '').trim(); if (CNTR_ID_RE.test(sv)) { curCntr = sv; break; } }
        }
        const code = row[6], so = row[12];
        if (code === '' || code === null || code === undefined || so === '' || so === null || so === undefined) continue;
        if (ledgerRowDeleted_(row)) continue;   // [2026-11-24] 공장 삭제(취소선) 줄은 출하 계획 아님
        const key = String(so).trim() + '||' + String(code).trim();
        const qtyRaw = row[9];
        const qty = (qtyRaw === '' || qtyRaw === null || isNaN(Number(qtyRaw))) ? 0 : Number(qtyRaw);
        const date = curShipDate || (sheetDate ? fmt(sheetDate) : '');
        const tabYmd = sheetDate ? fmt(sheetDate) : date;
        (ents[key] = ents[key] || []).push({ kind: kind, date: date, qty: qty, cntr: curCntr, type: curType, tab: tabYmd, port: curPort });
        added++;
      }
      i = end + 1;
    }
    return added;
  }

  // 과거 ~ 오늘: 명재완님 파일
  let todayActual = 0;
  const cSheets = getOrCreateContainerTrackSpreadsheet_().getSheets();
  cSheets
    .filter(sh => DATE_RE.test(sh.getName()) && dateKeyOf(sh.getName()) <= todayKey && isRecentDateTab_(sh.getName(), 365))
    .forEach(sh => { const n = addFromSheet(sh, 'actual'); if (dateKeyOf(sh.getName()) === todayKey) todayActual += n; });
  // [2026-12-01 사용자] 내일 이후(미래 구간) 출하 계획은 조성원님 원장에서만 — 명재완님 파일의 미래 날짜 탭은 쓰지 않음
  //   (2026-11-24 에 넣었던 "명재완님 최근 첨부의 미래 탭 우선" 규칙 제거)
  const planFromC = {};
  // 내일 이후: 조성원님 원장. [2026-11-18] 오늘 실적이 아직 명재완님 파일에 안 올라왔으면 오늘 계획도 (그날 출하가 통째로 빠지던 문제)
  SpreadsheetApp.openById(SPREADSHEET_ID).getSheets()
    .filter(sh => DATE_RE.test(sh.getName()) && !planFromC[sh.getName()] && (dateKeyOf(sh.getName()) > todayKey || (!todayActual && dateKeyOf(sh.getName()) === todayKey)))
    .forEach(sh => addFromSheet(sh, 'plan'));
  // [2026-11-16] 인천공장 출고계획 (박명환님 메일) — 오늘까지 = 출하, 내일부터 = 출하 예정. 컨테이너 번호는 없어 "인천 11/16 #1" 순번
  readIncheonRows_().forEach(x => {
    if (!x.so || !x.code) return;
    const key = x.so + '||' + x.code;
    (ents[key] = ents[key] || []).push({ kind: x.date <= todayYmd ? 'actual' : 'plan', date: x.date, qty: x.qty, cntr: '', type: INC_CNTR_TYPE,
      tab: x.date, src: 'inc', plant: '인천', unit: x.unit, port: x.port || '' });
  });

  // [2026-11-12] 명재완님 파일의 지난 날짜 탭에 컨테이너 번호 없이 남은 줄 = 미뤄진 계획(실제로 안 나감).
  //   같은 SO·제품·수량이 뒤 날짜(14일 안)에 다시 나오면 앞 줄은 뺀다 → 출하수량이 2배로 잡히던 문제
  Object.keys(ents).forEach(key => {
    const list = ents[key];
    const keep = list.filter(e => {
      if (e.src === 'inc' || e.kind !== 'actual' || e.cntr || !/^(20|40)/i.test(e.type) || e.tab >= todayYmd) return true;   // 인천은 원래 번호가 없어 제외
      return !list.some(o => o !== e && o.qty === e.qty && o.date > e.date &&
        (new Date(o.date) - new Date(e.date)) / 86400000 <= 14);
    });
    const x = idx[key] = { actualQty: 0, actualDate: '', planQty: 0, planDate: '', planBy: {}, ents: keep, dropped: list.length - keep.length };
    keep.forEach(e => {
      if (e.kind === 'actual') { x.actualQty += e.qty; if (e.date > x.actualDate) x.actualDate = e.date; }
      else { x.planQty += e.qty; if (e.date > x.planDate) x.planDate = e.date; if (e.date) x.planBy[e.date] = (x.planBy[e.date] || 0) + e.qty; }
    });
  });
  return idx;
}
/** [2026-11-12] 출하 실적이 PO수량을 넘으면, 컨테이너 번호 없는 줄 중 같은 수량이 뒤 날짜에 다시 나오는 줄(= 미뤄진 계획)을 앞에서부터 뺀다.
 *  예: SO 2100017017 / 114196 PO 390 — 9/29 "AIR 용차 건"(번호 없음) 390 · 10/02(번호 없음) 390 · 10/15 HPCU4945572 390 → 10/15 만 실적 */
function refineShip_(ship, poQty) {
  if (!ship || !ship.ents || !(Number(poQty) > 0)) return ship;
  let ents = ship.ents.slice();
  const actSum = () => ents.filter(e => e.kind === 'actual').reduce((x, e) => x + e.qty, 0);
  let guard = 50;
  while (actSum() > Number(poQty) && guard-- > 0) {
    const cand = ents.filter(e => e.kind === 'actual' && !e.cntr && ents.some(o => o !== e && o.qty === e.qty && o.date > e.date))
      .sort((a, b) => a.date.localeCompare(b.date))[0];
    if (!cand) break;
    ents = ents.filter(e => e !== cand);
  }
  if (ents.length === ship.ents.length) return ship;
  const x = { actualQty: 0, actualDate: '', planQty: 0, planDate: '', planBy: {}, ents: ents, dropped: (ship.dropped || 0) + ship.ents.length - ents.length };
  ents.forEach(e => {
    if (e.kind === 'actual') { x.actualQty += e.qty; if (e.date > x.actualDate) x.actualDate = e.date; }
    else { x.planQty += e.qty; if (e.date > x.planDate) x.planDate = e.date; if (e.date) x.planBy[e.date] = (x.planBy[e.date] || 0) + e.qty; }
  });
  return x;
}
/** 출하일 칸: 날짜, "2026-10-08 ->13"(13일로 변경), "10/30 -> 4"(다음 달 4일), "-> 11월4일" → yyyy-MM-dd */
function shipCellDate_(c, fallback) {
  const f = d => Utilities.formatDate(d, 'Asia/Seoul', 'yyyy-MM-dd');
  let base = '';
  if (c instanceof Date) base = f(c);
  const s = c instanceof Date ? '' : String(c).trim();
  if (!base) {
    const m = s.match(/(20\d{2})[-.\/]\s*(\d{1,2})[-.\/]\s*(\d{1,2})/);
    base = m ? m[1] + '-' + ('0' + m[2]).slice(-2) + '-' + ('0' + m[3]).slice(-2) : (fallback || s);
  }
  const arrows = s.split(/->|→/).slice(1);
  if (!arrows.length || !/^20\d{2}-\d{2}-\d{2}$/.test(base)) return base;
  const last = arrows[arrows.length - 1].trim();
  let y = Number(base.slice(0, 4)), mo = Number(base.slice(5, 7)), d;
  let m2 = last.match(/^(\d{1,2})\s*(?:월|\/)\s*(\d{1,2})/);
  if (m2) { mo = Number(m2[1]); d = Number(m2[2]); }
  else if ((m2 = last.match(/^(\d{1,2})/))) { d = Number(m2[1]); if (d < Number(base.slice(8, 10))) mo++; }
  else return base;
  if (mo > 12) { mo -= 12; y++; }
  return y + '-' + ('0' + mo).slice(-2) + '-' + ('0' + d).slice(-2);
}

function isoWeekNumberOf_(dateVal) {
  const d = (dateVal instanceof Date) ? new Date(dateVal.getTime()) : new Date(dateVal);
  if (isNaN(d.getTime())) return '';
  const target = new Date(Date.UTC(d.getFullYear(), d.getMonth(), d.getDate()));
  const dayNr = (target.getUTCDay() + 6) % 7;
  target.setUTCDate(target.getUTCDate() - dayNr + 3);
  const firstThursday = new Date(Date.UTC(target.getUTCFullYear(), 0, 4));
  const firstDayNr = (firstThursday.getUTCDay() + 6) % 7;
  firstThursday.setUTCDate(firstThursday.getUTCDate() - firstDayNr + 3);
  return 1 + Math.round((target.getTime() - firstThursday.getTime()) / (7 * 86400000));
}

function getMalaysiaOpenPoStatus_(containerParts, trackingRecords, allCountries) {
  const poRows = getMalaysiaPoRows_(allCountries);
  const shipIndex = getSplitShipmentIndex_();   // 오늘까지 = 명재완님 실적, 내일부터 = 조성원님 계획
  // [2026-11-16] 삼국간 선적(한솔 "삼국간 신규안내" 메일 · 해외공장 → 법인 직송) — 출하지 CRD 를 출하로 (ThreeCountry.gs)
  try { addTriShipments_(shipIndex); } catch (e) { Logger.log('삼국간 출하 연결 실패: ' + e.message); }
  // [2026-11-16] 삼국간 — 글로비스 부킹 메일 제목(코웨이 SO ↔ H/BL·선사 부킹) + 글로비스 트래킹 컨테이너 (ThreeCountry.gs)
  try { addGlvShipments_(shipIndex, poRows, trackingRecords); } catch (e) { Logger.log('글로비스 삼국간 출하 연결 실패: ' + e.message); }

  const cntrBySoCode = {}, cntrBySoDate = {}, cntrDate = {};
  const partYmd = name => { const d = parseSheetDate(name); return d ? Utilities.formatDate(d, 'Asia/Seoul', 'yyyy-MM-dd') : ''; };
  containerParts.forEach(p => {
    if (!p.so || !p.cntr) return;
    if (p.code) {
      const k = p.so + '||' + p.code;
      (cntrBySoCode[k] = cntrBySoCode[k] || []).push(p.cntr);
      cntrDate[k + '||' + p.cntr] = partYmd(p.date);   // 이 SO·제품을 이 컨테이너로 실은 날(탭 날짜)
    }
    // SO 단위 보완은 "같은 날 같은 SO로 나간 컨테이너"만 (다른 날 나간 다른 제품의 배를 붙이지 않게)
    const k2 = p.so + '||' + partYmd(p.date);
    (cntrBySoDate[k2] = cntrBySoDate[k2] || []).push(p.cntr);
  });

  const trackList = trackListByCntr_(trackingRecords);
  // trackByCntr(c, 출하일) = 그 출하 뒤에 출항한 항차의 트래킹 (컨테이너 번호 재사용 대비)
  const trackByCntr = (c, ymd) => pickTrackForShip_(trackList[c], ymd);

  // [보완] 컨테이너번호로 못 이은 행 중 "출하일"이 있는 행은, 같은 CDC 도착항으로 가는 트래킹 중
  // 출항일(ATD)이 출하일과 가장 가까운 건(출하일 -1일 ~ +21일)의 ETD/ETA를 가져온다(=같은 배로 추정).
  // INV는 다른 선적의 송장일 수 있어 추정 매칭에는 채우지 않는다.
  const CDC_POD_RE = { 'Penang': /PENANG/i, 'Kotakina Balu': /KOTA\s*KINABALU/i, 'Kelang': /KLANG|KELANG/i,
    'Pasir Gudang': /PASIR\s*GUDANG/i, 'Kuching': /KUCHING/i };
  const toDate_ = v => {
    if (v instanceof Date) return v;
    const m = String(v || '').trim().match(/^(\d{4})[-.\/](\d{1,2})[-.\/](\d{1,2})/);
    return m ? new Date(+m[1], +m[2] - 1, +m[3]) : null;
  };
  const departed = trackingRecords.filter(t => t.atd && toDate_(t.atd) && t.pod);
  // [2026-11-17] 말련 외 나라도 추정 — 말련은 CDC(지점) 도착항, 그 외는 수출국 도착항(bkPodRe_). 한국 출항(부산·인천·광양) 배만,
  //   해외공장(플랜트 2003) 물량은 다른 나라에서 출항하므로 추정하지 않는다
  const KR_POL_RE = /BUSAN|PUSAN|INCHEON|GWANGYANG|KWANGYANG|KOREA|^KR/i;
  function estimateByShipDate_(cdc, shipDate, row) {
    if (row && String(row.plant || '') === '2003') return null;
    const re = CDC_POD_RE[cdc] || (row ? bkPodRe_(row) : null), sd = toDate_(shipDate);
    if (!re || !sd) return null;
    let best = null, bestGap = 1e9;
    departed.forEach(t => {
      if (!re.test(String(t.pod))) return;
      if (t.pol && !KR_POL_RE.test(String(t.pol))) return;
      const gap = (toDate_(t.atd) - sd) / 86400000;
      if (gap < -1 || gap > 21) return;
      if (gap < bestGap) { bestGap = gap; best = t; }
    });
    return best;
  }

  let matched = 0, estimated = 0, shippedNoEta = 0;
  const rows = poRows.map(r => {
    const key = r.so + '||' + r.code;
    const ship = refineShip_(shipIndex[key] || null, r.poQty);
    if (ship) shipIndex[key] = ship;   // 출하 건 목록(buildShipments_)도 정리된 값으로
    // [2026-11-09] 예전엔 SO만 같으면 다른 제품 컨테이너(예: 10/29 출항)를 붙여서, 아직 생산 중인 제품이 "도착 예정"으로 보였다
    //   → 제품코드로 못 찾으면, 이 제품이 실제로 나간 날(actualDate)에 같은 SO로 나간 컨테이너만 보완
    const byCode = !!cntrBySoCode[key];
    const cDate = c => byCode ? (cntrDate[key + '||' + c] || (ship && ship.actualDate) || '') : ((ship && ship.actualDate) || '');
    const cntrList = (cntrBySoCode[key] || (ship && ship.actualQty > 0 && ship.actualDate ? cntrBySoDate[r.so + '||' + ship.actualDate] : null) || [])
      .filter(c => trackByCntr(c, cDate(c)));
    let t = cntrList.length ? trackByCntr(cntrList[cntrList.length - 1], cDate(cntrList[cntrList.length - 1])) : null;
    let etaSrc = t ? 'cntr' : '';
    // [2026-11-17] 실적 출하가 모두 컨테이너 번호 없이 LCL·용차·AIR·택배면 운송 방식만 표시 (배 추적 대상 아님 → ETA 못 찾음에서 제외)
    const shipMode = shipModeOf_(ship);
    // ETA 추정은 실제로 나간 출하(실적)에만 — 미래 계획분은 아직 배가 없다
    if (!t && ship && ship.actualDate && !shipMode) {
      t = estimateByShipDate_(r.cdc, ship.actualDate, r);
      if (t) etaSrc = 'est';
    }
    if (etaSrc === 'cntr') matched++;
    if (etaSrc === 'est') estimated++;
    if (ship && ship.actualDate && !t && !shipMode) shippedNoEta++;
    // [2026-11-12] 사람 파일과 같은 기준: ETD = Revised ETD(없으면 Original → ATD), ETA = Revised ETA(없으면 Original → ATA)
    const eta = t ? (t.revEta || t.origEta || t.ata || '') : '';
    return {
      so: r.so, poMonth: r.poMonth, country: r.country, buyer: r.buyer || '', plant: r.plant || '', supplier: r.supplier || '', sapOut: r.sapOut || 0, cdc: r.cdc, code: r.code, name: r.name,
      poInputAt: r.poInputAt, prodReqAt: r.prodReqAt, deliveryAt: r.deliveryAt, prodEndRaw: r.prodEndRaw,
      po: r.po, poQty: r.poQty, soCreatedAt: r.soCreatedAt, prodEndAt: r.prodEndAt,
      shippedQty: ship ? ship.actualQty + ship.planQty : 0,
      shippedQtyActual: ship ? ship.actualQty : 0, shippedQtyPlan: ship ? ship.planQty : 0,
      // 출하일: 실적이 있으면 마지막 실적일, 실적 없이 계획만 있으면 계획일(화면에 "예정" 표시)
      shipDate: ship ? (ship.actualDate || ship.planDate) : '',
      shipPlanDate: ship ? ship.planDate : '', shipIsPlan: !!(ship && !ship.actualDate && ship.planDate),
      shipPlanList: ship ? Object.keys(ship.planBy || {}).sort().map(d => ({ date: d, qty: ship.planBy[d] })) : [],
      // ETD = 실제 출항일(ATD). 트래킹 레포트에 ETD 열이 따로 없어서 ATD를 쓴다(이전엔 ETA가 잘못 들어갔음).
      etd: t ? (t.revEtd || t.origEtd || t.atd || '') : '', eta: eta, etaWeek: eta ? isoWeekNumberOf_(eta) : '',
      atdAct: t ? (t.atd || '') : '', ataAct: t ? (t.ata || '') : '',
      inv: (t && etaSrc === 'cntr') ? (t.invoice || '') : '',
      etaSrc: etaSrc, cntr: t ? (t.cntr || '') : '', _t: t, shipMode: shipMode,
      // 화면 단계 표시용: 이 줄에 맞는 항차의 트래킹 (같은 컨테이너 번호의 다른 항차와 섞이지 않게)
      tk: t ? { atd: t.atd || '', ata: t.ata || '', revEta: t.revEta || '', origEta: t.origEta || '', revEtd: t.revEtd || '', status: t.status || '', forwarder: t.forwarder || '', est: etaSrc === 'est' } : null
    };
  });
  // [2026-11-12] 생산계획: "공급점검 현황(공유)" 시트 — PO+SO(+제품코드) 기준 첫 생산 주차, 그 주 기간, 지연사유(구분·상세내용)
  let plan = {};
  try { plan = readSupplyPlan_(); } catch (e) { Logger.log('공급점검 현황 읽기 실패: ' + e.message); }
  rows.forEach(r => {
    const p = plan[r.so + '|' + r.po + '|' + r.code] || plan[r.so + '|' + r.po];
    if (!p) return;
    r.planWeek = p.week; r.planFrom = p.from; r.planTo = p.to; r.planReason = p.reason;
    r.planWeekTxt = p.week ? p.week + 'W' : '';
  });
  // [2026-11-13] 해외공장(RTP) 제품: Joyce 메일 "RTP Production & Shipping schedule" 최신 첨부 → [RTP생산계획] 탭
  //   날짜별 생산 수량의 첫날~마지막 날 = 생산 계획, O열 Ex-factory = 출하 주차, N열 비고 = 사유 (공급점검 현황 값이 있으면 그것 우선)
  let rtp = {};
  try { rtp = readRtpPlan_(); } catch (e) { Logger.log('RTP 생산계획 읽기 실패: ' + e.message); }
  rows.forEach(r => {
    const p = rtp[r.so + '|' + r.code];
    if (!p) return;
    r.rtp = true; r.rtpFactory = p.factory;
    if (p.from && !r.planWeek) {
      r.planWeek = rtpWeekOf_(p.from); r.planWeekTxt = r.planWeek + 'W'; r.planFrom = p.from; r.planTo = p.to; r.planSrc = 'rtp';
      if (!r.prodEndAt) r.prodEndAt = p.to;
    }
    if (p.remark && !r.planReason) r.planReason = 'RTP 비고: ' + p.remark;
    r.rtpShipTxt = p.exf; r.rtpShipWeek = p.exfWeek;
    if (p.exfWeek) { const rg = supplyWeekRange_(p.exfYear, p.exfWeek); r.rtpShipFrom = rg.from; r.rtpShipTo = rg.to; }
  });
  // [2026-11-16] 해외공장 출하계획 메일(Joyce · Midea/Donlim/Raymond 본문 표) → 같은 SO 의 CRD = 공장 출하 예정 (FactoryExf.gs)
  try { applyFactoryExf_(rows); } catch (e) { Logger.log('공장 출하계획 연결 실패: ' + e.message); }
  // [2026-11-12] 제품코드 3…(서비스 자재)은 생산이 아니라 납품 — 자재관리팀 "수출향 서비스 자재 입고일정" 메일의 발주일·납품요청일·납품예정일·비고
  let svcMat = {};
  try { svcMat = readServiceMaterial_(); } catch (e) { Logger.log('서비스 자재 입고일정 읽기 실패: ' + e.message); }
  rows.forEach(r => {
    if (String(r.code).charAt(0) !== '3') return;
    const m = svcMat[r.so + '||' + r.code];
    if (!m) return;
    r.matOrderAt = m.orderAt; r.matReqAt = m.reqAt; r.matDueAt = m.dueAt; r.matNote = m.note; r.matMail = m.mail;
    if (m.dueAt) r.prodEndAt = m.dueAt;   // 표의 "생산종료일" 칸 = 3코드는 납품예정일
  });
  // [2026-11-06] 부킹 메일(배차 요청·부킹 확정) ETD/ETA 먼저 → ETD 지나면 트래킹으로 (applyBookingSchedule_)
  const bookingUsed = applyBookingSchedule_(rows, trackingRecords);
  // [2026-11-16] 삼국간: 부킹·ETD/ETA(지연 포함)·B/L — 컨테이너 트래킹으로 못 이은 줄만 (ThreeCountry.gs)
  try { applyTriRows_(rows); } catch (e) { Logger.log('삼국간 출항·도착 연결 실패: ' + e.message); }
  try { applyGlvRows_(rows, trackingRecords); } catch (e) { Logger.log('글로비스 삼국간 출항·도착 연결 실패: ' + e.message); }
  // [2026-11-12] 출하 건 목록: 사람이 정리하는 "말련 Open PO 생산현황"처럼 출하 건(같은 날·같은 인보이스)마다 1줄
  try { buildShipments_(rows, shipIndex, trackByCntr, estimateByShipDate_); } catch (e) { Logger.log('출하 건 목록 실패: ' + e.message); }
  // [2026-11-12] 포워더 메일 ETD/ETA(출항·도착)는 코웨이 법인 바이어만. 그 외 바이어는 명재완님 파일 출하까지만 보고 도착은 없음
  rows.forEach(r => {
    r.ownSub = isOwnSubBuyer_(r.buyer);
    if (r.ownSub) return;
    ['etd', 'eta', 'etaWeek', 'atd', 'etdSrc', 'etaSrc', 'bk', 'bkKind', 'vessel', 'firstEtd', 'firstEta', 'bkHow', 'bkSplit', 'lateDays', 'bkChanged', 'cy'].forEach(k => { delete r[k]; });
    r.etd = ''; r.eta = ''; r.etaWeek = '';
    (r.shipments || []).forEach(x => { x.etd = ''; x.eta = ''; x.etaWeek = ''; x.atd = ''; x.ata = ''; if (x.src === 'bk' || x.src === 'tri') { x.inv = ''; x.bk = ''; } x.src = ''; });
  });
  rows.sort((a, b) => a.poMonth.localeCompare(b.poMonth) || a.so.localeCompare(b.so) ||
    a.code.localeCompare(b.code) || a.po.localeCompare(b.po));

  return {
    rows: rows, totalCount: rows.length, trackMatchedCount: matched + estimated, bookingUsedCount: bookingUsed,
    cntrMatchedCount: matched, estimatedCount: estimated, shippedNoEtaCount: shippedNoEta,
    generatedAt: Utilities.formatDate(new Date(), 'Asia/Seoul', 'yyyy-MM-dd HH:mm')
  };
}

/** [2026-11-17] 운송 방식 이름 — 원장 B열 글자(용차·AIR·LCL·DHL…)를 짧게. 컨테이너(20/40)면 '' */
function shipModeName_(type) {
  const t = String(type || '').trim();
  if (!t || /^(20|40)/i.test(t)) return '';
  if (/AIR|항공/i.test(t)) return 'AIR';
  if (/DHL|FEDEX|UPS|EMS|택배|특송|쿠리어|COURIER/i.test(t)) return '택배·특송';
  if (/LCL|CFS|혼적/i.test(t)) return 'LCL';
  if (/용차|트럭|TRUCK/i.test(t)) return '용차';
  return t.slice(0, 10);
}
/** 출하 건 종류 목록 → 모두 컨테이너가 아니면 운송 방식(여러 개면 ·로) */
function shipModeOfTypes_(types) {
  if (!types || !types.length) return '';
  const m = types.map(shipModeName_);
  if (m.some(x => !x)) return '';
  return m.filter((v, i, a) => a.indexOf(v) === i).join('·');
}
/** SO·제품의 실적 출하가 모두 컨테이너 번호 없는 LCL·용차·AIR 등이면 그 방식 */
function shipModeOf_(ship) {
  const act = ship && ship.ents ? ship.ents.filter(e => e.kind === 'actual') : [];
  if (!act.length || act.some(e => e.cntr)) return '';
  return shipModeOfTypes_(act.map(e => e.type || ''));
}
/** [2026-11-12] 코웨이 법인 바이어(PO 파일 I열 바이어명) — 이 바이어만 포워더 ETD/ETA 로 출항·도착까지 본다 */
const OWN_SUB_BUYERS = ['Coway(Thailand) Co.,Ltd.', 'PT COWAY INTERNATIONAL INDONESIA', 'Coway USA Inc._시판', 'COWAY(M) SDN BHD',
  'CONG TY TNHH COWAY VINA', 'Coway USA, Inc.', 'NECOA, Inc.', 'Coway India Pvt. Ltd.'];
const OWN_SUB_KEYS_ = OWN_SUB_BUYERS.map(b => String(b).toUpperCase().replace(/[^A-Z0-9가-힣]/g, ''));
function isOwnSubBuyer_(b) {
  const k = String(b || '').toUpperCase().replace(/[^A-Z0-9가-힣]/g, '');
  if (!k) return true;   // 바이어명이 비어 있으면 예전처럼 추적
  return OWN_SUB_KEYS_.indexOf(k) !== -1;
}

/** 출하 건 목록 r.shipments = [{ kind:'actual'|'plan', date, qty, cntrs, inv, bk, etd, eta, etaWeek, atd, ata, src }]
 *   실적: 같은 출하일 + 같은 인보이스(트래킹) 묶음. ETD/ETA = 트래킹 Revised (없으면 같은 도착항 출항편 추정)
 *   예정: 같은 출하일 묶음. INV 칸 = 부킹번호, ETD/ETA = 부킹 메일 값 */
function buildShipments_(rows, shipIndex, trackByCntr, estimate) {
  let sched = {};
  try { sched = readBookingSchedule_(); } catch (e) {}
  const list = Object.keys(sched).map(k => sched[k]);
  const ymd = v => !v ? '' : (v instanceof Date ? Utilities.formatDate(v, 'Asia/Seoul', 'yyyy-MM-dd') : String(v).slice(0, 10));
  const bkFor = (r, date, plant, port) => bkPick_(list, portPodRe_(port) || bkPodRe_(r), date, plant || '유구').b;
  rows.forEach(r => {
    const ship = shipIndex[r.so + '||' + r.code];
    if (!ship || !ship.ents || !ship.ents.length) { r.shipments = []; return; }
    const g = {}, order = [];
    ship.ents.forEach(e => {
      const t = e.cntr ? trackByCntr(e.cntr, e.date) : null;
      // [2026-11-18] 같은 날이라도 공장(유구·인천)·도착항(켈랑·코타…)이 다르면 다른 출하 건 — 부킹이 다르다
      const k = e.kind + '|' + e.date + '|' + (t && t.invoice ? String(t.invoice).trim() : '') + '|' + (e.plant || '') + '|' + portKey_(e.port);
      if (!g[k]) { g[k] = { kind: e.kind, date: e.date, qty: 0, cntrs: [], t: null, plant: '', units: [], port: e.port || '' }; order.push(k); }
      if (e.plant) { g[k].plant = e.plant; if (e.unit && g[k].units.indexOf(e.unit) === -1) g[k].units.push(e.unit); }
      if (e.tri && !g[k].tri) g[k].tri = e.tri;
      (g[k].types = g[k].types || []).push(e.cntr ? '40FT' : (e.type || ''));
      g[k].qty += e.qty;
      if (e.cntr && g[k].cntrs.indexOf(e.cntr) === -1) g[k].cntrs.push(e.cntr);
      if (t && !g[k].t) g[k].t = t;
    });
    r.shipments = order.map(k => {
      const x = g[k], t = x.t;
      const o = { kind: x.kind, date: x.date, qty: x.qty, cntrs: x.cntrs, inv: '', bk: '', etd: '', eta: '', atd: '', ata: '', src: '', plant: x.plant, units: x.units, port: x.port };
      if (t) {
        o.inv = String(t.invoice || '').trim(); o.bk = bkNorm_(t.booking);
        o.etd = ymd(t.revEtd || t.origEtd || t.atd); o.eta = ymd(t.revEta || t.origEta || t.ata);
        o.atd = ymd(t.atd); o.ata = ymd(t.ata); o.src = 'trk';
      } else if (x.tri) {   // 삼국간 안내 메일: 부킹 ETD/ETA, INV 칸 = 부킹번호(예정분 기준), B/L 따로
        o.bk = x.tri.bk; o.inv = x.tri.bk; o.bl = x.tri.bl || ''; o.etd = x.tri.etd || ''; o.eta = x.tri.eta || '';
        o.etdFirst = x.tri.etdFirst || ''; o.etaFirst = x.tri.etaFirst || ''; o.src = 'tri';
      } else {
        const b = bkFor(r, x.date, x.plant, x.port);
        if (b) { o.bk = b.bk; o.inv = b.bk; o.etd = b.lastEtd || b.firstEtd; o.eta = b.lastEta || b.firstEta; o.src = 'bk'; }
        else if (x.kind === 'actual' && !(o.mode = shipModeOfTypes_(x.types))) {
          const est = estimate(r.cdc, x.date, r);
          if (est) { o.etd = ymd(est.revEtd || est.origEtd || est.atd); o.eta = ymd(est.revEta || est.origEta || est.ata); o.src = 'est'; }
        }
      }
      o.etaWeek = o.eta ? isoWeekNumberOf_(o.eta) : '';
      return o;
    }).sort((a, b) => a.date.localeCompare(b.date) || (a.kind === 'actual' ? -1 : 1));
  });
}

/** [2026-11-12] 컨테이너 번호는 항차마다 재사용된다. 같은 번호의 트래킹이 여러 개면, 이 출하(shipYmd) 뒤에 출항한 항차를 고른다.
 *  기준일 = ATD → Revised ETD → Original ETD. 출하일보다 7일 넘게 앞선 항차(예: 11/11 출하인데 8/9 출항)는 예전 항차라 버린다.
 *  출하일을 모르면 가장 최근 항차. */
function trackDate_(t) {
  const v = t.atd || t.revEtd || t.origEtd || '';
  return v instanceof Date ? Utilities.formatDate(v, 'Asia/Seoul', 'yyyy-MM-dd') : String(v || '').slice(0, 10);
}
function pickTrackForShip_(list, shipYmd) {
  if (!list || !list.length) return null;
  const withD = list.map(t => ({ t: t, d: trackDate_(t) }));
  if (!shipYmd) return withD.sort((a, b) => b.d.localeCompare(a.d))[0].t;
  const lim = Utilities.formatDate(new Date(new Date(shipYmd + 'T00:00:00').getTime() - 7 * 86400000), 'Asia/Seoul', 'yyyy-MM-dd');
  const ok = withD.filter(x => !x.d || x.d >= lim).sort((a, b) => (a.d || '9999').localeCompare(b.d || '9999'));
  return ok.length ? ok[0].t : null;
}
/** 트래킹 → { 컨테이너: [레코드…] } */
function trackListByCntr_(trackingRecords) {
  const m = {};
  (trackingRecords || []).forEach(t => { const c = String(t.cntr || '').trim(); if (c) (m[c] = m[c] || []).push(t); });
  return m;
}

function debugMalaysiaMatchRate() {
  // [2026-11-16] 인천공장 출고계획 (박명환님 메일) → 같은 모양의 줄로 추가 (plant: '인천')
  try {
    incheonLedgerRows_().forEach(r => {
      rows.push(r);
      if (dates.indexOf(r.date) === -1) dates.push(r.date);
      if (weekSortMap[r.week] === undefined) { weekSortMap[r.week] = r.weekSort; weeks.push(r.week); }
    });
    weeks.sort((a, b) => weekSortMap[a] - weekSortMap[b]);
    rows.sort((a, b) => a.dateKey - b.dateKey || a.port.localeCompare(b.port));
    dates.sort((a, b) => dateKeyOf(a) - dateKeyOf(b));
  } catch (e) { Logger.log('인천 출고계획 컨테이너 반영 실패: ' + e); }

  const containerParts = getContainerPartIndex_();
  const trackingRecords = getTrackingRecords_();
  const result = getMalaysiaOpenPoStatus_(containerParts, trackingRecords);
  Logger.log('말레이시아 PO 행(=SO+제품코드 조합) 총 ' + result.totalCount + '건 중 트래킹 매칭(ETD/ETA/INV 채워짐) ' +
    result.trackMatchedCount + '건 (' + (result.totalCount ? Math.round(result.trackMatchedCount / result.totalCount * 100) : 0) + '%).');
  const unmatched = result.rows.filter(r => !r.eta).slice(0, 10).map(r => r.so + '/' + r.code);
  Logger.log('매칭 안 된 예시(최대 10건, SO/제품코드): ' + JSON.stringify(unmatched));
}

const MALAYSIA_REF_SPREADSHEET_ID = '1Mo8RpbzjuDKrTLdDEZHPcyjAShYC-SAMv01tC0JuvIA';
const MALAYSIA_REF_HEADER_ROW = 2;
const MALAYSIA_REF_DATA_START_ROW = 3;
const MALAYSIA_REF_FIELD_MAP = {
  'S/O No.': 'so', 'PO월': 'poMonth', 'CDC명': 'cdc', '제품코드': 'code', '제품명': 'name',
  'PO 번호': 'po', 'PO수량': 'poQty', '출하수량': 'shippedQty', 'SO생성일': 'soCreatedAt',
  '생산종료일': 'prodEndAt', '출하일': 'shipDate', 'ETD': 'etd', 'ETA': 'eta',
  'ETA 주차': 'etaWeek', 'INV': 'inv'
};
const MALAYSIA_REF_FIELD_TYPES = {
  'S/O No.': 'text', 'PO월': 'number', 'CDC명': 'text',   // [2026-11-17] PO월은 숫자로 비교 (시트 1 = 웹앱 "01") '제품코드': 'text', '제품명': 'text',
  'PO 번호': 'text', 'PO수량': 'number', '출하수량': 'number', 'SO생성일': 'date',
  '생산종료일': 'date', '출하일': 'date', 'ETD': 'date', 'ETA': 'date', 'ETA 주차': 'number',
  'INV': 'text'
};

/* [2026-11-18] 이 날짜 이전 출하 줄은 사람 파일 값이 우선 (사람이 정리한 파일로 업데이트):
 *   적힌 출하일·수량·ETD·ETA·INV 는 덮어쓰지 않고, 비어 있는 칸만 출하 파일·트래킹 레포트·부킹 메일로 채운다.
 *   그 날짜 이전 출하 건으로 새 줄은 만들지 않는다. PO 정보(PO월·CDC·제품명·SO생성일·생산종료일·PO수량)는 계속 최신으로.
 *   이 날짜부터의 출하는 웹앱이 관리(최신 값으로 덮어씀) */
const MY_SYNC_FROM = '2026-11-18';
/* [2026-11-17] 말련 Open PO 시트 시간대 — 동기화할 때 시트에서 읽어 넣는다. 날짜 칸은 이 시간대의 자정으로 쓴다 */
var MY_SHEET_TZ_ = 'Asia/Seoul';
function parseFlexibleDate_(v) {
  if (v instanceof Date) return isNaN(v.getTime()) ? null : v;
  if (v === '' || v === null || v === undefined) return null;
  const ms = String(v).trim().match(/^(\d{4})-(\d{2})-(\d{2})$/);
  if (ms) return Utilities.parseDate(ms[0], MY_SHEET_TZ_, 'yyyy-MM-dd');
  const d = new Date(v);
  return isNaN(d.getTime()) ? null : d;
}

function normalizeForCompare_(v, type) {
  if (v === '' || v === null || v === undefined) return '';
  if (type === 'date') {
    const d = parseFlexibleDate_(v);
    return d ? Utilities.formatDate(d, MY_SHEET_TZ_, 'yyyy-MM-dd') : String(v).trim();
  }
  if (type === 'number') {
    const num = Number(v);
    return isNaN(num) ? String(v).trim() : String(num);
  }
  return String(v).trim();
}

/** ymd 에서 n일 전 (n 이 음수면 뒤) */
function myDaysBefore_(ymd, n) {
  const m = String(ymd || '').match(/^(\d{4})-(\d{2})-(\d{2})$/);
  if (!m) return '';
  const d = new Date(Date.UTC(+m[1], +m[2] - 1, +m[3] - n));
  return d.getUTCFullYear() + '-' + ('0' + (d.getUTCMonth() + 1)).slice(-2) + '-' + ('0' + d.getUTCDate()).slice(-2);
}
/** [2026-11-18] 인보이스 "MY261023-01KE00" → 서류 마감일 "2026-10-23" (형식이 다르면 '') */
function invYmd_(inv) {
  const m = String(inv || '').match(/^[A-Z]{2}(\d{2})(\d{2})(\d{2})-/);
  return m ? '20' + m[1] + '-' + m[2] + '-' + m[3] : '';
}
/** 틀어진 인보이스: 서류 마감일이 출하일보다 4일 넘게 앞서고, 그 줄 ETD 가 마감일~마감일+15일 밖 (= 그 인보이스로 나간 줄이 아님) */
function staleInv_(inv, rowEtd, shipYmd) {
  const d = invYmd_(inv);
  if (!d || !shipYmd || shipYmd <= myDaysBefore_(d, -4)) return false;
  return !(rowEtd && rowEtd >= d && rowEtd <= myDaysBefore_(d, -15));
}
/** "2026-11-10" → "2026-11-09" */
function myDayBefore_(ymd) {
  const m = String(ymd || '').match(/^(\d{4})-(\d{2})-(\d{2})$/);
  if (!m) return '';
  const d = new Date(Date.UTC(+m[1], +m[2] - 1, +m[3] - 1));
  return d.getUTCFullYear() + '-' + ('0' + (d.getUTCMonth() + 1)).slice(-2) + '-' + ('0' + d.getUTCDate()).slice(-2);
}
function coerceForWrite_(v, type) {
  if (type === 'date') {
    const d = parseFlexibleDate_(v);
    return d || v;
  }
  if (type === 'number') {
    const num = Number(v);
    return isNaN(num) ? v : num;
  }
  return v;
}

/** [2026-11-12 → 11-17 개정] 출하 건 단위로 맞춰 쓰기 (버전 확인용 표시: 동기화 v3 · INV 합치기)
 *   · 같은 SO+제품+PO 의 여러 줄 중 같은 출하 건(INV → 부킹번호 → 출하일 → 계획분 미래 줄 → 출하일 빈 줄)을 찾아 그 줄만 고친다
 *   · 같은 INV 의 출하 건(여러 날 실음)은 한 건으로 합쳐 맞춘다 — 사람은 INV 한 줄에 수량을 합쳐 적는다
 *   · PO 정보·생산종료일·PO수량 = 항상 최신 / 출하수량 = 계획분은 최신, 실적은 0·빈칸일 때만 / ETD·ETA = 부킹·트래킹 값이면 항상 최신(추정은 안 씀)
 *   · INV 가 부킹번호로 적혀 있다가 실제 인보이스가 나오면 인보이스로 바꾼다
 *   · 시트에 없는 출하 건은 맨 아래 새 줄(PO수량은 그 SO·제품의 첫 줄에만), 줄은 지우지 않는다 */
function syncMalaysiaOpenPoSheetNow_(status, dryRun, ctx) {
  const ss = SpreadsheetApp.openById(MALAYSIA_REF_SPREADSHEET_ID);
  MY_SHEET_TZ_ = ss.getSpreadsheetTimeZone() || 'Asia/Seoul';
  const sh = ss.getSheets()[0];
  const lastRow = sh.getLastRow(), lastCol = sh.getLastColumn();
  if (lastRow < MALAYSIA_REF_DATA_START_ROW || lastCol < 1) {
    return { updated: 0, created: 0, matched: 0, checked: status.rows.length, error: '참고 시트에 데이터가 없음' };
  }
  const headerRow = sh.getRange(MALAYSIA_REF_HEADER_ROW, 1, 1, lastCol).getValues()[0].map(h => String(h).trim());
  const col = {};
  headerRow.forEach((h, i) => { if (h) col[h] = i; });
  const need = ['S/O No.', '제품코드', 'PO 번호'];
  if (need.some(k => !(k in col))) {
    return { updated: 0, created: 0, matched: 0, checked: status.rows.length, error: '참고 시트에서 S/O No./제품코드/PO 번호 헤더를 못 찾음(2행 헤더 확인 필요)' };
  }
  const numDataRows = lastRow - MALAYSIA_REF_DATA_START_ROW + 1;
  const data = sh.getRange(MALAYSIA_REF_DATA_START_ROW, 1, numDataRows, lastCol).getValues();
  const T = k => MALAYSIA_REF_FIELD_TYPES[k] || 'text';
  const norm = (row, k) => k in col ? normalizeForCompare_(row[col[k]], T(k)) : '';
  const groups = {};
  data.forEach((row, i) => {
    const so = String(row[col['S/O No.']] || '').trim(), code = String(row[col['제품코드']] || '').trim(), po = String(row[col['PO 번호']] || '').trim();
    if (so && code && po) (groups[so + '||' + code + '||' + po] = groups[so + '||' + code + '||' + po] || []).push(i);
  });
  let matched = 0, updated = 0, created = 0;
  const newRows = [], changes = [];
  const setIf = (row, k, val, force, tag) => {
    if (!(k in col) || val === '' || val === null || val === undefined) return false;
    const cur = norm(row, k), nv = normalizeForCompare_(val, T(k));
    if (cur === nv) return false;
    if (cur && !force && !(T(k) === 'date' && cur === myDayBefore_(nv))) return false;   // 하루 앞선 값 = 예전 시간대 오류 → 바로잡음
    row[col[k]] = coerceForWrite_(val, T(k));
    if (changes.length < 60) changes.push(tag + ' ' + k + ': ' + (cur || '(빈칸)') + ' → ' + nv);
    return true;
  };
  /* [2026-11-17] 말련 Open PO 흐름 (사용자 기준):
   *   ① PO 파일을 고치면 → PO월·CDC명·제품명·SO생성일·생산종료일·PO수량을 최신 값으로 덮어씀
   *   ② 유구 출하계획(조성원님)·실적(명재완님)에 출하가 나오면 → 출하 건 줄(출하일·출하수량), 계획이 바뀌면 같은 줄을 고침
   *   ③ 부킹 확정(부킹 메일) → ETD·ETA·INV(=부킹번호) 채움
   *   ④ 이후 오더트래킹(포워더 트래킹·삼국간 메일)이 바뀌면 → ETD·ETA 계속 최신 값으로 (실제 인보이스가 나오면 INV 도 바꿈)
   *   추정(같은 도착항 출항편) ETD/ETA 는 이 시트에 쓰지 않는다 — 확정된 값만 */
  const todayYmd = Utilities.formatDate(new Date(), MY_SHEET_TZ_, 'yyyy-MM-dd');
  let bkKnown = {};
  try { bkKnown = readBookingSchedule_(); } catch (e) {}
  status.rows.forEach(r => {
    if (!r.po) return;
    const key = r.so + '||' + r.code + '||' + r.po;
    const grp = groups[key] = groups[key] || [];
    const tag = r.so + '/' + r.code;
    const poFields = row => ['PO월', 'CDC명', '제품명', 'SO생성일', '생산종료일'].reduce((ch, k) => setIf(row, k, r[MALAYSIA_REF_FIELD_MAP[k]], true, tag) || ch, false);
    const used = {};
    // PO수량: 이 SO·제품 줄 중 PO수량이 적힌 줄(보통 첫 줄)을 최신 값으로, 없으면 첫 줄에
    const live = grp.filter(i => i >= 0);
    if (live.length && 'PO수량' in col) {
      const withQty = live.filter(i => norm(data[i], 'PO수량'));
      (withQty.length ? withQty : [live[0]]).forEach(i => { if (setIf(data[i], 'PO수량', r.poQty, true, tag)) updated++; });
    }
    // [2026-12-01] INV·부킹번호 앞뒤 공백 제거 — "40600800563 " 처럼 끝에 공백이 붙으면 시트 줄(공백 없이 비교)과 안 맞아 동기화마다 같은 줄이 새로 추가되던 문제 (373줄 중복)
    const shipments = (r.shipments && r.shipments.length) ? r.shipments.map(x => Object.assign({}, x, { inv: String(x.inv || '').trim(), bk: String(x.bk || '').trim() })) : [];
    if (!shipments.length) {   // 아직 출하 없음 → 줄이 없으면 PO 정보로 한 줄, 있으면 PO 정보만 최신으로
      if (!grp.length) {
        const nr = new Array(lastCol).fill('');
        Object.keys(MALAYSIA_REF_FIELD_MAP).forEach(k => { if (k in col && /^(S\/O No\.|PO월|CDC명|제품코드|제품명|PO 번호|PO수량|SO생성일|생산종료일)$/.test(k)) { const v = r[MALAYSIA_REF_FIELD_MAP[k]]; if (v !== '' && v != null) nr[col[k]] = coerceForWrite_(v, T(k)); } });
        newRows.push(nr); grp.push(-1); created++;
      } else { matched++; live.forEach(i => { if (poFields(data[i])) updated++; }); }
      return;
    }
    // [2026-11-17] 같은 INV 의 출하 건(여러 날 나눠 실음)은 한 건으로 합침: 수량 합, 날짜 목록, 출하일 = 마지막 날
    // [2026-11-18] 단, 시트에 그 INV 의 날짜별 줄이 따로 있으면(또는 아직 줄이 없으면) 날짜별로 맞춘다.
    //   합치는 건 "사람이 INV 한 줄에 여러 날 수량을 합쳐 적은" 경우(그 INV 줄이 1개이고 수량이 하루치보다 큼)만.
    //   예전엔 늘 합쳐서 첫 줄에만 넣어, 다른 날짜 줄은 예전 계획 수량·하루 앞선 날짜로 남고 그날 수량이 모자라 보였다
    const invGroups = [], byInv = {};
    shipments.forEach(x => {
      const k = x.inv || '';
      if (k) { if (!byInv[k]) { byInv[k] = { inv: k, bk: x.bk || '', parts: [] }; invGroups.push(byInv[k]); } byInv[k].parts.push(x); }
      else invGroups.push({ inv: '', bk: '', parts: [x] });
    });
    const one = x => Object.assign({}, x, { qty: Number(x.qty) || 0, dates: [x.date] });
    const sameInv = (j, g) => { const v = norm(data[j], 'INV'); return !!v && (v === g.inv || (!!g.bk && v === g.bk)); };
    const sameDay = (j, d) => { const v = norm(data[j], '출하일'); return !!v && (v === d || v === myDayBefore_(d)); };
    // [2026-11-18] 기준일 이전 출하 줄(사람 관리)은 맞추기 후보에서 뺀다. 출하일이 비었으면 ETD 로 판단
    const locked = j => { const d = norm(data[j], '출하일') || norm(data[j], 'ETD'); return !!d && d < MY_SYNC_FROM; };
    // 기준일 이전 출하 건(pre) = 사람 줄의 빈 칸 채우기용. 새 줄은 만들지 않는다
    const merged = [];
    invGroups.forEach(g => {
      if (g.parts.length === 1) { merged.push(one(g.parts[0])); return; }
      const rowsInv = grp.filter(j => j >= 0 && !used[j] && sameInv(j, g));
      const maxPart = Math.max.apply(null, g.parts.map(x => Number(x.qty) || 0));
      if (rowsInv.length === 1 && (Number(norm(data[rowsInv[0]], '출하수량')) || 0) > maxPart) {
        const m = one(g.parts[0]);
        g.parts.slice(1).forEach(x => { m.qty += Number(x.qty) || 0; m.dates.push(x.date); if (x.date > m.date) m.date = x.date; if (x.kind === 'actual') m.kind = 'actual'; });
        merged.push(m);
      } else g.parts.forEach(x => { const m = one(x); m.perDate = true; merged.push(m); });
    });
    // 날짜별 건은 먼저 같은 INV·같은 날(하루 앞선 값 포함) 줄을 잡아 둔다 — 다른 날짜 건이 그 줄을 가져가지 않게
    merged.forEach(sp => {
      if (!sp.perDate) return;
      const g = { inv: sp.inv, bk: sp.bk };
      const j = grp.find(k => k >= 0 && !used[k] && sameInv(k, g) && sameDay(k, sp.date));
      if (j !== undefined) { sp._row = j; used[j] = true; }
    });
    merged.forEach((sp, si) => {
      const pre = sp.dates.every(x => x && x < MY_SYNC_FROM);   // 기준일 이전 출하 건
      const rowsAll = grp.filter(i => i >= 0 && !used[i]);
      const rowsOf = rowsAll.filter(i => !locked(i));
      // 같은 출하 건 줄 찾기: (날짜별) 미리 잡은 줄 → INV → 부킹번호 → 출하일(예전 하루 앞선 값 포함) → (계획분) 아직 배 안 잡힌 미래 출하 줄 → 출하일 빈 줄
      //   사람 줄(기준일 이전)은 INV·부킹번호가 같거나, 출하일이 정확히 같거나, 출하일이 비고 INV 도 빈 줄만 (빈 칸 채우기)
      let i = sp._row !== undefined ? sp._row : rowsAll.find(j => sp.inv && norm(data[j], 'INV') === sp.inv);
      if (i === undefined && sp.bk) i = rowsAll.find(j => norm(data[j], 'INV') === sp.bk);
      if (i === undefined && pre) i = rowsAll.find(j => locked(j) && sp.dates.indexOf(norm(data[j], '출하일')) !== -1);
      if (i === undefined && pre) i = rowsAll.find(j => !norm(data[j], '출하일') && !norm(data[j], 'INV') && !norm(data[j], 'ETD'));
      if (i === undefined && pre) { if (rowsAll.length || grp.length) return; }   // 기준일 이전 출하로 새 줄은 안 만든다 (줄이 아예 없을 때만 아래에서 추가)
      // [2026-11-18] 날짜로만 맞출 땐, 다른 출하의 실제 인보이스가 적힌 줄은 건너뛴다
      //   (예: 3403행 — 10/26 켈랑 인보이스 줄이 하루 앞선 날짜 때문에 11/16 코타 출하로 잘못 맞춰짐)
      //   [2026-11-18] 단, "틀어진" 인보이스(인보이스 날짜가 이 출하보다 4일 넘게 앞서고, 그 줄 ETD 도 인보이스 날짜와 안 맞음)는
      //   예전 동기화가 다른 출하를 덮어쓴 흔적이라 다시 맞추고 INV 도 바꾼다 (예: 2855행 11/19 계획분에 MY261023 인보이스)
      const otherInv = j => { const v = norm(data[j], 'INV'); return !!v && v !== sp.inv && v !== sp.bk && !bkKnown[bkNorm_(v)] && !staleInv_(v, norm(data[j], 'ETD'), sp.date); };
      if (i === undefined) i = rowsOf.find(j => { const d = norm(data[j], '출하일'); return d && !otherInv(j) && sp.dates.some(x => d === x || d === myDayBefore_(x)); });
      if (i === undefined && sp.kind === 'plan') i = rowsOf.find(j => !otherInv(j) && !norm(data[j], 'ETD') && norm(data[j], '출하일') >= todayYmd);   // 출하 계획 날짜가 바뀐 경우
      if (i === undefined) i = rowsOf.find(j => !otherInv(j) && !norm(data[j], '출하일'));
      const fixed = sp.src === 'trk' || sp.src === 'tri' || sp.src === 'bk';   // 부킹 확정·트래킹 값 = 최신으로 계속 덮어씀 (추정 'est' 는 안 씀)
      if (i !== undefined) {
        used[i] = true; matched++;
        const row = data[i];
        let ch = poFields(row);
        if (pre || locked(i)) {   // [2026-11-18] 사람 줄: 비어 있는 칸만 채움 (0 수량도 빈 칸으로 봄)
          const fill = (k, v) => { if (!(k in col) || v === '' || v == null) return false; const cur = norm(row, k); if (cur && !(k === '출하수량' && Number(cur) === 0)) return false; row[col[k]] = coerceForWrite_(v, T(k)); if (changes.length < 60) changes.push(tag + ' ' + k + ' 빈칸 채움 → ' + v); return true; };
          ch = fill('출하일', sp.date) || ch; ch = fill('출하수량', sp.qty) || ch; ch = fill('INV', sp.inv) || ch;
          if (fixed) { ch = fill('ETD', sp.etd) || ch; ch = fill('ETA', sp.eta) || ch; ch = fill('ETA 주차', sp.etaWeek) || ch; }
          if (ch) updated++;
          return;
        }
        // 출하수량: 계획분은 최신 계획으로, 실적은 칸이 비었거나 0 일 때만 (같은 INV 를 사람이 합쳐 적은 수량을 줄이지 않게)
        const curQty = Number(norm(row, '출하수량')) || 0;
        //   [2026-11-18] 날짜별로 맞춘 줄은 그날 수량 그대로 (예전 계획 수량이 남아 그날이 모자라 보이던 문제)
        //   [2026-11-18] INV 가 부킹번호인 줄(아직 실제 인보이스 전)은 실적이 나오면 실적 수량으로 (계획 때 적힌 PO 전량이 남던 문제 — 예: 2100017182/114183 280 → 178)
        const bkRow = !!bkKnown[bkNorm_(norm(row, 'INV'))];
        ch = setIf(row, '출하수량', sp.qty, sp.kind === 'plan' || !curQty || !!sp.perDate || (sp.kind === 'actual' && bkRow), tag) || ch;
        // 출하일: 지금 값이 그 INV 의 실은 날 중 하나면 그대로, 아니면 최신(마지막 날)으로
        const curD = norm(row, '출하일');
        ch = setIf(row, '출하일', sp.date, !(curD && sp.dates.some(x => curD === x)), tag) || ch;
        const curInv = norm(row, 'INV');
        //   [2026-11-18] 다른 부킹번호가 잘못 붙어 있던 줄(예: 인천분인데 유구 부킹)도 부킹 메일 기준으로 바꾼다
        ch = setIf(row, 'INV', sp.inv, !!(curInv && sp.inv && curInv !== sp.inv && (curInv === sp.bk || sp.src === 'trk' || ((sp.src === 'bk' || sp.src === 'tri') && bkKnown[bkNorm_(curInv)]) || staleInv_(curInv, norm(row, 'ETD'), sp.date))), tag) || ch;
        if (fixed) {
          ch = setIf(row, 'ETD', sp.etd, true, tag) || ch;
          ch = setIf(row, 'ETA', sp.eta, true, tag) || ch;
          ch = setIf(row, 'ETA 주차', sp.etaWeek, true, tag) || ch;
        }
        if (ch) updated++;
      } else {
        const nr = new Array(lastCol).fill('');
        const put = (k, v) => { if (k in col && v !== '' && v != null) nr[col[k]] = coerceForWrite_(v, T(k)); };
        ['S/O No.', 'PO월', 'CDC명', '제품코드', '제품명', 'PO 번호', 'SO생성일', '생산종료일'].forEach(k => put(k, r[MALAYSIA_REF_FIELD_MAP[k]]));
        if (!grp.length && si === 0) put('PO수량', r.poQty);   // PO수량은 그 SO·제품의 첫 줄에만
        put('출하수량', sp.qty); put('출하일', sp.date); put('INV', sp.inv);
        if (fixed) { put('ETD', sp.etd); put('ETA', sp.eta); put('ETA 주차', sp.etaWeek); }
        newRows.push(nr); grp.push(-1); created++;
        if (changes.length < 60) changes.push(tag + ' 새 줄: 출하 ' + sp.date + ' ' + sp.qty + ' · INV ' + (sp.inv || '-') + ' · ETD ' + (fixed && sp.etd || '-') + ' · ETA ' + (fixed && sp.eta || '-'));
      }
    });
    // 출하 건과 안 맞은 나머지 줄도 PO 정보(생산종료일 등)는 최신 값으로
    grp.forEach(i => { if (i >= 0 && !used[i] && poFields(data[i])) updated++; });
  });
  // ── [2026-11-18] 같은 부킹번호 = 같은 ETD/ETA. INV 칸이 부킹번호인 줄은 출하 건과 맞았든 아니든 모두 그 부킹의 대표 값으로
  //   (예: PUS26J05092 — 예전 시간대 오류로 하루 앞선 11/21·12/2 가 남아 있던 줄, 웹앱이 출하 건을 모르는 필터 줄)
  //   대표 값 = 그 부킹 트래킹(출항 확인 > Revised > Original) › 부킹 메일 최신 › 최초
  try {
    const sched = readBookingSchedule_();
    const tY = v => !v ? '' : (v instanceof Date ? Utilities.formatDate(v, 'Asia/Seoul', 'yyyy-MM-dd') : String(v).slice(0, 10));
    const trkBk = {};
    ((ctx && ctx.trk) || []).forEach(t => { const k = bkNorm_(t.booking); if (k) (trkBk[k] = trkBk[k] || []).push(t); });
    const repOf = bk => {
      const ts = (trkBk[bk] || []).slice().sort((a, c) => (c.atd ? 2 : c.revEtd ? 1 : 0) - (a.atd ? 2 : a.revEtd ? 1 : 0));
      const t = ts[0];
      if (t && (t.revEtd || t.origEtd || t.atd)) return { etd: tY(t.revEtd || t.origEtd || t.atd), eta: tY(t.revEta || t.origEta || t.ata) };
      const b = sched[bk];
      return b ? { etd: b.lastEtd || b.firstEtd, eta: b.lastEta || b.firstEta } : null;
    };
    const reps = {};
    data.concat(newRows).forEach((row, i) => {
      const sd0 = norm(row, '출하일') || norm(row, 'ETD');
      const human = !!sd0 && sd0 < MY_SYNC_FROM;   // 기준일 이전 = 사람 줄 → 빈 칸만
      const bk = bkNorm_(norm(row, 'INV'));
      if (!bk || !(sched[bk] || trkBk[bk])) return;
      const rep = reps[bk] !== undefined ? reps[bk] : (reps[bk] = repOf(bk));
      if (!rep || !rep.etd) return;
      const tag = norm(row, 'S/O No.') + '/' + norm(row, '제품코드') + ' (부킹 ' + bk + (human ? ' 빈칸 채움)' : ' 통일)');
      const f = !human;
      let ch = (f || !norm(row, 'ETD')) && setIf(row, 'ETD', rep.etd, f, tag);
      ch = ((f || !norm(row, 'ETA')) && setIf(row, 'ETA', rep.eta, f, tag)) || ch;
      if (rep.eta) ch = ((f || !norm(row, 'ETA 주차')) && setIf(row, 'ETA 주차', isoWeekNumberOf_(rep.eta), f, tag)) || ch;
      if (ch && i < data.length) updated++;
    });
  } catch (e) { Logger.log('부킹 ETD/ETA 통일 실패: ' + e.message); }
  // ── [2026-11-17] 웹앱이 출하 건을 모르는 줄 보충 (서비스 자재·필터·인천 예전분 등 — 유구 출하 실적 파일에 줄이 없음)
  //   ① SO·제품이 시트에 1줄뿐이고 ETD/INV 가 있는 줄: 출하일 = 그 INV 트래킹 컨테이너가 유구 출하 실적에 실린 날(없으면 ATD),
  //      출하수량 = SAP 출고수량 — 단 SAP 출고 = PO수량(전량)이고 웹앱이 아는 다른 출하·예정이 없을 때만. 아니면 "확인 필요"
  //   ② SAP 출고 증가 기록([SAP출고기록] 탭): 지난 기록보다 늘어난 만큼을 그 기간(±3일)에 출하일·ETD 가 있는 수량 0 줄 하나에
  //   자동으로 채운 칸에는 메모를 남긴다 ("자동 보충: …")
  const sup = { date: 0, qty: 0, check: [], notes: {} };
  try {
    const today = Utilities.formatDate(new Date(), MY_SHEET_TZ_, 'yyyy-MM-dd');
    const ymdOf = v => normalizeForCompare_(v, 'date');
    const stByKey = {}; status.rows.forEach(r => { const k = r.so + '|' + r.code; if (!stByKey[k]) stByKey[k] = r; });
    const rowsByKey = {}; data.forEach((row, i) => { const k = String(row[col['S/O No.']] || '').trim() + '|' + String(row[col['제품코드']] || '').trim(); (rowsByKey[k] = rowsByKey[k] || []).push(i); });
    const invTrk = {}; ((ctx && ctx.trk) || []).forEach(t => { const v = String(t.invoice || '').trim(); if (v) (invTrk[v] = invTrk[v] || []).push(t); });
    const cntrDays = {}; ((ctx && ctx.parts) || []).forEach(p => { if (!p.cntr) return; const d = parseSheetDate(p.date); if (d) (cntrDays[p.cntr] = cntrDays[p.cntr] || []).push(Utilities.formatDate(d, 'Asia/Seoul', 'yyyy-MM-dd')); });
    const note = (i, k, txt) => { (sup.notes[k] = sup.notes[k] || {})[i] = txt; };
    // 컨테이너가 유구 출하 실적에 실린 날: ETD 30일 전 ~ ETD 사이 가장 늦은 날
    const loadDay = (inv, etd) => {
      const trs = invTrk[inv] || [];
      let best = '';
      trs.forEach(t => (cntrDays[String(t.cntr || '').trim()] || []).forEach(d => { if ((!etd || (d <= etd && d >= myDaysBefore_(etd, 30))) && d > best) best = d; }));
      if (best) return { d: best, how: '컨테이너 ' + trs.map(t => t.cntr).filter(Boolean)[0] + ' 작업일' };
      const atd = trs.map(t => t.atd ? ymdOf(t.atd) : '').filter(x => x && x <= today).sort()[0];
      return atd ? { d: atd, how: '트래킹 출항일(ATD)' } : null;
    };
    // [2026-11-18] ⓪ INV 가 실제 인보이스인데 ETD·ETA·출하일이 빈 줄 (사람 파일에서 아직 안 적은 칸) → 포워더 트래킹 레포트로 채움
    //   ETD = Revised › Original › ATD, ETA = Revised › Original › ATA, 출하일 = 그 인보이스 컨테이너의 유구 작업일(없으면 ATD). 적힌 칸은 안 건드림
    sup.trkFill = 0;
    data.forEach((row, i) => {
      const inv = norm(row, 'INV');
      if (!inv || bkKnown[bkNorm_(inv)]) return;
      const trs = invTrk[inv];
      if (!trs || !trs.length) return;
      const t = trs.slice().sort((a, c) => (c.atd ? 2 : c.revEtd ? 1 : 0) - (a.atd ? 2 : a.revEtd ? 1 : 0))[0];
      const etd = ymdOf(t.revEtd || t.origEtd || t.atd), eta = ymdOf(t.revEta || t.origEta || t.ata);
      const tag = norm(row, 'S/O No.') + '/' + norm(row, '제품코드') + ' (트래킹 빈칸)';
      let ch = false;
      if (etd && !norm(row, 'ETD')) { ch = setIf(row, 'ETD', etd, false, tag) || ch; note(i, 'ETD', '자동 보충: 트래킹 ' + inv); }
      if (eta && !norm(row, 'ETA')) { ch = setIf(row, 'ETA', eta, false, tag) || ch; note(i, 'ETA', '자동 보충: 트래킹 ' + inv); if (!norm(row, 'ETA 주차')) setIf(row, 'ETA 주차', isoWeekNumberOf_(eta), false, tag); }
      // [2026-12-01 사용자] 출하일은 여기서 채우지 않음 — 출하일은 명재완님 파일(오늘까지)·조성원님 원장(내일부터)에서만
      if (ch) { sup.trkFill++; updated++; }
    });
    Object.keys(rowsByKey).forEach(k => {
      const idx = rowsByKey[k], r = stByKey[k];
      if (!r || idx.length !== 1) return;
      const i = idx[0], row = data[i];
      const inv = norm(row, 'INV'), etd = norm(row, 'ETD');
      if (!inv || !(etd || norm(row, 'ETA'))) return;
      if (r.shipments && r.shipments.length) return;   // 웹앱이 아는 출하가 있으면 위 규칙으로 처리됨
      const rowNo = MALAYSIA_REF_DATA_START_ROW + i;
      // [2026-12-01 사용자] SAP 출고 보충 단계에서는 출하일을 채우지 않음 (출하수량만)
      if (!(Number(norm(row, '출하수량')) > 0)) {
        const so = Number(r.sapOut) || 0, po = Number(r.poQty) || 0;
        if (so > 0 && so === po) {
          if (setIf(row, '출하수량', so, true, k.replace('|', '/'))) { sup.qty++; updated++; note(i, '출하수량', '자동 보충: SAP 출고수량(전량) ' + so); }
        } else sup.check.push(rowNo + '행 ' + k.replace('|', '/') + ' · SAP 출고 ' + so + ' / PO ' + po + ' · INV ' + inv + ' → 수량 확인 필요');
      }
    });
    // ② SAP 출고 증가 기록
    const logSs = SpreadsheetApp.openById(SPREADSHEET_ID);
    let logSh = logSs.getSheetByName('SAP출고기록');
    const LOG_HEAD = ['기록일', 'SO', '제품코드', '누적 출고', '증가분', '이전 기록일'];
    const logRows = logSh && logSh.getLastRow() > 1 ? logSh.getRange(2, 1, logSh.getLastRow() - 1, LOG_HEAD.length).getValues() : [];
    const last = {}; logRows.forEach(x => { const key = String(x[1]).trim() + '|' + String(x[2]).trim(); last[key] = { cum: Number(x[3]) || 0, d: ymdOf(x[0]) }; });
    const add = [], incs = logRows.filter(x => Number(x[4]) > 0).map(x => ({ k: String(x[1]).trim() + '|' + String(x[2]).trim(), d: ymdOf(x[0]), p: ymdOf(x[5]), q: Number(x[4]) }));
    Object.keys(stByKey).forEach(k => {
      const cum = Number(stByKey[k].sapOut) || 0, L = last[k];
      if (!L) { add.push([today, k.split('|')[0], k.split('|')[1], cum, '', '']); return; }   // 첫 기록(기준)
      if (cum !== L.cum && L.d !== today) { add.push([today, k.split('|')[0], k.split('|')[1], cum, cum - L.cum, L.d]); if (cum > L.cum) incs.push({ k: k, d: today, p: L.d, q: cum - L.cum }); }
    });
    incs.forEach(x => {
      const idx = (rowsByKey[x.k] || []).filter(i => !(Number(norm(data[i], '출하수량')) > 0));
      const from = myDaysBefore_(x.p || x.d, 3), to = myDaysBefore_(x.d, -3);
      const cand = idx.filter(i => { const d = norm(data[i], '출하일') || norm(data[i], 'ETD'); return d && d >= MY_SYNC_FROM && d >= from && d <= to; });
      if (cand.length === 1 && setIf(data[cand[0]], '출하수량', x.q, true, x.k.replace('|', '/'))) { sup.qty++; updated++; note(cand[0], '출하수량', '자동 보충: SAP 출고 증가 ' + x.q + ' (' + (x.p || '') + '~' + x.d + ')'); }
    });
    if (!dryRun && add.length) {
      if (!logSh) { logSh = logSs.insertSheet('SAP출고기록'); logSh.getRange(1, 1, 1, LOG_HEAD.length).setValues([LOG_HEAD]).setFontWeight('bold'); logSh.setFrozenRows(1); }
      logSh.getRange(logSh.getLastRow() + 1, 1, add.length, LOG_HEAD.length).setValues(add);
    }
    sup.logAdded = add.length;
  } catch (e) { sup.error = e.message; Logger.log('보충 단계 오류: ' + e.message); }
  if (!dryRun) {
    if (updated > 0) sh.getRange(MALAYSIA_REF_DATA_START_ROW, 1, numDataRows, lastCol).setValues(data);
    // 자동 보충 칸 메모
    Object.keys(sup.notes).forEach(k => {
      if (!(k in col)) return;
      const rg = sh.getRange(MALAYSIA_REF_DATA_START_ROW, col[k] + 1, numDataRows, 1), nt = rg.getNotes();
      Object.keys(sup.notes[k]).forEach(i => { nt[i][0] = sup.notes[k][i]; });
      rg.setNotes(nt);
    });
    if (newRows.length > 0) sh.getRange(lastRow + 1, 1, newRows.length, lastCol).setValues(newRows);
  }
  // [2026-11-17] 점검: 동기화 뒤에도 ETD/ETA 는 있는데 출하일이 없거나 출하수량이 0 인 줄 (웹앱에 그 출하 건 자료가 없는 줄)
  const odd = [];
  data.concat(newRows).forEach((row, i) => {
    if (!(norm(row, 'ETD') || norm(row, 'ETA'))) return;
    const noDate = !norm(row, '출하일'), noQty = !(Number(norm(row, '출하수량')) > 0);
    if (noDate || noQty) odd.push((i < data.length ? (MALAYSIA_REF_DATA_START_ROW + i) + '행' : '새 줄') + ' ' + norm(row, 'S/O No.') + '/' + norm(row, '제품코드') +
      ' · 출하일 ' + (norm(row, '출하일') || '없음') + ' · 수량 ' + (norm(row, '출하수량') || '없음') + ' · ETD ' + norm(row, 'ETD') + ' · INV ' + norm(row, 'INV'));
  });
  return { updated: updated, created: created, matched: matched, checked: status.rows.length, changes: changes, odd: odd, sup: sup };
}

function syncMalaysiaOpenPoSheet() {
  const containerParts = getContainerPartIndex_();
  const trackingRecords = getTrackingRecords_();
  const status = getMalaysiaOpenPoStatus_(containerParts, trackingRecords);
  const result = syncMalaysiaOpenPoSheetNow_(status, false, { parts: containerParts, trk: trackingRecords });
  healthMark_('syncMalaysiaOpenPoSheet');
  return {
    updated: result.updated, created: result.created, matched: result.matched, checked: result.checked,
    message: '말련 생산현황 참고 시트: 계산 ' + result.checked + '건 중 기존 줄과 매칭 ' + result.matched +
      '건(그중 값이 바뀌어 갱신된 줄 ' + result.updated + '건), 신규로 추가된 줄 ' + result.created + '건' +
      (result.sup ? ' · 트래킹으로 빈칸 채움 ' + (result.sup.trkFill || 0) + '줄 · 자동 보충 출하일 ' + result.sup.date + '건 / 수량 ' + result.sup.qty + '건 · 수량 확인 필요 ' + result.sup.check.length + '건' : '') +
      (result.error ? (' · 오류: ' + result.error) : '')
  };
}

function debugMalaysiaSheetSyncDryRun() {
  const containerParts = getContainerPartIndex_();
  const trackingRecords = getTrackingRecords_();
  const status = getMalaysiaOpenPoStatus_(containerParts, trackingRecords);
  const result = syncMalaysiaOpenPoSheetNow_(status, true, { parts: containerParts, trk: trackingRecords });
  Logger.log('[미리보기, 실제로 쓰지 않음] SO·제품 ' + result.checked + '건 · 출하 건 매칭 ' +
    result.matched + '건(그중 값이 바뀌는 줄 ' + result.updated + '건), 새로 추가될 줄 ' +
    result.created + '건' + (result.error ? (' · 오류: ' + result.error) : ''));
  (result.changes || []).forEach(c => Logger.log('  · ' + c));
  const sp = result.sup || { date: 0, qty: 0, check: [] };
  Logger.log('[트래킹으로 빈칸 채움] ' + (sp.trkFill || 0) + '줄 (기준일 ' + MY_SYNC_FROM + ' 이전 줄은 빈 칸만 채움)');
  Logger.log('[자동 보충] 출하일 ' + sp.date + '건 · 출하수량 ' + sp.qty + '건 (SAP 출고 전량·트래킹 컨테이너 작업일) · 수량 확인 필요 ' + sp.check.length + '건' + (sp.error ? ' · 오류: ' + sp.error : '') + ' · SAP출고기록 추가 예정 ' + (sp.logAdded || 0) + '줄');
  sp.check.slice(0, 25).forEach(c => Logger.log('  ? ' + c));
  const odd = result.odd || [];
  Logger.log('[점검] 반영 후에도 ETD/ETA 는 있는데 출하일 없음·출하수량 0 인 줄 ' + odd.length + '건 (웹앱에 그 출하 건 자료가 없음 — 사람이 넣은 줄이거나 인천·포천 등 출하 자료 미연결)');
  odd.slice(-30).forEach(c => Logger.log('  - ' + c));
}

/** [2026-11-17] 확인용: 말련 Open PO 시트에서 ETD/ETA 는 있는데 출하일이 없는 줄 → 웹앱이 그 SO·제품의 출하를 어디까지 알고 있는지
 *  (유구 출하 실적·계획에 그 SO·제품 줄이 있는지, 컨테이너 번호·날짜, 같은 INV 트래킹이 있는지) */
function debugMalaysiaSheetGaps() {
  const ss = SpreadsheetApp.openById(MALAYSIA_REF_SPREADSHEET_ID);
  MY_SHEET_TZ_ = ss.getSpreadsheetTimeZone() || 'Asia/Seoul';
  const sh = ss.getSheets()[0];
  const head = sh.getRange(MALAYSIA_REF_HEADER_ROW, 1, 1, sh.getLastColumn()).getValues()[0].map(h => String(h).trim());
  const c = n => head.indexOf(n);
  const data = sh.getRange(MALAYSIA_REF_DATA_START_ROW, 1, sh.getLastRow() - MALAYSIA_REF_DATA_START_ROW + 1, head.length).getValues();
  const gaps = data.map((r, i) => ({ r: r, row: MALAYSIA_REF_DATA_START_ROW + i })).filter(x => (x.r[c('ETD')] || x.r[c('ETA')]) && !x.r[c('출하일')]);
  const ship = getSplitShipmentIndex_(), parts = getContainerPartIndex_(), trk = getTrackingRecords_();
  const invSet = {}; trk.forEach(t => { const v = String(t.invoice || '').trim(); if (v) (invSet[v] = invSet[v] || []).push(t); });
  let noShip = 0, hasShip = 0, invInTrk = 0;
  const lines = [];
  gaps.forEach(x => {
    const so = String(x.r[c('S/O No.')]).trim(), code = String(x.r[c('제품코드')]).trim(), inv = String(x.r[c('INV')]).trim();
    const s = ship[so + '||' + code];
    const p = parts.filter(q => q.so === so && q.code === code);
    const ti = invSet[inv] || [];
    if (ti.length) invInTrk++;
    if (s && s.ents && s.ents.length) hasShip++; else noShip++;
    if (lines.length < 40) lines.push(x.row + '행 ' + so + '/' + code + ' INV ' + inv + ' → 웹앱 출하 ' + (s && s.ents ? s.ents.map(e => e.kind + ' ' + e.date + ' ' + e.qty + (e.cntr ? ' ' + e.cntr : '')).join(', ') : '없음') +
      ' · 유구 출하 실적 줄 ' + p.length + (p[0] ? '(' + p[0].date + ' ' + (p[0].cntr || '번호없음') + ')' : '') + ' · 트래킹 같은 INV ' + ti.length + (ti[0] ? '(' + ti[0].cntr + ')' : ''));
  });
  Logger.log('ETD/ETA 있는데 출하일 없는 줄 ' + gaps.length + ' · 웹앱에 그 SO·제품 출하 있음 ' + hasShip + ' / 없음 ' + noShip + ' · 트래킹에 같은 INV 있음 ' + invInTrk);
  lines.forEach(l => Logger.log('  ' + l));
}
/** 업데이트 버튼용: 1분 뒤 말련 Open PO 시트 동기화를 한 번 실행 (이미 예약돼 있으면 그대로) */
function scheduleMalaysiaSyncSoon_() {
  const exists = ScriptApp.getProjectTriggers().some(t => t.getHandlerFunction() === 'syncMalaysiaOpenPoSheetOnce');
  if (!exists) ScriptApp.newTrigger('syncMalaysiaOpenPoSheetOnce').timeBased().after(60 * 1000).create();
  return '1분 뒤 따로 반영 (3~4분 걸림)' + (exists ? ' · 이미 예약됨' : '');
}
/** 예약 실행: 동기화 후 자기 트리거를 지운다. 결과는 스크립트 속성 MY_SYNC_LAST 에 남김 */
function syncMalaysiaOpenPoSheetOnce() {
  ScriptApp.getProjectTriggers().forEach(t => { if (t.getHandlerFunction() === 'syncMalaysiaOpenPoSheetOnce') ScriptApp.deleteTrigger(t); });
  let msg;
  try { msg = syncMalaysiaOpenPoSheet().message; } catch (e) { msg = '오류: ' + e.message; }
  msg = Utilities.formatDate(new Date(), 'Asia/Seoul', 'MM/dd HH:mm') + ' ' + msg;
  PropertiesService.getScriptProperties().setProperty('MY_SYNC_LAST', msg);
  Logger.log(msg);
}
function setupDailyMalaysiaSyncTrigger() {
  ScriptApp.getProjectTriggers().forEach(t => {
    if (t.getHandlerFunction() === 'syncMalaysiaOpenPoSheet') ScriptApp.deleteTrigger(t);
  });
  // [2026-11-17] 트래킹·메일 반영(07시·18시) 30분 뒤 — 07:30 · 18:30
  [7, 18].forEach(h => ScriptApp.newTrigger('syncMalaysiaOpenPoSheet').timeBased().everyDays(1).atHour(h).nearMinute(30).create());
}

function doGet() {
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('글로벌SCM 수출현황')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

function normPort(raw) {
  let s = String(raw || '').replace(/[\r\n]+/g, ' ');
  s = s.replace(/\([^)]*\)/g, '');
  s = s.replace(/SNKO\s*\d+/gi, '').replace(/PU\s*\d+/gi, '');
  ['물량 조정', 'SO 조정', '추가', '세컨작업', '15시 작업 필요',
   '작업건 회수', '쉬핑마크 부착'].forEach(w => { s = s.split(w).join(''); });
  s = s.replace(/토론토/g, '캐나다');
  s = s.replace(/\s+/g, ' ').trim();
  const k = portPlain_(s), a = Object.keys(ALIAS).find(x => portPlain_(x) === k);   // 별칭도 띄어쓰기 무시
  return a ? ALIAS[a] : s;
}

function parseSheetDate(name) {
  if (name instanceof Date) return new Date(name.getFullYear(), name.getMonth(), name.getDate());
  const m = String(name == null ? '' : name).match(/^(\d+)월(\d+)일$/);
  if (!m) return null;
  const month = parseInt(m[1], 10), day = parseInt(m[2], 10);
  const year = new Date().getFullYear();
  return new Date(year, month - 1, day);
}

function mondayOf(d) {
  const date = new Date(d.getTime());
  const dow = date.getDay();
  const diff = dow === 0 ? -6 : 1 - dow;
  date.setDate(date.getDate() + diff);
  date.setHours(0, 0, 0, 0);
  return date;
}

function weekLabelOf(d) {
  const mon = mondayOf(d);
  const sun = new Date(mon.getTime());
  sun.setDate(mon.getDate() + 6);
  return Utilities.formatDate(mon, 'Asia/Seoul', 'MM/dd') + '~' + Utilities.formatDate(sun, 'Asia/Seoul', 'MM/dd');
}

function dateKeyOf(name) {
  if (name instanceof Date) {
    return name.getFullYear() * 10000 + (name.getMonth() + 1) * 100 + name.getDate();
  }
  const m = String(name == null ? '' : name).match(/^(\d+)월(\d+)일$/);
  if (!m) return 0;
  const month = parseInt(m[1], 10), day = parseInt(m[2], 10);
  const year = new Date().getFullYear();
  return year * 10000 + month * 100 + day;
}

function mergeContinuationRows_(sheet, numRows, numCols, colIndex1Based) {
  const covered = {};
  if (numRows < 1 || numCols < 1) return covered;
  const merges = sheet.getRange(1, 1, numRows, numCols).getMergedRanges();
  merges.forEach(m => {
    const c0 = m.getColumn(), c1 = m.getLastColumn();
    if (c0 > colIndex1Based || c1 < colIndex1Based) return;
    const r0 = m.getRow(), rowCount = m.getNumRows();
    if (rowCount < 2) return;
    for (let k = 1; k < rowCount; k++) covered[(r0 - 1) + k] = true;
  });
  return { covered: covered, mergeCount: merges.filter(m => {
    const c0 = m.getColumn(), c1 = m.getLastColumn();
    return c0 <= colIndex1Based && c1 >= colIndex1Based && m.getNumRows() > 1;
  }).length };
}

function findLedgerAnomalies_(srcSheet, data, dateName) {
  const numCols = data.length && data[0] ? data[0].length : 0;
  const info = mergeContinuationRows_(srcSheet, data.length, numCols, 2);
  if (info.mergeCount === 0) return null;
  const anomalies = [];
  // [2026-11-13] 컨테이너 블록("플랜트" 머리글 ~ 빈 줄) 안의 제품 줄만 본다.
  //   탭 아래쪽 작업 시간표(국가/바이어 · 시간 · 작업자)처럼 블록 밖 줄이 "확인 필요"로 잘못 뜨던 것 방지
  let inBlock = false;
  for (let i = 0; i < data.length; i++) {
    const row = data[i];
    if (String(row[0]).trim() === '플랜트') { inBlock = true; continue; }
    if (row.slice(0, 7).every(x => x === '' || x === null || x === undefined)) { inBlock = false; continue; }
    if (!inBlock) continue;
    const blockBlank = row.slice(0, 5).every(x => x === '' || x === null || x === undefined);
    if (blockBlank) continue;
    if (String(row[6] == null ? '' : row[6]).trim() === '') continue;   // 제품코드 없는 줄은 제품 줄이 아님
    const b = String(row[1] || '').trim();
    if (b) continue;
    if (info.covered[i]) continue;
    anomalies.push({
      date: dateName, row: i + 1,
      plant: String(row[0] || '').trim(),
      po: row[4] || '', code: row[6] || '', desc: row[7] || '', so: row[12] || ''
    });
  }
  return anomalies;
}

function normalizeDateSheetName_(v) {
  if (v instanceof Date) return Utilities.formatDate(v, 'Asia/Seoul', 'M월d일');
  return String(v == null ? '' : v).trim();
}

function syncLedgerAnomalies_(ss, dateName, anomalies) {
  if (anomalies === null) return;
  let sh = ss.getSheetByName(LEDGER_ANOMALY_SHEET);
  if (!sh) {
    sh = ss.insertSheet(LEDGER_ANOMALY_SHEET);
    sh.getRange(1, 1, 1, 7).setValues([['일자', '행', '플랜트', 'PO번호', '자재코드', '자재내역', 'SO번호']]);
  }
  sh.getRange(1, 1, Math.max(sh.getMaxRows(), 1000), 1).setNumberFormat('@');
  const lastRow = sh.getLastRow();
  let keep = [];
  if (lastRow > 1) {
    const existing = sh.getRange(2, 1, lastRow - 1, 7).getValues();
    keep = existing.filter(r => normalizeDateSheetName_(r[0]) !== dateName && r.some(x => x !== '' && x !== null));
    keep = keep.map(r => { const r2 = r.slice(); r2[0] = normalizeDateSheetName_(r[0]); return r2; });
    sh.getRange(2, 1, lastRow - 1, 7).clearContent();
  }
  const values = keep.concat(anomalies.map(a => [a.date, a.row, a.plant, a.po, a.code, a.desc, a.so]));
  if (values.length) sh.getRange(2, 1, values.length, 7).setValues(values);
}

/** [2026-09-28 변경] "이미 출하가 끝난 과거 날짜"는 더 이상 확인할 필요가 없다는 요청에 따라,
 *  오늘(Asia/Seoul 기준) 이후(오늘 포함)의 일자만 남기고 과거 일자는 걸러낸다. 이 시트의
 *  일자는 dateKeyOf()가 "현재 연도" 기준으로 해석하므로(예: "9월21일" → 올해 9월21일),
 *  오늘 날짜도 같은 함수로 키를 구해 그대로 비교하면 연도 경계 문제 없이 일관되게 맞는다. */
function getLedgerAnomalies(bColCache) {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const sh = ss.getSheetByName(LEDGER_ANOMALY_SHEET);
  if (!sh || sh.getLastRow() < 2) return [];
  const v = sh.getRange(2, 1, sh.getLastRow() - 1, 7).getValues();
  const todayKey = dateKeyOf(new Date());
  // [2026-11-06] 시트에서 B열(규격)을 직접 채웠으면 그 건은 확인 필요 목록에서 뺀다
  const bCache = bColCache || {};   // getLedger()가 이미 읽은 B열을 넘겨주면 시트를 다시 읽지 않음
  const bFilled = r => {
    if (!(r.date in bCache)) {
      const ds = ss.getSheetByName(r.date);
      bCache[r.date] = ds && ds.getLastRow() >= 1 ? ds.getRange(1, 2, ds.getLastRow(), 1).getValues().map(x => String(x[0] || '').trim()) : [];
    }
    return !!bCache[r.date][Number(r.row) - 1];
  };
  return v
    .map(r => ({ date: normalizeDateSheetName_(r[0]), row: r[1], plant: r[2], po: r[3], code: r[4], desc: r[5], so: r[6] }))
    .filter(r => r.date !== '' && dateKeyOf(r.date) >= todayKey)
    .filter(r => String(r.code || '').trim() !== '')   // 예전에 잘못 들어간 시간표 줄(제품코드 없음) 제외
    .filter(r => !bFilled(r))
    .sort((a, b) => dateKeyOf(a.date) - dateKeyOf(b.date) || a.row - b.row);
}

/* ── [2026-11-06] 원장 일자 탭의 연도 관리 ──
 *  탭 이름("1월5일")에 연도가 없어 해가 바뀌면 같은 이름이 겹친다. 그래서
 *  · 탭마다 연도를 스크립트 속성(LEDGER_TAB_YEARS)에 기록하고
 *  · 올해가 아닌 지난 해 탭은 "26년 1월5일"처럼 이름을 바꿔 보관(시트에서 지우지 않음 — 누적 유지)
 *  · 웹앱 화면에는 올해 탭만 보인다(보관 탭은 DATE_RE에 안 맞아 자동으로 빠짐).
 *  연도 추정: 기준일(메일 수신일 또는 오늘)+45일 이전인 가장 늦은 해 — 차주 일정이라 조금 앞 날짜까지 들어오므로 */
const LEDGER_TAB_YEARS_PROP = 'LEDGER_TAB_YEARS';
function ledgerTabYears_() {
  try { return JSON.parse(PropertiesService.getScriptProperties().getProperty(LEDGER_TAB_YEARS_PROP) || '{}'); } catch (e) { return {}; }
}
function saveLedgerTabYears_(map) { PropertiesService.getScriptProperties().setProperty(LEDGER_TAB_YEARS_PROP, JSON.stringify(map)); }
function inferLedgerTabYear_(name, ref) {
  const m = String(name).match(/^(\d+)월(\d+)일$/);
  if (!m) return null;
  const limit = new Date((ref || new Date()).getTime() + 45 * 86400000);
  for (let y = limit.getFullYear(); y > limit.getFullYear() - 3; y--) {
    if (new Date(y, +m[1] - 1, +m[2]) <= limit) return y;
  }
  return limit.getFullYear() - 1;
}
/** 기록이 없는 일자 탭은 지금 기준으로 연도를 정해 기록해 둔다(한 번 정하면 해가 바뀌어도 고정) */
function ensureLedgerTabYears_(ss) {
  const map = ledgerTabYears_();
  let changed = false;
  ss.getSheets().forEach(sh => {
    const name = sh.getName();
    if (DATE_RE.test(name) && !map[name]) { map[name] = inferLedgerTabYear_(name, new Date()); changed = true; }
  });
  if (changed) saveLedgerTabYears_(map);
  return map;
}
function ledgerArchiveName_(ss, year, name) {
  const base = String(year).slice(2) + '년 ' + name;
  let nn = base, k = 2;
  while (ss.getSheetByName(nn)) nn = base + '(' + (k++) + ')';
  return nn;
}
/** 올해가 아닌(지난 해) 일자 탭 → "YY년 M월D일"로 이름 바꿔 보관. 매일 06시 메일 가져오기 때 실행 */
function archiveOldLedgerTabs_(ss) {
  const thisY = new Date().getFullYear();
  const map = ensureLedgerTabYears_(ss);
  const renamed = [];
  ss.getSheets().forEach(sh => {
    const name = sh.getName();
    if (!DATE_RE.test(name) || !(map[name] < thisY)) return;
    const nn = ledgerArchiveName_(ss, map[name], name);
    sh.setName(nn);
    delete map[name];
    renamed.push(nn);
  });
  if (renamed.length) saveLedgerTabYears_(map);
  return renamed;
}
/** 탭 정렬용 키(연도 포함) */
function ledgerTabKey_(name, map) {
  const m = String(name).match(/^(\d+)월(\d+)일$/);
  if (!m) return 0;
  return ((map && map[name]) || inferLedgerTabYear_(name, new Date())) * 10000 + (+m[1]) * 100 + (+m[2]);
}

function getLedgerFresh_() {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const rows = [], dates = [], bCol = {}, typeFixed = [];
  const tabYears = ensureLedgerTabYears_(ss), thisYear = new Date().getFullYear();

  ss.getSheets().forEach(sh => {
    const name = sh.getName();
    if (!DATE_RE.test(name)) return;
    if (tabYears[name] && tabYears[name] !== thisYear) return;   // 화면에는 올해 탭만 (지난 해 탭은 시트에 그대로 누적)
    const lastRow = sh.getLastRow();
    if (lastRow < 2) return;
    dates.push(name);

    const dObj = parseSheetDate(name);
    const week = dObj ? weekLabelOf(dObj) : '기타';
    const weekSort = dObj ? mondayOf(dObj).getTime() : 0;
    const dateKey = dateKeyOf(name);

    const v = sheetValsMemo_(sh);
    bCol[name] = v.map(r => String(r[1] || '').trim());   // 확인 필요 목록 정리용 (시트를 다시 읽지 않게)
    const heads = [];
    v.forEach((r, i) => { if (String(r[0]).trim() === '플랜트') heads.push(i); });

    heads.forEach((h, hi) => {
      const start = h + 1;
      let end = (hi + 1 < heads.length) ? heads[hi + 1] - 1 : v.length - 1;
      while (end >= start && v[end].slice(0, 5).every(x => x === '' || x === null)) end--;
      if (end < start) return;

      let c20 = 0, c40 = 0, other = 0, raw = '';
      let s20 = 0, s40 = 0, sEtc = 0;   // 그중 세컨작업(D열 포트 칸에 "세컨작업") 대수
      const volumes = {};
      // 컨테이너별 D열: 그 컨테이너 줄(B열 있는 줄 ~ 다음 컨테이너 전)에 적힌 값, 비었으면(병합) 앞 컨테이너 값을 이어받음
      const cntrs = [];
      let lastD = '';
      for (let r = start; r <= end; r++) {
        const d = String(v[r][3] == null ? '' : v[r][3]).trim();
        if (raw === '' && d !== '') raw = v[r][3];
        const nb = normCntrType_(v[r][1]), b = nb.type;
        if (b && ledgerRowDeleted_(v[r])) continue;   // [2026-11-24] 공장 삭제(취소선) 컨테이너는 대수에서 뺌
        if (b) {
          cntrs.push({ b: b, d: d });
          if (nb.fixed && typeFixed.length < 200) typeFixed.push({ date: name, row: r + 1, raw: String(v[r][1]).trim(), to: b, port: String(raw || d || '').replace(/\s+/g, ' ').slice(0, 30) });
        }
        else if (d && cntrs.length && !cntrs[cntrs.length - 1].d) cntrs[cntrs.length - 1].d = d;
      }
      cntrs.forEach(c => {
        if (c.d) lastD = c.d; else c.d = lastD;
        const second = /세컨/.test(c.d);
        const b = c.b;
        volumes[b] = (volumes[b] || 0) + 1;
        if (b.toUpperCase() === '20FT') { c20++; if (second) s20++; }   // '20ft' 소문자도 20FT
        else if (b.toUpperCase().indexOf('40FT') === 0) { c40++; if (second) s40++; }
        else { other++; if (second) sEtc++; }
      });
      const port = matchPortWhitelist(normPort(raw));
      if (!port) return;

      rows.push({
        date: name, week: week, weekSort: weekSort, dateKey: dateKey,
        port: port, c20: c20, c40: c40, etc: other, volumes: volumes,
        s20: s20, s40: s40, sEtc: sEtc   // c20/c40/etc 안에 포함된 세컨작업 대수
      });
    });
  });

  const weekSortMap = {};
  rows.forEach(r => { weekSortMap[r.week] = r.weekSort; });
  const weeks = Object.keys(weekSortMap).sort((a, b) => weekSortMap[a] - weekSortMap[b]);

  rows.sort((a, b) => a.dateKey - b.dateKey || a.port.localeCompare(b.port));
  dates.sort((a, b) => dateKeyOf(a) - dateKeyOf(b));

  const containerParts = getContainerPartIndex_();
  const trackingRecords = getTrackingRecords_();

  return {
    snapVer: 12,   // [2026-11-12] 저장본 형식 버전 — getLedgerJson 이 이 값이 없는 예전 저장본은 쓰지 않음
    rows: rows,
    dates: dates,
    weeks: weeks,
    generatedAt: Utilities.formatDate(new Date(), 'Asia/Seoul', 'yyyy-MM-dd HH:mm'),
    containerParts: containerParts,
    tracking: trackingRecords,
    anomalies: getLedgerAnomalies(bCol),
    health: (function () { try { return getHealthLast_(); } catch (e) { return null; } })(),   // [2026-11-18] 데이터 점검 결과(머리글 표시)
    typeFixed: typeFixed,   // B열 규격 자동 보정 (예: "4" → 40FT)
    poIndex: getPoIndex_(),
    malaysia: getMalaysiaOpenPoStatus_(containerParts, trackingRecords, true),   // 웹앱 생산현황 = 수출국 전체
    cy: (function () { try { return getCyStorage_(trackingRecords); } catch (e) { return { error: e.message }; } })(),   // 신탄진 CY 보관
    containerDistSheetUrl: (function () {
      const containerSs = getOrCreateContainerTrackSpreadsheet_();
      const distSh = containerSs.getSheetByName(CONTAINER_MAIL_TARGET_SHEET);
      const base = 'https://docs.google.com/spreadsheets/d/' + containerSs.getId() + '/edit';
      return distSh ? (base + '#gid=' + distSh.getSheetId()) : base;
    })()
  };
}

function debugLedgerDateCoverage(onlyDate) {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const dateSheets = ss.getSheets().filter(sh => DATE_RE.test(sh.getName()));
  Logger.log('스프레드시트 안의 일자 시트(DATE_RE 통과) 총 ' + dateSheets.length + '개: ' +
    JSON.stringify(dateSheets.map(sh => sh.getName())));

  if (onlyDate && !dateSheets.some(sh => sh.getName() === onlyDate)) {
    Logger.log('→ "' + onlyDate + '" 이름의 시트 자체가 스프레드시트에 없습니다. 위 목록에 있는' +
      ' 정확한 이름과 비교해보세요(예: 전각 숫자, 띄어쓰기, "9월28일" vs "09월28일" 등 표기 차이).');
    return;
  }

  dateSheets.forEach(sh => {
    const name = sh.getName();
    if (onlyDate && name !== onlyDate) return;

    const lastRow = sh.getLastRow();
    if (lastRow < 2) { Logger.log('──── ' + name + ' → 데이터 행이 사실상 없음(lastRow=' + lastRow + ').'); return; }

    const v = sh.getRange(1, 1, lastRow, 5).getValues();
    const heads = [];
    v.forEach((r, i) => { if (String(r[0]).trim() === '플랜트') heads.push(i); });

    if (!heads.length) {
      const sample = v.slice(0, 15).map((r, i) => (i + 1) + '행=' + JSON.stringify(String(r[0])));
      Logger.log('──── ' + name + ' → "플랜트" 헤더 셀을 하나도 못 찾음(0건으로 처리됨). A열 앞부분 원문: ' +
        sample.join(' / '));
      return;
    }

    let kept = 0, excluded = [];
    heads.forEach((h, hi) => {
      const start = h + 1;
      let end = (hi + 1 < heads.length) ? heads[hi + 1] - 1 : v.length - 1;
      while (end >= start && v[end].slice(0, 5).every(x => x === '' || x === null)) end--;
      if (end < start) return;
      let raw = '';
      for (let r = start; r <= end; r++) {
        if (raw === '' && String(v[r][3]).trim() !== '') raw = v[r][3];
      }
      const normalized = normPort(raw);
      const port = matchPortWhitelist(normalized);
      if (port) kept++;
      else excluded.push(JSON.stringify(String(raw)) + ' → normPort: ' + JSON.stringify(normalized) + ' → 화이트리스트에 없음(제외됨)');
    });
    Logger.log('──── ' + name + ' → "플랜트" 헤더 ' + heads.length + '개(블록 ' + heads.length + '개) · 화면에 반영되는 건 ' +
      kept + '개 · 화이트리스트에 안 걸려 제외된 건 ' + excluded.length + '개' +
      (excluded.length ? (': ' + excluded.join(' | ')) : ''));
  });
}

const CNTR_ID_RE = /^[A-Z]{4}\d{6,7}$/;

/** [2026-11-13] B열(컨테이너 규격) 표기 보정 — 엑셀 변환·입력 실수로 "4", "2", "40", "20'", "40HQ", "4OFT" 처럼 들어와도
 *  20FT / 40FT(HC) 로 센다. 바뀐 값은 { type, fixed:true } 로 알려 화면에 "자동 보정"으로 표시.
 *  용차·AIR·DHL·LCL 등 글자는 그대로(용차/AIR 칸) */
function normCntrType_(raw) {
  const s = String(raw == null ? '' : raw).trim();
  const k = s.toUpperCase().replace(/\s+/g, '').replace(/[‘’'"′″]/g, '').replace(/O(?=FT)/g, '0').replace(/^4O/, '40').replace(/^2O/, '20');
  if (/^(20|2)(FT|GP|DC|DV|피트)?(\.0+)?$/.test(k)) return { type: '20FT', fixed: s.toUpperCase() !== '20FT' };
  if (/^(40|4)(FT)?(HC|HQ)?(\.0+)?$/.test(k) || /^40(FT)?(GP|DC|DV|HC|HQ)$/.test(k)) {
    if (/^40FT/.test(s.toUpperCase().replace(/\s+/g, ''))) return { type: s, fixed: false };   // 40FT, 40FTHC 등 원래 표기는 그대로
    return { type: /HC|HQ/.test(k) ? '40FTHC' : '40FT', fixed: true };
  }
  return { type: s, fixed: false };
}

/* [2026-11-06 속도] 한 번 실행하는 동안 같은 탭을 여러 함수가 읽으면 처음 한 번만 실제로 읽는다
 *  (원장·명재완님 일자 탭, PO 파일을 각각 두 번씩 읽던 것 → 한 번) */
var SHEET_VALS_MEMO_ = {};
function sheetValsMemo_(sh) {
  const k = sh.getParent().getId() + '|' + sh.getSheetId();
  if (!(k in SHEET_VALS_MEMO_)) {
    const lr = sh.getLastRow(), lc = sh.getLastColumn();
    SHEET_VALS_MEMO_[k] = (lr < 1 || lc < 1) ? [] : sh.getRange(1, 1, lr, lc).getValues();
  }
  return SHEET_VALS_MEMO_[k];
}
/* ── 3) 읽는 범위 줄이기: 명재완님 일자 탭은 최근 12개월 것만 (탭 이름에 연도가 없어 원장과 같은 규칙으로 연도 추정) */
function isRecentDateTab_(name, days) {
  const m = String(name).match(/^(\d+)월(\d+)일$/);
  if (!m) return false;
  const y = inferLedgerTabYear_(name, new Date());
  return new Date(y, +m[1] - 1, +m[2]).getTime() >= Date.now() - (days || 365) * 86400000;
}

function getOrCreateContainerTrackSpreadsheet_() {
  const props = PropertiesService.getScriptProperties();
  const savedId = props.getProperty('CONTAINER_SPREADSHEET_ID');
  if (savedId) {
    try {
      return SpreadsheetApp.openById(savedId);
    } catch (e) {
      Logger.log('저장된 CONTAINER_SPREADSHEET_ID(' + savedId + ')를 열 수 없어 새로 만듭니다: ' + e);
    }
  }
  const ss = SpreadsheetApp.create('컨테이너 추적용 - 명재완님 파일 동기화');
  props.setProperty('CONTAINER_SPREADSHEET_ID', ss.getId());
  Logger.log('컨테이너 추적용 스프레드시트를 새로 만들었습니다 → ' + ss.getUrl());
  return ss;
}

function getContainerPartIndex_() {
  const ss = getOrCreateContainerTrackSpreadsheet_();
  const out = [];

  ss.getSheets().forEach(sh => {
    const name = sh.getName();
    if (!DATE_RE.test(name) || !isRecentDateTab_(name, 365)) return;   // 최근 12개월 탭만
    const v = sheetValsMemo_(sh);
    if (v.length < 2) return;
    const n = v.length;

    let i = 0;
    while (i < n) {
      if (String(v[i][0]).trim() === '플랜트') {
        let start = i + 1, end = start;
        while (end < n) {
          const blank = v[end].slice(0, 7).every(x => x === '' || x === null || x === undefined);
          if (blank) break;
          end++;
        }
        end--;

        let curCntr = '', curPort = '';
        for (let rr = start; rr <= end; rr++) {
          const row = v[rr];
          const port = String(row[3] || '').trim();
          const code = row[6];
          if (port) curPort = port;
          for (let c = 0; c < row.length; c++) {
            const cell = row[c];
            if (typeof cell === 'string' && CNTR_ID_RE.test(cell.trim())) { curCntr = cell.trim(); break; }
          }
          if (code !== '' && code !== null && code !== undefined && !ledgerRowDeleted_(row)) {   // [2026-11-24] 공장 삭제(취소선) 줄 제외
            const so = row[12];
            const qtyRaw = row[9];
            const qty = (qtyRaw === '' || qtyRaw === null || qtyRaw === undefined || isNaN(Number(qtyRaw)))
              ? 0 : Number(qtyRaw);
            out.push({
              code: String(code).trim(),
              desc: row[7] || '',
              so: (so !== '' && so !== null && so !== undefined) ? String(so).trim() : '',
              qty: qty,
              cntr: curCntr,
              port: matchPortWhitelist(normPort(curPort)) || curPort,
              date: name
            });
          }
        }
        i = end + 1;
      } else {
        i++;
      }
    }
  });

  return out;
}

const TRACKING_SPREADSHEET_ID = '1NxGS7EOkbu7NX9-vXzbzIRqgV4rwYA1112_Mxa7GvAs';

const TRACKING_SOURCES = [
  {
    id: 'lxpantos', label: 'LX판토스',
    fromQuery: 'minae.kim@lxpantos.com OR lxpantos.com', subjectHas: '코웨이 Tracking Report',   // [2026-12-16] 담당자 변경 → 회사 도메인 전체 (제목 조건으로 거름)
    targets: [{ match: null, sheet: 'LX판토스_Tracking Report' }]
  },
  {
    id: 'hansol_import', label: '한솔',
    fromQuery: 'judy@hansol.com OR hansol.com', subjectHas: '상품구매팀 수입 Tracking',
    // 제목·발신자가 바뀌어도 최근 30일 안의 한솔 트래킹 메일을 찾는 보완 검색
    fallbackQuery: 'from:(hansol.com) subject:(상품구매팀) (Tracking OR 트래킹 OR 트랙킹) 수입 has:attachment newer_than:30d',
    targets: [{ match: null, sheet: '한솔_상품구매팀', team: '상품구매팀' }]
  },
  {
    id: 'hansol_export', label: '한솔',
    fromQuery: '0226000061g@coway.com OR jiyeon.kang@hansol.com OR hansol.com', subjectHas: 'Export Tracking',
    fallbackQuery: 'from:(hansol.com OR 0226000061g@coway.com) subject:(Export) (Tracking OR 트래킹) -수입 -물류비 has:attachment newer_than:30d',
    targets: [
      { match: '글로벌SCM팀', matchRe: /글로벌|GSCM|SCM/i, sheet: '한솔_Tracking_수출(글로벌SCM팀)', team: '글로벌SCM팀' },
      // [2026-11-09] 시트 이름이 바뀌어도 잡히게 키워드를 넓힘 (해외사업개발·글로벌개발·Overseas / 구매조달·Procurement)
      { match: '해외개발팀', matchRe: /해외\s*(사업)?\s*개발|해외|개발|OVERSEAS|R\s*&\s*D/i, sheet: '한솔_Tracking_수출(해외개발팀)', team: '해외개발팀' },
      { match: '조달구매팀', matchRe: /조달|구매|PROCURE|PURCHAS/i, sheet: '한솔_Tracking_수출(조달구매팀)', team: '조달구매팀' }
    ]
  },
  {
    id: 'kci', label: 'KCI',
    fromQuery: 'jiaying.lee@kc-intl.com', subjectHas: '트랙킹',
    targets: [{ match: null, sheet: 'KCI_말련', team: '말련' }]
  },
  {
    id: 'glovis', label: '현대글로비스',
    // [2026-11-16] 박아영 매니저(young0@) 휴가 중엔 김해솔 매니저(haesolkim@)가 보냄 — 두 사람 메일 중 최신
    fromQuery: 'young0@glovis.net OR haesolkim@glovis.net', subjectHas: 'Tracking report',
    targets: [{ match: null, sheet: '현대글로비스_수출(글로벌SCM팀)', team: '글로벌SCM팀' }]
  }
];

const TRACKING_FIELD_MAP = {
  'Lading Month': 'ladingMonth',
  'Booking No.': 'booking', 'H/BL No.': 'hbl', 'M/BL No.': 'mbl', 'INVOICE No.': 'invoice',
  'Vessel/Voy': 'vessel', 'POL': 'pol', 'POD': 'pod', 'CNTR NO.': 'cntr', 'LINER': 'liner',
  'Status': 'status',
  'Status\n(현재위치)': 'status',
  ' ATD': 'atd', 'ATA': 'ata',
  'Original\nETA': 'origEta', 'Revised\nETA': 'revEta', 'PIC': 'pic',
  'Original\nETD': 'origEtd', 'Revised\nETD': 'revEtd',   // [2026-11-12] 사람 파일 기준 ETD = Revised ETD
  'Remark': 'remark', 'Remarks': 'remark', 'REMARK': 'remark', 'REMARKS': 'remark', '비고': 'remark'
};

const STATUS_ALIAS = {
  '선적대기': 'Awaiting',
  '선적완료': 'Shipped',
  'PORT도착': 'Arrived',
  '배송완료': 'Delivered'
};

function isDeliveredStatusRaw_(raw) {
  const v = String(raw || '').trim();
  if (!v) return false;
  if (STATUS_ALIAS[v] === 'Delivered') return true;
  return v.toLowerCase() === 'delivered';
}

function normalizeHeaderLabel_(s) {
  const v = String(s || '').replace(/[\r\n]+/g, ' ').replace(/\s+/g, ' ').trim().toUpperCase();
  // 컨테이너 번호 열은 표기가 포워더마다 달라서 하나로 통일한다
  if (/^(CNTR|CONTAINER|CTNR)\s*\.?\s*(NO|NUMBER|#)\.?$/.test(v) || /^컨테이너\s*(번호|NO\.?)$/.test(v)) return 'CNTR NO.';
  return v;
}

/** 첨부 엑셀의 시트 이름 → 저장할 탭. 정확히 같은 팀명이 없어도 키워드(글로벌/SCM, 해외개발, 조달)로 찾는다.
 *  시트가 하나뿐이면(팀별로 안 나뉜 파일) 첫 번째 대상 탭으로 보낸다. */
function findTrackingTarget_(src, subName) {
  const exact = src.targets.find(t => t.match === null || subName.indexOf(t.match) !== -1);
  if (exact) return exact;
  const loose = src.targets.find(t => t.matchRe && t.matchRe.test(subName));
  if (loose) return loose;
  return null;
}

/** 비고에 "shipper(측) 요청 / shipper request / 쉬퍼·화주 요청" 문구가 있으면 true — 띄어쓰기·대소문자 무관 */
function isShipperRequestRemark_(s) {
  const t = String(s || '').replace(/\s+/g, '').toUpperCase();
  return /(SHIPPER|쉬퍼|쉽퍼|화주)(측|SIDE|'S)?(의)?(요청|REQUEST|REQ)/.test(t) || /REQUEST(ED)?(FROM|BY)SHIPPER/.test(t);
}

function parseTrackingSheet_(sh, forwarderLabel, team) {
  const lastRow = sh.getLastRow(), lastCol = sh.getLastColumn();
  if (lastRow < 2 || lastCol < 2) return [];
  const v = sh.getRange(1, 1, lastRow, lastCol).getValues();

  let headerRowIdx = -1;
  for (let i = 0; i < v.length && headerRowIdx === -1; i++) {
    for (let c = 0; c < v[i].length; c++) {
      if (normalizeHeaderLabel_(v[i][c]) === 'CNTR NO.') { headerRowIdx = i; break; }
    }
  }
  if (headerRowIdx === -1) return [];

  const headerRow = v[headerRowIdx];
  const colMap = {};
  for (let c = 0; c < headerRow.length; c++) {
    const label = normalizeHeaderLabel_(headerRow[c]);
    Object.keys(TRACKING_FIELD_MAP).forEach(k => {
      if (label === normalizeHeaderLabel_(k)) colMap[TRACKING_FIELD_MAP[k]] = c;
    });
  }
  if (colMap.cntr === undefined) return [];

  // [2026-11-06] 비고 열: 이름이 조금 달라도("Remarks (지연사유)" 등) 모두 모으고, LX판토스는 AM열도 함께 본다.
  //   "shipper(측) 요청" 같은 문구가 있으면 화주 요청으로 늦어진 것이라 ETA 지연 목록에서 뺀다(shipperReq).
  const remarkCols = [];
  for (let c = 0; c < headerRow.length; c++) {
    if (/REMARK|비고/i.test(normalizeHeaderLabel_(headerRow[c]))) remarkCols.push(c);
  }
  const AM_COL = 38;   // A=0 … AM=38
  if (/LX/i.test(String(forwarderLabel || '')) && remarkCols.indexOf(AM_COL) === -1 && headerRow.length > AM_COL) remarkCols.push(AM_COL);

  const fmtDate = d => (d instanceof Date) ? Utilities.formatDate(d, 'Asia/Seoul', 'yyyy-MM-dd') : d;
  const recs = [];
  let cur = null, curHasCntr = false;
  // [2026-12-03] 컨테이너 번호 없이 들어온 선적 건(한솔 해외개발팀 시트 양식)도 1건으로 — 부킹·B/L·인보이스 중 하나는 있어야 함
  const flushNoCntr = () => { if (cur && !curHasCntr && (cur.booking || cur.hbl || cur.mbl || cur.invoice)) recs.push(Object.assign({}, cur, { cntr: '' })); };
  for (let i = headerRowIdx + 1; i < v.length; i++) {
    const row = v[i];
    const cntrVal = row[colMap.cntr];
    const ladingVal = colMap.ladingMonth !== undefined ? row[colMap.ladingMonth] : cntrVal;
    if (ladingVal !== '' && ladingVal !== null && ladingVal !== undefined) {
      flushNoCntr();
      curHasCntr = false;
      cur = { forwarder: forwarderLabel, team: team || null };
      Object.keys(colMap).forEach(k => {
        if (k === 'ladingMonth') return;
        const val = fmtDate(row[colMap[k]]);
        cur[k] = (k === 'status' && STATUS_ALIAS[String(val).trim()]) ? STATUS_ALIAS[String(val).trim()] : val;
      });
      const rmk = remarkCols.map(c => String(row[c] == null ? '' : row[c]).trim()).filter(Boolean)
        .filter((s, idx, a) => a.indexOf(s) === idx).join(' / ');
      if (rmk) cur.remark = rmk;
      cur.shipperReq = isShipperRequestRemark_(rmk);
    }
    if (cntrVal && cur) {
      const rec = Object.assign({}, cur);
      rec.cntr = String(cntrVal).trim();
      recs.push(rec);
      curHasCntr = true;
    }
  }
  flushNoCntr();
  return recs;
}

function debugTrackingEtaCoverage() {
  const ss = SpreadsheetApp.openById(TRACKING_SPREADSHEET_ID);
  const seenSheets = {};
  TRACKING_SOURCES.forEach(src => {
    src.targets.forEach(t => {
      if (seenSheets[t.sheet]) return;
      seenSheets[t.sheet] = true;
      const teamNote = t.team ? ' (팀: ' + t.team + ')' : '';
      Logger.log('──────── ' + src.label + teamNote + ' → 탭 [' + t.sheet + '] ────────');
      const sh = ss.getSheetByName(t.sheet);
      if (!sh) { Logger.log('  → 이 이름의 탭이 스프레드시트에 없음.'); return; }

      const header = findHeaderRow_(sh);
      if (!header) { Logger.log('  → "CNTR NO." 헤더를 못 찾음 → 이 탭은 아예 파싱이 안 되고 있음(0건).'); return; }

      const rawLabels = header.labels.map(l => normalizeHeaderLabel_(l));
      const hasOrig = rawLabels.indexOf(normalizeHeaderLabel_('Original\nETA')) !== -1;
      const hasRev = rawLabels.indexOf(normalizeHeaderLabel_('Revised\nETA')) !== -1;
      Logger.log('  헤더 행 실제 라벨(정규화 후): ' + JSON.stringify(rawLabels));
      Logger.log('  Original ETA 열 인식: ' + (hasOrig ? 'O' : 'X') + ' / Revised ETA 열 인식: ' + (hasRev ? 'O' : 'X'));

      const recs = parseTrackingSheet_(sh, src.label, t.team);
      const bothDates = recs.filter(r => r.origEta && r.revEta);
      const delayed5 = bothDates.filter(r => {
        const o = new Date(r.origEta), rv = new Date(r.revEta);
        if (isNaN(o) || isNaN(rv)) return false;
        return Math.round((rv - o) / 86400000) >= 5;
      });
      Logger.log('  전체 레코드 ' + recs.length + '건 중 ETA 두 날짜 모두 있는 건 ' + bothDates.length +
        '건, 그중 5일 이상 지연 ' + delayed5.length + '건.');
      if (recs.length && !bothDates.length) {
        Logger.log('  ↳ 레코드는 있는데 ETA 날짜가 전부 비어있음 → 헤더 텍스트가 "Original ETA"/"Revised ETA"와' +
          ' 다르게 적혀 있을 가능성이 큼(위 "실제 라벨" 목록에서 비슷한 이름을 찾아보세요).');
      }

      if (delayed5.length) {
        const statusCounts = {};
        delayed5.forEach(r => { const s = String(r.status); statusCounts[s] = (statusCounts[s] || 0) + 1; });
        const knownStages = { Awaiting: 1, Shipped: 1, Arrived: 1, Delivered: 1 };
        const passesDefaultFilter = delayed5.filter(r => r.status === 'Awaiting' || r.status === 'Shipped').length;
        Logger.log('  5일 이상 지연 ' + delayed5.length + '건의 Status 값 분포(원문 그대로): ' +
          JSON.stringify(statusCounts));
        Logger.log('  → 그중 화면 기본 상태 필터("Awaiting"/"Shipped", 대소문자까지 정확히 일치)를' +
          ' 통과해 실제로 목록에 보이는 건: ' + passesDefaultFilter + '건.');
        Object.keys(statusCounts).forEach(s => {
          if (!knownStages.hasOwnProperty(s)) {
            Logger.log('    ↳ ' + JSON.stringify(s) + '는 화면이 아는 4개 상태(Awaiting/Shipped/Arrived/Delivered) 중' +
              ' 어느 것과도 정확히 일치하지 않음 → 이 상태값을 가진 레코드는 상태 필터를 아무리 조정해도' +
              ' 목록/배지에 정상적으로 표시되지 않습니다(대소문자·공백 차이일 가능성이 높음).');
          }
        });
      }
    });
  });
}

function findHeaderRow_(sh) {
  const lastRow = sh.getLastRow(), lastCol = sh.getLastColumn();
  if (lastRow < 1 || lastCol < 1) return null;
  const v = sh.getRange(1, 1, lastRow, lastCol).getValues();
  let rowIdx = -1;
  for (let i = 0; i < v.length && rowIdx === -1; i++) {
    for (let c = 0; c < v[i].length; c++) {
      if (normalizeHeaderLabel_(v[i][c]) === 'CNTR NO.') { rowIdx = i; break; }
    }
  }
  // [2026-12-03] 한솔 [수출(해외개발팀)] 시트처럼 컨테이너 번호 열이 없는 양식 — "Lading Month" 머리글 줄로 찾는다
  //   (2026-09 무렵 한솔이 이 시트의 CNTR NO. 열을 빼고 ROUTE 열을 넣어, 9월 이후 줄이 통째로 안 들어오던 문제)
  for (let i = 0; i < Math.min(v.length, 40) && rowIdx === -1; i++) {
    if (v[i].some(x => normalizeHeaderLabel_(x) === 'LADING MONTH')) rowIdx = i;
  }
  if (rowIdx === -1) return null;
  const labels = v[rowIdx].map(x => String(x || '').trim());
  return {
    rowIdx: rowIdx, numCols: lastCol, labels: labels,
    colOf: label => labels.findIndex(l => normalizeHeaderLabel_(l) === normalizeHeaderLabel_(label))
  };
}

const TRACKING_REF_LABELS_ = ['H/BL No.', 'Booking No.', 'M/BL No.'];
function trackingKey_(cntr, ref) { return String(cntr || '').trim().toUpperCase() + '|' + String(ref || '').trim().toUpperCase(); }

function upsertRawTrackingRows_(destSh, sourceSh) {
  const destHeader = findHeaderRow_(destSh);
  const srcHeader = findHeaderRow_(sourceSh);
  if (!destHeader || !srcHeader) return { added: 0, updated: 0, locked: 0 };

  const destCntrCol = destHeader.colOf('CNTR NO.');
  const srcCntrCol = srcHeader.colOf('CNTR NO.');
  if (destCntrCol === -1) return { added: 0, updated: 0, locked: 0 };
  const srcLadingCol = srcHeader.colOf('Lading Month');
  // [2026-12-03] 원본에 컨테이너 번호 열이 없으면(한솔 해외개발팀 시트) 선적 건(Lading Month 가 적힌 줄) 1줄 = 1건,
  //   같은 건 판단은 H/BL → Booking → M/BL → INVOICE 중 처음 값이 있는 것으로
  if (srcCntrCol === -1) return upsertNoCntrTrackingRows_(destSh, destHeader, sourceSh, srcHeader, destCntrCol, srcLadingCol);
  const destStatusCol = destHeader.colOf('Status') !== -1 ? destHeader.colOf('Status') : destHeader.colOf('Status\n(현재위치)');
  // [2026-10] 컨테이너 번호는 항차마다 재사용된다 → "컨테이너 + H/BL(없으면 Booking·M/BL)"로 같은 건인지 판단.
  // 전에는 컨테이너 번호만 봐서, 예전에 쓴 컨테이너가 다시 나오면 새 항차가 '배송완료 보호'로 막히거나 옛 줄을 덮어썼다.
  const refLabel = TRACKING_REF_LABELS_.find(l => destHeader.colOf(l) !== -1 && srcHeader.colOf(l) !== -1);
  const destRefCol = refLabel ? destHeader.colOf(refLabel) : -1, srcRefCol = refLabel ? srcHeader.colOf(refLabel) : -1;

  const colPairs = [];
  destHeader.labels.forEach((label, dc) => {
    if (!label) return;
    const sc = srcHeader.colOf(label);
    if (sc !== -1) colPairs.push([dc, sc]);
  });

  const destLastRow = destSh.getLastRow();
  const bodyStartRow = destHeader.rowIdx + 2;
  const bodyLen = Math.max(0, destLastRow - bodyStartRow + 1);
  const destBody = bodyLen > 0 ? destSh.getRange(bodyStartRow, 1, bodyLen, destHeader.numCols).getValues() : [];

  const rowByCntr = {}, rowByCntrNoRef = {};
  destBody.forEach((row, i) => {
    const c = String(row[destCntrCol] || '').trim();
    if (!c) return;
    const ref = destRefCol !== -1 ? String(row[destRefCol] || '').trim() : '';
    rowByCntr[trackingKey_(c, ref)] = { type: 'existing', idx: i };
    if (!ref) rowByCntrNoRef[c] = { type: 'existing', idx: i };   // H/BL이 나중에 채워지는 경우 대비
  });

  const srcLastRow = sourceSh.getLastRow(), srcLastCol = sourceSh.getLastColumn();
  const v = sourceSh.getRange(1, 1, srcLastRow, srcLastCol).getValues();
  let cur = null;
  let added = 0, updated = 0, locked = 0, touchedExisting = false;
  const newRows = [];

  for (let i = srcHeader.rowIdx + 1; i < v.length; i++) {
    const row = v[i];
    const ladingVal = srcLadingCol !== -1 ? row[srcLadingCol] : row[srcCntrCol];
    if (ladingVal !== '' && ladingVal !== null && ladingVal !== undefined) {
      cur = row.slice();
    }
    const cntrVal = row[srcCntrCol];
    if (!cntrVal || !cur) continue;
    const blockRow = cur.slice();
    blockRow[srcCntrCol] = cntrVal;
    const cntrKey = trackingKey_(cntrVal, srcRefCol !== -1 ? blockRow[srcRefCol] : '');

    let hit = rowByCntr[cntrKey];
    if (!hit && rowByCntrNoRef[String(cntrVal).trim()]) hit = rowByCntrNoRef[String(cntrVal).trim()];   // 예전 줄은 H/BL 빈칸
    if (hit && hit.type === 'existing') {
      if (destStatusCol !== -1 && isDeliveredStatusRaw_(destBody[hit.idx][destStatusCol])) {
        locked++;
        continue;
      }
      colPairs.forEach(pair => { destBody[hit.idx][pair[0]] = blockRow[pair[1]]; });
      touchedExisting = true;
      updated++;
    } else if (hit && hit.type === 'new') {
      colPairs.forEach(pair => { newRows[hit.idx][pair[0]] = blockRow[pair[1]]; });
    } else {
      const destRow = new Array(destHeader.numCols).fill('');
      colPairs.forEach(pair => { destRow[pair[0]] = blockRow[pair[1]]; });
      newRows.push(destRow);
      rowByCntr[cntrKey] = { type: 'new', idx: newRows.length - 1 };
      added++;
    }
  }

  if (touchedExisting && destBody.length) {
    destSh.getRange(bodyStartRow, 1, destBody.length, destHeader.numCols).setValues(destBody);
  }
  if (newRows.length) {
    destSh.getRange(destSh.getLastRow() + 1, 1, newRows.length, destHeader.numCols).setValues(newRows);
  }
  return { added: added, updated: updated, locked: locked };
}

/** [2026-12-03] 컨테이너 번호 열이 없는 원본 → 대상 탭 (대상 탭의 CNTR NO. 칸은 비워 둠).
 *  배송완료(Delivered)로 적힌 대상 줄은 예전처럼 덮어쓰지 않는다 */
const NO_CNTR_REF_LABELS_ = ['H/BL No.', 'Booking No.', 'M/BL No.', 'INVOICE No.'];
/** 그 줄의 H/BL·Booking·M/BL·INVOICE 값 전부 (하나라도 같으면 같은 선적 건 — B/L 이 나중에 채워져도 이어짐) */
function noCntrRefs_(row, colOf) {
  const out = [];
  NO_CNTR_REF_LABELS_.forEach(l => {
    const c = colOf(l);
    const v = c === -1 ? '' : String(row[c] == null ? '' : row[c]).trim().toUpperCase();
    if (v && v !== 'N/A' && v !== '-') out.push(l + '|' + v);
  });
  return out;
}
function upsertNoCntrTrackingRows_(destSh, destHeader, sourceSh, srcHeader, destCntrCol, srcLadingCol) {
  if (srcLadingCol === -1) return { added: 0, updated: 0, locked: 0 };
  const destStatusCol = destHeader.colOf('Status') !== -1 ? destHeader.colOf('Status') : destHeader.colOf('Status\n(현재위치)');
  const colPairs = [];
  destHeader.labels.forEach((label, dc) => { if (!label) return; const sc = srcHeader.colOf(label); if (sc !== -1) colPairs.push([dc, sc]); });
  const destLastRow = destSh.getLastRow(), bodyStartRow = destHeader.rowIdx + 2;
  const bodyLen = Math.max(0, destLastRow - bodyStartRow + 1);
  const destBody = bodyLen > 0 ? destSh.getRange(bodyStartRow, 1, bodyLen, destHeader.numCols).getValues() : [];
  const destLadingCol = destHeader.colOf('Lading Month');
  // 대상 탭의 기존 줄(예전에 컨테이너별로 들어간 줄 포함)을 같은 B/L·부킹번호로 묶어 둔다 → 다시 추가하지 않고 그 줄들을 갱신
  const byRef = {};
  destBody.forEach((row, i) => {
    if (destLadingCol !== -1 && !String(row[destLadingCol] || '').trim()) return;
    noCntrRefs_(row, destHeader.colOf).forEach(k => { if ((byRef[k] = byRef[k] || []).indexOf(i) === -1) byRef[k].push(i); });
  });
  const v = sourceSh.getRange(1, 1, sourceSh.getLastRow(), sourceSh.getLastColumn()).getValues();
  let added = 0, updated = 0, locked = 0, touched = false;
  const newRows = [], newByRef = {};
  for (let i = srcHeader.rowIdx + 1; i < v.length; i++) {
    const row = v[i];
    const lad = row[srcLadingCol];
    if (lad === '' || lad === null || lad === undefined) continue;
    const keys = noCntrRefs_(row, srcHeader.colOf);
    if (!keys.length) continue;   // 부킹·B/L·인보이스가 하나도 없는 줄(아직 부킹 전)은 건너뜀
    const hk = keys.find(x => byRef[x] && byRef[x].length);
    const hits = hk ? byRef[hk] : null;
    const nk = keys.find(x => newByRef[x] !== undefined);
    if (hits && hits.length) {
      let any = false;
      hits.forEach(h => {
        if (destStatusCol !== -1 && isDeliveredStatusRaw_(destBody[h][destStatusCol])) return;
        colPairs.forEach(p => { if (p[0] !== destCntrCol) destBody[h][p[0]] = row[p[1]]; });
        any = true;
      });
      if (any) { touched = true; updated++; } else locked++;
    } else if (nk) {
      colPairs.forEach(p => { newRows[newByRef[nk]][p[0]] = row[p[1]]; });
    } else {
      const r = new Array(destHeader.numCols).fill('');
      colPairs.forEach(p => { r[p[0]] = row[p[1]]; });
      newRows.push(r); keys.forEach(x => { newByRef[x] = newRows.length - 1; }); added++;
    }
  }
  if (touched && destBody.length) destSh.getRange(bodyStartRow, 1, destBody.length, destHeader.numCols).setValues(destBody);
  if (newRows.length) destSh.getRange(destSh.getLastRow() + 1, 1, newRows.length, destHeader.numCols).setValues(newRows);
  return { added: added, updated: updated, locked: locked };
}

/** 첨부를 구글 시트로 변환하기 전에 파일 형식을 확장자 기준으로 바로잡는다.
 *  한솔처럼 엑셀을 "application/octet-stream"(정체불명 파일)로 보내면 드라이브가 엑셀로 인식하지 못해
 *  변환이 실패하기 때문(2026-10 확인: 한솔 수출·수입 트래킹 첨부가 이 형식). */
function excelBlob_(att) {
  const blob = att.copyBlob();
  const name = String(att.getName() || '').toLowerCase();
  const type = name.endsWith('.xlsx') ? 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
    : name.endsWith('.xlsm') ? 'application/vnd.ms-excel.sheet.macroEnabled.12'
    : name.endsWith('.xls') ? 'application/vnd.ms-excel' : null;
  if (type) blob.setContentType(type);
  return blob;
}

function xlsxAttachmentsOf_(message) {
  return message.getAttachments({ includeInlineImages: false }).filter(a =>
    /\.xls[xm]?$/i.test(a.getName()) || a.getContentType().indexOf('spreadsheet') !== -1 || a.getContentType().indexOf('ms-excel') !== -1
  );
}

function findLatestMessageWithAttachment_(threads) {
  let allMessages = [];
  threads.forEach(t => { allMessages = allMessages.concat(t.getMessages()); });
  allMessages.sort((a, b) => b.getDate() - a.getDate());
  for (let i = 0; i < allMessages.length; i++) {
    const atts = xlsxAttachmentsOf_(allMessages[i]);
    if (atts.length) return { message: allMessages[i], attachments: atts };
  }
  return null;
}

function importOneTrackingSource_(ss, src) {
  const query = 'from:(' + src.fromQuery + ') subject:(' + src.subjectHas + ') has:attachment (filename:xlsx OR filename:xls OR filename:xlsm)';
  let found = findLatestMessageWithAttachment_(GmailApp.search(query, 0, 20));
  let usedFallback = false;
  // 기본 조건으로 찾은 메일이 3일보다 오래됐거나 없으면, 보완 검색으로 더 최신 메일이 있는지 본다
  if (src.fallbackQuery && (!found || (Date.now() - found.message.getDate().getTime()) > 3 * 86400000)) {
    const alt = findLatestMessageWithAttachment_(GmailApp.search(src.fallbackQuery, 0, 20));
    if (alt && (!found || alt.message.getDate() > found.message.getDate())) { found = alt; usedFallback = true; }
  }
  if (!found) return { source: src.id, label: src.label, found: false,
    message: '엑셀 첨부가 있는 메일을 못 찾음 — 최근 메일이 대용량 첨부(링크)로 왔거나 제목/발신자가 바뀌었을 수 있음. debugHansolRecentMails() 실행해 확인' };
  const ageDays = Math.floor((Date.now() - found.message.getDate().getTime()) / 86400000);
  const latest = found.message;
  const attachments = found.attachments;

  const perTarget = {};
  const skippedTabs = [];

  attachments.forEach(att => {
    const blob = excelBlob_(att);
    const fileMetadata = { name: 'tmp_track_' + Date.now(), mimeType: MimeType.GOOGLE_SHEETS };
    const tempFile = Drive.Files.create(fileMetadata, blob);
    try {
      const tempSs = SpreadsheetApp.openById(tempFile.id);
      tempSs.getSheets().forEach(sourceSh => {
        const subName = sourceSh.getName();
        const target = findTrackingTarget_(src, subName);
        if (!target) { skippedTabs.push('시트 "' + subName + '"(대상 팀 판별 불가)'); return; }

        let destSh = ss.getSheetByName(target.sheet);
        if (!destSh) {
          const srcHeader = findHeaderRow_(sourceSh);
          if (!srcHeader) { skippedTabs.push(target.sheet + '(컨테이너 번호 헤더 없음)'); return; }
          destSh = ss.insertSheet(target.sheet);
          const headerVals = sourceSh.getRange(srcHeader.rowIdx + 1, 1, 1, srcHeader.numCols).getValues();
          destSh.getRange(1, 1, 1, srcHeader.numCols).setValues(headerVals);
        }

        const result = upsertRawTrackingRows_(destSh, sourceSh);
        if (!perTarget[target.sheet]) perTarget[target.sheet] = { added: 0, updated: 0, locked: 0 };
        perTarget[target.sheet].added += result.added;
        perTarget[target.sheet].updated += result.updated;
        perTarget[target.sheet].locked += (result.locked || 0);
      });
    } finally {
      Drive.Files.remove(tempFile.id);
    }
  });

  const totalAdded = Object.keys(perTarget).reduce((s, k) => s + perTarget[k].added, 0);
  const totalUpdated = Object.keys(perTarget).reduce((s, k) => s + perTarget[k].updated, 0);
  const totalLocked = Object.keys(perTarget).reduce((s, k) => s + perTarget[k].locked, 0);
  return {
    source: src.id, label: src.label, found: true, usedFallback: usedFallback, ageDays: ageDays,
    file: attachments[0].getName(),
    mailDate: Utilities.formatDate(latest.getDate(), 'Asia/Seoul', 'MM/dd HH:mm'),
    targets: Object.keys(perTarget), skippedTabs: skippedTabs,
    added: totalAdded, updated: totalUpdated, locked: totalLocked
  };
}

/**
 * 점검용(시트에 쓰지 않음): 한솔 수출 트래킹이 이번 달(기본) 반영되는지 단계별로 확인.
 *   ① 자동 실행 트리거  ② 메일 검색(기본·보완)  ③ 첨부 엑셀 시트→대상 탭·헤더  ④ 이번 달 컨테이너가 탭에 들어가는지
 * 실행: debugHansolMonth (이번 달) / debugHansolMonthOf('2026-10')
 */
function debugHansolMonth() { debugHansolMonthOf(Utilities.formatDate(new Date(), 'Asia/Seoul', 'yyyy-MM')); }
/** [2026-11-09] 해외개발팀·조달구매팀 트래킹 탭이 8월 이후 안 늘어나는 원인 확인용 — 지난달 기준으로 첨부 시트 이름·대상 탭·컨테이너 수를 로그로 */
function debugHansolTeams() {
  const d = new Date(); d.setDate(1); d.setMonth(d.getMonth() - 1);
  debugHansolMonthOf(Utilities.formatDate(d, 'Asia/Seoul', 'yyyy-MM'), ['hansol_export']);
}
/** 모든 수출 포워더(LX판토스·한솔·KCI·현대글로비스)를 같은 방식으로 점검 */
function debugAllForwardersMonth() {
  debugHansolMonthOf(Utilities.formatDate(new Date(), 'Asia/Seoul', 'yyyy-MM'),
    TRACKING_SOURCES.filter(s => s.id !== 'hansol_import').map(s => s.id));
}

function debugHansolMonthOf(ym, ids) {
  ids = ids || ['hansol_export'];
  const L = s => Logger.log(s);
  const year = Number(ym.slice(0, 4));
  const ymOf = v => (typeof logiYmWithYear_ === 'function' ? logiYmWithYear_(v, year) : (v instanceof Date ? Utilities.formatDate(v, 'Asia/Seoul', 'yyyy-MM') : ''));
  L('════════ 포워더 트래킹 ' + ym + ' 점검 (' + ids.join(', ') + ') ════════');

  // ① 트리거
  const trig = ScriptApp.getProjectTriggers().map(t => t.getHandlerFunction() + '(' + t.getEventType() + ')');
  L('① 트리거: ' + (trig.length ? trig.join(', ') : '없음') +
    (trig.some(t => /importTrackingReportsNow|updateAllNow/.test(t)) ? '' : ' ⚠ 메일 자동 반영 트리거가 없음 → setupDailyTrackingTrigger() 실행 필요'));

  const ss = SpreadsheetApp.openById(TRACKING_SPREADSHEET_ID);
  ids.forEach(id => {
    const src = TRACKING_SOURCES.find(s => s.id === id);
    L('━━━━ ' + src.label + ' [' + id + '] ━━━━');
    // ② 메일
    const q = 'from:(' + src.fromQuery + ') subject:(' + src.subjectHas + ') has:attachment (filename:xlsx OR filename:xls OR filename:xlsm)';
    const main = findLatestMessageWithAttachment_(GmailApp.search(q, 0, 20));
    const alt = src.fallbackQuery ? findLatestMessageWithAttachment_(GmailApp.search(src.fallbackQuery, 0, 20)) : null;
    const show = (tag, f) => L('   ' + tag + ': ' + (f ? Utilities.formatDate(f.message.getDate(), 'Asia/Seoul', 'yyyy-MM-dd HH:mm') + ' "' + f.message.getSubject() + '" · ' +
      f.message.getFrom() + ' · 첨부 ' + f.attachments.map(a => a.getName()).join(', ') : '없음'));
    L('② 메일');
    show('기본 검색', main); show('보완 검색', alt);
    // 이 포워더의 최근 메일 제목(검색 조건이 안 맞는지 보려고)
    GmailApp.search('from:(' + src.fromQuery + ') newer_than:21d', 0, 5).forEach(t => {
      const m = t.getMessages().pop();
      L('   · 최근 ' + src.label + ' 메일: ' + Utilities.formatDate(m.getDate(), 'Asia/Seoul', 'MM-dd HH:mm') + ' "' + m.getSubject() + '" · 첨부 ' +
        m.getAttachments({ includeInlineImages: false }).map(a => a.getName()).join(', '));
    });
    let found = main;
    if (alt && (!found || alt.message.getDate() > found.message.getDate())) found = alt;
    if (!found) { L('→ 판정: 메일을 못 찾음. 위 "최근 ' + src.label + ' 메일" 제목·첨부를 보고 검색 조건을 고쳐야 함'); return; }
    const ageDays = Math.floor((Date.now() - found.message.getDate().getTime()) / 86400000);
    if (ageDays > 7) L('   ⚠ 가장 최근 첨부 메일이 ' + ageDays + '일 전 → 10월 메일이 검색 조건에 안 걸리는 것');

    // ③·④ 첨부
    L('③ 첨부 엑셀 (' + Utilities.formatDate(found.message.getDate(), 'Asia/Seoul', 'MM-dd') + ' 메일)');
    found.attachments.forEach(att => {
      const tmp = Drive.Files.create({ name: 'tmp_hansol_debug_' + Date.now(), mimeType: MimeType.GOOGLE_SHEETS }, excelBlob_(att));
      try {
        SpreadsheetApp.openById(tmp.id).getSheets().forEach(sh => {
          const target = findTrackingTarget_(src, sh.getName());
          const hdr = findHeaderRow_(sh);
          if (!target) { L('   · 시트 "' + sh.getName() + '" → 대상 팀 판별 불가(건너뜀)'); return; }
          if (!hdr) { L('   · 시트 "' + sh.getName() + '" → [' + target.sheet + '] 대상이지만 CNTR NO. 헤더 없음 → 0건'); return; }
          const v = sh.getRange(1, 1, sh.getLastRow(), sh.getLastColumn()).getValues();
          const cC = hdr.colOf('CNTR NO.'), cL = hdr.colOf('Lading Month'), cD = hdr.colOf('ATD');
          const refLabel = TRACKING_REF_LABELS_.find(l => hdr.colOf(l) !== -1), cR = refLabel ? hdr.colOf(refLabel) : -1;
          let cur = null; const mine = [];
          for (let r = hdr.rowIdx + 1; r < v.length; r++) {
            const lead = cL !== -1 ? v[r][cL] : v[r][cC];
            if (lead !== '' && lead !== null) cur = v[r];
            const cn = String(v[r][cC] || '').trim();
            if (!cn || !cur) continue;
            const m = ymOf(cL !== -1 ? cur[cL] : '') || ymOf(cD !== -1 ? (v[r][cD] || cur[cD]) : '');
            if (m === ym) mine.push({ cntr: cn, ref: cR !== -1 ? String(cur[cR] || '').trim() : '' });
          }
          // 대상 탭과 비교
          const dest = ss.getSheetByName(target.sheet);
          let inDest = 0, reused = 0, lockedOld = 0;
          if (dest) {
            const dh = findHeaderRow_(dest);
            const dv = dest.getRange(dh.rowIdx + 2, 1, Math.max(dest.getLastRow() - dh.rowIdx - 1, 1), dh.numCols).getValues();
            const dC = dh.colOf('CNTR NO.'), dR = refLabel ? dh.colOf(refLabel) : -1;
            const dS = dh.colOf('Status') !== -1 ? dh.colOf('Status') : dh.colOf('Status\n(현재위치)');
            const byKey = {}, byCntr = {};
            dv.forEach(row => { const c = String(row[dC] || '').trim().toUpperCase(); if (!c) return;
              byKey[trackingKey_(c, dR !== -1 ? row[dR] : '')] = row; byCntr[c] = row; });
            mine.forEach(x => {
              if (byKey[trackingKey_(x.cntr, x.ref)]) inDest++;
              else if (byCntr[x.cntr.toUpperCase()]) { reused++; if (dS !== -1 && isDeliveredStatusRaw_(byCntr[x.cntr.toUpperCase()][dS])) lockedOld++; }
            });
          }
          L('   · 시트 "' + sh.getName() + '" → [' + target.sheet + '] · ' + ym + ' 컨테이너 ' + mine.length + '대 · 탭에 이미 있음 ' + inDest +
            '대 · 같은 컨테이너 번호의 예전 항차만 있음 ' + reused + '대(그중 배송완료 ' + lockedOld + '대)' +
            (reused ? ' ← 예전 버전 코드는 이 컨테이너들을 못 넣었음(이번 수정으로 새 줄로 추가됨)' : '') +
            ' · 아직 없음 ' + (mine.length - inDest - reused) + '대');
        });
      } finally { Drive.Files.remove(tmp.id); }
    });
  });
  L('→ 수정 후 importTrackingReportsNow()(또는 🔄 업데이트)를 한 번 실행하면 위 "아직 없음/예전 항차만 있음" 컨테이너가 들어갑니다.');
}

function getTrackingRecords_() {
  const ss = SpreadsheetApp.openById(TRACKING_SPREADSHEET_ID);
  const out = [];
  const seenSheets = {};
  TRACKING_SOURCES.forEach(src => {
    src.targets.forEach(t => {
      if (seenSheets[t.sheet]) return;
      seenSheets[t.sheet] = true;
      const sh = ss.getSheetByName(t.sheet);
      if (!sh) return;
      out.push.apply(out, parseTrackingSheet_(sh, src.label, t.team));
    });
  });
  return out;
}

function importTrackingReportsNow() {
  const ss = SpreadsheetApp.openById(TRACKING_SPREADSHEET_ID);
  const results = TRACKING_SOURCES.map(src => {
    try { return importOneTrackingSource_(ss, src); }
    catch (e) { return { source: src.id, id: src.id, label: src.label, found: false, message: '오류 — ' + e.message }; }
  });

  const foundCount = results.filter(r => r.found).length;
  const totalAdded = results.reduce((s, r) => s + (r.added || 0), 0);
  const totalUpdated = results.reduce((s, r) => s + (r.updated || 0), 0);
  const totalLocked = results.reduce((s, r) => s + (r.locked || 0), 0);
  const summary = results.map(r =>
    r.found ? r.label + '(' + r.mailDate + (r.usedFallback ? ', 보완검색' : '') + (r.ageDays > 3 ? ', ⚠' + r.ageDays + '일 전 메일' : '') +
              '): 신규 ' + r.added + '건/갱신 ' + r.updated + '건' +
              (r.locked ? '/배송완료 보호 ' + r.locked + '건' : '') +
              (r.skippedTabs && r.skippedTabs.length ? ' ⚠건너뜀: ' + r.skippedTabs.join(', ') : '')
            : r.label + (r.id ? '[' + r.id + ']' : '') + ': ' + (r.message || '검색되는 메일 없음(발신자/제목 조건 확인)')
  ).join(' · ');

  // 트래킹 파일이 갱신됐으니 물동량 파일 [통합] 탭에도 바로 반영(Logistics.gs)
  let tongMsg = '';
  try { if (typeof syncTongFromTracking === 'function') tongMsg = ' · ' + syncTongFromTracking().message; }
  catch (e) { tongMsg = ' · [통합] 탭 동기화 실패: ' + e.message; }
  // 해외공장 RTP 생산계획 (Joyce 메일 최신 첨부) → [RTP생산계획] 탭 — 매일 07·18시 + 업데이트 버튼
  try { tongMsg += ' · ' + updateRtpSchedule().message; } catch (e) { tongMsg += ' · RTP 생산계획 실패: ' + e.message; }
  // 해외공장 출하계획 (Joyce 메일 본문 표 · Midea/Donlim/Raymond) → [해외공장출하계획] 탭 (FactoryExf.gs)
  try { tongMsg += ' · ' + updateFactoryExfPlan().message; } catch (e) { tongMsg += ' · 공장 출하계획 실패: ' + e.message; }
  // 인천공장 수출용 출고계획 (박명환님 매주 메일) → [인천출고계획] 탭
  try { tongMsg += ' · ' + updateIncheonPlan().message; } catch (e) { tongMsg += ' · 인천 출고계획 실패: ' + e.message; }
  // 삼국간 선적 (한솔 "삼국간 신규안내" 메일) → [삼국간선적] 탭 (ThreeCountry.gs)
  try { tongMsg += ' · ' + updateTriSchedule().message; } catch (e) { tongMsg += ' · 삼국간 선적 실패: ' + e.message; }
  // 삼국간 — 글로비스 부킹 메일 제목 → [글로비스부킹] 탭 (ThreeCountry.gs)
  try { tongMsg += ' · ' + updateGlvBooking().message; } catch (e) { tongMsg += ' · 글로비스 삼국간 부킹 실패: ' + e.message; }
  // 부킹 메일(배차 요청·부킹 확정) → [부킹스케줄] 탭
  try { tongMsg += ' · ' + updateBookingSchedule(10).message; } catch (e) { tongMsg += ' · 부킹 스케줄 실패: ' + e.message; }

  healthMark_('importTrackingReportsNow');
  return {
    imported: foundCount > 0,
    message: (foundCount
      ? foundCount + '개 포워더 반영(신규 ' + totalAdded + '건/갱신 ' + totalUpdated + '건' +
        (totalLocked ? '/배송완료 보호 ' + totalLocked + '건' : '') + ') — '
      : '새로 반영된 포워더가 없습니다 — ') + summary + tongMsg,
    updatedAt: Utilities.formatDate(new Date(), 'Asia/Seoul', 'yyyy-MM-dd HH:mm')
  };
}

/** 처음 한 번(또는 트리거가 사라졌을 때) 실행: 포워더 트래킹 메일 자동 반영 — 매일 07시 + 18시.
 *  한솔 메일이 16:40~17:30쯤 오므로 18시에 한 번 더 돌려 당일 메일을 당일 반영한다. */
function setupDailyTrackingTrigger() {
  ScriptApp.getProjectTriggers().forEach(t => {
    if (t.getHandlerFunction() === 'importTrackingReportsNow') ScriptApp.deleteTrigger(t);
  });
  ScriptApp.newTrigger('importTrackingReportsNow').timeBased().everyDays(1).atHour(7).create();
  ScriptApp.newTrigger('importTrackingReportsNow').timeBased().everyDays(1).atHour(18).create();
  Logger.log('트래킹 메일 자동 반영 트리거 등록: 매일 07시, 18시');
}

function debugTrackingImportSources() {
  const ss = SpreadsheetApp.openById(TRACKING_SPREADSHEET_ID);

  TRACKING_SOURCES.forEach(src => {
    const query = 'from:(' + src.fromQuery + ') subject:(' + src.subjectHas + ') has:attachment (filename:xlsx OR filename:xls OR filename:xlsm)';
    Logger.log('──────── ' + src.label + ' (' + src.id + ') ────────');
    Logger.log('검색 조건: ' + query);
    const threads = GmailApp.search(query, 0, 10);

    if (!threads.length) {
      Logger.log('→ 검색 결과 0건.');
      const bySenderOnly = GmailApp.search('from:(' + src.fromQuery + ') has:attachment', 0, 5);
      if (bySenderOnly.length) {
        Logger.log('  (참고) 제목 조건 없이 "발신자+첨부파일"만으로는 ' + bySenderOnly.length +
          '건 걸림 → 제목 고정 문구("' + src.subjectHas + '")가 실제 메일 제목과 다를 가능성이 높습니다. 최근 제목:');
        bySenderOnly.slice(0, 5).forEach(t => {
          const msgs = t.getMessages();
          const latest = msgs[msgs.length - 1];
          Logger.log('    · "' + latest.getSubject() + '" (' + latest.getFrom() + ', ' +
            Utilities.formatDate(t.getLastMessageDate(), 'Asia/Seoul', 'MM/dd HH:mm') + ')');
        });
      } else {
        Logger.log('  (참고) 제목 조건 없이 발신자+첨부파일만으로도 0건 → 발신자 주소("' + src.fromQuery +
          '")가 실제 발신 주소와 다르거나, 최근에 받은 메일이 없을 수 있습니다.');
      }
      return;
    }

    const found = findLatestMessageWithAttachment_(threads);
    if (!found) {
      Logger.log('→ ' + threads.length + '건 찾음. 하지만 그 안의 모든 메시지를 다 훑어봐도 xlsx/xls 첨부가 붙은 메시지가 없음' +
        '(발신자가 보낸 원본 메일이 아니라, 첨부 없는 회신만 검색된 경우일 수 있음).');
      return;
    }
    const latest = found.message, attachments = found.attachments;
    Logger.log('→ ' + threads.length + '건 찾음. 첨부 있는 가장 최근 메시지: "' + latest.getSubject() + '" (' +
      latest.getFrom() + ', ' + Utilities.formatDate(latest.getDate(), 'Asia/Seoul', 'MM/dd HH:mm') + ')');
    Logger.log('  첨부파일: ' + attachments.map(a => a.getName()).join(', '));

    attachments.forEach(att => {
      const blob = excelBlob_(att);
      const fileMetadata = { name: 'tmp_debug_' + Date.now(), mimeType: MimeType.GOOGLE_SHEETS };
      const tempFile = Drive.Files.create(fileMetadata, blob);
      try {
        const tempSs = SpreadsheetApp.openById(tempFile.id);
        tempSs.getSheets().forEach(sourceSh => {
          const subName = sourceSh.getName();
          const target = findTrackingTarget_(src, subName);
          if (!target) {
            Logger.log('    · 시트 "' + subName + '" → 이 포워더가 다루도록 설정된 시트가 아님(건너뜀)');
            return;
          }
          const srcHeader = findHeaderRow_(sourceSh);
          if (!srcHeader) {
            Logger.log('    · 시트 "' + subName + '" → 대상 탭 [' + target.sheet + ']로 가야 하지만, 이 시트에서 "CNTR NO." 헤더를 못 찾음(참고용 시트이거나 열 이름이 다를 수 있음) → 0건');
            const lastRow2 = sourceSh.getLastRow(), lastCol2 = sourceSh.getLastColumn();
            if (lastRow2 > 0 && lastCol2 > 0) {
              const scanRows = Math.min(lastRow2, 15);
              const vv = sourceSh.getRange(1, 1, scanRows, lastCol2).getValues();
              const hits = [];
              for (let rr = 0; rr < vv.length; rr++) {
                for (let cc = 0; cc < vv[rr].length; cc++) {
                  const cellStr = String(vv[rr][cc] || '');
                  if (cellStr.toUpperCase().indexOf('CNTR') !== -1) {
                    hits.push('(' + (rr + 1) + '행,' + (cc + 1) + '열)=' + JSON.stringify(cellStr));
                  }
                }
              }
              if (hits.length) {
                Logger.log('      ↳ "CNTR" 글자가 포함된 셀 발견(원문 그대로): ' + hits.join(' / '));
              } else {
                Logger.log('      ↳ 앞 ' + scanRows + '행 안에 "CNTR" 글자가 들어간 셀이 아예 없음 → 참고용 시트일 가능성이 높음');
              }
            }
            return;
          }
          const destSh = ss.getSheetByName(target.sheet);
          const cntrCol = srcHeader.colOf('CNTR NO.');
          let cntrCount = 0;
          const lastRow = sourceSh.getLastRow();
          if (lastRow > srcHeader.rowIdx + 1) {
            const body = sourceSh.getRange(srcHeader.rowIdx + 2, cntrCol + 1, lastRow - srcHeader.rowIdx - 1, 1).getValues();
            cntrCount = body.filter(r => r[0]).length;
          }
          Logger.log('    · 시트 "' + subName + '" → 대상 탭 [' + target.sheet + ']' +
            (destSh ? '(실제 존재함)' : '(!! 통합 스프레드시트에 이 이름의 탭이 없음 — 실제 반영 시 새로 만들어짐)') +
            ' · "CNTR NO." 헤더 ' + (srcHeader.rowIdx + 1) + '행에서 찾음 · 컨테이너 번호가 채워진 데이터 행 ' + cntrCount + '개');
        });
      } finally {
        Drive.Files.remove(tempFile.id);
      }
    });
  });
}

/** 한솔 관련 최근 60일 메일을 조건 없이 전부 보여준다 — 10월 메일이 왜 안 잡히는지 확인용 */
function debugHansolRecentMails() {
  const q = '(from:hansol.com OR from:0226000061g@coway.com OR to:0226000061g@coway.com OR 한솔) newer_than:60d';
  const threads = GmailApp.search(q, 0, 40);
  Logger.log('검색: ' + q + ' → 스레드 ' + threads.length + '개 (최근 것부터)');
  const msgs = [];
  threads.forEach(t => t.getMessages().forEach(m => msgs.push(m)));
  msgs.sort((a, b) => b.getDate() - a.getDate());
  msgs.slice(0, 40).forEach(m => {
    const atts = m.getAttachments({ includeInlineImages: false });
    const body = m.getPlainBody() || '';
    const bigLink = /대용량|다운로드\s*기간|download\s*link|첨부파일\s*다운로드/i.test(body);
    Logger.log(Utilities.formatDate(m.getDate(), 'Asia/Seoul', 'MM/dd HH:mm') + ' | 보낸사람: ' + m.getFrom() +
      ' | 받는사람: ' + String(m.getTo()).slice(0, 60) + ' | 제목: ' + m.getSubject() +
      ' | 첨부: ' + (atts.length ? atts.map(a => a.getName() + '(' + a.getContentType() + ')').join(', ') : '없음') +
      (bigLink ? ' | ⚠ 본문에 대용량 첨부 링크로 보이는 문구 있음' : ''));
  });
  TRACKING_SOURCES.filter(s => s.label === '한솔').forEach(src => {
    const q1 = 'from:(' + src.fromQuery + ') subject:(' + src.subjectHas + ') has:attachment (filename:xlsx OR filename:xls OR filename:xlsm)';
    const f1 = findLatestMessageWithAttachment_(GmailApp.search(q1, 0, 20));
    const f2 = src.fallbackQuery ? findLatestMessageWithAttachment_(GmailApp.search(src.fallbackQuery, 0, 20)) : null;
    Logger.log('── [' + src.id + '] 기본검색 최신: ' + (f1 ? Utilities.formatDate(f1.message.getDate(), 'Asia/Seoul', 'MM/dd') + ' "' + f1.message.getSubject() + '"' : '없음') +
      ' / 보완검색 최신: ' + (f2 ? Utilities.formatDate(f2.message.getDate(), 'Asia/Seoul', 'MM/dd') + ' "' + f2.message.getSubject() + '"' : '없음'));
  });
}

function updateAllNow() {
  const parts = [];
  let anyImported = false;

  try {
    const r = importFromEmailNow();
    anyImported = anyImported || r.imported;
    parts.push('[원장] ' + r.message);
  } catch (e) {
    parts.push('[원장] 오류: ' + e.message);
  }

  try {
    const r = importContainerTrackEmailNow();
    anyImported = anyImported || r.imported;
    parts.push('[컨테이너 추적] ' + r.message);
  } catch (e) {
    parts.push('[컨테이너 추적] 오류: ' + e.message);
  }

  try {
    const r = importTrackingReportsNow();
    anyImported = anyImported || r.imported;
    parts.push('[트래킹] ' + r.message);
  } catch (e) {
    parts.push('[트래킹] 오류: ' + e.message);
  }

  // SCFI: 상해항운교역소 웹사이트에서 최신 발표 확인 → SCFI 파일 맨 위에 추가 (Logistics.gs)
  try {
    if (typeof updateScfiFromWeb === 'function') parts.push('[SCFI] ' + updateScfiFromWeb().message);
  } catch (e) {
    parts.push('[SCFI] 오류: ' + e.message);
  }

  // 자재관리팀 "수출향 서비스 자재 입고일정" 메일 첨부 → [서비스자재입고일정] 탭
  try { parts.push('[서비스 자재] ' + updateServiceMaterialSchedule().message); } catch (e) { parts.push('[서비스 자재] 오류: ' + e.message); }

  // [2026-11-17] 말련 Open PO 시트 동기화는 3분 넘게 걸려 업데이트 버튼(6분 제한) 안에서 같이 돌리면 중간에 끊긴다
  //   → 1분 뒤 따로 실행되게 예약 (실행 기록: 원장 시트가 아니라 Apps Script 실행 로그)
  try { parts.push('[말련 생산현황] ' + scheduleMalaysiaSyncSoon_()); } catch (e) { parts.push('[말련 생산현황] 예약 오류: ' + e.message); }

  return {
    imported: anyImported,
    message: parts.concat([(function () { try { return '[화면 저장본] ' + refreshWebSnapshots(); } catch (e) { return '[화면 저장본] 오류: ' + e.message; } })()]).join(' · '),
    updatedAt: Utilities.formatDate(new Date(), 'Asia/Seoul', 'yyyy-MM-dd HH:mm')
  };
}

function importFromEmailNow() {
  const processedLabel = GmailApp.getUserLabelByName(LEDGER_MAIL_PROCESSED_LABEL) || GmailApp.createLabel(LEDGER_MAIL_PROCESSED_LABEL);
  const query = 'from:(' + LEDGER_MAIL_SENDER + ') subject:(' + LEDGER_MAIL_SUBJECT_HAS + ') has:attachment (filename:xlsx OR filename:xls OR filename:xlsm)';
  const threads = GmailApp.search(query, 0, 10);

  if (!threads.length) {
    return { imported: false, message: '첨부파일이 있는 메일을 찾지 못했습니다.' };
  }

  const found = findLatestMessageWithAttachment_(threads);
  if (!found) {
    return { imported: false, message: threads.length + '건 찾았지만, 그 안의 모든 메시지를 훑어봐도 xlsx/xls 첨부가 붙은 메시지가 없습니다.' };
  }
  const latest = found.message;
  const xlsx = found.attachments;
  const thread = threads.find(t => t.getMessages().indexOf(latest) !== -1) || threads[0];

  const mailInfo = '[' + latest.getSubject() + ', ' +
    Utilities.formatDate(latest.getDate(), 'Asia/Seoul', 'MM/dd HH:mm') + ' 수신]';

  // 해가 바뀌었으면 지난 해 일자 탭을 "YY년 M월D일"로 보관 (새 메일이 없어도 매일 06시에 확인)
  let archived = [];
  try { archived = archiveOldLedgerTabs_(SpreadsheetApp.openById(SPREADSHEET_ID)); } catch (e) { Logger.log('일자 탭 보관 실패: ' + e.message); }
  const archMsg = archived.length ? ' · 지난 해 탭 ' + archived.length + '개 보관(이름 앞에 연도)' : '';

  // [2026-11-06] 이미 반영한 메일이면 다시 덮어쓰지 않는다 — 예전에는 업데이트 버튼·매일 06시 실행 때마다
  // 같은 첨부로 일자 시트를 지우고 다시 써서, 시트에서 직접 고친 내용(B열 규격 등)이 사라졌다.
  // 새 메일(다른 메시지)이 오면 그때만 반영. 같은 메일을 일부러 다시 반영하려면 importFromEmailForce() 실행.
  const props = PropertiesService.getScriptProperties();
  // 처음 배포 직후(기록 없음)에는 이미 "처리완료" 라벨이 붙은 메일 = 예전에 반영한 메일로 보고 덮어쓰지 않는다
  if (!LEDGER_FORCE_ && !props.getProperty('LEDGER_LAST_MSG_ID') &&
      thread.getLabels().some(l => l.getName() === LEDGER_MAIL_PROCESSED_LABEL)) {
    props.setProperty('LEDGER_LAST_MSG_ID', latest.getId());
  }
  if (!LEDGER_FORCE_ && props.getProperty('LEDGER_LAST_MSG_ID') === latest.getId()) {
    mailArchiveLabeled_(threads, LEDGER_MAIL_PROCESSED_LABEL);
    return { imported: archived.length > 0, message: mailInfo + ' 이미 반영한 메일 — 새 메일이 없어 시트(직접 고친 내용 포함)를 그대로 둡니다.' + archMsg };
  }

  const result = importLedgerAttachmentToSheet_(xlsx[0], latest.getDate());
  props.setProperty('LEDGER_LAST_MSG_ID', latest.getId());
  mailFileAway_(thread, processedLabel);   // [2026-12-16] 반영 뒤 라벨로 이동 (받은편지함에서 뺌)
  mailArchiveLabeled_(threads, LEDGER_MAIL_PROCESSED_LABEL);
  const names = result.updatedSheets;
  const shown = names.slice(-6).join(', ') + (names.length > 6 ? ' 등' : '');
  const anomalyMsg = (result.anomalyCount > 0 ? ' · ⚠ 규격 확인 필요 ' + result.anomalyCount + '건' : '') + (result.deleted ? ' · 공장 삭제(취소선) ' + result.deleted + '줄 제외' : '');

  return {
    imported: true,
    message: mailInfo + ' "' + xlsx[0].getName() + '" 첨부파일에서 ' +
      (names.length
        ? '일자 시트 ' + names.length + '개(' + shown + ')를 반영했습니다.'
        : '"n월n일" 형식의 일자 시트를 찾지 못했습니다.') + anomalyMsg,
    updatedAt: Utilities.formatDate(new Date(), 'Asia/Seoul', 'yyyy-MM-dd HH:mm')
  };
}

/** 같은 메일이라도 강제로 다시 반영 (편집기에서 직접 실행용) — 시트에서 고친 내용은 메일 첨부 내용으로 덮어써짐 */
let LEDGER_FORCE_ = false;
function importFromEmailForce() {
  LEDGER_FORCE_ = true;
  try { const r = importFromEmailNow(); Logger.log(r.message); return r; } finally { LEDGER_FORCE_ = false; }
}

function importContainerTrackEmailNow() {
  const processedLabel = GmailApp.getUserLabelByName(CONTAINER_MAIL_PROCESSED_LABEL) || GmailApp.createLabel(CONTAINER_MAIL_PROCESSED_LABEL);
  const query = 'from:(' + CONTAINER_MAIL_SENDER + ') subject:(' + CONTAINER_MAIL_SUBJECT_HAS + ') has:attachment (filename:xlsx OR filename:xls OR filename:xlsm)';
  const threads = GmailApp.search(query, 0, 10);

  if (!threads.length) {
    return { imported: false, message: '첨부파일이 있는 메일을 찾지 못했습니다.' };
  }

  const found = findLatestMessageWithAttachment_(threads);
  if (!found) {
    return { imported: false, message: threads.length + '건 찾았지만, 그 안의 모든 메시지를 훑어봐도 xlsx/xls 첨부가 붙은 메시지가 없습니다.' };
  }
  const latest = found.message;
  const xlsx = found.attachments;
  const thread = threads.find(t => t.getMessages().indexOf(latest) !== -1) || threads[0];

  const mailInfo = '[' + latest.getSubject() + ', ' +
    Utilities.formatDate(latest.getDate(), 'Asia/Seoul', 'MM/dd HH:mm') + ' 수신]';

  const result = importContainerAttachmentToSheet_(xlsx[0]);
  mailFileAway_(thread, processedLabel);   // [2026-12-16] 반영 뒤 라벨로 이동 (받은편지함에서 뺌)
  mailArchiveLabeled_(threads, CONTAINER_MAIL_PROCESSED_LABEL);
  healthMark_('importContainerTrackEmailNow');
  const names = result.updatedSheets;
  const shown = names.slice(-6).join(', ') + (names.length > 6 ? ' 등' : '');

  return {
    imported: true,
    message: mailInfo + ' "' + xlsx[0].getName() + '" 첨부파일에서 ' +
      (names.length
        ? '일자 시트 ' + names.length + '개(' + shown + ')를 반영했습니다.'
        : '"n월n일" 형식의 일자 시트를 찾지 못했습니다.'),
    updatedAt: Utilities.formatDate(new Date(), 'Asia/Seoul', 'yyyy-MM-dd HH:mm')
  };
}

function setupDailyLedgerEmailTrigger() {
  ScriptApp.getProjectTriggers().forEach(t => {
    const fn = t.getHandlerFunction();
    if (fn === 'checkContainerDistributionEmailWeekly' || fn === 'importFromEmailNow') ScriptApp.deleteTrigger(t);
  });
  ScriptApp.newTrigger('importFromEmailNow').timeBased().everyDays(1).atHour(6).create();
}

function setupDailyContainerTrackEmailTrigger() {
  ScriptApp.getProjectTriggers().forEach(t => {
    if (t.getHandlerFunction() === 'importContainerTrackEmailNow') ScriptApp.deleteTrigger(t);
  });
  ScriptApp.newTrigger('importContainerTrackEmailNow').timeBased().everyDays(1).atHour(6).nearMinute(30).create();
  // [2026-12-09] 명재완님 메일은 보통 오후 늦게 옴 → 저녁에도 한 번 (아침 한 번만 돌다 빠지면 데이터 점검 경고)
  ScriptApp.newTrigger('importContainerTrackEmailNow').timeBased().everyDays(1).atHour(18).nearMinute(30).create();
}

function debugLedgerMergeStructure() {
  const query = 'from:(' + LEDGER_MAIL_SENDER + ') subject:(' + LEDGER_MAIL_SUBJECT_HAS + ') has:attachment (filename:xlsx OR filename:xls OR filename:xlsm)';
  const threads = GmailApp.search(query, 0, 10);
  if (!threads.length) { Logger.log('검색된 메일이 없습니다. (검색 조건: ' + query + ')'); return; }
  const found = findLatestMessageWithAttachment_(threads);
  if (!found) { Logger.log('첨부 있는 메시지를 찾지 못했습니다.'); return; }
  const latest = found.message;
  Logger.log('확인 대상 메일: "' + latest.getSubject() + '" (' +
    Utilities.formatDate(latest.getDate(), 'Asia/Seoul', 'MM/dd HH:mm') + ' 수신)');
  const att = found.attachments[0];
  const blob = excelBlob_(att);
  const fileMetadata = { name: 'tmp_mergecheck_' + Date.now(), mimeType: MimeType.GOOGLE_SHEETS };
  const tempFile = Drive.Files.create(fileMetadata, blob);
  try {
    const tempSs = SpreadsheetApp.openById(tempFile.id);
    let anySheetChecked = false, anyBMerge = false;
    tempSs.getSheets().forEach(sh => {
      const name = sh.getName();
      if (!DATE_RE.test(name)) return;
      anySheetChecked = true;
      const lastRow = sh.getLastRow(), lastCol = sh.getLastColumn();
      if (lastRow < 2 || lastCol < 1) { Logger.log('[' + name + '] 데이터 없음'); return; }
      const merges = sh.getRange(1, 1, lastRow, lastCol).getMergedRanges();
      const bMerges = merges.filter(m => m.getColumn() <= 2 && m.getLastColumn() >= 2 && m.getNumRows() > 1);
      if (bMerges.length) anyBMerge = true;
      Logger.log('[' + name + '] 전체 병합 ' + merges.length + '개 중 B열 세로병합 ' + bMerges.length + '개' +
        (bMerges.length
          ? ' (예: ' + bMerges[0].getA1Notation() + ')'
          : ' — 이 시트는 B열 병합이 전혀 없음(그 날짜는 판정 보류됨)'));
    });
    if (!anySheetChecked) Logger.log('"n월n일" 형식의 일자 시트를 찾지 못했습니다.');
    else Logger.log(anyBMerge
      ? '→ B열 병합이 확인됨. getLedgerAnomalies()가 실제로 이상행을 찾아낼 수 있습니다.'
      : '→ 모든 시트에서 B열 병합이 0개. 이 파일은 실제 셀 병합 구조가 아닌 것으로 보이며, 현재 로직으로는 "규격 확인 필요" 판정이 항상 보류(빈 목록)됩니다.');
  } finally {
    Drive.Files.remove(tempFile.id);
  }
}

function debugListRecentLedgerMails() {
  const query = 'from:(' + LEDGER_MAIL_SENDER + ') subject:(' + LEDGER_MAIL_SUBJECT_HAS + ') has:attachment (filename:xlsx OR filename:xls OR filename:xlsm)';
  const threads = GmailApp.search(query, 0, 10);
  threads.sort((a, b) => b.getLastMessageDate() - a.getLastMessageDate());
  threads.forEach((t, i) => {
    const messages = t.getMessages();
    const latest = messages[messages.length - 1];
    const names = latest.getAttachments({ includeInlineImages: false }).map(a => a.getName());
    Logger.log(
      (i + 1) + '. [' + Utilities.formatDate(t.getLastMessageDate(), 'Asia/Seoul', 'yyyy-MM-dd HH:mm') + '] ' +
      '"' + latest.getSubject() + '" — 보낸사람: ' + latest.getFrom() + ' — 첨부: ' + (names.join(', ') || '(없음)')
    );
  });
  if (!threads.length) Logger.log('검색 조건(' + query + ')에 걸리는 메일이 없습니다.');
}

function debugListRecentContainerTrackMails() {
  const query = 'from:(' + CONTAINER_MAIL_SENDER + ') subject:(' + CONTAINER_MAIL_SUBJECT_HAS + ') has:attachment (filename:xlsx OR filename:xls OR filename:xlsm)';
  const threads = GmailApp.search(query, 0, 10);
  threads.sort((a, b) => b.getLastMessageDate() - a.getLastMessageDate());
  threads.forEach((t, i) => {
    const messages = t.getMessages();
    const latest = messages[messages.length - 1];
    const names = latest.getAttachments({ includeInlineImages: false }).map(a => a.getName());
    Logger.log(
      (i + 1) + '. [' + Utilities.formatDate(t.getLastMessageDate(), 'Asia/Seoul', 'yyyy-MM-dd HH:mm') + '] ' +
      '"' + latest.getSubject() + '" — 보낸사람: ' + latest.getFrom() + ' — 첨부: ' + (names.join(', ') || '(없음)')
    );
  });
  if (!threads.length) Logger.log('검색 조건(' + query + ')에 걸리는 메일이 없습니다.');
}

function debugLedgerMailAttachment() {
  const query = 'from:(' + LEDGER_MAIL_SENDER + ') subject:(' + LEDGER_MAIL_SUBJECT_HAS + ') has:attachment (filename:xlsx OR filename:xls OR filename:xlsm)';
  Logger.log('검색 조건: ' + query);
  const threads = GmailApp.search(query, 0, 10);
  if (!threads.length) {
    Logger.log('→ 검색 결과 0건. 발신자/제목 조건이 실제 메일과 다를 수 있습니다.');
    return;
  }

  const found = findLatestMessageWithAttachment_(threads);
  if (!found) {
    Logger.log('→ ' + threads.length + '건 찾음. 하지만 그 안의 모든 메시지를 다 훑어봐도 xlsx/xls 첨부가 붙은 메시지가 없음.');
    return;
  }
  const latest = found.message;
  const attachments = found.attachments;
  Logger.log('→ ' + threads.length + '건 찾음. 첨부 있는 가장 최근 메시지: "' + latest.getSubject() + '" (' +
    latest.getFrom() + ', ' + Utilities.formatDate(latest.getDate(), 'Asia/Seoul', 'MM/dd HH:mm') + ')');
  Logger.log('  첨부파일: ' + attachments.map(a => a.getName()).join(', '));

  attachments.forEach(att => {
    const blob = excelBlob_(att);
    const fileMetadata = { name: 'tmp_maildebug_' + Date.now(), mimeType: MimeType.GOOGLE_SHEETS };
    const tempFile = Drive.Files.create(fileMetadata, blob);
    try {
      const tempSs = SpreadsheetApp.openById(tempFile.id);
      const sheets = tempSs.getSheets();
      Logger.log('  첨부 "' + att.getName() + '" 안의 시트 수: ' + sheets.length);
      sheets.forEach((sh, idx) => {
        const name = sh.getName();
        const matches = DATE_RE.test(name);
        Logger.log('    [' + (idx + 1) + '] 시트 이름(원문 그대로) = ' + JSON.stringify(name) +
          ' · DATE_RE(/^\\d+월\\d+일$/) 통과? ' + (matches ? 'O (반영됨)' : 'X (건너뜀 — 원장에 반영 안 됨)'));
        if (!matches) {
          const trimmed = name.trim();
          if (trimmed !== name) {
            Logger.log('        ↳ 앞뒤 공백/보이지 않는 문자가 있음(trim 후 = ' + JSON.stringify(trimmed) +
              ') · trim 후 DATE_RE 통과? ' + (DATE_RE.test(trimmed) ? 'O' : 'X'));
          }
          const fullWidthDigits = /[０-９]/.test(name);
          if (fullWidthDigits) Logger.log('        ↳ 숫자가 전각문자(０-９)로 되어 있어 \\d+와 매칭되지 않음');
        }
      });
    } finally {
      Drive.Files.remove(tempFile.id);
    }
  });
}

function debugContainerTrackMailAttachment() {
  const query = 'from:(' + CONTAINER_MAIL_SENDER + ') subject:(' + CONTAINER_MAIL_SUBJECT_HAS + ') has:attachment (filename:xlsx OR filename:xls OR filename:xlsm)';
  Logger.log('검색 조건: ' + query);
  const threads = GmailApp.search(query, 0, 10);
  if (!threads.length) {
    Logger.log('→ 검색 결과 0건. 발신자/제목 조건이 실제 메일과 다를 수 있습니다.');
    return;
  }

  const found = findLatestMessageWithAttachment_(threads);
  if (!found) {
    Logger.log('→ ' + threads.length + '건 찾음. 하지만 그 안의 모든 메시지를 다 훑어봐도 xlsx/xls 첨부가 붙은 메시지가 없음.');
    return;
  }
  const latest = found.message;
  const attachments = found.attachments;
  Logger.log('→ ' + threads.length + '건 찾음. 첨부 있는 가장 최근 메시지: "' + latest.getSubject() + '" (' +
    latest.getFrom() + ', ' + Utilities.formatDate(latest.getDate(), 'Asia/Seoul', 'MM/dd HH:mm') + ')');
  Logger.log('  첨부파일: ' + attachments.map(a => a.getName()).join(', '));

  attachments.forEach(att => {
    const blob = excelBlob_(att);
    const fileMetadata = { name: 'tmp_maildebug_' + Date.now(), mimeType: MimeType.GOOGLE_SHEETS };
    const tempFile = Drive.Files.create(fileMetadata, blob);
    try {
      const tempSs = SpreadsheetApp.openById(tempFile.id);
      const sheets = tempSs.getSheets();
      Logger.log('  첨부 "' + att.getName() + '" 안의 시트 수: ' + sheets.length);
      sheets.forEach((sh, idx) => {
        const name = sh.getName();
        const matches = DATE_RE.test(name);
        Logger.log('    [' + (idx + 1) + '] 시트 이름(원문 그대로) = ' + JSON.stringify(name) +
          ' · DATE_RE(/^\\d+월\\d+일$/) 통과? ' + (matches ? 'O (반영됨)' : 'X (건너뜀 — 반영 안 됨)'));
        if (!matches) {
          const trimmed = name.trim();
          if (trimmed !== name) {
            Logger.log('        ↳ 앞뒤 공백/보이지 않는 문자가 있음(trim 후 = ' + JSON.stringify(trimmed) +
              ') · trim 후 DATE_RE 통과? ' + (DATE_RE.test(trimmed) ? 'O' : 'X'));
          }
          const fullWidthDigits = /[０-９]/.test(name);
          if (fullWidthDigits) Logger.log('        ↳ 숫자가 전각문자(０-９)로 되어 있어 \\d+와 매칭되지 않음');
        }
      });
    } finally {
      Drive.Files.remove(tempFile.id);
    }
  });
}

/* [2026-11-24] 조성원님 차주일정 파일에서 공장이 지운 줄(취소선, 또는 "공장삭제" 글자) — 출하 계획에서 뺀다.
 *  가져올 때 값만 복사하면 취소선이 사라져서, 그 줄 맨 끝 칸에 표시(LEDGER_DEL_MARK)를 남기고 시트에도 취소선을 그대로 옮긴다.
 *  읽는 곳(출하 계획 getSplitShipmentIndex_ · 컨테이너 대수 getLedgerFresh_)은 표시가 있는 줄을 건너뛴다 */
const LEDGER_DEL_MARK = '공장삭제(취소선)';
function ledgerRowDeleted_(row) {
  return (row || []).some(v => { const t = String(v == null ? '' : v); return t === LEDGER_DEL_MARK || /공장\s*삭제/.test(t); });
}
/** 원본 시트 값 + 취소선 → 지운 줄 끝에 표시. 제품코드(G)·수량(J)·SO(M) 중 값 있는 칸이 취소선이면 지운 줄 */
function markLedgerDeletedRows_(srcSheet, data) {
  if (!data.length) return { data: data, lines: null, n: 0 };
  let lines = null;
  try { lines = srcSheet.getRange(1, 1, data.length, data[0].length).getFontLines(); } catch (e) { return { data: data, lines: null, n: 0 }; }
  const w = data[0].length;
  let n = 0;
  const out = data.map((r, i) => {
    const key = [1, 6, 9, 12].filter(c => c < w && r[c] !== '' && r[c] != null);
    const struck = key.length && key.some(c => lines[i][c] === 'line-through');
    if (struck) n++;
    return r.concat([struck ? LEDGER_DEL_MARK : '']);
  });
  return { data: out, lines: lines, n: n };
}

function importLedgerAttachmentToSheet_(attachment, mailDate) {
  const blob = excelBlob_(attachment);
  const fileMetadata = { name: 'tmp_import_' + Date.now(), mimeType: MimeType.GOOGLE_SHEETS };
  const tempFile = Drive.Files.create(fileMetadata, blob);

  const result = { updatedSheets: [] };
  try {
    const tempSs = SpreadsheetApp.openById(tempFile.id);
    const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    const tabYears = ensureLedgerTabYears_(ss);

    tempSs.getSheets().forEach(srcSheet => {
      const name = srcSheet.getName();
      if (!DATE_RE.test(name)) return;

      // 이 탭이 몇 년도 날짜인지(메일 수신일 기준). 같은 이름의 기존 탭이 다른 해 것이면 먼저 "YY년 …"로 보관
      const year = inferLedgerTabYear_(name, mailDate || new Date());
      const old = ss.getSheetByName(name);
      if (old && tabYears[name] && tabYears[name] !== year) old.setName(ledgerArchiveName_(ss, tabYears[name], name));
      tabYears[name] = year;

      const data0 = srcSheet.getDataRange().getValues();
      const mk = markLedgerDeletedRows_(srcSheet, data0);   // [2026-11-24] 공장 삭제(취소선) 줄 표시
      const data = mk.data;
      result.deleted = (result.deleted || 0) + mk.n;

      const anomalies = findLedgerAnomalies_(srcSheet, data0, name);
      syncLedgerAnomalies_(ss, name, anomalies);

      let target = ss.getSheetByName(name);
      if (!target) {
        target = ss.insertSheet(name);
        ss.setActiveSheet(target);
        ss.moveActiveSheet(ss.getNumSheets());
      }
      target.clearContents();
      try { target.getRange(1, 1, target.getMaxRows(), target.getMaxColumns()).setFontLine('none'); } catch (e) {}
      if (data.length && data[0].length) {
        target.getRange(1, 1, data.length, data[0].length).setValues(data);
        if (mk.lines) try { target.getRange(1, 1, mk.lines.length, mk.lines[0].length).setFontLines(mk.lines); } catch (e) {}
      }
      result.updatedSheets.push(name);
    });
    saveLedgerTabYears_(tabYears);
    result.anomalyCount = getLedgerAnomalies().length;

    const dateSheets = ss.getSheets().filter(sh => DATE_RE.test(sh.getName()));
    dateSheets.sort((a, b) => ledgerTabKey_(a.getName(), tabYears) - ledgerTabKey_(b.getName(), tabYears));   // 연도까지 보고 정렬
    dateSheets.forEach(sh => {
      ss.setActiveSheet(sh);
      ss.moveActiveSheet(ss.getNumSheets());
    });

    const rawSheet = tempSs.getSheets()[0];
    const rawData = rawSheet.getDataRange().getValues();
    let rawTarget = ss.getSheetByName(LEDGER_MAIL_TARGET_SHEET);
    if (!rawTarget) rawTarget = ss.insertSheet(LEDGER_MAIL_TARGET_SHEET);
    rawTarget.clearContents();
    if (rawData.length && rawData[0].length) {
      rawTarget.getRange(1, 1, rawData.length, rawData[0].length).setValues(rawData);
    }
  } finally {
    Drive.Files.remove(tempFile.id);
  }
  return result;
}

function importContainerAttachmentToSheet_(attachment) {
  const blob = excelBlob_(attachment);
  const fileMetadata = { name: 'tmp_import_' + Date.now(), mimeType: MimeType.GOOGLE_SHEETS };
  const tempFile = Drive.Files.create(fileMetadata, blob);

  const result = { updatedSheets: [] };
  try {
    const tempSs = SpreadsheetApp.openById(tempFile.id);
    const ss = getOrCreateContainerTrackSpreadsheet_();

    tempSs.getSheets().forEach(srcSheet => {
      const name = srcSheet.getName();
      if (!DATE_RE.test(name)) return;

      // [2026-11-24] 출하 실적 파일에도 공장 삭제(취소선) 줄이 있음 (예: 11/24 탭 112444 선카본필터) → 같은 표시
      const mk = markLedgerDeletedRows_(srcSheet, srcSheet.getDataRange().getValues());
      const data = mk.data;
      result.deleted = (result.deleted || 0) + mk.n;
      let target = ss.getSheetByName(name);
      if (!target) {
        target = ss.insertSheet(name);
        ss.setActiveSheet(target);
        ss.moveActiveSheet(ss.getNumSheets());
      }
      target.clearContents();
      try { target.getRange(1, 1, target.getMaxRows(), target.getMaxColumns()).setFontLine('none'); } catch (e) {}
      if (data.length && data[0].length) {
        target.getRange(1, 1, data.length, data[0].length).setValues(data);
        if (mk.lines) try { target.getRange(1, 1, mk.lines.length, mk.lines[0].length).setFontLines(mk.lines); } catch (e) {}
      }
      result.updatedSheets.push(name);
    });

    // [2026-11-24] 이번 첨부에 들어 있던 날짜 탭 = 최신 계획 (getSplitShipmentIndex_ 가 내일 이후 계획으로 우선 사용)
    try { PropertiesService.getScriptProperties().setProperty('CONTAINER_TABS_LAST', JSON.stringify({ names: result.updatedSheets, at: Utilities.formatDate(new Date(), 'Asia/Seoul', 'yyyy-MM-dd HH:mm') })); } catch (e) {}
    const dateSheets = ss.getSheets().filter(sh => DATE_RE.test(sh.getName()));
    dateSheets.sort((a, b) => dateKeyOf(a.getName()) - dateKeyOf(b.getName()));
    dateSheets.forEach(sh => {
      ss.setActiveSheet(sh);
      ss.moveActiveSheet(ss.getNumSheets());
    });

    const rawSheet = tempSs.getSheets()[0];
    const rawData = rawSheet.getDataRange().getValues();
    let rawTarget = ss.getSheetByName(CONTAINER_MAIL_TARGET_SHEET);
    if (!rawTarget) rawTarget = ss.insertSheet(CONTAINER_MAIL_TARGET_SHEET);
    rawTarget.clearContents();
    if (rawData.length && rawData[0].length) {
      rawTarget.getRange(1, 1, rawData.length, rawData[0].length).setValues(rawData);
    }
  } finally {
    Drive.Files.remove(tempFile.id);
  }
  return result;
}

function resortDateSheetsNow() {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const before = ss.getSheets().filter(sh => DATE_RE.test(sh.getName())).map(sh => sh.getName());
  Logger.log('정리 전 일자 시트 탭 순서(' + before.length + '개): ' + JSON.stringify(before));

  const dateSheets = ss.getSheets().filter(sh => DATE_RE.test(sh.getName()));
  dateSheets.sort((a, b) => dateKeyOf(a.getName()) - dateKeyOf(b.getName()));
  dateSheets.forEach(sh => {
    ss.setActiveSheet(sh);
    ss.moveActiveSheet(ss.getNumSheets());
  });

  const after = ss.getSheets().filter(sh => DATE_RE.test(sh.getName())).map(sh => sh.getName());
  Logger.log('정리 후 일자 시트 탭 순서(날짜순, ' + after.length + '개): ' + JSON.stringify(after));
}

function resortContainerTrackDateSheetsNow() {
  const ss = getOrCreateContainerTrackSpreadsheet_();
  const before = ss.getSheets().filter(sh => DATE_RE.test(sh.getName())).map(sh => sh.getName());
  Logger.log('정리 전 일자 시트 탭 순서(' + before.length + '개): ' + JSON.stringify(before));

  const dateSheets = ss.getSheets().filter(sh => DATE_RE.test(sh.getName()));
  dateSheets.sort((a, b) => dateKeyOf(a.getName()) - dateKeyOf(b.getName()));
  dateSheets.forEach(sh => {
    ss.setActiveSheet(sh);
    ss.moveActiveSheet(ss.getNumSheets());
  });

  const after = ss.getSheets().filter(sh => DATE_RE.test(sh.getName())).map(sh => sh.getName());
  Logger.log('정리 후 일자 시트 탭 순서(날짜순, ' + after.length + '개): ' + JSON.stringify(after));
}


/* ═════════ [2026-11-06] 화면용 저장본(스냅샷) ═════════
 *  업데이트 버튼 · 매일 정해진 시각에 화면에 필요한 데이터를 한 번 계산해 드라이브 파일(JSON)로 저장해 두고,
 *  웹앱을 열면(누가 열든) 이 저장본만 읽어 바로 띄운다. 저장본이 없거나 깨졌으면 예전처럼 시트를 직접 읽는다.
 *  - 원장·추적·생산현황: getLedgerFresh_()   - 물류비·물동량·SCFI: buildLogisticsDashboard_()
 *  - 처음 한 번 setupWebSnapshotTriggers() 실행 → 매일 08:30 · 12:30 · 19:30 자동 갱신 */
const SNAP_FILE_NAMES = { ledger: 'SCM웹앱_저장본_원장.json', logi: 'SCM웹앱_저장본_물류비.json' };
/* [2026-11-09] 메모리 캐시: gzip 압축 → base64 → 90KB 조각으로 나눠 저장 (값 1개 최대 100KB, 최대 6시간 보관).
 *  저장본을 만들 때 같이 넣고, 읽을 때 캐시 → 없으면 드라이브 파일 → 다시 캐시에 넣음 */
const SNAP_CACHE_SEC = 21600, SNAP_CHUNK = 90000;
function snapCachePut_(key, json) {
  try {
    const b64 = Utilities.base64Encode(Utilities.gzip(Utilities.newBlob(json, 'application/json')).getBytes());
    const n = Math.ceil(b64.length / SNAP_CHUNK), o = {};
    for (let i = 0; i < n; i++) o['snap_' + key + '_' + i] = b64.substr(i * SNAP_CHUNK, SNAP_CHUNK);
    if (n > 900) return false;   // 너무 크면 캐시는 건너뜀 (드라이브 파일로)
    const c = CacheService.getScriptCache();
    c.putAll(o, SNAP_CACHE_SEC);
    c.put('snap_' + key + '_n', String(n), SNAP_CACHE_SEC);
    return true;
  } catch (e) { Logger.log('저장본 캐시 넣기 실패(' + key + '): ' + e.message); return false; }
}
function snapCacheGet_(key) {
  try {
    const c = CacheService.getScriptCache(), n = Number(c.get('snap_' + key + '_n'));
    if (!n) return null;
    const keys = []; for (let i = 0; i < n; i++) keys.push('snap_' + key + '_' + i);
    const got = c.getAll(keys);
    if (keys.some(k => !got[k])) return null;
    const blob = Utilities.newBlob(Utilities.base64Decode(keys.map(k => got[k]).join('')), 'application/x-gzip');
    return Utilities.ungzip(blob).getDataAsString('UTF-8');
  } catch (e) { return null; }
}
function snapSave_(key, data) {
  const props = PropertiesService.getScriptProperties(), pk = 'SNAP_FILE_ID_' + key;
  const json = typeof data === 'string' ? data : JSON.stringify(data);
  snapCachePut_(key, json);
  let f = null;
  const id = props.getProperty(pk);
  if (id) { try { f = DriveApp.getFileById(id); if (f.isTrashed()) f = null; } catch (e) { f = null; } }
  if (f) f.setContent(json);
  else { f = DriveApp.createFile(SNAP_FILE_NAMES[key], json, MimeType.PLAIN_TEXT); props.setProperty(pk, f.getId()); }
  return json.length;
}
function snapLoad_(key) {
  const hit = snapCacheGet_(key);
  if (hit) return hit;
  try {
    const id = PropertiesService.getScriptProperties().getProperty('SNAP_FILE_ID_' + key);
    if (!id) return null;
    const f = DriveApp.getFileById(id);
    if (f.isTrashed()) return null;
    const json = f.getBlob().getDataAsString();
    snapCachePut_(key, json);   // 다음 사람은 캐시에서
    return json;
  } catch (e) { return null; }
}
/** 웹앱용: 원장 저장본을 JSON 문자열 그대로 (객체로 바꿔 보내는 것보다 빠르고, 브라우저 저장본과 같은지 바로 비교 가능) */
function getLedgerJson() {
  const s = snapLoad_('ledger');
  // [2026-11-12] 예전 형식 저장본(바이어명·출하 건·법인 구분 없음)이면 쓰지 않고 새로 만든다
  if (s && s.indexOf('"snapVer":12') !== -1) return s;
  const fresh = JSON.stringify(getLedgerFresh_());
  try { snapSave_('ledger', fresh); } catch (e) { Logger.log('원장 저장본 저장 실패: ' + e); }
  return fresh;
}
/** 확인용: 저장본 읽기 속도 — 캐시 / 드라이브 */
function debugSnapSpeed() {
  ['ledger', 'logi'].forEach(k => {
    let t = Date.now(); const a = snapCacheGet_(k); const tc = Date.now() - t;
    t = Date.now(); let b = null;
    try { const id = PropertiesService.getScriptProperties().getProperty('SNAP_FILE_ID_' + k); if (id) b = DriveApp.getFileById(id).getBlob().getDataAsString(); } catch (e) {}
    const td = Date.now() - t;
    Logger.log('%s: 캐시 %s (%sms) · 드라이브 %s (%sms)', k, a ? Math.round(a.length / 1024) + 'KB' : '없음', tc, b ? Math.round(b.length / 1024) + 'KB' : '없음', td);
  });
}
/** 저장본 다시 만들기 — 업데이트 버튼(updateAllNow) 끝과 자동 실행 때 호출 */
function refreshWebSnapshots() {
  const t0 = Date.now();
  const led = getLedgerFresh_();
  const n1 = snapSave_('ledger', led);
  const t1 = Date.now();
  let n2 = 0, logiMsg = '';
  try { n2 = snapSave_('logi', JSON.stringify(buildLogisticsDashboard_())); } catch (e) { logiMsg = ' (물류비 저장본 실패: ' + e.message + ')'; }
  const t2 = Date.now();
  healthMark_('refreshWebSnapshots');
  const msg = '갱신 완료 · 원장/추적/생산 ' + ((t1 - t0) / 1000).toFixed(1) + '초 · 물류비/SCFI ' + ((t2 - t1) / 1000).toFixed(1) + '초' + logiMsg;
  Logger.log(msg + ' · 크기 ' + Math.round(n1 / 1024) + 'KB + ' + Math.round(n2 / 1024) + 'KB');
  return msg;
}
/** 웹앱이 부르는 함수 — 저장본이 있으면 바로, 없으면 직접 계산 후 저장 */
function getLedger() {
  const s = snapLoad_('ledger');
  if (s) { try { const o = JSON.parse(s); o.fromSnapshot = true; return o; } catch (e) { Logger.log('원장 저장본 읽기 실패: ' + e); } }
  const fresh = getLedgerFresh_();
  try { snapSave_('ledger', fresh); } catch (e) { Logger.log('원장 저장본 저장 실패: ' + e); }
  return fresh;
}
function setupWebSnapshotTriggers() {
  ScriptApp.getProjectTriggers().forEach(t => { if (t.getHandlerFunction() === 'refreshWebSnapshots') ScriptApp.deleteTrigger(t); });
  [8, 12, 19].forEach(h => ScriptApp.newTrigger('refreshWebSnapshots').timeBased().everyDays(1).atHour(h).nearMinute(30).create());
  Logger.log('화면 저장본 자동 갱신: 매일 08:30 · 12:30 · 19:30 (분은 ±15분 오차)');
}
/** 속도 확인용 — 저장본을 읽는 시간과 직접 계산하는 시간을 로그로 비교 */
function debugLoadTiming() {
  let t = Date.now();
  const a = snapLoad_('ledger'), b = snapLoad_('logi');
  Logger.log('저장본 읽기: ' + ((Date.now() - t) / 1000).toFixed(2) + '초 (원장 ' + (a ? Math.round(a.length / 1024) + 'KB' : '없음') + ', 물류비 ' + (b ? Math.round(b.length / 1024) + 'KB' : '없음') + ')');
  t = Date.now(); getLedgerFresh_(); Logger.log('원장·추적·생산 직접 계산: ' + ((Date.now() - t) / 1000).toFixed(1) + '초');
  t = Date.now(); buildLogisticsDashboard_(); Logger.log('물류비·SCFI 직접 계산: ' + ((Date.now() - t) / 1000).toFixed(1) + '초');
}


/* [2026-11-06] 관리자(나)만 보이는 기능용 — "확인할 것" 팝업 등.
 *  웹앱이 "나(소유자)"로 실행되므로 보는 사람 이메일은 Session.getActiveUser()로 확인 (같은 회사 도메인) */
const ADMIN_EMAILS = ['toytown72@coway.com'];
function getViewerInfo() {
  let email = '';
  try { email = String(Session.getActiveUser().getEmail() || '').toLowerCase(); } catch (e) {}
  return { isAdmin: ADMIN_EMAILS.indexOf(email) !== -1 };
}


/* ═════════ [2026-11-06] 신탄진(신탄지) CY 보관 현황 ═════════
 *  새 시트는 만들지 않는다. 이미 있는 두 곳을 맞춰서 계산한다.
 *   1) 명재완님 출하 파일(동기화 시트 일자 탭): 포트 칸에 "인도네시아 법인 / SNKO010261002325"처럼
 *      보관 부킹번호가 적힌 컨테이너 = CY로 들어간 컨테이너 → 컨테이너번호·품목·수량·PO·SO
 *   2) 신지혜님 "…_신탄지 CY" 메일(부킹별 최신 메일 = 누적표): CRD(입고일)별 대수, DOC(서류마감), 국가
 *      + 한솔 "반영완료" 회신의 선명/ETD/ETA(읽히면)
 *   3) CY에서 나감 = 포워더 트래킹에 그 컨테이너 ATD(출항일)가 생김
 *  확인: debugCyStorage() 실행 → 로그 */
const CY_MAIL_QUERY = 'subject:(신탄지 OR 신탄진) subject:CY newer_than:200d';
const CY_COUNTRY_ALIAS = { '인니': '인도네시아', '말련': '말레이시아', '태국': '태국', '미국': '미국', '일본': '일본', '베트남': '베트남' };
const CY_BK_RE = /[A-Z]{4}\d{9,}/g;   // 보관 부킹번호 (컨테이너번호 4+7자리와 구분: 숫자 9자리 이상)

function cyYmd_(d) { return Utilities.formatDate(d, 'Asia/Seoul', 'yyyy-MM-dd'); }
function cyDays_(fromYmd, toYmd) {
  const a = new Date(fromYmd + 'T00:00:00'), b = new Date(toYmd + 'T00:00:00');
  return Math.round((b - a) / 86400000);
}

/** 신지혜님 메일 → 부킹별 계획 { BK: { bk, country, doc, etd, eta, vessel, plan:[{date,type,n}], total, mailDate, subject } } */
var CY_ALL_BKS_ = {};
function readCyMails_() {
  const out = {};
  let threads = [];
  try { threads = GmailApp.search(CY_MAIL_QUERY, 0, 40); } catch (e) { Logger.log('CY 메일 검색 실패: ' + e.message); return out; }
  const msgs = [];
  threads.forEach(t => t.getMessages().forEach(m => msgs.push(m)));
  msgs.sort((a, b) => a.getDate() - b.getDate());   // 오래된 것 → 최신 (최신이 덮어씀)

  msgs.forEach(m => {
    const subj = m.getSubject() || '';
    const bks = subj.match(CY_BK_RE) || [];
    bks.forEach(b => { CY_ALL_BKS_[b] = true; });   // 1차/2차로 나뉜 보관 부킹도 모두 CY로
    let body = m.getPlainBody() || '';
    // 인용된 예전 메일은 빼고 이 메일 본문만
    const cut = body.search(/님이 작성:|-{5,}\s*원본 메일|-----Original Message|From: .*\n/);
    if (cut > 0) body = body.slice(0, cut);
    const bodyBks = body.match(CY_BK_RE) || [];
    const bk = bks.length ? bks[bks.length - 1] : (bodyBks[0] || '');
    if (!bk) return;
    const cm = subj.match(/\[([^\]]+)\]/);
    const countryRaw = cm ? cm[1].trim() : '';
    const e = out[bk] = out[bk] || { bk: bk, country: CY_COUNTRY_ALIAS[countryRaw] || countryRaw, plan: null, doc: '', etd: '', eta: '', vessel: '', mailDate: '', subject: '' };
    if (countryRaw && !e.country) e.country = CY_COUNTRY_ALIAS[countryRaw] || countryRaw;
    const from = String(m.getFrom() || '').toLowerCase();
    const mailDate = cyYmd_(m.getDate());

    // 표: "… 2026-10-12  40HC  1" (CRD · TYPE · VOLUME)
    const plan = [];
    const re = /(20\d{2}-\d{2}-\d{2})\s+(\d{2}\s?[A-Z]{2})\s+(\d{1,3})(?![\d\-\/])/g;
    let x;
    while ((x = re.exec(body)) !== null) plan.push({ date: x[1], type: x[2].replace(/\s/g, ''), n: Number(x[3]) });
    const docM = body.match(/VOLUME[\s\S]{0,200}?(20\d{2}-\d{2}-\d{2})/);
    if (plan.length && from.indexOf('@coway.com') !== -1) {   // 우리(신지혜님) 메일의 표가 기준
      e.plan = plan; e.mailDate = mailDate; e.subject = subj;
      if (docM) e.doc = docM[1];
    }
    // 한솔 회신: "HEUNG-A BANGKOK / 2615S  12/24  14  12/31  1/11"
    const vm = body.match(/([A-Z][A-Z0-9 .\-]{2,40}\/\s*[0-9A-Z]{3,6})\s+(\d{1,2}\/\d{1,2})\s+(\d{1,3})\s+(\d{1,2}\/\d{1,2})\s+(\d{1,2}\/\d{1,2})/);
    if (vm) {
      const docY = Number((e.doc || mailDate).slice(0, 4)), docMo = Number((e.doc || mailDate).slice(5, 7));
      const toYmd = md => { const p = md.split('/'); let y = docY; if (Number(p[0]) < docMo - 6) y++; return y + '-' + ('0' + p[0]).slice(-2) + '-' + ('0' + p[1]).slice(-2); };
      e.vessel = vm[1].replace(/\s+/g, ' ').trim(); e.etd = toYmd(vm[4]); e.eta = toYmd(vm[5]);
    }
  });
  Object.keys(out).forEach(k => {
    const e = out[k];
    if (!e.plan) { delete out[k]; return; }   // 표가 없는(취소만 있는) 부킹은 빼기
    e.total = e.plan.reduce((s, p) => s + p.n, 0);
  });
  return out;
}

function getCyStorage_(trackingRecords) {
  const today = cyYmd_(new Date());
  const mails = readCyMails_();
  const mailBks = Object.keys(mails);
  // CY로 보는 부킹: 신탄진 CY 메일 제목의 부킹(1차·2차 모두) + [부킹스케줄] 탭 구분 "보관"
  const cyBks = Object.assign({}, CY_ALL_BKS_);
  mailBks.forEach(b => { cyBks[b] = true; });
  try { const sc = readBookingSchedule_(); Object.keys(sc).forEach(k => { if (sc[k].kind === '보관') cyBks[k] = true; }); } catch (e) {}
  const cyBkList = Object.keys(cyBks);
  const trackList = trackListByCntr_(trackingRecords);   // 컨테이너 번호 재사용 대비: 입고일 뒤 항차만

  // 1) 명재완님 파일: 보관 부킹번호가 포트 칸에 적힌 컨테이너
  const containers = [];
  const ss = getOrCreateContainerTrackSpreadsheet_();
  ss.getSheets().forEach(sh => {
    const name = sh.getName();
    if (!DATE_RE.test(name) || !isRecentDateTab_(name, 200)) return;
    const mm = name.match(/^(\d+)월(\d+)일$/);
    const y = inferLedgerTabYear_(name, new Date());
    const tabYmd = y + '-' + ('0' + mm[1]).slice(-2) + '-' + ('0' + mm[2]).slice(-2);
    if (tabYmd > today) return;   // 내일 이후 탭은 배차 계획(아직 부킹번호 없음) → 메일 쪽 "입고 예정"으로
    const v = sheetValsMemo_(sh);
    let cur = null;
    for (let r = 0; r < v.length; r++) {
      const row = v[r];
      if (String(row[1]).trim() === '컨테이너' || String(row[0]).trim() === '플랜트') { cur = null; continue; }
      if (String(row[0]).trim() === '') { cur = null; continue; }   // 블록 밖(아래 요약표 등)
      if (String(row[1]).trim() !== '') {   // 새 컨테이너 시작 줄
        const portCell = String(row[3] || '');
        const bks = portCell.match(CY_BK_RE) || [];
        const bk = bks.find(b => !cyBkList.length || cyBkList.indexOf(b) !== -1) || (/보관|신탄/.test(portCell) ? (bks[0] || '보관') : '');
        cur = null;
        if (bk) {
          let cntr = '';
          for (let c = 0; c < row.length; c++) { const s = String(row[c] || '').trim(); if (CNTR_ID_RE.test(s)) { cntr = s; break; } }
          const d = row[2] instanceof Date ? cyYmd_(row[2]) : tabYmd;
          cur = { bk: bk, country: portCell.split(/\n/)[0].replace(/\s*법인\s*$/, '').trim(), date: d, type: String(row[1]).trim(),
                  cntr: cntr, items: [], qty: 0, tab: name };
          containers.push(cur);
        }
      }
      if (cur && row[6] !== '' && row[6] !== null) {
        const qty = Number(row[9]) || 0;
        cur.items.push({ code: String(row[6]).trim(), name: String(row[7] || '').trim(), qty: qty,
                         po: String(row[4] || '').trim(), so: String(row[12] || '').trim() });
        cur.qty += qty;
      }
    }
  });

  // 2) 상태: 트래킹 ATD 있으면 출항(=CY 반출), 아니면 보관 중
  containers.forEach(c => {
    const t = c.cntr ? pickTrackForShip_(trackList[c.cntr], c.date) : null;
    const atd = t && t.atd ? (t.atd instanceof Date ? cyYmd_(t.atd) : String(t.atd).slice(0, 10)) : '';
    c.atd = atd && atd <= today ? atd : '';
    c.status = c.atd ? 'out' : 'in';
    c.days = cyDays_(c.date, c.atd || today);
    c.tracked = !!t;
    const m = mails[c.bk];
    if (m && !c.country) c.country = m.country;
  });
  containers.sort((a, b) => a.date.localeCompare(b.date) || a.cntr.localeCompare(b.cntr));

  // 2-1) [2026-11-12] CY에서 나가는 일정(선적): 포워더 부킹 메일의 보관 부킹 → 선명·서류마감·ETD·ETA
  //      출하 파일에는 처음 부킹번호만 적혀 있으므로, 그 부킹(또는 그 부킹에서 분할된 부킹) 중 "입고일"이 들어 있는 부킹으로 연결
  let sched = {};
  try { sched = readBookingSchedule_(); } catch (e) {}
  const keepList = Object.keys(sched).map(k => sched[k]).filter(b => b.kind === '보관');
  const outOf = c => {
    const fam = keepList.filter(b => b.bk === bkNorm_(c.bk) || b.prev === bkNorm_(c.bk));
    return fam.find(b => b.dates.indexOf(c.date) !== -1) || fam.find(b => b.bk === bkNorm_(c.bk)) || null;
  };
  containers.forEach(c => {
    const b = outOf(c);
    if (!b) return;
    c.outBk = b.bk; c.outVessel = b.vessel; c.outDoc = b.doc; c.outEtd = b.lastEtd || b.firstEtd; c.outEta = b.lastEta || b.firstEta;
    c.outChanged = !!(b.firstEtd && b.lastEtd && b.firstEtd !== b.lastEtd);
  });
  const shipPlan = keepList.filter(b => cyBks[b.bk] || (b.prev && cyBks[b.prev]) || containers.some(c => c.outBk === b.bk)).map(b => {
    const mine = containers.filter(c => c.outBk === b.bk);
    const planned = Object.keys(b.counts).reduce((x, d) => x + b.counts[d], 0);
    return { bk: b.bk, prev: b.prev || '', pod: b.pod, vessel: b.vessel, doc: b.doc, etd: b.lastEtd || b.firstEtd, eta: b.lastEta || b.firstEta,
      firstEtd: b.firstEtd, planned: planned, dates: b.dates.slice().sort(), inCy: mine.filter(c => c.status === 'in').length,
      out: mine.filter(c => c.status === 'out').length, qty: mine.reduce((x, c) => x + c.qty, 0),
      country: (mine[0] && mine[0].country) || '' };
  }).sort((a, b) => (a.etd || '9').localeCompare(b.etd || '9'));

  // 3) 메일 계획과 맞추기: 날짜별 메일 대수 vs 파일 대수
  const bookings = mailBks.map(k => {
    const m = mails[k];
    const byDate = {};
    m.plan.forEach(p => { byDate[p.date] = (byDate[p.date] || 0) + p.n; });
    const fileByDate = {};
    containers.filter(c => c.bk === k).forEach(c => { fileByDate[c.date] = (fileByDate[c.date] || 0) + 1; });
    const upcoming = [], diffs = [];
    Object.keys(byDate).sort().forEach(d => {
      if (d > today) upcoming.push({ date: d, n: byDate[d] });
      else if ((fileByDate[d] || 0) !== byDate[d]) diffs.push({ date: d, mail: byDate[d], file: fileByDate[d] || 0 });
    });
    return { bk: k, country: m.country, doc: m.doc, etd: m.etd, eta: m.eta, vessel: m.vessel, total: m.total,
             mailDate: m.mailDate, subject: m.subject, upcoming: upcoming, diffs: diffs };
  }).sort((a, b) => (b.mailDate || '').localeCompare(a.mailDate || ''));

  return { today: today, containers: containers, bookings: bookings, shipPlan: shipPlan,
    place: { name: 'CY(Container Yard)', addr: '대전 대덕구 평촌1길 84', lat: 36.4402, lng: 127.4314 } };
}

/** 확인용: 신탄진 CY 보관 계산 결과를 로그로 */
function debugCyStorage() {
  const r = getCyStorage_(getTrackingRecords_());
  r.bookings.forEach(b => Logger.log('[메일] ' + b.bk + ' ' + b.country + ' 총 ' + b.total + '대 · DOC ' + b.doc + ' · ETD ' + (b.etd || '?') +
    ' · 최신 메일 ' + b.mailDate + ' · 입고 예정 ' + JSON.stringify(b.upcoming) + (b.diffs.length ? ' · ⚠메일≠파일 ' + JSON.stringify(b.diffs) : '')));
  const inCy = r.containers.filter(c => c.status === 'in');
  Logger.log('[파일] CY 컨테이너 ' + r.containers.length + '대 (보관 중 ' + inCy.length + ' / 출항 ' + (r.containers.length - inCy.length) + ')');
  r.containers.forEach(c => Logger.log('  ' + c.date + ' ' + c.cntr + ' ' + c.bk + ' ' + c.qty + '대 ' + c.days + '일 ' + c.status + ' · ' +
    c.items.map(i => i.code + ' ' + i.name + ' ' + i.qty).join(' / ')));
}


/* ═════════ [2026-11-06] 부킹 스케줄 (배차 요청 · 부킹 확정 메일) → 생산현황 ETD/ETA ═════════
 *  읽는 메일: 본문에 "PIC LINER BKGNO POL POD VESSEL DOC T/T ETD ETA … 출하일 반입지" 표가 있는 메일 전부
 *            (신지혜님 CFM/UPDATE, 허지현님 배차 요청 · 한솔 "반영완료" 회신, 신탄진 CY 메일 등 — 보낸 사람 무관)
 *  쌓는 곳: 원장 시트 [부킹스케줄] 탭 — 부킹번호 1줄. "최초 ETD/ETA"는 처음 본 값 그대로(덮어쓰지 않음, 시트에서 고치면 그 값 유지),
 *           "최신 ETD/ETA"는 더 최근 메일 값으로 갱신. "(보관부킹)" 또는 출하일 "(보관)"이면 구분 = 보관(신탄진 CY)
 *  생산현황 규칙(applyBookingSchedule_):
 *    ① 트래킹에 실제 출항(ATD)이 있으면 → 출항일 = ATD, 도착일 = 트래킹 ATA › Revised › Original ETA
 *    ② 아직 ETD 전(오늘 ≤ 최초 ETD) → 부킹 메일의 최초 ETD / ETA  (화면 "부킹" 표시)
 *    ③ ETD가 지났는데 출항 확인 안 됨 → 미출항 +N일, 도착일은 트래킹 Revised/Original ETA (없으면 최신 부킹 ETA)
 *  자동 실행: importTrackingReportsNow(매일 07·18시) 때 최근 10일 메일. 처음 한 번: backfillBookingSchedule() (최근 150일) */
const BOOKING_SHEET = '부킹스케줄';
const BOOKING_HEAD = ['부킹번호', '구분', 'PIC', '선사', 'POL', 'POD', '선명', '서류마감', '최초 ETD', '최초 ETA', '최신 ETD', '최신 ETA',
  '20FT', '40FT', '출하일별 대수', '반입지', '최초 메일', '최신 메일', '메일 제목', '분할 전 부킹', '요청자 메일'];   // [2026-11-18] 요청자 = 서류마감 알림 받는 사람
const BOOKING_QUERY = '(BKGNO OR "BKG NO" OR (("Booking No" OR 부킹내역 OR 배차) (ETD OR "POD ETA")))';   // 한솔형 + 글로비스형(이은별님 미국 부킹내역)

function bkNorm_(s) { return String(s || '').toUpperCase().replace(/[^A-Z0-9]/g, ''); }
function bkTxt_(html) {
  return String(html || '').replace(/<br\s*\/?>/gi, '\n').replace(/<\/(p|div)>/gi, '\n').replace(/<[^>]+>/g, '')
    .replace(/&nbsp;/g, ' ').replace(/&amp;/g, '&').replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&#39;/g, "'").replace(/&quot;/g, '"')
    .replace(/[ \t ]+/g, ' ').replace(/\s*\n\s*/g, '\n').trim();
}
/** "9/15", "9/15(화)", "2026-09-15" → yyyy-MM-dd (연도 없으면 메일 날짜 기준으로 가까운 해) */
function bkDate_(s, mailYmd) {
  s = String(s || '');
  // 일정 변경 표기 "11/18 > 11/20", "11/18 → 11/20", "11/18 -> 11/20" → 바뀐 값(마지막)
  const chg = s.split(/\s*(?:->|=>|>|→|➡|▶)\s*/).filter(x => /\d{1,2}\s*\/\s*\d{1,2}|20\d{2}[-.\/]\d/.test(x));
  if (chg.length > 1) s = chg[chg.length - 1];
  let m = s.match(/(20\d{2})[-.\/](\d{1,2})[-.\/](\d{1,2})/);
  if (m) return m[1] + '-' + ('0' + m[2]).slice(-2) + '-' + ('0' + m[3]).slice(-2);
  m = s.match(/(\d{1,2})\s*\/\s*(\d{1,2})/);
  if (!m) return '';
  const my = Number(mailYmd.slice(0, 4)), mm = Number(mailYmd.slice(5, 7)), mo = Number(m[1]);
  if (mo < 1 || mo > 12) return '';
  let y = my;
  if (mo < mm - 6) y++; else if (mo > mm + 6) y--;
  return y + '-' + ('0' + mo).slice(-2) + '-' + ('0' + m[2]).slice(-2);
}
/** 출하일 칸: "9/3 -2대 (보관)\n9/4 -2대" → [{date, n, cy}] */
function bkShipList_(s, mailYmd) {
  // [2026-11-18] 꼬리표 "(보관)" "(인천)" 를 모두 읽는다 — 예: "11/16 -1대 (인천)" = 인천공장 출하분
  const out = [], re = /(\d{1,2}\s*\/\s*\d{1,2})\s*-\s*(\d+)\s*대((?:\s*\([^)\n]*\))*)/g;
  let x;
  while ((x = re.exec(String(s || ''))) !== null) out.push({ date: bkDate_(x[1], mailYmd), n: Number(x[2]), cy: /보관/.test(x[3] || ''), inc: /인천/.test(x[3] || '') });
  return out;
}
/** [2026-11-17] 배차요청·반영완료 메일 위쪽 요약표(세로형)의 부킹 변경 — 열마다 PLANT·작업일·볼륨·수량·BOOKING NO.
 *  예: "KOTA | PLANT 유구 | 작업일 11월 16일 | 볼륨 40HQ | 수량 1 | BOOKING NO. 005GX37792 > 005GX40148"
 *  반환: [{ from, to, date, n }] (BOOKING NO. 칸에 화살표·">" 가 있는 열만) */
function bkChangesFromHtml_(html, mailYmd) {
  const out = [];
  (String(html || '').match(/<table[\s\S]*?<\/table>/gi) || []).forEach(tb => {
    const g = fexTableGrid_(tb);
    const rowOf = re => g.find(r => re.test(String(r[0] || '').replace(/\s+/g, ' ').trim()));
    const work = rowOf(/^작업일/), qty = rowOf(/^수량/), bkr = rowOf(/^BOOKING\s*NO/i);
    if (!work || !bkr) return;
    for (let j = 1; j < bkr.length; j++) {
      const cell = String(bkr[j] || '');
      const parts = cell.split(/->|=>|→|➡|▶|>/).map(x => (x.match(/[A-Z0-9]{8,20}/i) || [''])[0].toUpperCase()).filter(Boolean);
      if (parts.length < 2) continue;
      const wm = String(work[j] || '').match(/(\d{1,2})\s*월\s*(\d{1,2})\s*일/) || String(work[j] || '').match(/(\d{1,2})\s*\/\s*(\d{1,2})/);
      out.push({ from: bkNorm_(parts[0]), to: bkNorm_(parts[parts.length - 1]), date: wm ? bkDate_(wm[1] + '/' + wm[2], mailYmd) : '', n: Number(String(qty && qty[j] || '').replace(/\D/g, '')) || 1 });
    }
  });
  return out;
}
/** HTML 본문에서 부킹 표 줄 뽑기 */
function bkRowsFromHtml_(html, mailYmd) {
  const rows = [];
  const trs = String(html || '').split(/<tr[\s>]/i).slice(1);
  let H = null;
  trs.forEach(tr => {
    const cells = tr.split(/<\/tr>/i)[0].split(/<t[dh](?=[\s>])/i).slice(1).map(c => bkTxt_('<x' + c));
    const joined = cells.join(' | ');
    // 머리글: 한솔형(PIC LINER BKGNO … 출하일 반입지) / 글로비스형(SHIPPER POL POD FDS 서류마감 ETD POD ETA LINER VESSEL/VOY 20' 40H Booking No 반입 배차)
    if (/BKG\s*NO|BOOKING\s*NO/i.test(joined) && /ETD/i.test(joined) && /ETA/i.test(joined)) {
      const f = re => cells.findIndex(c => re.test(c));
      let pod = f(/^POD$/i); if (pod === -1) pod = f(/^POD(?!\s*ETA)/i);
      let eta = f(/^ETA/i); if (eta === -1) eta = f(/POD\s*ETA|ETA/i);
      const ship = f(/출하일/);
      H = { pic: f(/^PIC|^SHIPPER/i), liner: f(/LINER/i), bk: f(/BKG|BOOKING\s*NO/i), pol: f(/^POL/i), pod: pod, vessel: f(/VESSEL/i), doc: f(/DOC|서류\s*마감/i),
            etd: f(/^ETD/i), eta: eta, f20: f(/^20/i), f40: f(/^40/i), from: f(/출하지/), ship: ship,
            work: ship === -1 ? f(/배차|작업일/) : -1, cy: f(/반입/) };
      return;
    }
    if (!H || H.bk === -1 || H.etd === -1) return;
    const g = i => (i === -1 || i >= cells.length) ? '' : cells[i];
    // [2026-11-12] 부킹 칸이 "SNKO…2325 -> SNKO…4135 (보관부킹1-2차)" 처럼 분할·변경이면 화살표 뒤가 새 부킹, 앞은 "분할 전 부킹"
    const bkCell = g(H.bk);
    let bkPart = bkCell, prevBk = '';
    const arrow = bkCell.split(/->|=>|→|➡|▶|\s>\s|>/);   // [2026-11-17] "005GX37792 > 005GX40148" 도
    if (arrow.length > 1 && /[A-Z0-9]{8,20}/.test(arrow[arrow.length - 1])) {
      bkPart = arrow[arrow.length - 1];
      const pm = arrow[0].match(/[A-Z0-9]{8,20}/g);
      prevBk = pm ? bkNorm_(pm[0]) : '';
    }
    const bks = bkPart.match(/[A-Z0-9]{8,20}/g);
    if (!bks) return;
    const etd = bkDate_(g(H.etd), mailYmd), eta = bkDate_(g(H.eta), mailYmd);
    if (!etd && !eta) return;
    let ship = bkShipList_(g(H.ship), mailYmd);
    if (!ship.length && H.work !== -1) {
      // 글로비스형: 한 줄 = 컨테이너 1대(40H/20' 수량), "배차" 칸(공장) 옆 칸이 작업일 "11/03(화)"
      const wd = [g(H.work), g(H.work + 1), g(H.work + 2)].map(c => bkDate_(c, mailYmd)).find(Boolean);
      const n = (Number(g(H.f40)) || 0) + (Number(g(H.f20)) || 0) || 1;
      if (wd) ship = [{ date: wd, n: n, cy: false }];
    }
    rows.push({ bk: bkNorm_(bks[0]), keep: /보관/.test(bkCell), pic: g(H.pic), liner: g(H.liner), pol: g(H.pol), pod: g(H.pod),
      vessel: g(H.vessel), doc: bkDate_(g(H.doc), mailYmd), etd: etd, eta: eta, f20: g(H.f20), f40: g(H.f40),
      ship: ship, cyName: g(H.cy), prev: prevBk });
  });
  // 같은 부킹이 여러 줄(컨테이너별)이면 한 줄로 합치기 — 작업일별 대수 합산
  //   [2026-11-24] 한 부킹에 구분(글로비스 SHIPPER 칸: 시판(LA)·방판(LA) …)이 섞이면 "시판(LA) 2 / 방판(LA) 1" 처럼 구분별 대수를 같이
  const by = {}, out = [];
  const units = r => r.ship.reduce((a, s) => a + (Number(s.n) || 0), 0) || (Number(r.f40) || 0) + (Number(r.f20) || 0) || 1;
  rows.forEach(r => {
    const e = by[r.bk];
    if (!e) { by[r.bk] = r; r._pics = {}; if (r.pic) r._pics[r.pic] = units(r); out.push(r); return; }
    if (r.pic) e._pics[r.pic] = (e._pics[r.pic] || 0) + units(r);
    r.ship.forEach(s => {
      const hit = e.ship.find(x => x.date === s.date && !!x.inc === !!s.inc);
      if (hit) hit.n += s.n; else e.ship.push(s);
    });
    e.keep = e.keep || r.keep;
    e.f40 = String((Number(e.f40) || 0) + (Number(r.f40) || 0) || e.f40);
    e.f20 = String((Number(e.f20) || 0) + (Number(r.f20) || 0) || e.f20);
  });
  out.forEach(r => {
    r.ship.sort((a, b) => a.date.localeCompare(b.date));
    const ks = Object.keys(r._pics || {});
    if (ks.length > 1) r.pic = ks.map(k => k + ' ' + r._pics[k]).join(' / ');
    delete r._pics;
  });
  return out;
}
/** HTML 표로 못 읽으면 일반 텍스트(탭 구분)로 한 번 더 */
function bkRowsFromPlain_(plain, mailYmd) {
  const rows = [];
  const re = /(?:^|\n)([^\t\n]{1,15})\t([A-Z][A-Z .\-]{1,20})\t\s*([A-Z0-9]{8,20})\s*(\(보관부킹\))?\s*\t\s*([A-Z][A-Z .\-]*?)\s*\t\s*([A-Z][A-Z .\-]*?)\s*\t\s*([^\t\n]*?)\s*\t\s*(\d{1,2}\/\d{1,2})[^\t\n]*\t\s*(\d{1,3})\s*\t\s*(\d{1,2}\/\d{1,2})\s*\t\s*(\d{1,2}\/\d{1,2})/g;
  const hits = [];
  let x;
  while ((x = re.exec(plain)) !== null) hits.push({ x: x, end: re.lastIndex });
  hits.forEach((h, i) => {
    const x = h.x, tail = plain.slice(h.end, i + 1 < hits.length ? hits[i + 1].x.index : h.end + 400);
    rows.push({ bk: bkNorm_(x[3]), keep: !!x[4], pic: x[1].trim(), liner: x[2].trim(), pol: x[5], pod: x[6], vessel: x[7].trim(),
      doc: bkDate_(x[8], mailYmd), etd: bkDate_(x[10], mailYmd), eta: bkDate_(x[11], mailYmd), f20: '', f40: '',
      ship: bkShipList_(tail.split(/감사합니다|Thanks|-{5,}/)[0], mailYmd), cyName: '' });
  });
  return rows;
}

/** 메일을 읽어 [부킹스케줄] 탭에 반영. days = 최근 며칠 메일 */
function updateBookingSchedule(days) {
  days = days || 10;
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  let sh = ss.getSheetByName(BOOKING_SHEET);
  if (!sh) {
    sh = ss.insertSheet(BOOKING_SHEET);
    sh.getRange(1, 1, 1, BOOKING_HEAD.length).setValues([BOOKING_HEAD]).setFontWeight('bold');
    sh.setFrozenRows(1);
  }
  if (sh.getMaxColumns() < BOOKING_HEAD.length) sh.insertColumnsAfter(sh.getMaxColumns(), BOOKING_HEAD.length - sh.getMaxColumns());
  sh.getRange(1, 1, 1, BOOKING_HEAD.length).setValues([BOOKING_HEAD]).setFontWeight('bold');   // 머리글(새 열 "분할 전 부킹" 포함)
  sh.getRange(1, 1, Math.max(sh.getMaxRows(), 500), BOOKING_HEAD.length).setNumberFormat('@');
  const last = sh.getLastRow();
  const vals = last > 1 ? sh.getRange(2, 1, last - 1, BOOKING_HEAD.length).getValues().map(r => r.map(c => c instanceof Date ? cyYmd_(c) : String(c))) : [];
  const idx = {};
  vals.forEach((r, i) => { if (r[0]) idx[bkNorm_(r[0])] = i; });

  let threads = [];
  try { threads = GmailApp.search(BOOKING_QUERY + ' newer_than:' + days + 'd', 0, 300); } catch (e) { return { message: '부킹 메일 검색 실패: ' + e.message }; }
  const msgs = [];
  threads.forEach(t => t.getMessages().forEach(m => msgs.push(m)));
  msgs.sort((a, b) => a.getDate() - b.getDate());
  let added = 0, updated = 0, seenRows = 0;

  const reqOf = {};   // 스레드 → 부킹 요청자(코웨이) 메일
  msgs.forEach(m => {
    const mailYmd = cyYmd_(m.getDate());
    const html = m.getBody() || '';
    const thId = m.getThread().getId();
    if (reqOf[thId] === undefined) { try { reqOf[thId] = bookingRequester_(m.getThread()); } catch (e) { reqOf[thId] = ''; } }
    const reqMail = reqOf[thId];
    // 이 메일 본문(인용 전) / 인용된 예전 메일을 나눔: 최신 값은 본문 것만, 최초 값은 인용까지
    const qi = html.search(/class="gmail_quote|<blockquote|-{5,}\s*원본 메일|-{5,}\s*Original Message|id="divRplyFwdMsg"|gmail_attr/i);
    const parts = qi > 0 ? [{ h: html.slice(0, qi), top: true }, { h: html.slice(qi), top: false }] : [{ h: html, top: true }];
    parts.forEach(p => {
      let rows = bkRowsFromHtml_(p.h, mailYmd);
      if (!rows.length && p.top && /BKG\s*NO/i.test(p.h)) {
        let plain = m.getPlainBody() || '';
        const c = plain.search(/님이 작성:|-{5,}\s*원본 메일|-----Original Message/);
        if (c > 0) plain = plain.slice(0, c);
        rows = bkRowsFromPlain_(plain, mailYmd);
      }
      // [2026-11-17] 요약표의 부킹 변경 (BKGNO 표에 새 부킹이 없을 때만 옛 부킹 정보를 복사해 만든다)
      if (p.top) bkChangesFromHtml_(p.h, mailYmd).forEach(c => {
        if (rows.some(r => r.bk === c.to)) { const r = rows.find(x => x.bk === c.to); if (!r.prev) r.prev = c.from; return; }
        const ia = idx[c.from];
        if (ia === undefined) return;
        const a = vals[ia];
        const moveTxt = (c.date ? c.date + ' ' + c.n : '');
        if (c.date) {   // 옛 부킹의 그 작업일 대수에서 뺌
          let left = c.n;
          a[14] = String(a[14] || '').split(/\s*,\s*/).filter(Boolean).map(t => { const m = t.match(/^(\S+)\s+(\d+)(.*)$/); if (!m || m[1] !== c.date || left <= 0) return t; const k = Math.min(left, +m[2]); left -= k; return +m[2] - k > 0 ? m[1] + ' ' + (+m[2] - k) + m[3] : ''; }).filter(Boolean).join(', ');
        }
        let ib = idx[c.to];
        if (ib === undefined) {
          const b = a.slice(); b[0] = c.to; b[14] = moveTxt; b[16] = mailYmd; b[17] = mailYmd; b[18] = m.getSubject() + ' (요약표 부킹 변경 ' + c.from + ' > ' + c.to + ')'; b[19] = c.from;
          vals.push(b); idx[c.to] = vals.length - 1; added++;
        } else if (!vals[ib][19]) vals[ib][19] = c.from;
        updated++;
      });
      rows.forEach(r => {
        if (!r.bk) return;
        seenRows++;
        const kind = r.keep || (r.ship.length && r.ship.every(s => s.cy)) ? '보관' : /가부킹/.test(r.pic) ? '가부킹' : '부킹';
        const shipTxt = r.ship.map(s => s.date + ' ' + s.n + (s.cy ? '(보관)' : '') + (s.inc ? '(인천)' : '')).join(', ');
        let i = idx[r.bk];
        if (i === undefined) {
          vals.push([r.bk, kind, r.pic, r.liner, r.pol, r.pod, r.vessel, r.doc, r.etd, r.eta, r.etd, r.eta, r.f20, r.f40, shipTxt, r.cyName, mailYmd, mailYmd, m.getSubject(), r.prev || '', reqMail || '']);
          idx[r.bk] = vals.length - 1; added++;
          return;
        }
        const v = vals[i];
        if (!v[20] && reqMail) v[20] = reqMail;
        if (!v[8] && r.etd) v[8] = r.etd;     // 최초 값은 비어 있을 때만
        if (!v[9] && r.eta) v[9] = r.eta;
        if (!p.top) return;                   // 인용된 예전 메일은 최신 값으로 쓰지 않음
        if (mailYmd >= (v[17] || '')) {
          if (v[1] !== '보관') v[1] = kind === '가부킹' && v[1] === '부킹' ? '부킹' : kind;
          if (r.pic && !/가부킹/.test(r.pic)) v[2] = r.pic;
          v[3] = r.liner || v[3]; v[4] = r.pol || v[4]; v[5] = r.pod || v[5]; v[6] = r.vessel || v[6]; v[7] = r.doc || v[7];
          v[10] = r.etd || v[10]; v[11] = r.eta || v[11]; v[12] = r.f20 || v[12]; v[13] = r.f40 || v[13];
          v[14] = shipTxt || v[14]; v[15] = r.cyName || v[15]; v[17] = mailYmd; v[18] = m.getSubject();
          if (r.prev) v[19] = r.prev;
          updated++;
        }
      });
    });
  });
  if (vals.length) sh.getRange(2, 1, vals.length, BOOKING_HEAD.length).setValues(vals);
  return { message: '부킹 스케줄: 메일 ' + msgs.length + '통에서 ' + seenRows + '줄 읽음 → 신규 ' + added + ' · 갱신 ' + updated + ' (총 ' + vals.length + '건)' };
}
/** [2026-11-18] 부킹 메일 스레드에서 부킹을 요청한 코웨이 담당자 메일.
 *  ① 스레드에서 가장 먼저 보낸 @coway.com 발신자  ② 없으면 본문에 인용된 "보낸사람 : … <x@coway.com>" / "From: … <x@coway.com>" 중 가장 아래(=처음 요청) */
function bookingRequester_(thread) {
  const ms = thread.getMessages();
  const em = s => { const m = String(s || '').match(/[\w.+-]+@coway\.com/i); return m ? m[0].toLowerCase() : ''; };
  for (let i = 0; i < ms.length; i++) { const e = em(ms[i].getFrom()); if (e) return e; }
  let found = '';
  ms.forEach(m => {
    const body = m.getPlainBody() || '';
    const re = /(?:보낸\s*사람|From)\s*:\s*[^\n]*?<?([\w.+-]+@coway\.com)>?/gi;
    let x; while ((x = re.exec(body)) !== null) found = x[1].toLowerCase();   // 가장 아래(가장 오래된 인용)
  });
  return found;
}

/* ═════════ [2026-11-18] 서류마감 알림 ═════════
 *  [부킹스케줄] "서류마감"이 오늘 또는 다음 영업일인 부킹 → 그 부킹을 요청한 사람(요청자 메일)에게 메일. 요청자를 모르면 관리자에게.
 *  관리자(ADMIN_EMAILS)는 참조. 같은 부킹·같은 마감일·같은 단계(전날/당일)는 한 번만.
 *  실행: 매일 08시(setupDocCutoffAlertTrigger 한 번). 바로 확인: debugDocCutoffAlert() — 메일 안 보내고 로그만 */
/** [2026-11-26] 부킹 POL → 메일 표시 ("BUSAN"/"KRPUS" → "부산", "INCHEON"/"KRINC" → "인천", 그 밖은 그대로) */
function bkPolName_(v) {
  const s = String(v || '').trim();
  if (!s) return '-';
  if (/BUSAN|PUSAN|KRPUS/i.test(s)) return '부산';
  if (/INCHEON|INCH|KRINC/i.test(s)) return '인천';
  if (/GWANGYANG|KWANGYANG|KRKAN/i.test(s)) return '광양';
  if (/PYEONGTAEK|PYONGTAEK|KRPTK/i.test(s)) return '평택';
  return s;
}
function sendDocCutoffAlerts(dryRun) {
  const sh = SpreadsheetApp.openById(SPREADSHEET_ID).getSheetByName(BOOKING_SHEET);
  if (!sh || sh.getLastRow() < 2) return '부킹스케줄 없음';
  const v = sh.getRange(2, 1, sh.getLastRow() - 1, BOOKING_HEAD.length).getValues();
  const d = c => c instanceof Date ? cyYmd_(c) : String(c || '').trim().slice(0, 10);
  const today = cyYmd_(new Date());
  let next = new Date(); for (let i = 0; i < 10; i++) { next = new Date(next.getTime() + 86400000); if (healthIsBizDay_(next)) break; }
  const nextYmd = cyYmd_(next);
  // PIC 이름 → 메일 (다른 부킹에서 본 짝으로 요청자 메일이 빈 줄 보충)
  const picMail = {};
  v.forEach(r => { const pic = String(r[2] || '').trim(), em = String(r[20] || '').trim(); if (pic && em && !picMail[pic]) picMail[pic] = em; });
  const props = PropertiesService.getScriptProperties();
  const by = {}, keys = [];
  v.forEach(r => {
    const bk = String(r[0] || '').trim(), doc = d(r[7]);
    if (!bk || !doc || doc < today || doc > nextYmd) return;
    const stage = doc === today ? '당일' : '전날';
    const key = 'DOCALERT_' + bk + '_' + doc + '_' + stage;
    if (!dryRun && props.getProperty(key)) return;
    const to = String(r[20] || '').trim() || picMail[String(r[2] || '').trim()] || ADMIN_EMAILS[0];
    (by[to] = by[to] || []).push({ bk: bk, stage: stage, doc: doc, pod: String(r[5] || ''), liner: String(r[3] || ''), vessel: String(r[6] || '').replace(/\s+/g, ' '),
      etd: d(r[10]) || d(r[8]), eta: d(r[11]) || d(r[9]), ship: String(r[14] || ''), cy: String(r[15] || ''), pol: bkPolName_(r[4]) });
    keys.push(key);
  });
  const tos = Object.keys(by);
  if (!tos.length) return '서류마감 알림 대상 없음 (오늘 ' + today + ' · 다음 영업일 ' + nextYmd + ')';
  const md = s => s ? s.slice(5).replace('-', '/') : '-';
  const lines = [];
  tos.forEach(to => {
    const list = by[to].sort((a, b) => a.doc.localeCompare(b.doc) || a.pod.localeCompare(b.pod));
    const hasToday = list.some(x => x.stage === '당일');
    const subject = '[서류마감 알림] ' + (hasToday ? '오늘' : md(list[0].doc)) + ' 서류마감 부킹 ' + list.length + '건 - ' + list.map(x => x.bk).slice(0, 3).join(', ') + (list.length > 3 ? ' 외' : '');
    const td = 'style="padding:4px 8px"';
    const url = webAppUrl_();
    const link = bk => url ? '<a href="' + url + '?view=doc&bk=' + encodeURIComponent(bk) + '" style="color:#0058B9;font-weight:600">서류작성</a>' : '-';
    const rowsHtml = list.map(x => '<tr><td style="padding:4px 8px;color:' + (x.stage === '당일' ? '#C00' : '#333') + '"><b>' + md(x.doc) + (x.stage === '당일' ? ' (오늘)' : ' (다음 영업일)') + '</b></td>' +
      '<td ' + td + '>' + x.bk + '</td><td ' + td + '>' + x.liner + ' / ' + x.vessel + '</td><td ' + td + '>' + x.pod + '</td><td ' + td + '>' + md(x.etd) + ' → ' + md(x.eta) +
      '</td><td ' + td + '>' + x.ship + '</td><td ' + td + '>' + x.pol + '</td><td ' + td + '>' + link(x.bk) + '</td></tr>').join('');
    const html = '<p>아래 부킹의 <b>서류마감(11AM)</b>이 다가왔습니다. 마감 전까지 선적 서류를 제출해 주세요.</p>' +
      '<table border="1" style="border-collapse:collapse;font-size:13px"><tr style="background:#F2F4F7"><th>서류마감</th><th>부킹번호</th><th>선사 / 선명</th><th>도착항</th><th>ETD → ETA</th><th>출하일별 대수</th><th>POL(출발항)</th><th>서류</th></tr>' + rowsHtml + '</table>' +
      (url ? '<p><a href="' + url + '?view=doc" style="display:inline-block;padding:8px 16px;background:#0058B9;color:#fff;border-radius:6px;text-decoration:none">웹앱에서 서류작성 열기</a></p>' : '') +
      '<p style="color:#888;font-size:12px">수출현황 웹앱 자동 알림 · 포워더 부킹 회신 메일의 DOC CLS 기준 · 받는 사람 = 그 부킹을 요청한 담당자</p>';
    lines.push(to + ' <- ' + list.map(x => x.bk + '(' + x.stage + ' ' + x.doc + ')').join(', '));
    if (!dryRun) {
      const cc = ADMIN_EMAILS.filter(e => e.toLowerCase() !== to.toLowerCase()).join(',');
      GmailApp.sendEmail(to, subject, list.map(x => x.doc + ' ' + x.bk + ' ' + x.pod).join('\n'), { htmlBody: html, cc: cc, name: '수출현황 웹앱' });
    }
  });
  if (!dryRun) keys.forEach(k => props.setProperty(k, today));
  return (dryRun ? '[미리보기] ' : '') + '서류마감 알림 ' + tos.length + '명: ' + lines.join(' / ');
}

/** [2026-11-18] 웹앱 수출 > 서류작성: 서류마감이 3일 전 ~ 앞으로 14일 안인 부킹 목록 */
function getDocCutoffList() {
  const sh = SpreadsheetApp.openById(SPREADSHEET_ID).getSheetByName(BOOKING_SHEET);
  if (!sh || sh.getLastRow() < 2) return [];
  const v = sh.getRange(2, 1, sh.getLastRow() - 1, BOOKING_HEAD.length).getValues();
  const d = c => c instanceof Date ? cyYmd_(c) : String(c || '').trim().slice(0, 10);
  const today = cyYmd_(new Date());
  const day = s => Math.round((new Date(s + 'T00:00:00') - new Date(today + 'T00:00:00')) / 86400000);
  return v.map(r => ({ bk: String(r[0] || '').trim(), kind: String(r[1] || ''), pic: String(r[2] || ''), liner: String(r[3] || ''), pod: String(r[5] || '').replace(/\s+/g, ' '),
    vessel: String(r[6] || '').replace(/\s+/g, ' '), doc: d(r[7]), etd: d(r[10]) || d(r[8]), eta: d(r[11]) || d(r[9]), ship: String(r[14] || ''), cy: String(r[15] || ''), req: String(r[20] || '') }))
    .filter(x => x.bk && /^\d{4}-\d{2}-\d{2}$/.test(x.doc) && day(x.doc) >= -3 && day(x.doc) <= 14)
    .map(x => Object.assign(x, { dday: day(x.doc) }))
    .sort((a, b) => a.doc.localeCompare(b.doc) || a.pod.localeCompare(b.pod));
}
/** 웹앱 주소 (메일 링크용) */
/* [2026-11-23] ScriptApp.getService().getUrl() 은 예전(없어진) 배포 ID 주소를 돌려줘 메일 링크가 404 였음 → 실제 배포 주소를 고정.
 *  배포를 "새 배포"로 다시 만들면 주소가 바뀌므로 그때는 스크립트 속성 WEBAPP_URL 에 새 주소를 넣으면 그걸 씀
 *  (지금처럼 "배포 관리 → 수정 → 새 버전"으로 올리면 주소가 그대로라 바꿀 필요 없음) */
const WEBAPP_URL_DEFAULT = 'https://script.google.com/a/macros/coway.com/s/AKfycbwvzSKs7Ic-QM7u2qPmbRrqaxWcqvOCGFubHhAjdyUAMl5yw1_JtpLVKFxSuiUFBt9c9A/exec';
function webAppUrl_() {
  try { const p = PropertiesService.getScriptProperties().getProperty('WEBAPP_URL'); if (p) return p; } catch (e) {}
  return WEBAPP_URL_DEFAULT;
}
/** 트리거용 (매일 08시) — 주말·공휴일엔 안 보냄. 보내기 전에 부킹 메일을 다시 읽어 최신 서류마감일로 */
function sendDocCutoffAlertsDaily() {
  if (!healthIsBizDay_(new Date())) return;
  try { updateBookingSchedule(10); } catch (e) { Logger.log('부킹 메일 다시 읽기 실패: ' + e.message); }
  Logger.log(sendDocCutoffAlerts(false));
}
/** 처음 한 번 실행: 매일 08시 서류마감 알림 */
function setupDocCutoffAlertTrigger() {
  ScriptApp.getProjectTriggers().forEach(t => { if (t.getHandlerFunction() === 'sendDocCutoffAlertsDaily') ScriptApp.deleteTrigger(t); });
  ScriptApp.newTrigger('sendDocCutoffAlertsDaily').timeBased().everyDays(1).atHour(8).create();
  Logger.log('서류마감 알림: 매일 08시 (주말·공휴일 제외) — 마감 전 영업일·당일, 받는 사람 = 부킹 요청자, 참조 = 관리자');
}
/** 확인용: 메일 안 보내고 누구에게 어떤 부킹이 갈지 로그 + [부킹스케줄] 요청자 메일 현황 */
function debugDocCutoffAlert() {
  Logger.log(sendDocCutoffAlerts(true));
  const sh = SpreadsheetApp.openById(SPREADSHEET_ID).getSheetByName(BOOKING_SHEET);
  const v = sh.getRange(2, 1, sh.getLastRow() - 1, BOOKING_HEAD.length).getValues();
  const cnt = {}; v.forEach(r => { const k = String(r[20] || '(모름)'); cnt[k] = (cnt[k] || 0) + 1; });
  Logger.log('요청자 메일별 부킹 수: ' + JSON.stringify(cnt));
}

/** 처음 한 번 실행: 최근 150일 부킹 메일을 모두 읽어 [부킹스케줄] 탭 만들기 */
function backfillBookingSchedule() { Logger.log(updateBookingSchedule(150).message); }

/** [부킹스케줄] 탭 → { 부킹번호: {...} } */
function readBookingSchedule_() {
  const sh = SpreadsheetApp.openById(SPREADSHEET_ID).getSheetByName(BOOKING_SHEET);
  const out = {};
  if (!sh || sh.getLastRow() < 2) return out;
  const v = sh.getRange(2, 1, sh.getLastRow() - 1, BOOKING_HEAD.length).getValues();
  const d = c => c instanceof Date ? cyYmd_(c) : String(c || '').trim();
  v.forEach(r => {
    const bk = bkNorm_(r[0]);
    if (!bk) return;
    const shipTxt = String(r[14] || '');
    out[bk] = { bk: bk, kind: String(r[1] || ''), pod: String(r[5] || '').toUpperCase(), vessel: String(r[6] || ''), doc: d(r[7]), prev: bkNorm_(r[19]),
      firstEtd: d(r[8]), firstEta: d(r[9]), lastEtd: d(r[10]), lastEta: d(r[11]),
      dates: (shipTxt.match(/20\d{2}-\d{2}-\d{2}/g) || []),
      counts: (function () { const o = {}; (shipTxt.match(/20\d{2}-\d{2}-\d{2} \d+/g) || []).forEach(s => { const p = s.split(' '); o[p[0]] = (o[p[0]] || 0) + Number(p[1]); }); return o; })(),
      // [2026-11-18] 그중 인천공장 대수 (메일 출하일 칸 "(인천)")
      inc: (function () { const o = {}; (shipTxt.match(/20\d{2}-\d{2}-\d{2} \d+(?:\([^)]*\))*/g) || []).forEach(s => { if (!/인천/.test(s)) return; const m = s.match(/^(\S+) (\d+)/); o[m[1]] = (o[m[1]] || 0) + Number(m[2]); }); return o; })() };
  });
  return out;
}

/* 수출국/CDC → 도착항(POD) */
const BK_CDC_POD_RE = { 'Penang': /PENANG/i, 'Kotakina Balu': /KOTA\s*KINABALU/i, 'Kelang': /KLANG|KELANG/i, 'Pasir Gudang': /PASIR\s*GUDANG/i, 'Kuching': /KUCHING/i };
const BK_COUNTRY_POD_RE = [
  [/말레이시아|말련/, /KLANG|KELANG|PENANG|PASIR|KUCHING|KINABALU/i], [/태국/, /LAEM|CHABANG|BANGKOK/i], [/인도네시아|인니/, /JAKARTA|SURABAYA|SEMARANG/i],
  [/베트남/, /HAIPHONG|HAI PHONG|HO CHI|CAT LAI/i], [/미국/, /LONG BEACH|LOS ANGELES|NEW YORK|NEWARK|HOUSTON|SAVANNAH|OAKLAND|SEATTLE|TACOMA|NORFOLK|^US[A-Z]{3}$/i],
  [/캐나다/, /VANCOUVER|TORONTO|MONTREAL|^CA[A-Z]{3}$/i], [/일본/, /TOKYO|OSAKA|YOKOHAMA|NAGOYA|HAKATA|KOBE/i], [/인도/, /NHAVA|CHENNAI|MUNDRA|MUMBAI/i],
  [/중국/, /SHANGHAI|QINGDAO|NINGBO|SHENZHEN|TIANJIN/i], [/필리핀/, /MANILA/i], [/대만/, /KAOHSIUNG|KEELUNG|TAICHUNG/i]
];
function bkPodRe_(r) {
  if (BK_CDC_POD_RE[r.cdc]) return BK_CDC_POD_RE[r.cdc];
  const hit = BK_COUNTRY_POD_RE.find(p => p[0].test(String(r.country || '')));
  return hit ? hit[1] : null;
}
/** [2026-11-18] 출하 파일 포트 칸("말련 코타", "말련 켈랑" …) → 도착항 정규식. 모르면 null (그땐 CDC/나라 기준) */
const PORT_POD_RE_ = [[/켈랑|클랑|KLANG|KELANG/i, /KLANG|KELANG/i], [/페낭|PENANG/i, /PENANG/i], [/파시|PASIR/i, /PASIR\s*GUDANG/i],
  [/쿠칭|KUCHING/i, /KUCHING/i], [/코타|KINABALU|KOTA/i, /KOTA\s*KINABALU/i]];
function portPodRe_(port) {
  const hit = PORT_POD_RE_.find(p => p[0].test(String(port || '')));
  return hit ? hit[1] : null;
}
function portKey_(port) {
  const i = PORT_POD_RE_.findIndex(p => p[0].test(String(port || '')));
  return i === -1 ? '' : String(i);
}
/** [2026-11-18] 도착항 + 출하일로 부킹 고르기. 인천 출하분은 그날 인천 대수가 있는 부킹을, 그 밖은 인천 외 대수가 많은 부킹을 먼저 */
function bkPick_(list, re, date, plant) {
  if (!re || !date) return { b: null, n: 0 };
  const cands = list.filter(x => re.test(x.pod) && x.dates.indexOf(date) !== -1);
  if (!cands.length) return { b: null, n: 0 };
  const inc = x => (x.inc && x.inc[date]) || 0, all = x => x.counts[date] || 0;
  const score = plant === '인천' ? (x => (inc(x) > 0 ? 1e6 : 0) + inc(x)) : plant ? (x => all(x) - inc(x)) : all;
  cands.sort((a, c) => score(c) - score(a));
  return { b: cands[0], n: cands.length };
}

/** 생산현황 행에 부킹 ETD/ETA 규칙 적용. rows[i]._t = 컨테이너로(또는 추정으로) 찾은 트래킹 레코드 */
function applyBookingSchedule_(rows, trackingRecords) {
  let sched = {};
  try { sched = readBookingSchedule_(); } catch (e) { Logger.log('부킹스케줄 읽기 실패: ' + e.message); }
  const list = Object.keys(sched).map(k => sched[k]);
  const today = cyYmd_(new Date());
  const ymd = v => !v ? '' : (v instanceof Date ? cyYmd_(v) : String(v).slice(0, 10));
  const trackByBk = {};
  (trackingRecords || []).forEach(t => { const k = bkNorm_(t.booking); if (k) (trackByBk[k] = trackByBk[k] || []).push(t); });
  let used = 0;
  let fileBk = {};
  try { if (list.length) fileBk = getFileBookingIndex_(); } catch (e) { Logger.log('출하 파일 부킹번호 읽기 실패: ' + e.message); }
  rows.forEach(r => {
    const t = r._t; delete r._t;
    r.atd = r.atdAct || '';            // 실제 출항(트래킹 ATD) — 화면 ETD 는 Revised ETD
    r.etdSrc = r.atd ? 'atd' : (r.etd ? 'trk' : '');
    if (!list.length) return;
    // 부킹 찾기: ① 컨테이너 트래킹의 Booking No. ② 명재완님 출하 파일·조성원님 원장에 적힌 부킹번호(SO+제품코드) ③ 도착항 + 출하일
    let b = null, ambig = 0, how = '';
    if (t && r.etaSrc === 'cntr' && sched[bkNorm_(t.booking)]) { b = sched[bkNorm_(t.booking)]; how = 'track'; }
    if (!b) {
      const fl = (fileBk[r.so + '||' + r.code] || []).filter(x => sched[x.bk]);
      if (fl.length) {
        fl.sort((a, c) => c.date.localeCompare(a.date));   // 여러 번 나눠 나갔으면 가장 최근 출하분
        b = sched[fl[0].bk]; how = 'file';
        ambig = 0;
      }
    }
    if (!b) {
      how = 'date';
      const re = bkPodRe_(r);
      const pl = (r.shipPlanList || []).map(x => x.date);
      const dates = (r.shipIsPlan ? pl.concat([r.shipDate]) : [r.shipDate].concat(pl)).filter(Boolean);   // 아직 안 나갔으면 가장 빠른 예정일부터
      if (re && dates.length) {
        for (let di = 0; di < dates.length && !b; di++) {
          const pk = bkPick_(list, re, dates[di], String(r.plant || '') === '인천' ? '인천' : '');
          if (pk.b) { b = pk.b; ambig = pk.n - 1; }
        }
      }
    }
    if (!b) return;
    used++;
    const fE = b.firstEtd || b.lastEtd, fA = b.firstEta || b.lastEta;
    r.bk = b.bk; r.bkKind = b.kind; r.vessel = b.vessel; r.firstEtd = fE; r.firstEta = fA; r.bkAmbig = ambig; r.bkHow = how;
    if (b.kind === '보관') r.cy = true;
    // 실제 출항 확인: 컨테이너 트래킹 ATD, 없으면 같은 부킹번호 트래킹 중 ATD
    const tb = trackByBk[b.bk] || [];
    let tr = (t && r.etaSrc === 'cntr') ? t : null;
    if (!(tr && tr.atd)) { const sd = r.shipDate || ''; const dep = tb.find(x => x.atd && ymd(x.atd) <= today && (!sd || ymd(x.atd) >= sd)); if (dep) tr = dep; }
    if (tr && tr.atd && ymd(tr.atd) <= today) {
      r.atd = ymd(tr.atd); r.etd = ymd(tr.revEtd || tr.origEtd) || r.atd; r.etdSrc = 'atd';
      r.eta = ymd(tr.revEta || tr.origEta || tr.ata) || r.eta || fA; r.etaSrc = r.etaSrc === 'cntr' ? 'cntr' : 'track';
      if (!r.cntr && tr.cntr) r.cntr = tr.cntr;
    } else if (!(b.lastEtd || fE) || today <= (b.lastEtd || fE)) {
      // 출항 전: 최초 부킹 값, 단 포워더 메일로 일정이 바뀌었으면(예: 11/18 > 11/20) 바뀐 값
      const lE = b.lastEtd || fE, lA = b.lastEta || fA;
      r.etd = lE; r.eta = lA || r.eta; r.atd = ''; r.etdSrc = 'bk'; r.etaSrc = 'bk';
      r.bkChanged = !!(fE && lE && lE !== fE) || !!(fA && lA && lA !== fA);
    } else {
      // ETD(바뀐 일정 포함)가 지났는데 출항 확인이 안 됨 → 딜레이: 트래킹 값으로 다시
      const tt = tr || tb[0] || null;
      const tEta = tt ? ymd(tt.revEta || tt.origEta) : '';
      const lE = (b.lastEtd && b.lastEtd > fE) ? b.lastEtd : fE;
      r.etd = lE; r.atd = ''; r.etdSrc = 'late';
      r.lateDays = Math.round((new Date(today + 'T00:00:00') - new Date(lE + 'T00:00:00')) / 86400000);
      r.bkChanged = lE !== fE;
      r.eta = tEta || b.lastEta || fA; r.etaSrc = tEta ? 'track' : 'bk';
    }
    // 예정일이 여러 날이고 날마다 다른 부킹이면 나눠서 보여 줌 (예: 11/10~11/13분 KR04533045, 11/16분 PUS26J05092)
    if ((r.etdSrc === 'bk' || r.etdSrc === 'late') && how === 'date' && (r.shipPlanList || []).length > 1) {
      const re = bkPodRe_(r), grp = {}, order = [];
      if (re) r.shipPlanList.forEach(p => {
        const c = bkPick_(list, re, p.date, '').b;
        const k = c ? c.bk : '';
        if (!grp[k]) { grp[k] = { bk: k, qty: 0, dates: [], etd: c ? (c.lastEtd || c.firstEtd) : '', eta: c ? (c.lastEta || c.firstEta) : '',
          vessel: c ? c.vessel : '', changed: !!(c && c.lastEtd && c.firstEtd && c.lastEtd !== c.firstEtd) }; order.push(k); }
        grp[k].qty += p.qty; grp[k].dates.push(p.date);
      });
      if (order.length > 1) r.bkSplit = order.map(k => grp[k]).sort((a, c) => (a.etd || '9').localeCompare(c.etd || '9'));
    }
    r.etaWeek = r.eta ? isoWeekNumberOf_(r.eta) : '';
  });
  return used;
}


/** [2026-11-06] 명재완님 출하 파일(동기화 시트) + 조성원님 원장 일자 탭에 적힌 부킹번호 → { 'SO||제품코드': [{bk, date}] }
 *  컨테이너 블록 첫 줄의 포트 칸(예: "인도네시아 법인 / SNKO010261002325")이나 그 줄 다른 칸에 적힌 번호를 읽는다.
 *  포트 칸 밖의 칸은 PO·SO번호와 헷갈리지 않게 [부킹스케줄] 탭에 있는 번호만 인정 */
function getFileBookingIndex_() {
  const known = readBookingSchedule_();
  const idx = {};
  const RE = /(?=[A-Z0-9]*\d)[A-Z0-9]{8,20}/g;
  function scan(ss, tabYmdOf) {
    ss.getSheets().forEach(sh => {
      const name = sh.getName();
      if (!DATE_RE.test(name) || !isRecentDateTab_(name, 200)) return;
      const tabYmd = tabYmdOf(name);
      const v = sheetValsMemo_(sh);
      let cur = null;
      for (let r = 0; r < v.length; r++) {
        const row = v[r];
        const a = String(row[0]).trim(), b = String(row[1]).trim();
        if (b === '컨테이너' || a === '플랜트' || a === '') { cur = null; continue; }
        if (b !== '') {   // 컨테이너 블록 첫 줄
          const found = [];
          const portCell = String(row[3] || '').toUpperCase();
          (portCell.match(RE) || []).forEach(x => { if (!CNTR_ID_RE.test(x)) found.push(bkNorm_(x)); });
          row.forEach((c, ci) => {
            if (ci === 3 || ci === 4 || ci === 12) return;   // 포트(위에서), PO, SO 칸 제외
            (String(c || '').toUpperCase().match(RE) || []).forEach(x => { const k = bkNorm_(x); if (known[k] && found.indexOf(k) === -1) found.push(k); });
          });
          const d = row[2] instanceof Date ? cyYmd_(row[2]) : tabYmd;
          cur = found.length ? { bks: found, date: d } : null;
        }
        if (cur && row[6] !== '' && row[6] !== null && row[12] !== '' && row[12] !== null) {
          const key = String(row[12]).trim() + '||' + String(row[6]).trim();
          const list = idx[key] = idx[key] || [];
          cur.bks.forEach(k => { if (!list.some(x => x.bk === k && x.date === cur.date)) list.push({ bk: k, date: cur.date }); });
        }
      }
    });
  }
  const ymdOf = name => {
    const m = name.match(/^(\d+)월(\d+)일$/), y = inferLedgerTabYear_(name, new Date());
    return y + '-' + ('0' + m[1]).slice(-2) + '-' + ('0' + m[2]).slice(-2);
  };
  scan(getOrCreateContainerTrackSpreadsheet_(), ymdOf);   // 명재완님(실적)
  scan(SpreadsheetApp.openById(SPREADSHEET_ID), ymdOf);   // 조성원님 원장(계획)
  return idx;
}

/** 확인용: 부킹 연결 결과 — 어떤 방법(트래킹/출하 파일/날짜)으로 몇 줄 연결됐는지 */
function debugBookingMatch() {
  const parts = getContainerPartIndex_(), trk = getTrackingRecords_();
  const st = getMalaysiaOpenPoStatus_(parts, trk, true);
  const c = { track: 0, file: 0, date: 0, none: 0 }, amb = [];
  st.rows.forEach(r => { if (!r.bk) c.none++; else c[r.bkHow]++; if (r.bkHow === 'date' && r.bkAmbig) amb.push(r.so + ' ' + r.code + ' ' + r.shipDate + ' → ' + r.bk); });
  Logger.log('부킹 연결: 트래킹 ' + c.track + ' · 출하 파일 부킹번호 ' + c.file + ' · 도착항+출하일 ' + c.date + ' · 연결 안 됨 ' + c.none);
  if (amb.length) Logger.log('날짜로 연결했는데 후보가 여러 개인 줄(확인 필요):\n' + amb.slice(0, 50).join('\n'));
  const idx = getFileBookingIndex_();
  Logger.log('출하 파일에서 부킹번호가 적힌 SO·제품: ' + Object.keys(idx).length + '건 (예: ' + Object.keys(idx).slice(0, 5).map(k => k + '=' + idx[k].map(x => x.bk).join('/')).join(', ') + ')');
}

/** [2026-11-18] 부킹번호 하나의 ETD/ETA 가 줄마다 다른 이유 점검 — 부킹 메일 / 트래킹 / 생산현황 줄·출하 건을 출처별로 찍는다.
 *  실행: debugBookingDates()  (다른 번호는 BK 값만 바꿔서) */
function debugBookingDates(bkIn) {
  const BK = bkNorm_(bkIn || 'PUS26J05092');
  const y = v => !v ? '-' : (v instanceof Date ? Utilities.formatDate(v, 'Asia/Seoul', 'yyyy-MM-dd') : String(v).slice(0, 10));
  const sched = readBookingSchedule_(), b = sched[BK];
  Logger.log('■ 부킹 메일 [부킹스케줄] ' + BK + ': ' + (b ? '최초 ETD ' + y(b.firstEtd) + ' / ETA ' + y(b.firstEta) + ' · 최신 ETD ' + y(b.lastEtd) + ' / ETA ' + y(b.lastEta) +
    ' · POD ' + b.pod + ' · 선명 ' + b.vessel + ' · 출하일 ' + b.dates.join(',') : '없음'));
  Object.keys(sched).forEach(k => { if (sched[k].prev === BK) Logger.log('  (이 부킹에서 나뉜 부킹: ' + k + ')'); });
  const trk = getTrackingRecords_();
  const tb = trk.filter(t => bkNorm_(t.booking) === BK);
  Logger.log('■ 트래킹에서 이 부킹 ' + tb.length + '줄');
  tb.forEach(t => Logger.log('  CNTR ' + (t.cntr || '-') + ' · INV ' + (t.invoice || '-') + ' · ETD 원/변경/ATD ' + y(t.origEtd) + ' / ' + y(t.revEtd) + ' / ' + y(t.atd) +
    ' · ETA 원/변경/ATA ' + y(t.origEta) + ' / ' + y(t.revEta) + ' / ' + y(t.ata) + ' · ' + (t.forwarder || '')));
  const st = getMalaysiaOpenPoStatus_(getContainerPartIndex_(), trk, true);
  Logger.log('■ 생산현황 줄 (ETD 출처: atd=트래킹 출항확인 · bk=부킹 메일 · late=미출항(ETD 메일, ETA 트래킹) · trk=트래킹)');
  st.rows.forEach(r => {
    const hit = r.bk === BK, split = (r.bkSplit || []).filter(s => s.bk === BK), sh = (r.shipments || []).filter(x => x.bk === BK);
    if (!hit && !split.length && !sh.length) return;
    if (hit) Logger.log('  [줄] ' + r.so + ' ' + r.code + ' 출하 ' + (r.shipDate || '-') + (r.shipIsPlan ? '(예정)' : '') + ' · ETD ' + y(r.etd) + ' / ETA ' + y(r.eta) +
      ' · 출처 ' + r.etdSrc + '/' + r.etaSrc + ' · 부킹 연결 ' + r.bkHow + ' · CNTR ' + (r.cntr || '-'));
    split.forEach(s => Logger.log('  [나눔] ' + r.so + ' ' + r.code + ' ' + s.dates.join(',') + ' ' + s.qty + '대 · ETD ' + y(s.etd) + ' / ETA ' + y(s.eta) + ' (줄 대표 부킹 ' + r.bk + ' ETD ' + y(r.etd) + ')'));
    sh.forEach(x => Logger.log('  [출하 건] ' + r.so + ' ' + r.code + ' ' + x.kind + ' ' + x.date + ' ' + x.qty + '대 · ETD ' + y(x.etd) + ' / ETA ' + y(x.eta) + ' · 출처 ' + x.src + ' · CNTR ' + (x.cntrs || []).join(',')));
  });
}


/* ═════════ [2026-11-12] 수출향 서비스 자재 입고일정 (제품코드 3…) ═════════
 *  메일: 이진용님(jylee@coway.com) "수출향 서비스 자재 입고일정 공유의 건 (MM/DD) 발주잔량" — 매주, 엑셀 첨부
 *  첨부: B열 자재코드 · E열 SO번호 · G열 발주일 · H열 납품요청일 · O열 납품예정일 · 비고(머리글에 "비고"가 있는 열)
 *  쌓는 곳: 원장 시트 [서비스자재입고일정] 탭 — SO+자재코드 1줄. 첨부는 "발주잔량"만 나오므로, 새 파일에서 빠진 줄(입고 완료)은 지우지 않고 그대로 둔다
 *  쓰는 곳: 생산현황 3코드 줄의 단계 = SO 입력(발주일) → 납품 요청 → 납품 예정 → 출하 → 출항 → 도착, 비고는 사유로 표시
 *  실행: 업데이트 버튼(updateAllNow) 때 새 메일이 있으면 자동. 처음 한 번은 debugServiceMaterial() 로 열 확인 */
const SVC_MAT_QUERY = 'from:(jylee@coway.com) subject:(수출향 서비스 자재 입고일정) has:attachment';
const SVC_MAT_SHEET = '서비스자재입고일정';
const SVC_MAT_HEAD = ['SO번호', '자재코드', '발주일', '납품요청일', '납품예정일', '비고', '기준 메일', '첨부 파일'];
const SVC_MAT_COL = { code: 1, so: 4, order: 6, req: 7, due: 14 };   // B, E, G, H, O (0부터)

function svcYmd_(v) {
  if (v instanceof Date) return isNaN(v.getTime()) ? '' : Utilities.formatDate(v, 'Asia/Seoul', 'yyyy-MM-dd');
  const s = String(v == null ? '' : v).trim();
  let m = s.match(/(20\d{2})[-./]\s*(\d{1,2})[-./]\s*(\d{1,2})/);
  if (m) return m[1] + '-' + ('0' + m[2]).slice(-2) + '-' + ('0' + m[3]).slice(-2);
  m = s.match(/^(\d{2})[-./](\d{1,2})[-./](\d{1,2})$/);
  if (m) return '20' + m[1] + '-' + ('0' + m[2]).slice(-2) + '-' + ('0' + m[3]).slice(-2);
  return '';
}
/** 첨부 시트 1장 → [{so, code, orderAt, reqAt, dueAt, note}] */
function svcParseSheet_(v) {
  const C = SVC_MAT_COL, out = [];
  // 머리글 줄: "자재"와 "SO/납품/발주" 글자가 같이 있는 줄 (없으면 첫 줄)
  let h = 0;
  for (let i = 0; i < Math.min(v.length, 15); i++) {
    const j = v[i].map(x => String(x == null ? '' : x)).join('|');
    if (/자재|품번|코드/.test(j) && /납품|발주|S\/?O/i.test(j)) { h = i; break; }
  }
  const head = (v[h] || []).map(x => String(x == null ? '' : x).replace(/\s+/g, ' ').trim());
  const noteCols = head.map((x, i) => /비고|사유|REMARK/i.test(x) ? i : -1).filter(i => i !== -1);
  for (let r = h + 1; r < v.length; r++) {
    const row = v[r];
    const code = String(row[C.code] == null ? '' : row[C.code]).trim().replace(/\.0$/, '');
    const so = String(row[C.so] == null ? '' : row[C.so]).replace(/\.0$/, '').replace(/[^0-9]/g, '');
    if (!/^\d{5,}$/.test(code) || so.length < 8) continue;
    out.push({ so: so, code: code, orderAt: svcYmd_(row[C.order]), reqAt: svcYmd_(row[C.req]), dueAt: svcYmd_(row[C.due]),
      note: noteCols.map(i => String(row[i] == null ? '' : row[i]).replace(/\s+/g, ' ').trim()).filter(Boolean).join(' / ') });
  }
  return { rows: out, head: head, headRow: h + 1, noteCols: noteCols };
}
function svcLatestMail_() {
  const threads = GmailApp.search(SVC_MAT_QUERY, 0, 8);
  return findLatestMessageWithAttachment_(threads);
}
/** 최신 메일 첨부를 읽어 [서비스자재입고일정] 탭에 반영. force = true 면 이미 읽은 메일도 다시 */
function updateServiceMaterialSchedule(force) {
  const found = svcLatestMail_();
  if (!found) return { message: '입고일정 메일을 못 찾음 (보낸사람 jylee@coway.com · 제목 "수출향 서비스 자재 입고일정")' };
  const props = PropertiesService.getScriptProperties();
  const id = found.message.getId(), mailYmd = Utilities.formatDate(found.message.getDate(), 'Asia/Seoul', 'yyyy-MM-dd');
  if (!force && props.getProperty('SVC_MAT_LAST_MAIL') === id) return { message: '새 메일 없음 (최근 ' + mailYmd + ')' };

  const rows = [];
  let fileName = '';
  found.attachments.forEach(att => {
    const tmp = Drive.Files.create({ name: 'tmp_svcmat_' + Date.now(), mimeType: MimeType.GOOGLE_SHEETS }, excelBlob_(att));
    try {
      SpreadsheetApp.openById(tmp.id).getSheets().forEach(sh => {
        if (sh.getLastRow() < 2) return;
        const p = svcParseSheet_(sh.getDataRange().getValues());
        if (p.rows.length) { fileName = att.getName(); p.rows.forEach(x => rows.push(x)); }
      });
    } finally { Drive.Files.remove(tmp.id); }
  });
  if (!rows.length) return { message: '첨부에서 SO·자재코드 줄을 못 읽음 — debugServiceMaterial() 로 열 위치 확인 필요 (' + mailYmd + ')' };

  // SO+자재코드로 합치기: 발주일·납품요청일은 가장 이른 날, 납품예정일은 가장 늦은 날(마지막 입고), 비고는 모두
  const agg = {};
  rows.forEach(x => {
    const k = x.so + '||' + x.code, e = agg[k] = agg[k] || { so: x.so, code: x.code, orderAt: '', reqAt: '', dueAt: '', notes: [] };
    if (x.orderAt && (!e.orderAt || x.orderAt < e.orderAt)) e.orderAt = x.orderAt;
    if (x.reqAt && (!e.reqAt || x.reqAt < e.reqAt)) e.reqAt = x.reqAt;
    if (x.dueAt && x.dueAt > e.dueAt) e.dueAt = x.dueAt;
    if (x.note && e.notes.indexOf(x.note) === -1) e.notes.push(x.note);
  });

  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  let sh = ss.getSheetByName(SVC_MAT_SHEET);
  if (!sh) { sh = ss.insertSheet(SVC_MAT_SHEET); sh.setFrozenRows(1); }
  sh.getRange(1, 1, 1, SVC_MAT_HEAD.length).setValues([SVC_MAT_HEAD]).setFontWeight('bold');
  sh.getRange(1, 1, Math.max(sh.getMaxRows(), 2), SVC_MAT_HEAD.length).setNumberFormat('@');
  const last = sh.getLastRow();
  const cur = last > 1 ? sh.getRange(2, 1, last - 1, SVC_MAT_HEAD.length).getValues().map(r => r.map(c => c instanceof Date ? svcYmd_(c) : String(c))) : [];
  const idx = {};
  cur.forEach((r, i) => { idx[r[0] + '||' + r[1]] = i; });
  let added = 0, updated = 0;
  Object.keys(agg).forEach(k => {
    const e = agg[k], line = [e.so, e.code, e.orderAt, e.reqAt, e.dueAt, e.notes.join(' / '), mailYmd, fileName];
    if (idx[k] === undefined) { cur.push(line); idx[k] = cur.length - 1; added++; }
    else { if (cur[idx[k]].slice(0, 6).join('|') !== line.slice(0, 6).join('|')) updated++; cur[idx[k]] = line; }
  });
  if (cur.length) sh.getRange(2, 1, cur.length, SVC_MAT_HEAD.length).setValues(cur);
  props.setProperty('SVC_MAT_LAST_MAIL', id);
  return { message: mailYmd + ' 메일 · ' + Object.keys(agg).length + '건 읽음 → 신규 ' + added + ' · 변경 ' + updated + ' (총 ' + cur.length + '건)' };
}
/** [서비스자재입고일정] 탭 → { 'SO||자재코드': { orderAt, reqAt, dueAt, note, mail } } */
function readServiceMaterial_() {
  const sh = SpreadsheetApp.openById(SPREADSHEET_ID).getSheetByName(SVC_MAT_SHEET);
  const out = {};
  if (!sh || sh.getLastRow() < 2) return out;
  sh.getRange(2, 1, sh.getLastRow() - 1, SVC_MAT_HEAD.length).getValues().forEach(r => {
    const so = String(r[0] || '').trim(), code = String(r[1] || '').trim();
    if (!so || !code) return;
    out[so + '||' + code] = { orderAt: svcYmd_(r[2]), reqAt: svcYmd_(r[3]), dueAt: svcYmd_(r[4]), note: String(r[5] || '').trim(), mail: svcYmd_(r[6]) };
  });
  return out;
}
/** 확인용(시트에 쓰지 않음): 최신 입고일정 메일 첨부의 머리글·열 위치·읽힌 줄, 생산현황 3코드와 몇 건 연결되는지 */
function debugServiceMaterial() {
  const found = svcLatestMail_();
  if (!found) { Logger.log('메일을 못 찾음: ' + SVC_MAT_QUERY); return; }
  Logger.log('메일: ' + Utilities.formatDate(found.message.getDate(), 'Asia/Seoul', 'yyyy-MM-dd HH:mm') + ' "' + found.message.getSubject() + '" · 첨부 ' + found.attachments.map(a => a.getName()).join(', '));
  const all = [];
  found.attachments.forEach(att => {
    const tmp = Drive.Files.create({ name: 'tmp_svcmat_dbg_' + Date.now(), mimeType: MimeType.GOOGLE_SHEETS }, excelBlob_(att));
    try {
      SpreadsheetApp.openById(tmp.id).getSheets().forEach(sh => {
        if (sh.getLastRow() < 2) return;
        const p = svcParseSheet_(sh.getDataRange().getValues());
        const L = i => String.fromCharCode(65 + i) + '열 "' + (p.head[i] || '') + '"';
        Logger.log('시트 "' + sh.getName() + '" 머리글 ' + p.headRow + '행 · 자재코드=' + L(SVC_MAT_COL.code) + ' · SO=' + L(SVC_MAT_COL.so) + ' · 발주일=' + L(SVC_MAT_COL.order) +
          ' · 납품요청일=' + L(SVC_MAT_COL.req) + ' · 납품예정일=' + L(SVC_MAT_COL.due) + ' · 비고=' + (p.noteCols.length ? p.noteCols.map(L).join(', ') : '못 찾음') + ' → ' + p.rows.length + '줄');
        p.rows.slice(0, 5).forEach(x => Logger.log('   예: SO ' + x.so + ' · ' + x.code + ' · 발주 ' + x.orderAt + ' · 요청 ' + x.reqAt + ' · 예정 ' + x.dueAt + (x.note ? ' · 비고 ' + x.note : '')));
        p.rows.forEach(x => all.push(x));
      });
    } finally { Drive.Files.remove(tmp.id); }
  });
  const keys = {}; all.forEach(x => { keys[x.so + '||' + x.code] = 1; });
  const po = getMalaysiaPoRows_(true).filter(r => String(r.code).charAt(0) === '3');
  const hit = po.filter(r => keys[r.so + '||' + r.code]).length;
  Logger.log('생산현황 3코드 ' + po.length + '줄 중 입고일정과 연결 ' + hit + '줄 (첨부 ' + Object.keys(keys).length + '건). 0건이면 열 위치(B·E·G·H·O)가 다른 것 → 위 머리글 이름을 알려주세요');
}


/* ═════════ [2026-11-12] 생산계획 — "공급점검 현황(공유)" 시트 ═════════
 *  J열 PO 번호 · K열 S/O No. (· G열 제품코드)로 생산현황 줄과 연결
 *  Q~BC열(10W … 48W) 중 수량이 있는 첫 열 = 생산계획 주차. 주는 일요일~토요일(1월 1일이 든 주 = 1주차) → 예: 45W = 11/01~11/07
 *  BF열 구분 + BG열 상세내용 = 지연사유 → 화면 "확인할 것"에 표시 */
const SUPPLY_SPREADSHEET_ID = '1X_4zmxABfuzE1fz9byj4DPnQkRhIFRsAOdn2qtQx0KU';
function supplyWeekRange_(year, week) {
  const jan1 = new Date(year, 0, 1);
  const start = new Date(year, 0, 1 - jan1.getDay() + (week - 1) * 7);
  const end = new Date(start.getFullYear(), start.getMonth(), start.getDate() + 6);
  const f = d => Utilities.formatDate(d, 'Asia/Seoul', 'yyyy-MM-dd');
  return { from: f(start), to: f(end) };
}
function readSupplyPlan_() {
  const sh = SpreadsheetApp.openById(SUPPLY_SPREADSHEET_ID).getSheets()[0];
  const v = sheetValsMemo_(sh);
  if (v.length < 2) return {};
  const head = v[0].map(x => String(x == null ? '' : x).replace(/\s+/g, ' ').trim());
  const find = (re, dflt) => { const i = head.findIndex(x => re.test(x)); return i === -1 ? dflt : i; };
  const cPo = find(/^PO\s*번호$/, 9), cSo = find(/^S\/?O\s*No\.?$/i, 10), cCode = find(/^제품\s*코드$/, 6);
  const cReq = find(/^생산\s*요청\s*일$/, 12), cCat = find(/^구분$/, 57), cDetail = find(/^상세\s*내용$/, 58);
  const weekCols = head.map((x, i) => { const m = x.match(/^(\d{1,2})\s*W$/i); return m ? { i: i, w: Number(m[1]) } : null; }).filter(Boolean);
  const out = {};
  for (let r = 1; r < v.length; r++) {
    const row = v[r];
    const so = String(row[cSo] == null ? '' : row[cSo]).trim().replace(/\.0$/, ''), po = String(row[cPo] == null ? '' : row[cPo]).trim();
    if (!so || !po) continue;
    const code = String(row[cCode] == null ? '' : row[cCode]).trim().replace(/\.0$/, '');
    const wc = weekCols.find(c => Number(row[c.i]) > 0);
    const cat = String(row[cCat] == null ? '' : row[cCat]).trim(), det = String(row[cDetail] == null ? '' : row[cDetail]).replace(/\s+/g, ' ').trim();
    const reason = det ? (cat ? cat + ': ' : '') + det : '';
    if (!wc && !reason) continue;
    const req = row[cReq] instanceof Date ? row[cReq] : null;
    const year = req ? req.getFullYear() : new Date().getFullYear();
    const e = { week: wc ? wc.w : '', from: '', to: '', reason: reason };
    if (wc) { const rg = supplyWeekRange_(year, wc.w); e.from = rg.from; e.to = rg.to; }
    const k1 = so + '|' + po + '|' + code, k2 = so + '|' + po;
    if (!out[k1]) out[k1] = e;
    if (!out[k2] || (!out[k2].week && e.week)) out[k2] = e;
  }
  return out;
}
/** 확인용: 생산계획 연결 결과 */
function debugSupplyPlan() {
  const plan = readSupplyPlan_();
  const rows = getMalaysiaPoRows_(true);
  let hit = 0, why = 0;
  rows.forEach(r => { const p = plan[r.so + '|' + r.po + '|' + r.code] || plan[r.so + '|' + r.po]; if (p) { hit++; if (p.reason) why++; } });
  Logger.log('공급점검 현황 키 ' + Object.keys(plan).length + '개 · 생산현황 ' + rows.length + '줄 중 연결 ' + hit + '줄 (지연사유 있음 ' + why + '줄)');
  Object.keys(plan).slice(0, 5).forEach(k => Logger.log('  ' + k + ' → ' + plan[k].week + 'W ' + plan[k].from + '~' + plan[k].to + (plan[k].reason ? ' · ' + plan[k].reason : '')));
}


/* ═════════ [2026-11-13] 해외공장 RTP 생산·출하 일정 (Joyce) ═════════
 *  메일: joyce_0325@coway-china.com "RTP Production & Shipping schedule" — 같은 스레드에 회신으로 계속 오므로 가장 최근 첨부를 쓴다
 *  첨부 "Product" 시트: SO #(여러 개) · Product(제품코드) · Q'ty · Factory · Remark · Ex-factory date(w48, w47->w49, Jan, stock) · 날짜별 수량
 *  저장: 원장 시트 [RTP생산계획] 탭 (새 메일이 오면 통째로 바꿈). 생산현황은 SO+제품코드로 연결
 *  실행: importTrackingReportsNow(매일 07·18시)와 업데이트 버튼에서 자동. 확인: debugRtpSchedule() */
const RTP_QUERY = 'from:(joyce_0325@coway-china.com) subject:(RTP Production) has:attachment';
const RTP_SHEET = 'RTP생산계획';
const RTP_HEAD = ['SO번호', '제품코드', '제품명', '수량', '공장', '생산 시작', '생산 종료', '날짜별 수량', 'Ex-factory 원문', '출하 주차', '출하 연도', '비고', '메일일자', '첨부'];

function rtpYmd_(v) {
  if (v instanceof Date) return Utilities.formatDate(v, 'Asia/Seoul', 'yyyy-MM-dd');
  const m = String(v == null ? '' : v).match(/(20\d{2})[-.\/]\s*(\d{1,2})[-.\/]\s*(\d{1,2})/);
  return m ? m[1] + '-' + ('0' + m[2]).slice(-2) + '-' + ('0' + m[3]).slice(-2) : '';
}
/** 일요일~토요일 주차 (공급점검 현황과 같은 기준, 1월 1일이 든 주 = 1주차) */
function rtpWeekOf_(ymd) {
  const d = new Date(ymd + 'T00:00:00'), jan1 = new Date(d.getFullYear(), 0, 1);
  const start = new Date(d.getFullYear(), 0, 1 - jan1.getDay());
  return Math.floor((d - start) / (7 * 86400000)) + 1;
}
/** 시트 1장 → 줄 목록 (머리글: "SO" 와 "Product" 가 있는 줄, 날짜 머리글 칸 = 날짜별 수량) */
function rtpParseSheet_(v, mailYmd) {
  let h = -1;
  for (let i = 0; i < Math.min(v.length, 20); i++) {
    const j = v[i].map(x => String(x == null ? '' : x)).join('|');
    if (/SO\s*#/i.test(j) && /Product/i.test(j)) { h = i; break; }
  }
  if (h === -1) return null;
  const head = v[h].map(x => x instanceof Date ? '' : String(x == null ? '' : x).replace(/\s+/g, ' ').trim());
  const f = re => head.findIndex(x => re.test(x));
  const C = { so: f(/^SO\s*#/i), code: f(/^Product$/i), name: f(/^Name/i), qty: f(/^Q['’]?ty/i), fac: f(/^Factory/i), rmk: f(/^Remark/i), exf: f(/^Ex-?factory/i) };
  if (C.so === -1 || C.code === -1) return null;
  const dateCols = v[h].map((x, i) => ({ i: i, d: x instanceof Date ? rtpYmd_(x) : '' })).filter(x => x.d);
  const my = Number(mailYmd.slice(0, 4)), mm = Number(mailYmd.slice(5, 7));
  const out = [];
  for (let r = h + 1; r < v.length; r++) {
    const row = v[r];
    const code = String(row[C.code] == null ? '' : row[C.code]).trim().replace(/\.0$/, '');
    const sos = String(row[C.so] == null ? '' : row[C.so]).match(/\d{10}/g) || [];
    if (!code || !sos.length) continue;
    const days = dateCols.map(c => ({ d: c.d, q: Number(row[c.i]) || 0 })).filter(x => x.q > 0);
    const exf = C.exf === -1 ? '' : String(row[C.exf] == null ? '' : row[C.exf]).replace(/\s+/g, ' ').trim();
    const wks = exf.match(/w\s*(\d{1,2})/gi) || [];
    const exfWeek = wks.length ? Number(wks[wks.length - 1].replace(/\D/g, '')) : '';
    let exfYear = my; if (exfWeek && mm >= 10 && exfWeek <= 10) exfYear = my + 1;   // 연말에 w01~w10 = 내년
    out.push({ sos: sos, code: code, name: C.name === -1 ? '' : String(row[C.name] || '').trim(), qty: C.qty === -1 ? '' : row[C.qty],
      factory: C.fac === -1 ? '' : String(row[C.fac] || '').trim(), remark: C.rmk === -1 ? '' : String(row[C.rmk] || '').replace(/\s+/g, ' ').trim(),
      exf: exf, exfWeek: exfWeek, exfYear: exfYear, from: days.length ? days[0].d : '', to: days.length ? days[days.length - 1].d : '',
      daysTxt: days.map(x => x.d.slice(5) + ' ' + x.q).join(', ') });
  }
  return out;
}
function updateRtpSchedule(force) {
  const found = findLatestMessageWithAttachment_(GmailApp.search(RTP_QUERY, 0, 10));
  if (!found) return { message: 'RTP 메일을 못 찾음 (' + RTP_QUERY + ')' };
  const props = PropertiesService.getScriptProperties();
  const id = found.message.getId(), mailYmd = Utilities.formatDate(found.message.getDate(), 'Asia/Seoul', 'yyyy-MM-dd');
  if (!force && props.getProperty('RTP_LAST_MAIL') === id) return { message: 'RTP 새 메일 없음 (최근 ' + mailYmd + ')' };
  let rows = null, fileName = '';
  found.attachments.forEach(att => {
    if (rows) return;
    const tmp = Drive.Files.create({ name: 'tmp_rtp_' + Date.now(), mimeType: MimeType.GOOGLE_SHEETS }, excelBlob_(att));
    try {
      const sheets = SpreadsheetApp.openById(tmp.id).getSheets();
      const order = sheets.filter(sh => /^product$/i.test(sh.getName().trim())).concat(sheets.filter(sh => !/^product$/i.test(sh.getName().trim())));
      for (let i = 0; i < order.length && !rows; i++) {
        const p = rtpParseSheet_(order[i].getDataRange().getValues(), mailYmd);
        if (p && p.length) { rows = p; fileName = att.getName() + ' / ' + order[i].getName(); }
      }
    } finally { Drive.Files.remove(tmp.id); }
  });
  if (!rows) return { message: 'RTP 첨부에서 SO # · Product 표를 못 읽음 (' + mailYmd + ') — debugRtpSchedule() 확인' };
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  let sh = ss.getSheetByName(RTP_SHEET);
  if (!sh) { sh = ss.insertSheet(RTP_SHEET); sh.setFrozenRows(1); }
  sh.clearContents();
  const vals = [RTP_HEAD].concat(rows.map(x => [x.sos.join(', '), x.code, x.name, x.qty, x.factory, x.from, x.to, x.daysTxt, x.exf, x.exfWeek, x.exfYear, x.remark, mailYmd, fileName]));
  sh.getRange(1, 1, vals.length, RTP_HEAD.length).setNumberFormat('@').setValues(vals.map(r => r.map(c => c == null ? '' : String(c))));
  sh.getRange(1, 1, 1, RTP_HEAD.length).setFontWeight('bold');
  props.setProperty('RTP_LAST_MAIL', id);
  return { message: 'RTP 생산계획 ' + mailYmd + ' 메일 · ' + rows.length + '줄 (생산 일정 있는 줄 ' + rows.filter(x => x.from).length + ')' };
}
/** [RTP생산계획] 탭 → { 'SO|제품코드': {...} } (SO가 여러 개면 각각) */
function readRtpPlan_() {
  const sh = SpreadsheetApp.openById(SPREADSHEET_ID).getSheetByName(RTP_SHEET);
  const out = {};
  if (!sh || sh.getLastRow() < 2) return out;
  sh.getRange(2, 1, sh.getLastRow() - 1, RTP_HEAD.length).getValues().forEach(r => {
    const e = { code: String(r[1]).trim(), factory: String(r[4] || ''), from: rtpYmd_(r[5]), to: rtpYmd_(r[6]), exf: String(r[8] || ''),
      exfWeek: Number(r[9]) || '', exfYear: Number(r[10]) || new Date().getFullYear(), remark: String(r[11] || '') };
    (String(r[0]).match(/\d{10}/g) || []).forEach(so => { out[so + '|' + e.code] = e; });
  });
  return out;
}
/* ── [2026-11-16] 인천공장 수출용 출고계획 (박명환[인천생산팀] 매주 메일 "인천공장 수출용 제품 출고계획 공유 건(47W)")
 *  = 인천공장판 "조성원님 원장"(출고 계획). 인천에는 명재완님 파일 같은 실적(컨테이너 번호) 자료가 없다.
 *  첨부 "수출용 출고계획(인천공장)_47W.xlsx": 유구 원장과 같은 배치 — A 플랜트 · B 컨테이너(1 = 새 컨테이너 시작) · C 출고일자 ·
 *  D 포트 · E PO번호 · F 출하확인 · G 자재코드 · H 자재내역 · I 생산처 · J 출고 수량 · K 박스 · L 팔레트 · M SO 번호 · N 변경 · O 비고
 *  기록: 사용자 구글시트 "수출용 출고계획(인천공장)" 에 메일이 올 때마다 주차 탭을 만든다 — 탭 이름 "26w47"(연도 2자리 + w + 주차).
 *        첨부 시트를 서식째 복사, 새 탭은 맨 앞. 같은 주차 메일이 다시 오면(수정본) 그 탭을 새 첨부로 바꾼다.
 *        연도가 바뀌어도 같은 파일에 "27w01" 처럼 이어 쌓는다. 예전 이름 "w47" 탭은 올해 것으로 보고 "26w47" 로 이름만 바꾼다.
 *  읽기: 최근 INC_READ_WEEKS 주 탭만 — 같은 출고일자가 여러 탭에 있으면 나중 주차 탭 값 (미뤄진 일정 반영)
 *  쓰는 곳: 컨테이너 탭(포트·일자별 대수, 플랜트 "인천") · 생산현황 출하(오늘까지 = 출하, 내일부터 = 출하 예정)
 *  실행: importTrackingReportsNow(매일 07·18시)와 업데이트 버튼. 확인: debugIncheonPlan() */
const INC_SPREADSHEET_ID = '1ljrRq9imVYeW8yoz7DFjkiBe1Jui4ZMH1bAtH7-eSJ0';
const INC_QUERY = 'subject:(인천공장 수출용 제품 출고계획) has:attachment newer_than:60d';
const INC_TAB_RE = /^(\d{2})?w(\d{1,2})$/i;   // "26w47" (예전 "w47" 도 인식)
const INC_READ_WEEKS = 26;
const INC_CNTR_TYPE = '40FT';   // 인천 첨부 B열은 "1"(대수)만 있고 규격이 없음 — 인천 부킹은 40HQ 라 40FT 로 센다

/** 첨부 시트 1장 → 줄 목록. 머리글 줄(A = "플랜트")을 찾아 열 이름으로 위치를 잡는다 */
function incParseSheet_(v) {
  const h = v.findIndex(r => String(r[0] == null ? '' : r[0]).replace(/\s+/g, '') === '플랜트');
  if (h === -1) return null;
  const head = v[h].map(x => String(x == null ? '' : x).replace(/\s+/g, ''));
  const f = (re, def) => { const i = head.findIndex(x => re.test(x)); return i === -1 ? def : i; };
  const C = { b: f(/^컨테이너/, 1), date: f(/^출고일/, 2), port: f(/^포트/, 3), po: f(/^PO/i, 4), chk: f(/^출하확인/, 5), code: f(/^자재코드/, 6),
    desc: f(/^자재내역/, 7), maker: f(/^생산처/, 8), qty: f(/^출고수량/, 9), box: f(/^박스/, 10), pal: f(/^팔레트/, 11), so: f(/^SO/i, 12), chg: f(/^변경/, 13), rmk: f(/^비고/, 14) };
  const out = [];
  let curDate = '', curPort = '';
  for (let r = h + 1; r < v.length; r++) {
    const row = v[r], g = k => (C[k] < row.length && row[C[k]] != null) ? row[C[k]] : '';
    const code = String(g('code')).trim().replace(/\.0$/, '');
    if (!code) continue;
    const d = rtpYmd_(g('date')); if (d) curDate = d;
    const p = String(g('port')).trim(); if (p) curPort = p;
    if (!curDate) continue;
    out.push({ plant: String(row[0] == null ? '' : row[0]).trim(), b: String(g('b')).trim().replace(/\.0$/, ''), date: curDate, port: p || curPort,
      po: String(g('po')).trim(), chk: String(g('chk')).trim(), code: code, desc: String(g('desc')).trim(), maker: String(g('maker')).trim(),
      qty: qtyNum_(g('qty')), box: qtyNum_(g('box')), pal: qtyNum_(g('pal')), so: String(g('so')).trim().replace(/\.0$/, ''), chg: String(g('chg')).trim(),
      rmk: String(g('rmk')).replace(/\s+/g, ' ').trim() });
  }
  return out;
}
/** 메일 → 주차 탭 이름 "26w47". 주차 = 제목·파일명의 "47W", 없으면 첫 출고일의 주차(일~토). 연말·연초 넘어가는 주는 출고일 기준으로 연도 보정 */
function incTabName_(subject, fileName, rows) {
  const m = (String(subject) + ' ' + String(fileName)).match(/(\d{1,2})\s*W(?![A-Za-z])/i);
  const first = rows && rows.length ? rows.map(x => x.date).sort()[0] : '';
  let week = m ? Number(m[1]) : (first ? rtpWeekOf_(first) : 0);
  if (!week) return '';
  let year = first ? Number(first.slice(0, 4)) : new Date().getFullYear();
  if (first && week <= 2 && first.slice(5, 7) === '12') year++;        // 12월 말 출고인데 1~2주차 = 내년 1주차
  if (first && week >= 50 && first.slice(5, 7) === '01') year--;       // 1월 초 출고인데 50주차 이상 = 작년 마지막 주
  return String(year).slice(2) + 'w' + ('0' + week).slice(-2);
}
/** 탭 이름 → 정렬 키 (예전 "w47" = 올해) */
function incTabKey_(name) {
  const m = String(name).trim().match(INC_TAB_RE);
  if (!m) return 0;
  const yy = m[1] ? Number(m[1]) : Number(String(new Date().getFullYear()).slice(2));
  return yy * 100 + Number(m[2]);
}
/** 인천 메일이 올 때마다 사용자 구글시트에 주차 탭으로 기록 (이미 기록한 메일은 건너뜀) */
function updateIncheonPlan(force) {
  const msgs = [];
  const incThreads = GmailApp.search(INC_QUERY, 0, 30);
  incThreads.forEach(t => t.getMessages().forEach(m => { if (xlsxAttachmentsOf_(m).length) msgs.push(m); }));
  if (!msgs.length) return { message: '인천 출고계획 메일 없음' };
  msgs.sort((a, b) => a.getDate() - b.getDate());   // 오래된 것부터 → 같은 주차 수정본은 뒤(최근) 메일이 덮어씀
  const props = PropertiesService.getScriptProperties();
  let done = {};
  try { done = JSON.parse(props.getProperty('INC_DONE_MAILS') || '{}'); } catch (e) {}
  const ss = SpreadsheetApp.openById(INC_SPREADSHEET_ID);
  const thisYY = String(new Date().getFullYear()).slice(2);
  ss.getSheets().forEach(sh => {   // 예전 이름 "w47" → "26w47"
    const n = sh.getName().trim(), m = n.match(/^w(\d{1,2})$/i);
    if (m) { const to = thisYY + 'w' + ('0' + m[1]).slice(-2); if (!ss.getSheetByName(to)) sh.setName(to); }
  });
  const made = [];
  msgs.forEach(m => {
    const id = m.getId();
    if (!force && done[id]) return;
    xlsxAttachmentsOf_(m).forEach(att => {
      const tmp = Drive.Files.create({ name: 'tmp_inc_' + Date.now(), mimeType: MimeType.GOOGLE_SHEETS }, excelBlob_(att));
      try {
        const src = SpreadsheetApp.openById(tmp.id).getSheets().find(sh => { const p = incParseSheet_(sh.getDataRange().getValues()); return p && p.length; });
        if (!src) return;
        const rows = incParseSheet_(src.getDataRange().getValues());
        const name = incTabName_(m.getSubject(), att.getName(), rows);
        if (!name) return;
        const old = ss.getSheetByName(name);
        const copy = src.copyTo(ss);   // 서식·열 너비째 복사
        if (old) ss.deleteSheet(old);
        copy.setName(name);
        ss.setActiveSheet(copy); ss.moveActiveSheet(1);   // 최신 주차가 맨 앞
        made.push(name + '(' + rows.length + '줄)');
        done[id] = name;
      } finally { Drive.Files.remove(tmp.id); }
    });
    if (!done[id]) done[id] = '-';
  });
  // 오래된 메일 기록은 정리 (최근 메일 것만 유지)
  const keep = {}; msgs.forEach(m => { if (done[m.getId()]) keep[m.getId()] = done[m.getId()]; });
  props.setProperty('INC_DONE_MAILS', JSON.stringify(keep));
  // [2026-12-16] 반영한 메일(탭으로 기록된 것)이 있는 스레드 → 라벨 붙이고 받은편지함에서 뺌
  try {
    const incLabel = GmailApp.getUserLabelByName(INC_MAIL_PROCESSED_LABEL) || GmailApp.createLabel(INC_MAIL_PROCESSED_LABEL);
    incThreads.forEach(t => { if (t.getMessages().some(m => keep[m.getId()] && keep[m.getId()] !== '-')) { if (t.isInInbox() || !t.getLabels().some(l => l.getName() === INC_MAIL_PROCESSED_LABEL)) mailFileAway_(t, incLabel); } });
  } catch (e) { Logger.log('인천 메일 라벨 이동 실패: ' + e.message); }
  const lastYmd = Utilities.formatDate(msgs[msgs.length - 1].getDate(), 'Asia/Seoul', 'yyyy-MM-dd');
  return { message: made.length ? '인천 출고계획 탭 기록: ' + made.join(', ') : '인천 출고계획 새 메일 없음 (최근 ' + lastYmd + ')' };
}
/** 사용자 구글시트의 최근 주차 탭들 → 줄 목록 (한 번 실행 중에는 한 번만 읽음). 같은 출고일자는 나중 주차 탭 값 */
var INC_ROWS_MEMO_ = null;
function readIncheonRows_() {
  if (INC_ROWS_MEMO_) return INC_ROWS_MEMO_;
  const byDate = {};
  try {
    const tabs = SpreadsheetApp.openById(INC_SPREADSHEET_ID).getSheets().filter(sh => incTabKey_(sh.getName()))
      .sort((a, b) => incTabKey_(a.getName()) - incTabKey_(b.getName())).slice(-INC_READ_WEEKS);
    tabs.forEach(sh => {
      const p = incParseSheet_(sheetValsMemo_(sh)) || [];
      const dates = {};
      p.forEach(x => { x.tab = sh.getName(); (dates[x.date] = dates[x.date] || []).push(x); });
      Object.keys(dates).forEach(d => { byDate[d] = dates[d]; });   // 나중 주차 탭이 같은 날짜를 덮어씀
    });
  } catch (e) { Logger.log('readIncheonRows_ 오류: ' + e); }
  const out = [];
  Object.keys(byDate).sort().forEach(d => byDate[d].forEach(x => out.push(x)));
  // 컨테이너 번호 대신 일자별 순번 (B열 값이 있는 줄 = 새 컨테이너)
  let curKey = '', n = 0;
  out.forEach(x => {
    if (x.date !== curKey) { curKey = x.date; n = 0; }
    if (x.b || !n) n++;
    x.unit = '인천 ' + x.date.slice(5).replace('-', '/') + ' #' + n;
  });
  return (INC_ROWS_MEMO_ = out);
}
/** 컨테이너 탭용: 일자·포트별 인천 컨테이너 대수 → getLedgerFresh_ 의 rows 와 같은 모양 */
function incheonLedgerRows_() {
  const m = {}, units = {};
  readIncheonRows_().forEach(x => {
    if (units[x.unit]) return;   // 컨테이너(순번)당 한 번만
    units[x.unit] = 1;
    const port = matchPortWhitelist(normPort(x.port));
    if (!port) return;
    const d = new Date(x.date + 'T00:00:00');
    const name = (d.getMonth() + 1) + '월' + d.getDate() + '일';
    const k = name + '|' + port;
    if (!m[k]) m[k] = { date: name, week: weekLabelOf(d), weekSort: mondayOf(d).getTime(), dateKey: dateKeyOf(d), port: port,
      c20: 0, c40: 0, etc: 0, volumes: {}, s20: 0, s40: 0, sEtc: 0, plant: '인천' };
    m[k].c40++; m[k].volumes[INC_CNTR_TYPE] = (m[k].volumes[INC_CNTR_TYPE] || 0) + 1;
  });
  return Object.keys(m).map(k => m[k]);
}
/** 확인용: 최근 인천 메일 첨부를 읽어(시트에 쓰지 않음) 몇 줄·몇 대가 잡히는지·어떤 탭 이름이 될지, 생산현황과 몇 줄이 연결되는지 */
function debugIncheonPlan() {
  const msgs = [];
  GmailApp.search(INC_QUERY, 0, 30).forEach(t => t.getMessages().forEach(m => { if (xlsxAttachmentsOf_(m).length) msgs.push(m); }));
  Logger.log('검색 "' + INC_QUERY + '" → 첨부 있는 메일 ' + msgs.length + '개');
  msgs.forEach(m => {
    Logger.log('메일 ' + Utilities.formatDate(m.getDate(), 'Asia/Seoul', 'yyyy-MM-dd') + ' "' + m.getSubject() + '"');
    xlsxAttachmentsOf_(m).forEach(att => {
      const tmp = Drive.Files.create({ name: 'tmp_inc_dbg_' + Date.now(), mimeType: MimeType.GOOGLE_SHEETS }, excelBlob_(att));
      try {
        SpreadsheetApp.openById(tmp.id).getSheets().forEach(sh => {
          const p = incParseSheet_(sh.getDataRange().getValues());
          Logger.log('  ' + att.getName() + ' / "' + sh.getName() + '" → ' + (p ? p.length + '줄, 컨테이너 ' + p.filter(x => x.b).length + '대 → 탭 "' + incTabName_(m.getSubject(), att.getName(), p) + '"' : '"플랜트" 머리글 없음'));
          (p || []).slice(0, 6).forEach(x => Logger.log('     ' + x.date + ' ' + x.port + ' · ' + x.so + ' ' + x.code + ' ' + x.qty + (x.b ? ' (컨테이너 시작)' : '')));
        });
      } finally { Drive.Files.remove(tmp.id); }
    });
  });
  const inc = readIncheonRows_(), po = getMalaysiaPoRows_(true);
  const keys = {}; po.forEach(r => { keys[r.so + '||' + r.code] = 1; });
  Logger.log('인천 구글시트 최근 주차 탭 합계 ' + inc.length + '줄 (같은 날짜는 나중 주차 값) 중 생산현황(PO)과 SO·제품코드가 맞는 줄 ' + inc.filter(x => keys[x.so + '||' + x.code]).length +
    ' · 컨테이너 탭 반영 ' + incheonLedgerRows_().length + '건(일자·포트)');
}

/** 확인용: 최신 RTP 메일 첨부를 읽어(시트에 쓰지 않음) 몇 줄이 생산현황과 연결되는지 */
function debugRtpSchedule() {
  const found = findLatestMessageWithAttachment_(GmailApp.search(RTP_QUERY, 0, 10));
  if (!found) { Logger.log('메일 없음: ' + RTP_QUERY); return; }
  const mailYmd = Utilities.formatDate(found.message.getDate(), 'Asia/Seoul', 'yyyy-MM-dd');
  Logger.log('메일 ' + mailYmd + ' "' + found.message.getSubject() + '" · 첨부 ' + found.attachments.map(a => a.getName()).join(', '));
  found.attachments.forEach(att => {
    const tmp = Drive.Files.create({ name: 'tmp_rtp_dbg_' + Date.now(), mimeType: MimeType.GOOGLE_SHEETS }, excelBlob_(att));
    try {
      SpreadsheetApp.openById(tmp.id).getSheets().forEach(sh => {
        const p = rtpParseSheet_(sh.getDataRange().getValues(), mailYmd);
        Logger.log('  시트 "' + sh.getName() + '" → ' + (p ? p.length + '줄 (생산 일정 ' + p.filter(x => x.from).length + '줄)' : '표 없음'));
        (p || []).slice(0, 5).forEach(x => Logger.log('     ' + x.sos.join('/') + ' ' + x.code + ' ' + x.qty + ' · ' + (x.from ? x.from + '~' + x.to : '일정 없음') + ' · Ex-factory ' + (x.exf || '-')));
      });
    } finally { Drive.Files.remove(tmp.id); }
  });
  const rtp = readRtpPlan_(), rows = getMalaysiaPoRows_(true);
  Logger.log('[RTP생산계획] 탭 키 ' + Object.keys(rtp).length + ' · 생산현황 ' + rows.length + '줄 중 연결 ' + rows.filter(r => rtp[r.so + '|' + r.code]).length + '줄');
}
