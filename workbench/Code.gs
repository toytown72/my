const SS_ID = '1wcAKGRF_rkpOU7FWw7gOsh1PGha-VeNNXam4c4JXF4o';
const SHEET_ACT = '누적';
const SHEET_BUD = '팀예산';

// 공급계획 (2003 플랜트 공급계획)
const SUP_ID = '1FkcI5ezArVPaRz9lDBoGqOLx59_Kn9snHJ9i6AGpGJE';
const SHEET_SUP = '정리';

// 업무일정표
const SCH_ID = '1FHN7CjlIKe34u3hgHvek-nBK2_AJOUdCVy_40Q1Tq70';
const SHEET_SCH = '업무일정표';

// 포워더 KPI 점검결과 시트 ID(KPI_ID)는 KpiData.gs, RTP @RAW 시트 ID(RAW_ID)는 RtpData.gs 에 있음

// 공급계획 옵션
var SUP_CFG = {
  weekPattern: /(?:^|[^A-Za-z])W\s*(\d{1,2})(?!\d)/i, // 주차 시트 이름 규칙 (예: W42, W42 공급계획)
  gubun: '공급계획', // 주차 시트 '구분' 열에서 이 값인 행만 사용 (판매계획·판매오더 행은 사유 판단에만 사용)
  // (선택) 자재 → 프로젝트·제품군·생산처. 취합용 파일 '전사제품공급계획상세' A~I열(제품코드~생산처)을 이 이름의 탭에 그대로 붙여넣기
  master: '품목마스터',
  reasonMin: 1000,  // 사유 대상: 자재별 '증감 계'(4개월 합계)가 ±1K 이상 (취합용 상세 시트 증감 계 필터와 같음)
  detailMin: 300,   // 월별 원인 판단 시 무시할 작은 월 증감
  sameMin: 500,     // 제품군 증감이 이 값 이하면 '변동사항 없음'
  // 취합용 요약 표기 (생산처 → 요약에 쓰는 이름)
  makerAlias: { '비렉스테크(말련)': '말련비렉스테크', '베트남공장': '파워넷VT', '인니공장': '동림' },
  // 납품처 → 법인/고객 이름 (위에서부터 먼저 맞는 것)
  custAlias: [[/COWAY\s*\(M\)/i, '말련법인'], [/Coway USA.*시판/i, '미국시판법인'], [/Coway USA/i, '미국방판법인'],
    [/COWAY VINA/i, '베트남법인'], [/COWAY INTERNATIONAL INDONES/i, '인니법인'], [/THAILAND/i, '태국법인'],
    [/Coway EU/i, '유럽법인'], [/AU WAREHOUSE/i, '호주'], [/GEWEI/i, 'GEWEI'], [/WATERSTAND/i, 'WATERSTAND']]
};

// 원본 탭 목록
function sourceList_() {
  return [
    { group: '물류비보고', id: SS_ID, sheets: [SHEET_ACT, SHEET_BUD] },
    { group: '공급계획', id: SUP_ID, sheets: [] },   // 파일 바로가기만
    { group: '업무일정', id: SCH_ID, sheets: [] },   // 파일 바로가기
    { group: '포워더 KPI', id: KPI_ID, sheets: [] }, // 점검결과 파일 바로가기
    { group: 'RTP 작성', id: RAW_ID, sheets: [] },   // @RAW_ZMMR2110 시트 바로가기
    { group: 'FCST 요약', id: FC_ID, sheets: [] },   // W주차_월별판매계획 / 세부시트 (FC_ID는 FcstData.gs)
    { group: 'FedEx 미납', id: FX_ID, sheets: ['미납장부', '월별현황', '담당자마스터'] }   // FedEx관련 시트 바로가기 (FX_ID는 FedexData.gs)
  ];
}

var CFG = {
  cats: ['수출부대비','해상운임','내륙운송비'],
  customsCat: '통관수수료',
  ACC_DOM: '운반비-제상품운송비(국내)', ACC_INT: '운반비-제상품운송비(국외)', ACC_CUS: '지급수수료-대행용역수수료(기타)',
  regions: [
    { name: '동남아', rows: ['말련','태국','인니','베트남','인도'] },
    { name: '북미',   rows: ['미국(시판)','미국(방판)','미국(NECOA)'] }
  ],
  monthBudget: [
    { rows: ['말련'], keys: ['말련'] }, { rows: ['태국'], keys: ['태국'] },
    { rows: ['인니','베트남','인도'], keys: ['일반(법인)'] },
    { rows: ['미국(시판)'], keys: ['미국(시판)'] }, { rows: ['미국(방판)'], keys: ['미국(방판)'] }, { rows: ['미국(NECOA)'], keys: ['미국(NECOA)'] }
  ],
  // 누적(전체) 예산: 태국은 일반(법인) 예산에서 태국법인으로 옮겨 받은 금액(가용예산)이 따로 있어 함께 더함
  cumBudget: [
    { rows: ['말련'], keys: ['말련'] },
    { rows: ['태국','인니','베트남','인도'], keys: ['일반(법인)','태국'] },
    { rows: ['미국(시판)'], keys: ['미국(시판)'] }, { rows: ['미국(방판)'], keys: ['미국(방판)'] }, { rows: ['미국(NECOA)'], keys: ['미국(NECOA)'] }
  ],
  customs: [
    { region: '동남아', name: '말련',    ents: ['말련'],          keys: ['말련'],       plants: ['유구','인천','포천'], note: '' },
    { region: '동남아', name: '말련 외', ents: ['말련 외','태국'], keys: ['일반(법인)'], plants: ['유구','인천','포천'], note: '말련 외 통관제비용 통합 처리' },
    { region: '북미',   name: '미국',    ents: ['미국'],          keys: ['미국(시판)','미국(방판)','미국(NECOA)'], plants: ['유구','인천'], note: '북미향 통관제비용 통합 처리' }
  ]
};

// Index.html 안의 <?!= include('Kpi') ?> 등으로 다른 HTML 파일(Kpi, Rtp, RtpCore)을 끼워 넣음
function doGet() {
  return HtmlService.createTemplateFromFile('Index').evaluate().setTitle('이한상 업무 자동화');
}
// HTML 파일이 없거나 이름이 틀려도 웹앱 전체가 멈추지 않도록, 그 자리에 안내만 표시
function include(name) {
  try { return HtmlService.createHtmlOutputFromFile(name).getContent(); }
  catch (e) {
    return '<div style="margin:12px 0;padding:10px 14px;border:1px solid #D32F2F;border-radius:6px;background:#FDECEC;color:#D32F2F;font-size:13px">' +
      'Apps Script 편집기에 HTML 파일 "' + name + '" 이(가) 없습니다. + → HTML → 이름 "' + name + '" 으로 만들어 주세요.</div>';
  }
}

function getSources() {
  return sourceList_().map(function (s) {
    var base = 'https://docs.google.com/spreadsheets/d/' + s.id + '/edit';
    var links = [];
    try {
      var ss = SpreadsheetApp.openById(s.id);
      (s.sheets || []).forEach(function (n) {
        var sh = findSheetCI_(ss, n);
        if (sh) links.push({ name: sh.getName(), url: base + '#gid=' + sh.getSheetId() });
      });
      if (s.weeks) weekSheets_(ss).slice(0, 4).forEach(function (w) { links.push({ name: w.name, url: base + '#gid=' + w.sh.getSheetId() }); });
      if (!links.length) links.push({ name: ss.getName(), url: base });
    } catch (e) {
      links.push({ name: '열기 (권한 확인 필요)', url: base });
    }
    return { group: s.group, links: links };
  });
}

function readSheet_(name) {
  var sh = SpreadsheetApp.openById(SS_ID).getSheetByName(name);
  if (!sh) throw new Error('"' + name + '" 시트를 찾을 수 없습니다.');
  return sh.getDataRange().getValues();
}
function getMonths() {
  var s = {};
  parseActuals_(readSheet_(SHEET_ACT)).forEach(function (r) { s[r.y * 100 + r.m] = 1; });
  return Object.keys(s).map(Number).sort(function (a, b) { return b - a; });
}
function getReport(ym) {
  ym = Number(ym);
  return buildReport_(readSheet_(SHEET_ACT), readSheet_(SHEET_BUD), Math.floor(ym / 100), ym % 100);
}

function norm_(s){ return String(s == null ? '' : s).replace(/\s+/g, ''); }
function num_(v){ if (typeof v === 'number') return v; var n = Number(String(v == null ? '' : v).replace(/[,\s원]/g, '')); return isNaN(n) ? 0 : n; }
function toYM_(v){
  if (v instanceof Date) return { y: v.getFullYear(), m: v.getMonth() + 1 };
  if (typeof v === 'number' && v > 20000 && v < 80000) { var d = new Date(Math.round((v - 25569) * 864e5)); return { y: d.getUTCFullYear(), m: d.getUTCMonth() + 1 }; }
  var mt = String(v == null ? '' : v).trim().match(/^(\d{4})[.\-\/]?(\d{1,2})/);
  return mt ? { y: +mt[1], m: +mt[2] } : null;
}
function sum_(arr, f){ var s = 0; arr.forEach(function(x){ s += f(x); }); return s; }
function id_(x){ return x; }
function findSheetCI_(ss, name){
  var n = norm_(name).toLowerCase(), all = ss.getSheets();
  for (var i = 0; i < all.length; i++) if (norm_(all[i].getName()).toLowerCase() === n) return all[i];
  return null;
}

/* ===================== 업무일정표 ===================== */
// 시트 형태 2가지 자동 인식
//  ① 격자형: 한 행에 월/화/수/목/금 머리글이 있고, 왼쪽 열에 주차(1주차·매주 등) 또는 월(10월 등)
//  ② 목록형: 업무 열 + 요일 / 주차 / 월상세(해당월) / 주기 / 비고 열
// 월상세에 월이 적힌 업무는 그 월에만 표시
// 파일 안의 모든 시트를 읽어 업무를 모음 → 시트·행을 추가/수정하면 웹앱 알림에 자동 반영
function getSchedule(){
  var ss;
  try { ss = SpreadsheetApp.openById(SCH_ID); }
  catch (e) { throw new Error('업무일정 파일을 열 수 없습니다 (권한/ID 확인): ' + e.message); }
  var items = [], info = [], url = '';
  ss.getSheets().forEach(function (sh) {
    if (sh.isSheetHidden()) return;
    var V = scheduleValues_(sh), got = [];
    try { got = parseSchedule_(V); } catch (e) {}
    got.forEach(function (it) { it.sheet = sh.getName(); items.push(it); });
    info.push(sh.getName() + ' ' + got.length + '건');
    if (got.length && !url) url = 'https://docs.google.com/spreadsheets/d/' + SCH_ID + '/edit#gid=' + sh.getSheetId();
  });
  if (!url) url = 'https://docs.google.com/spreadsheets/d/' + SCH_ID + '/edit';
  return { items: items, url: url, info: info.join(' · '),
           parseError: items.length ? '' : '요일/주차/업무 머리글을 찾지 못했습니다 (' + info.join(', ') + ')' };
}
function scheduleValues_(sh){
  var rg = sh.getDataRange(), V = rg.getDisplayValues();
  rg.getMergedRanges().forEach(function (m) {               // 병합 셀 값 채우기
    var r0 = m.getRow() - 1, c0 = m.getColumn() - 1, v = V[r0] ? V[r0][c0] : '';
    for (var i = 0; i < m.getNumRows(); i++) for (var j = 0; j < m.getNumColumns(); j++) if (V[r0 + i]) V[r0 + i][c0 + j] = v;
  });
  return V;
}
// Apps Script 편집기에서 실행 → [실행 로그]에서 읽힌 업무 확인용
function checkSchedule(){
  var d = getSchedule();
  Logger.log(d.info);
  d.items.forEach(function (it) {
    Logger.log('[' + it.sheet + '] ' + it.text + ' | 요일:' + (it.dow ? it.dow.map(function (x) { return DAYS_[x]; }).join(',') : '-') +
      ' | 주차:' + (it.week || '-') + ' | 월:' + (it.months || '-') + (it.note ? ' | ' + it.note : ''));
  });
  if (d.parseError) Logger.log(d.parseError);
}
var DAYS_ = '일월화수목금토';
function schDow_(s){
  s = String(s || '').replace(/\s/g, ''); if (!s) return null;
  if (/매일|평일|월[~\-]금/.test(s)) return [1, 2, 3, 4, 5];
  s = s.replace(/매월|월간|월말|월초|개월|\d+월|월상세|요일|매주|마다|격주|주차|\d+주/g, '');
  var r = s.match(/([월화수목금토일])[~\-]([월화수목금토일])/), out = [];
  if (r) { for (var d = DAYS_.indexOf(r[1]); d <= DAYS_.indexOf(r[2]); d++) out.push(d); return out; }
  for (var i = 0; i < s.length; i++) { var k = DAYS_.indexOf(s[i]); if (k >= 0 && out.indexOf(k) < 0) out.push(k); }
  return out.length ? out : null;
}
function schWeek_(s){
  s = String(s || '').replace(/\s/g, ''); if (!s) return null;
  if (/마지막주|말주|last/i.test(s)) return [-1];
  var ord = { '첫째': 1, '둘째': 2, '셋째': 3, '넷째': 4, '다섯째': 5 }, out = [];
  Object.keys(ord).forEach(function (k) { if (s.indexOf(k) >= 0) out.push(ord[k]); });
  var re = /([\d~\-,\/]+)(?:주|번째주)/g, m;
  while ((m = re.exec(s))) {
    m[1].split(/[,\/]/).forEach(function (p) {
      var rr = p.match(/^(\d)[~\-](\d)$/);
      if (rr) for (var i = +rr[1]; i <= +rr[2]; i++) out.push(i); else if (/^\d$/.test(p)) out.push(+p);
    });
  }
  if (!out.length && /^[1-5]$/.test(s)) out.push(+s);
  out = out.filter(function (x, i) { return x >= 1 && x <= 5 && out.indexOf(x) === i; });
  return out.length ? out : null;
}
function schMonths_(s){
  s = String(s || '').replace(/\s/g, '').replace(/\d{4}[.\-\/년]/g, ''); if (!s) return null;
  var out = [], m, re = /((?:\d{1,2}[,\/·、.]?)+)월/g;
  s.replace(/(\d{1,2})[~\-](\d{1,2})월/g, function (_, a, b) { for (var i = +a; i <= +b; i++) out.push(i); return ''; });
  while ((m = re.exec(s))) m[1].split(/[,\/·、.]/).forEach(function (x) { if (x) out.push(+x); });
  if (!out.length) { var d = s.match(/^(\d{1,2})[.\-\/]\d{1,2}$/); if (d) out.push(+d[1]); }
  if (!out.length && /^\d{1,2}$/.test(s)) out.push(+s);
  out = out.filter(function (x, i) { return x >= 1 && x <= 12 && out.indexOf(x) === i; });
  return out.length ? out : null;
}
function schText_(t){ return String(t || '').replace(/^[\s\-•·▶▷○●*]+/, '').trim(); }
function parenMonths_(t){ var m = String(t).match(/[(\[]([^)\]]*월[^)\]]*)[)\]]/); return m ? schMonths_(m[1]) : null; }
function parseSchedule_(V){
  for (var r = 0; r < Math.min(V.length, 15); r++) {
    var dc = {};
    V[r].forEach(function (v, j) { var m = norm_(v).match(/^([월화수목금토일])(요일)?$/); if (m) dc[j] = DAYS_.indexOf(m[1]); });
    if (Object.keys(dc).length >= 3) return parseSchGrid_(V, r, dc);
  }
  return parseSchList_(V);
}
function parseSchGrid_(V, r, dc){
  var cols = Object.keys(dc).map(Number), first = Math.min.apply(null, cols), H = V[r].map(norm_), mcol = -1, ncol = -1, items = [];
  H.forEach(function (h, j) { if (/월상세|해당월|적용월/.test(h)) mcol = j; else if (/비고|상세|메모/.test(h)) ncol = j; });
  for (var i = r + 1; i < V.length; i++) {
    var label = V[i].slice(0, first).join(' ').trim(), wk = schWeek_(label);
    var mo = schMonths_(mcol >= 0 ? V[i][mcol] : '') || schMonths_(label);
    var note = ncol >= 0 ? String(V[i][ncol] || '').trim() : '';
    cols.forEach(function (j) {
      String(V[i][j] || '').split(/\n/).forEach(function (t) {
        t = schText_(t); if (!t) return;
        items.push({ text: t, dow: [dc[j]], week: wk, months: parenMonths_(t) || mo, note: note });
      });
    });
  }
  return items;
}
function parseSchList_(V){
  var K = { text: ['업무','업무내용','내용','업무명','항목','할일','업무항목'], dow: ['요일'], week: ['주차','주','주간'],
            month: ['월상세','해당월','적용월','월','월별'], cycle: ['주기','구분','반복','일정','시기'], note: ['비고','상세','세부내용','메모'] };
  var h = -1, H;
  for (var r = 0; r < Math.min(V.length, 15); r++) {
    var R = V[r].map(norm_);
    if (K.text.some(function (k) { return R.indexOf(k) >= 0; })) { h = r; H = R; break; }
  }
  if (h < 0) return [];
  function col(names){
    for (var k = 0; k < names.length; k++) { var x = H.indexOf(names[k]); if (x >= 0) return x; }
    for (k = 0; k < names.length; k++) { if (names[k].length < 2) continue; for (var j = 0; j < H.length; j++) if (H[j].indexOf(names[k]) >= 0) return j; }
    return -1;
  }
  var c = {}; Object.keys(K).forEach(function (k) { c[k] = col(K[k]); });
  if (c.month === c.text) c.month = -1;
  var items = [];
  for (var i = h + 1; i < V.length; i++) {
    var row = V[i], g = function (j) { return j >= 0 ? String(row[j] || '').trim() : ''; };
    var cyc = g(c.cycle), mcell = g(c.month);
    var dow = schDow_(g(c.dow)) || schDow_(cyc), wk = schWeek_(g(c.week)) || schWeek_(cyc);
    var mo = schMonths_(mcell) || schMonths_(cyc);
    if (!dow && !wk && !mo && items.length) { var pv = items[items.length - 1]; dow = pv.dow; wk = pv.week; }   // 위 행과 같은 요일/주차 (병합 안 된 경우)
    var mtxt = mcell.replace(/[\d,\/·、.~\-\s]*월/g, '').replace(/^[\s:：\-]+/, '').trim();   // 월상세의 설명 글
    var note = [g(c.note), mtxt].filter(String).join(' / ');
    g(c.text).split(/\n/).forEach(function (t) {
      t = schText_(t); if (!t) return;
      items.push({ text: t, dow: dow, week: wk, months: parenMonths_(t) || mo, note: note });
    });
  }
  return items;
}

/* ===================== 공급계획 ===================== */
function txt_(v){
  if (v instanceof Date) return Utilities.formatDate(v, 'Asia/Seoul', 'yyyy-MM-dd');
  var s = String(v == null ? '' : v).trim();
  return /^#(N\/A|REF!|VALUE!|NAME\?|DIV\/0!|ERROR!|NUM!)/.test(s) ? '' : s;
}
function isMonthHdr_(v){
  if (v instanceof Date) return true;
  var s = norm_(v), m = s.match(/^(\d{4})[.\-\/]?(\d{1,2})월?$/);
  if (m) return +m[2] >= 1 && +m[2] <= 12;
  return /^(1[0-2]|[1-9])월$/.test(s);
}
function monthLabel_(v){
  if (v instanceof Date) return Utilities.formatDate(v, 'Asia/Seoul', 'yyyy.MM') + '월';
  var s = String(v).trim(), m = norm_(s).match(/^(\d{4})[.\-\/]?(\d{1,2})월?$/);
  return m ? m[1] + '.' + ('0' + m[2]).slice(-2) + '월' : s;
}
function monthKey_(l){
  var s = norm_(l), m = s.match(/(\d{4})\D?(\d{1,2})/);
  if (m) return m[1] + '.' + ('0' + m[2]).slice(-2);
  m = s.match(/(\d{1,2})월/); return m ? ('0' + m[1]).slice(-2) : s;
}
function wkNum_(s){ var m = String(s || '').match(SUP_CFG.weekPattern); return m ? +m[1] : null; }
function sameWeek_(a, b){ var x = wkNum_(a), y = wkNum_(b); return x != null && y != null ? x === y : norm_(a) === norm_(b); }
function findWeek_(list, label){ for (var i = 0; i < list.length; i++) if (sameWeek_(list[i].name, label)) return i; return -1; }

// 주차 시트 목록 (최신 주차가 앞). 같은 주차 시트가 여러 개면 이름이 가장 짧은 시트 사용
function weekSheets_(ss){
  var by = {};
  ss.getSheets().forEach(function (sh) {
    var n = sh.getName(); if (norm_(n) === norm_(SHEET_SUP)) return;
    var w = wkNum_(n); if (w == null) return;
    if (!by[w] || n.length < by[w].name.length) by[w] = { name: n, w: w, sh: sh };
  });
  var list = Object.keys(by).map(function (k) { return by[k]; });
  if (!list.length) return list;
  return list.sort(function (a, b) { return b.w - a.w; });   // 숫자가 클수록 최신 (W43 > W42 > W41)
}

function supplyMeta_(V){
  var h = -1;
  for (var i = 0; i < Math.min(V.length, 40); i++) { var R = V[i].map(norm_); if (R.indexOf('자재') >= 0 && R.indexOf('구분') >= 0) { h = i; break; } }
  if (h < 0) throw new Error('정리 시트에서 헤더(자재, 구분)를 찾지 못했습니다.');
  var H = V[h].map(norm_), U = h > 0 ? V[h - 1].map(function (x) { return txt_(x); }) : [];
  var blocks = [], cur = null;
  for (var j = 0; j < H.length; j++) {
    if (isMonthHdr_(V[h][j])) { if (!cur) cur = { label: U[j] || '', months: [], cols: [] }; cur.months.push(monthLabel_(V[h][j])); cur.cols.push(j); }
    else if (H[j] === '합계' && cur) { cur.tot = j; blocks.push(cur); cur = null; }
    else cur = null;
  }
  if (blocks.length < 2) throw new Error('정리 시트에서 금주/전주 월별 블록을 찾지 못했습니다.');
  if (!blocks[0].label) blocks[0].label = '금주';
  if (!blocks[1].label) blocks[1].label = '전주';
  return { h: h, H: H, blocks: blocks };
}
/* ===== 증감 사유 (취합용 '요약' 양식) =====
 *  [생산처] 법인향 프로젝트 모델 x.xK↑_11월 오더생성 및 12월 판매계획 증가에 따른 공급계획 증가
 *  - 월별 원인: 금주 공급계획이 같은 시트의 판매오더 이내면 '오더', 판매계획 이내면 '판매계획'
 *  - 합계는 거의 같고 월 사이로 옮겨가면 'm월→n월 단축(앞당김)/이월' */
function kq_(n){ return (Math.round(Math.abs(n) / 100) / 10).toFixed(1) + 'K'; }
function arrow_(n){ return n > 0 ? '↑' : '↓'; }
function monNm_(m){ var x = String(m || '').match(/(\d{1,2})월/); return x ? +x[1] + '월' : String(m || ''); }
function makerNm_(m){ return SUP_CFG.makerAlias[m] || m || '생산처 미등록'; }
function custNm_(c){
  var s = String(c || '').split(' / ')[0];
  for (var i = 0; i < SUP_CFG.custAlias.length; i++) if (SUP_CFG.custAlias[i][0].test(s)) return SUP_CFG.custAlias[i][1];
  return s;
}
function baseModel_(name){ return String(name || '').split('(')[0].replace(/_[A-Z]{2}$/, '').trim(); }
// 월별 원인 목록 [{m, t}] (s: +1 증가 / -1 감소)
function causeParts_(u, s, months){
  var out = [], lim = Math.max(SUP_CFG.detailMin, Math.abs(u.gapT) * 0.2);
  u.gap.forEach(function (g, i) {
    if (!g || (g > 0 ? 1 : -1) !== s || Math.abs(g) < lim) return;
    var cur = u.cur[i], pl = (u.plan || [])[i] || 0, od = (u.order || [])[i] || 0, pv = (u.prev || [])[i] || 0, t;
    // 증가분이 오더 안이면 오더생성 / 판매계획 안이거나 전주에 이미 오더만큼 있었으면(오더 위로 늘어남) 판매계획 증가
    if (s > 0) t = od >= cur ? '오더생성' : (pl >= cur || pv >= od) ? '판매계획 증가' : '오더·판매계획 증가';
    else t = !cur && !pl && !od ? '판매계획 삭제' : cur <= od ? '오더 감소' : '판매계획 감소';
    out.push({ i: i, m: monNm_(months[i]), t: t });
  });
  return out;
}
function causeText_(parts, s){
  var by = {}, order = [];
  parts.sort(function (a, b) { return a.i - b.i; }).forEach(function (p) {
    if (!by[p.t]) { by[p.t] = []; order.push(p.t); }
    if (by[p.t].indexOf(p.m) < 0) by[p.t].push(p.m);
  });
  var t = order.map(function (k) { return by[k].map(function (m) { return m.replace('월', ''); }).join('·') + '월 ' + k; }).join(' 및 ');
  return (t ? t + '에 따른 ' : '') + '공급계획 ' + (s > 0 ? '증가' : '감소');
}
function autoReason_(o, months){
  var head = '[' + makerNm_(o.maker) + '] ' + custNm_(o.cust) + '향 ' + (o.proj ? o.proj + ' ' : '') + baseModel_(o.name) + ' ';
  // 사유는 증감 계(4개월 합계) 기준만 — 합계가 그대로인 월 이동은 표의 '월 이동' 표시로만 보여줌
  if (Math.abs(o.gapT) < SUP_CFG.reasonMin || !months) return '';
  var s = o.gapT > 0 ? 1 : -1;
  return head + kq_(o.gapT) + arrow_(o.gapT) + '_' + causeText_(causeParts_(o, s, months), s);
}
// 월 이동: 줄어든 달과 늘어난 달이 함께 있으면, 가장 크게 줄어든 달 → 가장 크게 늘어난 달, 수량은 둘 중 작은 값
function monthMove_(gap, months){
  var lo = -1, hi = -1;
  gap.forEach(function (g, i) { if (g < 0 && (lo < 0 || g < gap[lo])) lo = i; if (g > 0 && (hi < 0 || g > gap[hi])) hi = i; });
  if (lo < 0 || hi < 0) return null;
  return { from: monNm_(months[lo]), to: monNm_(months[hi]), qty: Math.min(-gap[lo], gap[hi]), early: hi < lo };
}

/* 취합용 양식 요약: 생산처 × 제품군 표 + 제품군별 사유 문장
 *  rows: compareWeeks_ 결과 행 (maker·fam·plan·order 채워진 상태) */
function supSummary_(rows, months, title){
  var C = SUP_CFG, n = months.length, z = function () { return months.map(function () { return 0; }); };
  function addTo(a, b){ b.forEach(function (x, i) { a[i] += x || 0; }); }
  function tot(a){ return sum_(a, id_); }
  // 1) 표
  var fams = [], F = {};
  rows.forEach(function (o) {
    var f = o.fam || o.cls || '기타', m = makerNm_(o.maker);
    if (!F[f]) { F[f] = { fam: f, makers: {}, order: [], prev: z(), cur: z() }; fams.push(f); }
    var g = F[f];
    if (!g.makers[m]) { g.makers[m] = { maker: m, prev: z(), cur: z() }; g.order.push(m); }
    addTo(g.makers[m].prev, o.prev); addTo(g.makers[m].cur, o.cur); addTo(g.prev, o.prev); addTo(g.cur, o.cur);
  });
  var famOrder = ['정수기', '청정기', '비데', '연수기', '제습기', '전기레인지', '음식물처리기'];
  fams.sort(function (a, b) { var x = famOrder.indexOf(a), y = famOrder.indexOf(b); return (x < 0 ? 99 : x) - (y < 0 ? 99 : y) || (a < b ? -1 : 1); });
  function line(kind, fam, maker, p, c){
    var g = c.map(function (x, i) { return x - p[i]; });
    return { kind: kind, fam: fam, maker: maker, prev: p, prevT: tot(p), cur: c, curT: tot(c), gap: g, gapT: tot(g) };
  }
  var table = [], P = z(), Cu = z();
  fams.forEach(function (f) {
    var g = F[f];
    g.order.sort().forEach(function (m) { table.push(line('row', f, g.makers[m].maker, g.makers[m].prev, g.makers[m].cur)); });
    table.push(line('sub', f, '소계', g.prev, g.cur)); addTo(P, g.prev); addTo(Cu, g.cur);
  });
  var all = line('tot', '', '합계', P, Cu); table.push(all);

  // 2) 사유: 같은 생산처·법인·프로젝트(모델) 끼리 합쳐서 판단 (색상·국가코드만 다른 자재는 한 품목으로)
  var nm = n + '개월', text = [];
  text.push({ lv: 0, t: (title || '') + ' ' + nm + ' 공급계획 전주 比 ' + (Math.abs(all.gapT) <= C.sameMin ? '변동사항 없음' :
    kq_(all.gapT) + ' ' + (all.gapT > 0 ? '증가' : '감소')) + ' (' + kq_(all.prevT) + ' → ' + kq_(all.curT) + ')' });
  fams.forEach(function (f, fi) {
    var sub = table.filter(function (r) { return r.kind === 'sub' && r.fam === f; })[0];
    var mk = table.filter(function (r) { return r.kind === 'row' && r.fam === f && Math.abs(r.gapT) >= 100; });
    var head = (fi + 1) + ') ' + f + '군 : ' + nm + ' 공급계획 전주 比 ';
    if (Math.abs(sub.gapT) <= C.sameMin && !mk.length) { text.push({ lv: 1, t: head + '변동사항 없음' }); return; }
    text.push({ lv: 1, t: head + (Math.abs(sub.gapT) <= C.sameMin ? '변동 미미 (' + (sub.gapT >= 0 ? '+' : '-') + kq_(sub.gapT) + ')' : kq_(sub.gapT) + ' ' + (sub.gapT > 0 ? '증가' : '감소')) +
      (mk.length > 1 ? ' (' + mk.map(function (r) { return r.maker + ' ' + kq_(r.gapT) + arrow_(r.gapT); }).join(', ') + ')' : '') });
    // 자재별 증감 계 ±1K 이상만 (취합용 상세 시트에서 증감 계 필터 거는 것과 같음)
    var units = rows.filter(function (o) { return (o.fam || o.cls || '기타') === f && Math.abs(o.gapT) >= C.reasonMin; }).map(function (o) {
      return { maker: makerNm_(o.maker), corp: custNm_(o.cust), label: (o.proj ? o.proj + ' ' : '') + baseModel_(o.name),
               cur: o.cur, prev: o.prev, gap: o.gap, gapT: o.gapT, plan: o.plan, order: o.order };
    });
    // 생산처·법인·방향이 같은 자재가 여러 개면 한 줄로 묶고 ▶ 상세 품목
    var G = {}, go = [];
    units.forEach(function (u) {
      var k = u.maker + '|' + u.corp + '|' + (u.gapT > 0 ? '+' : '-');
      if (!G[k]) { G[k] = []; go.push(k); } G[k].push(u);
    });
    go.map(function (k) { return G[k]; })
      .sort(function (a, b) { return Math.abs(tot(b.map(function (u) { return u.gapT; }))) - Math.abs(tot(a.map(function (u) { return u.gapT; }))); })
      .forEach(function (us) {
        var S = tot(us.map(function (u) { return u.gapT; })), s = S > 0 ? 1 : -1;
        us.sort(function (a, b) { return Math.abs(b.gapT) - Math.abs(a.gapT); });
        var parts = []; us.forEach(function (u) { parts = parts.concat(causeParts_(u, s, months)); });
        var u0 = us[0], who = '[' + u0.maker + '] ' + u0.corp + '향 ';
        if (us.length === 1) { text.push({ lv: 2, t: who + u0.label + ' ' + kq_(S) + arrow_(S) + '_' + causeText_(parts, s) }); return; }
        text.push({ lv: 2, t: who + kq_(S) + arrow_(S) + '_' + causeText_(parts, s) });
        text.push({ lv: 3, t: '▶ 상세 품목 : ' + us.map(function (u) { return u.label + ' ' + kq_(u.gapT) + arrow_(u.gapT); }).join(', ') });
      });
  });
  return { months: months, table: table, text: text };
}
// 자재코드 기준으로 합치기 (SAP 전주공급계획은 납품처 이름이 금주와 다르게 나오는 경우가 있어 행이 어긋나지 않도록)
function byCode_(T){
  var rows = {}, order = [];
  T.order.forEach(function (k) {
    var r = T.rows[k], c = r.code;
    if (!rows[c]) { rows[c] = Object.assign({}, r, { vals: r.vals.slice() }); order.push(c); }
    else rows[c].vals = rows[c].vals.map(function (x, i) { return x + r.vals[i]; });
  });
  return Object.assign({}, T, { rows: rows, order: order });
}

// '정리' 시트 (수기 사유·이슈 포함) 읽기
function readZeongri_(ss){
  var sh = ss.getSheetByName(SHEET_SUP); if (!sh) return null;
  var V = sh.getDataRange().getValues(), M = supplyMeta_(V), H = M.H, b = M.blocks;
  function col(n){ return H.indexOf(norm_(n)); }
  var c = { code: col('자재'), name: col('자재명'), cls: col('자재분류'), biz: col('사업장'), cust: col('납품처'), sales: col('영업사원'),
            isNew: col('신규'), maker: col('생산처'), proj: col('프로젝트명'), note: col('비고'), reason: col('사유') };
  function tx(r, j){ return j < 0 ? '' : txt_(r[j]); }
  function nums(r, cols){ return cols.map(function (j) { return num_(r[j]); }); }
  var rows = [];
  for (var i = M.h + 1; i < V.length; i++) {
    var r = V[i], code = tx(r, c.code); if (!code) continue;
    var cur = nums(r, b[0].cols), prev = nums(r, b[1].cols), curT = num_(r[b[0].tot]), prevT = num_(r[b[1].tot]);
    var gap = b[2] ? nums(r, b[2].cols) : cur.map(function (x, k) { return x - (prev[k] || 0); });
    var gapT = b[2] ? num_(r[b[2].tot]) : curT - prevT;
    var o = { code: code, name: tx(r, c.name), cls: tx(r, c.cls), biz: tx(r, c.biz), cust: tx(r, c.cust), sales: tx(r, c.sales),
              maker: tx(r, c.maker), proj: tx(r, c.proj), note: tx(r, c.note), isNew: tx(r, c.isNew) === '신규',
              cur: cur, curT: curT, prev: prev, prevT: prevT, gap: gap, gapT: gapT };
    o.manual = tx(r, c.reason); o.reason = o.manual || autoReason_(o, b[0].months);
    rows.push(o);
  }
  var issues = [];
  for (var k = 1; k < M.h; k++) { var t = txt_(V[k][0]); if (t) issues.push(t); }
  // 금주/전주 라벨: 위쪽 라벨(TODAY 기준 주차일 수 있음) 대신 수식이 실제로 참조하는 시트 이름 사용
  function refSheet(col){
    if (!rows.length) return '';
    var fm = sh.getRange(M.h + 2, col + 1).getFormula().match(/INDEX\('?([^'!]+)'?!/i);
    return fm ? fm[1] : '';
  }
  var lc = refSheet(b[0].cols[0]) || b[0].label, lp = refSheet(b[1].cols[0]) || b[1].label;
  return { weekCur: lc, weekPrev: lp, months: b[0].months, issues: issues, rows: rows };
}

// 주차 시트 1개 읽기 (헤더 '자재' + 첫 번째 월 열 묶음 사용)
//  - 구분 = '공급계획' 행 → 금주 값
//  - 구분 = '전주공급계획(00X차)' 행 → SAP 가 같이 내려준 전주 확정 차수 값 (w44 부터 있음) → 전주 값으로 사용
function parseWeekSheet_(w){
  var V = w.sh.getDataRange().getValues(), h = -1;
  for (var i = 0; i < Math.min(V.length, 40); i++) if (V[i].map(norm_).indexOf('자재') >= 0) { h = i; break; }
  if (h < 0) throw new Error('"' + w.name + '" 시트에서 헤더(자재)를 찾지 못했습니다.');
  var H = V[h].map(norm_), cols = [], months = [];
  for (var j = 0; j < H.length; j++) {
    if (isMonthHdr_(V[h][j])) { cols.push(j); months.push(monthLabel_(V[h][j])); }
    else if (cols.length) break;
  }
  if (!cols.length) throw new Error('"' + w.name + '" 시트에서 월 열을 찾지 못했습니다. (헤더: ' + H.filter(String).slice(0, 20).join(', ') + ')');
  function col(names){ for (var k = 0; k < names.length; k++) { var x = H.indexOf(norm_(names[k])); if (x >= 0) return x; } return -1; }
  var c = { code: col(['자재','자재코드','자재번호']), name: col(['자재명','자재내역']), cls: col(['자재분류','분류']), biz: col(['사업장','플랜트']),
            cust: col(['납품처','납품처명','고객명']), sales: col(['영업사원']), maker: col(['생산처','공급처','공급처명']),
            proj: col(['프로젝트명','프로젝트']), isNew: col(['신규']), note: col(['비고']), reason: col(['사유']), gubun: col(['구분']) };
  function tx(r, j){ return j < 0 ? '' : txt_(r[j]); }
  var gf = norm_(SUP_CFG.gubun), cur = { rows: {}, order: [], seen: {}, dup: 0 }, prev = { rows: {}, order: [], seen: {}, dup: 0, label: '' };
  var aux = {}, auxSeen = {};   // 자재 → 판매계획(plan)·판매오더(order) 월별 합계 (사유 판단용)
  function addAux(r, code, k){
    var sig = [code, tx(r, c.cust), k].concat(r.slice(cols[0])).join('|'); if (auxSeen[sig]) return; auxSeen[sig] = 1;
    var a = aux[code] || (aux[code] = { plan: cols.map(function () { return 0; }), order: cols.map(function () { return 0; }) });
    cols.forEach(function (j, q) { a[k][q] += num_(r[j]); });
  }
  function add(T, r, code){
    var cust = tx(r, c.cust), key = code + '|' + cust, vals = cols.map(function (j) { return num_(r[j]); });
    // SAP 데이터를 두 번 붙여넣는 등 완전히 같은 행이 또 나오면 한 번만 계산
    var sig = [key, tx(r, c.biz), tx(r, c.gubun)].concat(r.slice(cols[0])).join('|');
    if (T.seen[sig]) { T.dup++; return; } T.seen[sig] = 1;
    if (T.rows[key]) { T.rows[key].vals = T.rows[key].vals.map(function (x, k) { return x + vals[k]; }); return; }
    T.rows[key] = { code: code, name: tx(r, c.name), cls: tx(r, c.cls), biz: tx(r, c.biz), cust: cust, sales: tx(r, c.sales),
                    maker: tx(r, c.maker), proj: tx(r, c.proj), note: tx(r, c.note), isNew: tx(r, c.isNew) === '신규',
                    reason: tx(r, c.reason), vals: vals };
    T.order.push(key);
  }
  for (i = h + 1; i < V.length; i++) {
    var r = V[i], code = tx(r, c.code);
    if (!code || /^\*|합계|total/i.test(code)) continue;
    var g = c.gubun >= 0 ? norm_(r[c.gubun]) : '';
    if (gf && c.gubun >= 0) {
      if (g.indexOf('전주' + gf) === 0) { add(prev, r, code); if (!prev.label) prev.label = tx(r, c.gubun); continue; }
      if (g === '판매계획' || g === '판매오더') { addAux(r, code, g === '판매계획' ? 'plan' : 'order'); continue; }
      if (g !== gf) continue;   // '공급계획 차이', 생산실적/계획 등은 제외
    }
    add(cur, r, code);
  }
  var issues = [];
  for (var k = 1; k < h; k++) { var t = txt_(V[k][0]); if (t) issues.push(t); }
  var sapPrev = prev.order.length ? { months: months, rows: prev.rows, order: prev.order, dup: prev.dup, label: prev.label } : null;
  return { months: months, rows: cur.rows, order: cur.order, issues: issues, dup: cur.dup, sapPrev: sapPrev, aux: aux };
}

// '품목마스터' 탭 (취합용 '전사제품공급계획상세' A~I열 붙여넣기) → 자재별 프로젝트·제품군·생산처. 수출 행 우선
function readMaster_(ss){
  var sh = findSheetCI_(ss, SUP_CFG.master); if (!sh) return null;
  var V = sh.getDataRange().getValues(), h = -1;
  for (var i = 0; i < Math.min(V.length, 10); i++) { var R = V[i].map(norm_); if (R.indexOf('제품코드') >= 0 || R.indexOf('자재') >= 0) { h = i; break; } }
  if (h < 0) return null;
  var H = V[h].map(norm_);
  function col(names){ for (var k = 0; k < names.length; k++) { var x = H.indexOf(norm_(names[k])); if (x >= 0) return x; } return -1; }
  var c = { code: col(['제품코드', '자재']), proj: col(['프로젝트', '프로젝트명']), gb: col(['내수/수출']), fam: col(['제품군']), maker: col(['생산처']) };
  var map = {};
  for (i = h + 1; i < V.length; i++) {
    var code = txt_(V[i][c.code]); if (!code) continue;
    var gb = c.gb >= 0 ? txt_(V[i][c.gb]) : '';
    if (map[code] && !(gb === '수출' && map[code].gb !== '수출')) continue;
    map[code] = { gb: gb, proj: c.proj >= 0 ? txt_(V[i][c.proj]) : '', fam: c.fam >= 0 ? txt_(V[i][c.fam]) : '', maker: c.maker >= 0 ? txt_(V[i][c.maker]) : '' };
  }
  return map;
}

// 선택 주차의 금주 vs 전주
//  - 시트에 '전주공급계획(00X차)' 행이 있으면 그 값을 전주로 사용 (SAP 확정 차수 기준)
//  - 없으면(w43 이전 형식) 직전 주차 시트의 '공급계획' 행과 비교
function compareWeeks_(cw, pw, Z, Mst){
  var A = parseWeekSheet_(cw), B, prevName, bi = {}, meta = {}, zr = {}, aux = A.aux || {};
  Mst = Mst || {};
  if (A.sapPrev) {
    B = byCode_(A.sapPrev); A = byCode_(A);
    var cha = (B.label.match(/\(([^)]*)\)/) || [])[1];
    prevName = (pw ? pw.name : '전주') + ' (SAP ' + (cha || '전주공급계획') + ')';
  } else {
    if (!pw) throw new Error('"' + cw.name + '" 의 이전 주차 시트가 없고, 시트 안에 전주공급계획 행도 없어 비교할 수 없습니다.');
    B = parseWeekSheet_(pw); prevName = pw.name;
  }
  B.months.forEach(function (m, k) { bi[monthKey_(m)] = k; });
  if (Z) Z.rows.forEach(function (r) { if (!meta[r.code]) meta[r.code] = r; });
  var zSame = Z && sameWeek_(Z.weekCur, cw.name);   // 정리 시트가 같은 주차면 수기 사유·이슈 사용
  if (zSame) Z.rows.forEach(function (r) { if (r.manual) { zr[r.code + '|' + r.cust] = r.manual; if (!zr[r.code]) zr[r.code] = r.manual; } });
  var keys = A.order.concat(B.order.filter(function (k) { return !A.rows[k]; }));
  var rows = keys.map(function (key) {
    var a = A.rows[key], b = B.rows[key], s = a || b, m = meta[s.code] || {}, ms = Mst[s.code] || {}, ax = aux[s.code] || {};
    var cur = A.months.map(function (_, k) { return a ? a.vals[k] : 0; });
    var prev = A.months.map(function (mm) { var k = bi[monthKey_(mm)]; return b && k != null ? b.vals[k] : 0; });
    var gap = cur.map(function (x, k) { return x - prev[k]; });
    var o = { code: s.code, name: s.name || m.name || '', cls: s.cls || m.cls || '', biz: s.biz || m.biz || '', cust: s.cust || m.cust || '',
              sales: s.sales || m.sales || '', maker: s.maker || m.maker || ms.maker || '', proj: s.proj || m.proj || ms.proj || '', note: s.note || '',
              fam: ms.fam || '', isNew: a ? (a.isNew || !b) : false, plan: ax.plan || null, order: ax.order || null,
              cur: cur, curT: sum_(cur, id_), prev: prev, prevT: sum_(prev, id_), gap: gap, gapT: sum_(gap, id_) };
    o.moved = monthMove_(gap, A.months);   // 월 사이 물량 이동 (합계가 같아도 표시)
    o.manual = (a && a.reason) || zr[s.code + '|' + s.cust] || zr[s.code] || ''; o.reason = o.manual || autoReason_(o, A.months);
    return o;
  });
  var summary = supSummary_(rows, A.months, '2003 플랜트(해외공장)');
  rows.forEach(function (o) { delete o.plan; delete o.order; });   // 화면 전송량 줄이기
  var warn = [[cw.name, A.dup], [prevName, B.dup]].filter(function (x) { return x[1]; })
    .map(function (x) { return x[0] + ' 중복 행 ' + x[1] + '개 제외'; }).join(', ');
  return { weekCur: cw.name, weekPrev: prevName, months: A.months, issues: zSame && Z.issues.length ? Z.issues : A.issues, rows: rows, warn: warn,
           sapPrev: !!A.sapPrev, summary: summary, master: !!Object.keys(Mst).length };
}

// week: 선택한 주차 시트 이름 (비우면 가장 최신 주차)
// 숫자는 항상 주차 시트에서 직접 계산: 금주(공급계획) − 전주(같은 시트의 SAP 전주공급계획, 없으면 직전 주차 시트) = 증감
//  - '정리' 시트 수식은 등록된 자재만 보고, 첫 달 증감을 0 으로 바꾸는 규칙이 있어 웹앱 계산에는 쓰지 않음
//  - '정리' 시트에서는 수기 사유·주요 이슈만 가져옴 (같은 주차일 때)
function getSupply(week){
  var ss = SpreadsheetApp.openById(SUP_ID), list = weekSheets_(ss), Z = null, zErr = '', res, names;
  try { Z = readZeongri_(ss); } catch (e) { zErr = e.message; }
  var Mst = null; try { Mst = readMaster_(ss); } catch (e) {}
  if (list.length) {
    names = list.map(function (x) { return x.name; });
    if (!week) week = names[0];
    var i = findWeek_(list, week);
    if (i < 0) throw new Error('"' + week + '" 주차 시트를 찾을 수 없습니다.');
    res = compareWeeks_(list[i], list[i + 1], Z, Mst);
    res.source = (res.sapPrev ? '전주 = SAP 전주공급계획' : '전주 = 직전 주차 시트') + (res.warn ? ' · ⚠ ' + res.warn : '') +
      (res.master ? '' : ' · ⚠ \'' + SUP_CFG.master + '\' 탭 없음 (생산처·프로젝트 미표시)');
  } else if (Z) {
    res = Z; res.source = '정리 시트'; names = [Z.weekCur]; week = Z.weekCur;
  } else throw new Error('주차 시트(W00) 2개 이상 또는 "' + SHEET_SUP + '" 시트가 필요합니다.' + (zErr ? ' (' + zErr + ')' : ''));
  var base = 'https://docs.google.com/spreadsheets/d/' + SUP_ID + '/edit', links = [], zs = ss.getSheetByName(SHEET_SUP);
  if (zs) links.push({ name: '정리 시트', url: base + '#gid=' + zs.getSheetId() });
  [res.weekCur, res.weekPrev].forEach(function (n, k) {
    var j = findWeek_(list, n); if (j >= 0) links.push({ name: (k ? '전주 ' : '금주 ') + list[j].name, url: base + '#gid=' + list[j].sh.getSheetId() });
  });
  res.links = links; res.weeks = names; res.selected = list.length ? list[findWeek_(list, week)].name : week;
  res.updated = Utilities.formatDate(new Date(), 'Asia/Seoul', 'yyyy-MM-dd HH:mm');
  return res;
}

/* ===== 원클릭: 주차 시트 → '정리' 시트 업데이트 =====
 * SAP 데이터를 주차 이름(W43 등)으로 시트에 붙여넣고 웹앱에서 버튼 클릭
 * - 선택 주차(기본: 최신) vs 직전 주차를 계산해 '정리' 시트를 다시 작성
 * - 기존 정리 시트는 '정리_백업' 시트로 복사해 둠
 * - 같은 주차를 다시 업데이트하면 수기 입력한 사유·이슈는 유지 */
function updateZeongri(week){
  var lock = LockService.getScriptLock(); lock.waitLock(30000);
  try {
    var ss = SpreadsheetApp.openById(SUP_ID), list = weekSheets_(ss);
    if (!list.length) throw new Error('주차 이름(W43 등)으로 된 시트가 없습니다.');
    var i = week ? findWeek_(list, week) : 0;
    if (i < 0) throw new Error('"' + week + '" 주차 시트를 찾을 수 없습니다.');
    var Z = null; try { Z = readZeongri_(ss); } catch (e) {}
    var Mst = null; try { Mst = readMaster_(ss); } catch (e) {}
    var res = compareWeeks_(list[i], list[i + 1], Z, Mst);
    var keep = Z && sameWeek_(Z.weekCur, res.weekCur), oldR = {}, issues = [];
    if (keep) { Z.rows.forEach(function (r) { if (r.manual) oldR[r.code + '|' + r.cust] = r.manual; }); issues = Z.issues; }

    var M = res.months, n = M.length + 1;
    var fixed = ['자재','자재명','자재분류','사업장','납품처','영업사원','구분','신규','생산처','프로젝트명'];
    var hdr = fixed.concat(M, ['합계'], M, ['합계'], M, ['합계'], ['비고','사유']), W = hdr.length;
    var blank = function () { var a = []; for (var k = 0; k < W; k++) a.push(''); return a; };
    var out = [], t = blank();
    t[0] = '■ 2003 플랜트 공급계획 주차비교 : ' + res.weekCur + ' vs ' + res.weekPrev + '  (업데이트 ' + Utilities.formatDate(new Date(), 'Asia/Seoul', 'yyyy-MM-dd HH:mm') + ')';
    out.push(t);
    (issues.length ? issues : ['']).forEach(function (x) { var r = blank(); r[0] = x; out.push(r); });   // A열: 주요 이슈 (수기 입력)
    var lb = blank(), f0 = fixed.length; lb[f0] = res.weekCur; lb[f0 + n] = res.weekPrev; lb[f0 + 2 * n] = '증감';
    out.push(lb); out.push(hdr);
    var hRow = out.length;  // 헤더 행 번호(1부터)
    res.rows.forEach(function (o) {
      var sumA = function (a) { return a.reduce(function (s, x) { return s + x; }, 0); };
      out.push([o.code, o.name, o.cls, o.biz, o.cust, o.sales, '공급계획', o.isNew ? '신규' : '', o.maker, o.proj]
        .concat(o.cur, [sumA(o.cur)], o.prev, [sumA(o.prev)], o.gap, [sumA(o.gap)], [o.note, oldR[o.code + '|' + o.cust] || o.manual || '']));
    });

    var sh = ss.getSheetByName(SHEET_SUP);
    if (sh) { var bk = ss.getSheetByName('정리_백업'); if (bk) ss.deleteSheet(bk); sh.copyTo(ss).setName('정리_백업'); sh.clear(); }
    else sh = ss.insertSheet(SHEET_SUP, 0);
    sh.getRange(1, 1, hRow, W).setNumberFormat('@');                                   // 제목·머리글은 글자 그대로
    if (res.rows.length) sh.getRange(hRow + 1, 1, res.rows.length, f0).setNumberFormat('@');   // 자재코드 앞자리 0 유지
    sh.getRange(1, 1, out.length, W).setValues(out);
    // 서식
    sh.getRange(1, 1).setFontWeight('bold').setFontSize(12);
    sh.getRange(hRow - 1, 1, 1, W).setFontWeight('bold').setFontColor('#0B4DA2');
    sh.getRange(hRow, 1, 1, W).setBackground('#0B4DA2').setFontColor('#FFFFFF').setFontWeight('bold').setHorizontalAlignment('center');
    if (res.rows.length) {
      sh.getRange(hRow + 1, f0 + 1, res.rows.length, 3 * n).setNumberFormat('#,##0;-#,##0;-');
      sh.getRange(hRow + 1, f0 + 2 * n + 1, res.rows.length, n).setNumberFormat('+#,##0;[Red]-#,##0;-');
      [n, 2 * n, 3 * n].forEach(function (k) { sh.getRange(hRow, f0 + k, res.rows.length + 1, 1).setBackground(null).setFontWeight('bold'); });
      sh.getRange(hRow, f0 + n, 1, 1).setBackground('#08356F'); sh.getRange(hRow, f0 + 2 * n, 1, 1).setBackground('#08356F'); sh.getRange(hRow, f0 + 3 * n, 1, 1).setBackground('#08356F');
    }
    sh.setFrozenRows(hRow); sh.setFrozenColumns(2);
    return { weekCur: res.weekCur, weekPrev: res.weekPrev, rows: res.rows.length, kept: !!keep };
  } finally { lock.releaseLock(); }
}

/* ===================== 물류비보고 ===================== */
function parseActuals_(values){
  var h = -1;
  for (var i = 0; i < Math.min(values.length, 20); i++) { var r = values[i].map(norm_); if (r.indexOf('법인명') >= 0 && r.indexOf('분류') >= 0) { h = i; break; } }
  if (h < 0) throw new Error('누적 시트에서 헤더(법인명, 분류)를 찾지 못했습니다.');
  var H = values[h].map(norm_);
  function col(names){ for (var k = 0; k < names.length; k++) { var j = H.indexOf(names[k]); if (j >= 0) return j; } throw new Error('누적 시트에 "' + names[0] + '" 열이 없습니다.'); }
  var c = { date: col(['전기일']), amt: col(['금액']), ent: col(['법인명']), plant: col(['공장명']), cat: col(['분류']), vendor: col(['거래처명','거채처명']) };
  var out = [];
  for (var i = h + 1; i < values.length; i++) {
    var r = values[i], ym = toYM_(r[c.date]); if (!ym) continue;
    out.push({ y: ym.y, m: ym.m, amt: num_(r[c.amt]), ent: String(r[c.ent]).trim(), plant: String(r[c.plant]).trim(), cat: String(r[c.cat]).trim(), vendor: String(r[c.vendor]).trim() });
  }
  return out;
}
// SAP 예산 원본(Lv2)을 그대로 붙여넣어 '법인명' 칸이 비어 있을 때 쓰는 이름 (수출 예산만)
var BUD_LV2 = { '말련법인': '말련', '미국(시판)': '미국(시판)', '미국법인': '미국(방판)', '미신사': '미국(NECOA)', '일반(법인)': '일반(법인)', '태국법인': '태국' };
function parseBudget_(values){
  var T = { total: [], month: [] }, cur = null, idx = null, label = '', found = 0;
  for (var i = 0; i < values.length; i++) {
    var r = values[i], R = r.map(norm_), joined = R.join('|');
    var a = R.indexOf('예산계정명'), b = R.indexOf('법인명'), l2 = R.indexOf('Lv2');
    if (a >= 0 && (b >= 0 || l2 >= 0)) {
      var type = label === '당월' ? 'month' : (label === '전체' ? 'total' : (found === 0 ? 'total' : 'month'));
      found++; cur = T[type]; idx = { acct: a, ent: b, lv1: R.indexOf('Lv1'), lv2: l2, rev: R.indexOf('수정예산'), avail: R.indexOf('가용예산') }; label = ''; continue;
    }
    if (/당월예산/.test(joined)) { label = '당월'; cur = null; continue; }
    if (/전체예산/.test(joined)) { label = '전체'; cur = null; continue; }
    if (cur && R[idx.acct]) {
      var ent = idx.ent >= 0 ? String(r[idx.ent] == null ? '' : r[idx.ent]).trim() : '';
      if (!ent && idx.lv2 >= 0 && (idx.lv1 < 0 || R[idx.lv1] === '수출')) ent = BUD_LV2[R[idx.lv2]] || '';   // 해외생산 등은 제외
      cur.push({ acct: R[idx.acct], ent: ent, rev: num_(r[idx.rev]), avail: num_(r[idx.avail]) });
    }
  }
  if (!T.total.length || !T.month.length) throw new Error('팀예산 시트에서 "* 전체 예산" / "* 당월 예산" 표를 찾지 못했습니다.');
  return T;
}

function buildReport_(actVals, budVals, y, m){
  var A = parseActuals_(actVals), B = parseBudget_(budVals);
  var isM = function(r){ return r.y === y && r.m === m; }, isC = function(r){ return r.y === y && r.m <= m; };
  var isTR = function(r){ return CFG.cats.indexOf(r.cat) >= 0; };
  function sumA(f){ return sum_(A, function(r){ return f(r) ? r.amt : 0; }); }
  function bsum(tbl, field, keys, accts){ var ac = accts.map(norm_); return sum_(B[tbl], function(r){ return keys.indexOf(r.ent) >= 0 && ac.indexOf(r.acct) >= 0 ? r[field] : 0; }); }
  function ratio(a, b){ return b ? a / b : null; }
  var TR = [CFG.ACC_DOM, CFG.ACC_INT], CU = [CFG.ACC_CUS];

  var regions = CFG.regions.map(function(rg){
    var rows = rg.rows.map(function(e){
      var o = { ent: e, cats: CFG.cats.map(function(c){ return sumA(function(r){ return isM(r) && r.ent === e && r.cat === c; }); }) };
      o.total = sum_(o.cats, function(x){ return x; });
      o.cum = sumA(function(r){ return isC(r) && r.ent === e && isTR(r); });
      var v = {}; A.forEach(function(r){ if (isM(r) && r.ent === e && isTR(r) && r.vendor) v[r.vendor] = 1; });
      o.fwd = Object.keys(v).join(', ');
      return o;
    });
    function grp(def, key, tbl, field, valKey){
      def.forEach(function(g){
        var i0 = rg.rows.indexOf(g.rows[0]); if (i0 < 0) return;
        var act = sum_(g.rows, function(e){ return rows[rg.rows.indexOf(e)][valKey]; });
        var bud = bsum(tbl, field, g.keys, TR);
        rows[i0][key] = { span: g.rows.length, budget: bud, ratio: ratio(act, bud) };
        for (var k = 1; k < g.rows.length; k++) rows[rg.rows.indexOf(g.rows[k])][key] = { skip: true };
      });
    }
    grp(CFG.monthBudget, 'mB', 'month', 'rev', 'total');
    grp(CFG.cumBudget, 'cB', 'total', 'avail', 'cum');
    var sub = { cats: CFG.cats.map(function(_, i){ return sum_(rows, function(r){ return r.cats[i]; }); }),
      total: sum_(rows, function(r){ return r.total; }), cum: sum_(rows, function(r){ return r.cum; }),
      mBudget: sum_(rows, function(r){ return r.mB && !r.mB.skip ? r.mB.budget : 0; }),
      cBudget: sum_(rows, function(r){ return r.cB && !r.cB.skip ? r.cB.budget : 0; }) };
    sub.mRatio = ratio(sub.total, sub.mBudget); sub.cRatio = ratio(sub.cum, sub.cBudget);
    return { name: rg.name, rows: rows, sub: sub };
  });
  var g = { cats: CFG.cats.map(function(_, i){ return sum_(regions, function(r){ return r.sub.cats[i]; }); }),
    total: sum_(regions, function(r){ return r.sub.total; }), cum: sum_(regions, function(r){ return r.sub.cum; }),
    mBudget: sum_(regions, function(r){ return r.sub.mBudget; }), cBudget: sum_(regions, function(r){ return r.sub.cBudget; }) };
  g.mRatio = ratio(g.total, g.mBudget); g.cRatio = ratio(g.cum, g.cBudget);

  var customs = CFG.customs.map(function(cg){
    var isCu = function(r){ return r.cat === CFG.customsCat && cg.ents.indexOf(r.ent) >= 0; };
    var plants = cg.plants.map(function(p){ return { plant: p, amt: sumA(function(r){ return isM(r) && isCu(r) && r.plant === p; }) }; });
    var total = sumA(function(r){ return isM(r) && isCu(r); });
    var other = total - sum_(plants, function(p){ return p.amt; });
    if (Math.abs(other) > 0.5) plants.push({ plant: '기타', amt: other });
    var mB = bsum('month', 'rev', cg.keys, CU), cum = sumA(function(r){ return isC(r) && isCu(r); }), cB = bsum('total', 'avail', cg.keys, CU);
    var v = {}; A.forEach(function(r){ if (isM(r) && isCu(r) && r.vendor) v[r.vendor] = 1; });
    return { region: cg.region, name: cg.name, plants: plants, total: total, mBudget: mB, mRatio: ratio(total, mB), cum: cum, cBudget: cB, cRatio: ratio(cum, cB), note: cg.note, vendor: Object.keys(v).join(', ') };
  });
  var cs = { total: sum_(customs, function(c){ return c.total; }), mBudget: sum_(customs, function(c){ return c.mBudget; }), cum: sum_(customs, function(c){ return c.cum; }), cBudget: sum_(customs, function(c){ return c.cBudget; }) };
  cs.mRatio = ratio(cs.total, cs.mBudget); cs.cRatio = ratio(cs.cum, cs.cBudget);

  return { y: y, m: m, cats: CFG.cats, regions: regions, grand: g, customs: customs, customsSum: cs,
    all: { total: g.total + cs.total, mBudget: g.mBudget + cs.mBudget, cum: g.cum + cs.cum, cBudget: g.cBudget + cs.cBudget } };
}
