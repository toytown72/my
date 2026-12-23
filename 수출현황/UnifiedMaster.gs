/* ═════════ [2026-11-27] 통합 자재마스터 ═════════
 *  구글시트 "통합 자재마스터" 하나를 원본으로 — 수출현황 · 재고·PSI 앱 · 신제품 관제판이 같이 읽는다.
 *   [품목]    자재코드 1줄: 품명·분류·모델·플랜트·생산처·본사 상태·HS 코드·포장(CT 입수·N/W·G/W·박스 W·D·H·CBM·팔레트당 박스)
 *   [국가별]  국가 + 자재코드 1줄: 법인 품명·분류·단가(USD)·공급 상태(공급/단종/표기 없음)·비고
 *   [변경이력] 사람이 고친 칸 기록 (일시·사용자·탭·자재코드·국가·항목·이전/새 값)
 *  사용자 결정(2026-11-27): 앞으로 통합 마스터가 원본. 국가별 자재마스터 엑셀(드라이브 08. 기준정보)은 처음 한 번만 옮겨 담는다.
 *
 *  처음 한 번: setupUnifiedMaster()  — 시트 만들기 + 국가별 파일·SAP PO 파일 옮겨 담기 + 변경이력 트리거
 *  [2026-12-04] umImportShipMaster() — '선적 마스터데이터'(서류작성용) 단가·수출품명·구분·포장·단품 무게를 옮겨 담기 (한 번).
 *     이후 서류작성(Docs.gs)도 이 시트만 읽고, 없는 제품도 이 시트에 추가한다 — 자재 기준정보는 통합 자재마스터 하나
 *  다시 실행해도 안전: 없는 자재코드만 추가하고, 비어 있는 칸만 채운다 (사람이 적은 값은 안 건드림)
 *  다른 앱(재고·PSI, 신제품): 이 시트 ID 로 같은 머리글을 읽으면 됨 — umReadMaster_() 를 그대로 복사해 쓰도록 만들었다 */

const UM_PROP = 'UM_SPREADSHEET_ID';
const UM_NAME = '통합 자재마스터';
const UM_ITEM_TAB = '품목', UM_CTRY_TAB = '국가별', UM_LOG_TAB = '변경이력', UM_HELP_TAB = '설명';
const UM_ITEM_HEAD = ['자재코드', '품명(KOR)', '품명(ENG)', '수출품명(서류용)', '대분류', '중분류', '소분류', '사용 모델',
  '사용 국가', '사용 국가코드', '사용 법인', '단종 여부', '단종 법인', '플랜트', '생산처',
  '본사 상태', 'HS 코드', 'CT 입수', '박스당 N/W(kg)', '박스당 G/W(kg)', '박스 W(mm)', '박스 D(mm)', '박스 H(mm)', '박스당 CBM', '팔레트당 박스',
  '단품 N/W(kg)', '단품 G/W(kg)', '빈 박스 무게(kg)', '무게 기준', '포장 출처', '비고', '수정일', '수정자'];
const UM_CTRY_HEAD = ['국가코드', '국가', '법인', '자재코드', '품명(KOR)', '품명(ENG)', '대분류', '중분류', '소분류', '사용 모델', '단가(USD)', '공급 상태', '상태 원문',
  '생산처', '비고', '출처', '수정일', '수정자', '수출품명(서류용)', '서류 구분', '선적 메모'];
const UM_LOG_HEAD = ['일시', '사용자', '탭', '자재코드', '국가', '항목', '이전 값', '새 값'];
const UM_COUNTRY_ORDER = ['태국', '인니', '베트남', '말련', '미국', '인도'];
/* [2026-11-27] 한 줄 = 법인 + 자재코드. 미국은 법인이 셋(방판·시판·네코아)이라 국가와 법인을 나눈다 */
const UM_CORP_ORDER = ['태국', '인니', '베트남', '말련', '미국 방판', '미국 시판', '네코아', '미국', '인도'];
const UM_CORP_COUNTRY = { '미국 방판': '미국', '미국 시판': '미국', '네코아': '미국' };
const UM_COUNTRY_CODE = { '태국': 'TH', '인니': 'ID', '베트남': 'VN', '말련': 'MY', '미국': 'US', '인도': 'IN', '한국': 'KR' };
const UM_STATUS = { A: '공급', D: '단종', U: '표기 없음', P: '개발중' };
const UM_STATUS_LIST = ['공급', '개발중', '단종', '표기 없음'];

/** 통합 자재마스터 스프레드시트 (없으면 null) */
function umSpreadsheet_() {
  const id = PropertiesService.getScriptProperties().getProperty(UM_PROP);
  if (!id) return null;
  try { return SpreadsheetApp.openById(id); } catch (e) { return null; }
}

/** 처음 한 번 실행 (다시 실행해도 안전) */
function setupUnifiedMaster() {
  const props = PropertiesService.getScriptProperties();
  let ss = umSpreadsheet_();
  if (!ss) { ss = SpreadsheetApp.create(UM_NAME); props.setProperty(UM_PROP, ss.getId()); }
  const itemSh = umEnsureTab_(ss, UM_ITEM_TAB, UM_ITEM_HEAD);
  const ctrySh = umEnsureTab_(ss, UM_CTRY_TAB, UM_CTRY_HEAD);
  umEnsureTab_(ss, UM_LOG_TAB, UM_LOG_HEAD);
  umWriteHelp_(ss);
  const first = ss.getSheetByName('Sheet1') || ss.getSheetByName('시트1');
  if (first && ss.getSheets().length > 1 && first.getLastRow() <= 1) ss.deleteSheet(first);

  const msg = [];
  umFillCorp_(ctrySh);   // 예전 형식(국가만 있던 줄)에 법인·국가코드 채우기 — 키가 법인+자재코드라서 먼저
  // ① 국가별 자재마스터 → [국가별]
  let ctryRows = [];
  try { ctryRows = umReadCountryMasters_(msg); } catch (e) { msg.push('국가별 자재마스터 읽기 실패: ' + e.message); }
  msg.push('[국가별] ' + umMergeRows_(ctrySh, UM_CTRY_HEAD, ctryRows.map(r => ({
    '국가코드': UM_COUNTRY_CODE[r.ctry] || '', '국가': r.ctry, '법인': r.corp || r.ctry, '자재코드': r.code, '품명(KOR)': r.kor, '품명(ENG)': r.eng, '대분류': r.c1, '중분류': r.c2, '소분류': r.c3,
    '사용 모델': r.model, '단가(USD)': r.fob, '공급 상태': UM_STATUS[r.st] || '', '상태 원문': r.stTxt, '비고': r.note, '출처': r.src
  })), ['법인', '자재코드']));

  // ② [품목]: 국가별에서 품명·분류·모델(태국 → 인니 → … 순서로 처음 값) + SAP PO 파일 제품명·플랜트·생산처
  const items = {};
  const order = c => { const i = UM_COUNTRY_ORDER.indexOf(c); return i === -1 ? 99 : i; };
  ctryRows.slice().sort((a, b) => order(a.ctry) - order(b.ctry)).forEach(r => {
    const it = items[r.code] = items[r.code] || { '자재코드': r.code };
    [['품명(KOR)', r.kor], ['품명(ENG)', r.eng], ['대분류', r.c1], ['중분류', r.c2], ['소분류', r.c3], ['사용 모델', r.model]]
      .forEach(p => { if (!it[p[0]] && p[1]) it[p[0]] = p[1]; });
  });
  try {
    const PLANT = { '2000': '유구', '2001': '인천', '2002': '포천', '2003': '해외공장' };
    getMalaysiaPoRows_(true).forEach(p => {
      if (!/^\d{4,12}$/.test(p.code)) return;
      const it = items[p.code] = items[p.code] || { '자재코드': p.code };
      if (!it['품명(KOR)'] && p.name) it['품명(KOR)'] = p.name;
      if (!it['플랜트'] && p.plant) it['플랜트'] = PLANT[p.plant] || p.plant;
      if (!it['생산처'] && p.supplier) it['생산처'] = p.supplier;
    });
  } catch (e) { msg.push('PO 파일 읽기 실패: ' + e.message); }
  // ③ '선적 마스터데이터'(서류작성용) → umImportShipMaster() 따로 (2026-12-04)
  msg.push('[품목] ' + umMergeRows_(itemSh, UM_ITEM_HEAD, Object.keys(items).map(k => items[k]), ['자재코드']));

  msg.push(umRefreshUsage_(ss));
  umSetupFormats_(ss);
  umInstallEditTrigger_(ss);
  umClearCache_();
  Logger.log('통합 자재마스터: ' + ss.getUrl() + '\n' + msg.join('\n'));
  return ss.getUrl();
}

/** 탭이 없으면 만들고 머리글을 맞춘다 (기존 머리글 뒤에 새 항목만 덧붙임) */
function umEnsureTab_(ss, name, head) {
  let sh = ss.getSheetByName(name);
  if (!sh) sh = ss.insertSheet(name);
  const lastCol = Math.max(sh.getLastColumn(), 1);
  const cur = sh.getRange(1, 1, 1, lastCol).getValues()[0].map(v => String(v).trim()).filter(Boolean);
  const add = head.filter(h => cur.indexOf(h) === -1);
  const all = cur.concat(add);
  if (sh.getMaxColumns() < all.length) sh.insertColumnsAfter(sh.getMaxColumns(), all.length - sh.getMaxColumns());
  sh.getRange(1, 1, 1, all.length).setValues([all]).setFontWeight('bold').setBackground('#1F4E79').setFontColor('#FFFFFF');
  sh.setFrozenRows(1);
  // 자재코드·국가는 글자로 (앞자리 0·긴 숫자 보호) — 값을 쓰기 전에
  ['자재코드', '국가'].forEach(h => { const i = all.indexOf(h); if (i !== -1) sh.getRange(2, i + 1, Math.max(sh.getMaxRows() - 1, 1), 1).setNumberFormat('@'); });
  return sh;
}

/** 키(keyCols)로 맞춰 합치기 — 없는 줄은 추가, 있는 줄은 빈 칸만 채움. 반환: 요약 글 */
function umMergeRows_(sh, head, rows, keyCols) {
  const lastCol = sh.getLastColumn();
  const hdr = sh.getRange(1, 1, 1, lastCol).getValues()[0].map(v => String(v).trim());
  const col = {}; hdr.forEach((h, i) => { col[h] = i; });
  const last = sh.getLastRow();
  const data = last > 1 ? sh.getRange(2, 1, last - 1, lastCol).getValues() : [];
  const key = obj => keyCols.map(k => String(obj[k] == null ? '' : obj[k]).trim()).join('|');
  const idx = {};
  data.forEach((r, i) => { const o = {}; keyCols.forEach(k => { o[k] = r[col[k]]; }); idx[key(o)] = i; });
  let added = 0, filled = 0;
  const now = Utilities.formatDate(new Date(), 'Asia/Seoul', 'yyyy-MM-dd');
  rows.forEach(o => {
    const k = key(o);
    if (!k.replace(/\|/g, '')) return;
    let i = idx[k];
    if (i === undefined) {
      const r = new Array(lastCol).fill('');
      Object.keys(o).forEach(h => { if (h in col && o[h] != null) r[col[h]] = o[h]; });
      if ('수정일' in col) r[col['수정일']] = now;
      if ('수정자' in col) r[col['수정자']] = '처음 옮겨 담기';
      data.push(r); idx[k] = data.length - 1; added++;
      return;
    }
    const r = data[i];
    Object.keys(o).forEach(h => { if (h in col && (r[col[h]] === '' || r[col[h]] == null) && o[h] !== '' && o[h] != null) { r[col[h]] = o[h]; filled++; } });
  });
  if (data.length) sh.getRange(2, 1, data.length, lastCol).setValues(data);
  return '총 ' + data.length + '줄 (새로 추가 ' + added + ' · 빈 칸 채움 ' + filled + ')';
}

/* ───── 국가별 자재마스터 엑셀 읽기 (웹앱 [자재마스터] 탭 Index.html MS 파서와 같은 규칙) ───── */
function umReadCountryMasters_(msg) {
  const init = getMasterInit();
  if (init.err.length) msg.push(init.err.join(' / '));
  const out = [];
  init.files.forEach(f => {
    try {
      const sheets = umSheetsOf_(f.id);
      const seen = {};
      let n = 0;
      sheets.forEach(a => (umParseSheet_(a, f.country) || []).forEach(r => {
        if (seen[r.corp + '|' + r.code]) return;
        seen[r.corp + '|' + r.code] = 1; r.src = f.name; out.push(r); n++;
      }));
      msg.push(f.country + ' ' + f.name + ' → ' + n + '개');
    } catch (e) { msg.push(f.country + ' 읽기 실패: ' + e.message); }
  });
  return out;
}
/** 파일 → 시트별 2차원 배열. 엑셀이면 잠깐 구글시트로 바꿔 읽고 지운다 */
function umSheetsOf_(id) {
  const f = DriveApp.getFileById(id);
  if (f.getMimeType() === MimeType.GOOGLE_SHEETS) return SpreadsheetApp.openById(id).getSheets().map(s => s.getDataRange().getValues());
  const tmp = Drive.Files.create({ name: 'tmp_um_' + Date.now(), mimeType: MimeType.GOOGLE_SHEETS }, f.getBlob());
  try { return SpreadsheetApp.openById(tmp.id).getSheets().map(s => s.getDataRange().getValues()); }
  finally { try { Drive.Files.remove(tmp.id); } catch (e) {} }
}
const UM_H = {
  code: /^(자재\s*코드|코드|Part\s*No\.?|Material(\s*Code)?|Item\s*Code)$/i,
  c1: /대분류|^Type$/i, c2: /중분류/, c3: /소분류|^Category$/i,
  kor: /품명\s*\(?\s*KOR|한글\s*품명/i, eng: /품명\s*\(?\s*ENG|Part\s*name|영문\s*품명/i,
  fob: /FOB|단가/i, st: /제품\s*상태/, sup: /공급\s*가능/, model: /^(제품|사용\s*모델|적용\s*모델.*|Model)$/i, corp: /^법인$/
};
const UM_NOTE = /^(비\s*고|특이\s*사항|Remark)/i, UM_BAD = /^#(ERROR|N\/A|REF|VALUE|DIV)/i;
const UM_C1EN = { 'product': '제품', 'spare parts': '부품', 'parts': '부품', 'filter': '필터' };
function umTxt_(v) { return v == null ? '' : String(v).replace(/\s+/g, ' ').trim(); }
function umNum_(v) { if (typeof v === 'number') return v; const s = umTxt_(v).replace(/[$,\s]|USD/gi, ''); if (!s || s === '-') return ''; const n = parseFloat(s); return isNaN(n) ? '' : n; }
function umParseSheet_(a, country) {
  let h = -1;
  for (let i = 0; i < Math.min(a.length, 40) && h < 0; i++) {
    const r = a[i] || [];
    if (r.some(v => UM_H.code.test(umTxt_(v))) && r.some(v => UM_H.kor.test(umTxt_(v)) || UM_H.eng.test(umTxt_(v)))) h = i;
  }
  if (h < 0) return null;
  const c = { code: [], note: [] };
  a[h].forEach((v, j) => {
    const t = umTxt_(v); if (!t) return;
    if (UM_H.code.test(t)) { c.code.push(j); return; }
    if (UM_NOTE.test(t)) { c.note.push(j); return; }
    for (const k in UM_H) if (k !== 'code' && c[k] == null && UM_H[k].test(t)) { c[k] = j; break; }
  });
  if (!c.code.length) return null;
  const cls = v => { v = umTxt_(v); return UM_BAD.test(v) ? '' : v; };
  const out = [];
  for (let i = h + 1; i < a.length; i++) {
    const r = a[i] || [];
    let code = '';
    for (let x = 0; x < c.code.length; x++) { const v = umTxt_(r[c.code[x]]).replace(/\.0$/, ''); if (/^\d{4,12}$/.test(v)) { code = v; break; } }
    if (!code) continue;
    const g = k => c[k] == null ? '' : umTxt_(r[c[k]]);
    const note = c.note.map(j => umTxt_(r[j])).filter(Boolean).join(' / ');
    const st = g('st'), sup = g('sup');
    let c1 = cls(g('c1')); c1 = UM_C1EN[c1.toLowerCase()] || c1;
    let c3 = cls(g('c3'));
    if (/^water\s*purifier\s*filter$/i.test(c3)) c3 = '정수기 필터';
    else if (/^water\s*purifier$/i.test(c3)) c3 = c1 === '부품' ? '정수기 부품' : '정수기';
    else if (/^pump$/i.test(c3)) c3 = '펌프';
    const stc = (/단종/.test(st) || /^x$/i.test(sup) || /단종|Not\s*avail|공급\s*불가|사용\s*불가|Discontinu|\bEOL\b/i.test(note)) ? 'D'
      : (/생산/.test(st) || /^[○◯oO0]$/.test(sup)) ? 'A' : 'U';
    const corp = g('corp');
    out.push({ ctry: country, corp: corp && /미국|네코아/.test(corp) ? corp.replace(/\s+/g, ' ') : country, code: code, c1: c1, c2: cls(g('c2')), c3: c3, kor: g('kor'), eng: g('eng'),
      fob: c.fob == null ? '' : umNum_(r[c.fob]), model: g('model'), st: stc,
      stTxt: [st, sup && ('공급가능 ' + sup)].filter(Boolean).join(' · '), note: note });
  }
  return out;
}

/* ═════ [2026-12-04] '선적 마스터데이터'(서류작성용, 사람이 정리) → 통합 자재마스터로 합치기 (한 번, 다시 실행해도 안전) ═════
 *  원본 시트1: A 국가(MY/TH/VN/ID/IN) · B 제품코드 · C 수출품명 · D 구분 · E 단가 · F CT 입수 · G/H 박스당 N/W·G/W · I 박스 사이즈 · J CBM
 *             K 팔레트당 박스 · L 출처 · M 업데이트 · N 메모 · O/P 단품 N/W·G/W · Q 빈 박스 무게 · R 무게 기준
 *  [국가별] 법인+코드: 단가는 빈 칸만 채움(다르면 '선적 메모'에 적고 [변경이력]에 남김) · 수출품명(서류용)·서류 구분·선적 메모 채움 · 없는 줄 추가
 *  [품목]  코드: 포장·단품 무게 — 기존 포장 출처가 비었거나 '참고'(선적서류 PL)·'선적 마스터데이터'면 새 값으로 바꾸고, 사람이 적은 값은 빈 칸만 채움
 *          같은 코드가 여러 나라에 있으면 포장 값이 있는 줄 중 MY → TH → VN → ID → IN 순서로 첫 줄 하나만 씀 */
const UM_SHIP_MASTER_ID = '1osvwEVwWN8sryPbPihHiooPhKJW4wnhWpJfkKTk6L_A';
const UM_CC_CORP = { MY: '말련', TH: '태국', VN: '베트남', ID: '인니', IN: '인도' };
const UM_PACK = ['CT 입수', '박스당 N/W(kg)', '박스당 G/W(kg)', '박스 W(mm)', '박스 D(mm)', '박스 H(mm)', '박스당 CBM', '팔레트당 박스',
  '단품 N/W(kg)', '단품 G/W(kg)', '빈 박스 무게(kg)', '무게 기준'];
function umImportShipMaster() {
  const ss = umSpreadsheet_();
  if (!ss) throw new Error('통합 자재마스터 없음 — setupUnifiedMaster() 를 먼저 실행하세요');
  const itemSh = umEnsureTab_(ss, UM_ITEM_TAB, UM_ITEM_HEAD), ctrySh = umEnsureTab_(ss, UM_CTRY_TAB, UM_CTRY_HEAD);
  umFillCorp_(ctrySh);
  const src = SpreadsheetApp.openById(UM_SHIP_MASTER_ID);
  const v = (src.getSheetByName('시트1') || src.getSheets()[0]).getDataRange().getValues().slice(1);
  const t = x => x == null ? '' : String(x).replace(/\s+/g, ' ').trim();
  const num = x => (x === '' || x == null || isNaN(Number(x))) ? '' : Number(x);
  const blank = x => x === '' || x == null;
  const recs = [];
  v.forEach(r => {
    const cc = t(r[0]).toUpperCase(), code = t(r[1]).replace(/\.0$/, '');
    if (!/^\d{4,12}$/.test(code) || !UM_CC_CORP[cc]) return;
    const dims = t(r[8]).match(/(\d+(?:\.\d+)?)\s*[x×*]\s*(\d+(?:\.\d+)?)\s*[x×*]\s*(\d+(?:\.\d+)?)/i);
    const memo = t(r[13]), basis = t(r[17]);
    const pack = { 'CT 입수': num(r[5]), '박스당 N/W(kg)': num(r[6]), '박스당 G/W(kg)': num(r[7]),
      '박스 W(mm)': dims ? +dims[1] : '', '박스 D(mm)': dims ? +dims[2] : '', '박스 H(mm)': dims ? +dims[3] : '',
      '박스당 CBM': num(r[9]), '팔레트당 박스': num(r[10]), '단품 N/W(kg)': num(r[14]), '단품 G/W(kg)': num(r[15]), '빈 박스 무게(kg)': num(r[16]),
      '무게 기준': /단품/.test(basis) ? '단품' : /박스/.test(basis) ? '박스' : '' };
    recs.push({ cc: cc, corp: UM_CC_CORP[cc], code: code, desc: t(r[2]), cat: t(r[3]).toUpperCase(), price: num(r[4]), memo: memo,
      kor: t((memo.match(/국문명\s*[:：]\s*([^/·]+)/) || [])[1]), pack: pack,
      hasPack: ['CT 입수', '박스당 N/W(kg)', '박스당 G/W(kg)', '단품 N/W(kg)'].some(h => pack[h] !== '') ? 1 : 0 });
  });
  const now = new Date(), today = Utilities.formatDate(now, 'Asia/Seoul', 'yyyy-MM-dd'), WHO = '선적 마스터데이터 통합';
  const log = [], priceDiff = [];
  const load = sh => {
    const lastCol = sh.getLastColumn(), c = {};
    sh.getRange(1, 1, 1, lastCol).getValues()[0].forEach((h, i) => { c[String(h).trim()] = i; });
    const n0 = Math.max(sh.getLastRow() - 1, 0);
    return { sh: sh, lastCol: lastCol, c: c, n0: n0, data: n0 ? sh.getRange(2, 1, n0, lastCol).getValues() : [] };
  };
  const save = T => {
    if (!T.data.length) return;
    if (T.data.length > T.n0 && '자재코드' in T.c) T.sh.getRange(T.n0 + 2, T.c['자재코드'] + 1, T.data.length - T.n0, 1).setNumberFormat('@');
    T.sh.getRange(2, 1, T.data.length, T.lastCol).setValues(T.data);
  };

  // ① [국가별] — 법인 + 자재코드
  const C = load(ctrySh), cIdx = {};
  C.data.forEach((r, i) => { cIdx[t(r[C.c['법인']]) + '|' + t(r[C.c['자재코드']]).replace(/\.0$/, '')] = i; });
  let cAdd = 0, cFill = 0;
  recs.forEach(x => {
    let i = cIdx[x.corp + '|' + x.code];
    if (i === undefined) {
      const r = new Array(C.lastCol).fill('');
      const put = (h, val) => { if (h in C.c) r[C.c[h]] = val; };
      put('국가코드', x.cc); put('국가', x.corp); put('법인', x.corp); put('자재코드', x.code);
      put('출처', '선적 마스터데이터'); put('수정일', today); put('수정자', WHO);
      C.data.push(r); i = cIdx[x.corp + '|' + x.code] = C.data.length - 1; cAdd++;
    }
    const r = C.data[i];
    const set = (h, val) => { if (h in C.c && blank(r[C.c[h]]) && !blank(val)) { r[C.c[h]] = val; cFill++; } };
    const cur = r[C.c['단가(USD)']];
    let memo = x.memo;
    if (!blank(cur) && x.price !== '' && Math.abs(Number(cur) - x.price) > 1e-6) {
      priceDiff.push(x.corp + ' ' + x.code + ' ' + cur + '→' + x.price);
      memo = (memo ? memo + ' / ' : '') + '선적 마스터 단가 ' + x.price + ' (국가별 ' + cur + ' 유지)';
      log.push([now, WHO, UM_CTRY_TAB, x.code, x.corp, '단가(USD) 다름 — 안 바꿈', cur, x.price]);
    }
    set('단가(USD)', x.price); set('수출품명(서류용)', x.desc); set('서류 구분', x.cat); set('선적 메모', memo); set('품명(KOR)', x.kor);
  });
  save(C);

  // ② [품목] — 자재코드 (포장·단품 무게)
  const I = load(itemSh), iIdx = {};
  I.data.forEach((r, i) => { iIdx[t(r[I.c['자재코드']]).replace(/\.0$/, '')] = i; });
  const rank = cc => Object.keys(UM_CC_CORP).indexOf(cc);
  const by = {};
  recs.forEach(x => { (by[x.code] = by[x.code] || []).push(x); });
  let iAdd = 0, iRep = 0, iFill = 0;
  const ctDiff = [];
  Object.keys(by).forEach(code => {
    const list = by[code].sort((a, b) => (b.hasPack - a.hasPack) || (rank(a.cc) - rank(b.cc)));
    const x = list[0];
    const withCt = list.filter(y => y.pack['CT 입수'] !== '');
    if (new Set(withCt.map(y => y.pack['CT 입수'])).size > 1) ctDiff.push(code + '(' + withCt.map(y => y.cc + ' ' + y.pack['CT 입수']).join(', ') + ')');
    let i = iIdx[code];
    if (i === undefined) {
      const r = new Array(I.lastCol).fill('');
      const put = (h, val) => { if (h in I.c) r[I.c[h]] = val; };
      put('자재코드', code); put('품명(KOR)', x.kor); put('수정일', today); put('수정자', WHO);
      I.data.push(r); i = iIdx[code] = I.data.length - 1; iAdd++;
    }
    const r = I.data[i];
    const srcCol = I.c['포장 출처'], oldSrc = srcCol == null ? '' : t(r[srcCol]);
    const replace = !oldSrc || /참고|선적 마스터데이터/.test(oldSrc);
    let touched = false;
    UM_PACK.forEach(h => {
      if (!(h in I.c) || x.pack[h] === '') return;
      const old = r[I.c[h]];
      if (blank(old)) { r[I.c[h]] = x.pack[h]; iFill++; touched = true; }
      else if (replace && String(old) !== String(x.pack[h])) { log.push([now, WHO, UM_ITEM_TAB, code, x.cc, h, old, x.pack[h]]); r[I.c[h]] = x.pack[h]; iRep++; touched = true; }
    });
    if ('수출품명(서류용)' in I.c && blank(r[I.c['수출품명(서류용)']]) && x.desc) r[I.c['수출품명(서류용)']] = x.desc;
    if (touched && srcCol != null) r[srcCol] = '선적 마스터데이터(' + x.cc + ')' + (oldSrc && !/^선적 마스터데이터/.test(oldSrc) ? ' · ' + oldSrc : '');
  });
  save(I);

  if (log.length) { const lg = ss.getSheetByName(UM_LOG_TAB); lg.getRange(lg.getLastRow() + 1, 1, log.length, UM_LOG_HEAD.length).setValues(log); }
  const msg = ['선적 마스터데이터 ' + recs.length + '줄 (' + Object.keys(by).length + '개 코드)',
    '[국가별] 새 줄 ' + cAdd + ' · 빈 칸 채움 ' + cFill + ' · 단가 다름(국가별 값 유지) ' + priceDiff.length,
    '[품목] 새 줄 ' + iAdd + ' · 포장 빈 칸 채움 ' + iFill + ' · 참고값 → 선적 마스터 값으로 바꿈 ' + iRep,
    priceDiff.length ? '단가 다름: ' + priceDiff.slice(0, 40).join(', ') + (priceDiff.length > 40 ? ' …' : '') : '',
    ctDiff.length ? '나라마다 CT 입수가 다른 코드(앞 나라 값 사용): ' + ctDiff.slice(0, 30).join(', ') : ''].filter(Boolean);
  msg.push(umRefreshUsage_(ss));
  umSetupFormats_(ss);
  umClearCache_();
  Logger.log(msg.join('\n'));
  return msg.join('\n');
}

/* ───── 서식 · 설명 · 변경이력 ───── */
function umSetupFormats_(ss) {
  const ctry = ss.getSheetByName(UM_CTRY_TAB), item = ss.getSheetByName(UM_ITEM_TAB);
  [item, ctry].forEach(sh => {
    if (!sh.getFilter() && sh.getLastRow() > 1) sh.getRange(1, 1, sh.getLastRow(), sh.getLastColumn()).createFilter();
  });
  const hdr = ctry.getRange(1, 1, 1, ctry.getLastColumn()).getValues()[0];
  const st = hdr.indexOf('공급 상태');
  if (st !== -1) ctry.getRange(2, st + 1, Math.max(ctry.getMaxRows() - 1, 1), 1)
    .setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(UM_STATUS_LIST, true).setAllowInvalid(false).build());
}
function umWriteHelp_(ss) {
  const sh = ss.getSheetByName(UM_HELP_TAB) || ss.insertSheet(UM_HELP_TAB);
  sh.clear();
  sh.getRange(1, 1, 10, 1).setValues([
    ['통합 자재마스터 — 수출현황 · 재고·PSI · 신제품 관제판이 같이 읽는 원본입니다.'],
    ['[품목] 자재코드 1줄: 품명·분류·모델·플랜트·생산처·본사 상태·HS 코드·포장(CT 입수, 박스당 N/W·G/W, 박스 W·D·H, CBM, 팔레트당 박스)'],
    ['[국가별] 법인 + 자재코드 1줄 (국가코드·국가·법인 — 미국은 미국 방판 / 미국 시판 / 네코아): 법인 품명·대·중·소분류·단가(USD)·공급 상태(공급/개발중/단종/표기 없음)·생산처·비고'],
    ['[변경이력] 사람이 고친 칸을 자동으로 기록합니다 (일시·사용자·탭·자재코드·국가·항목·이전 값·새 값).'],
    ['[품목]의 사용 국가 · 사용 국가코드 · 사용 법인 · 단종 여부(공급/일부 단종/단종/개발중/표기 없음) · 단종 법인은 [국가별]에서 자동 집계됩니다 — 직접 고치지 말고 [국가별]의 공급 상태를 고치세요.'],
    ['새 자재: 맨 아래 줄에 자재코드부터 적으면 됩니다. 자재코드·국가는 지우거나 바꾸지 마세요 (다른 앱이 이 값으로 찾습니다).'],
    ['머리글(1행) 이름은 바꾸지 마세요. 새 항목이 필요하면 맨 오른쪽에 열을 추가하세요.'],
    ['처음 값의 출처: 국가별 자재마스터 엑셀(08. 기준정보), SAP PO 파일(제품명·플랜트·생산처), 선적 마스터데이터(단가·수출품명·서류 구분·포장·단품 무게, 2026-12-04 통합). 서류작성도 이 시트만 읽습니다.'],
    ['포장 정보가 빈 제품은 과거 선적명세(패킹리스트)에서 채워 넣을 예정입니다.'],
    ['관리: 글로벌SCM팀 — 수출현황 웹앱 Apps Script(UnifiedMaster.gs)']
  ]);
  sh.setColumnWidth(1, 900);
}
function umInstallEditTrigger_(ss) {
  ScriptApp.getProjectTriggers().forEach(t => { if (t.getHandlerFunction() === 'umOnEdit') ScriptApp.deleteTrigger(t); });
  ScriptApp.newTrigger('umOnEdit').forSpreadsheet(ss).onEdit().create();
}
/** 설치형 onEdit — 사람이 고친 칸을 [변경이력]에 남기고 수정일·수정자 갱신 */
function umOnEdit(e) {
  try {
    const sh = e.range.getSheet(), tab = sh.getName();
    if ((tab !== UM_ITEM_TAB && tab !== UM_CTRY_TAB) || e.range.getRow() < 2) return;
    const lastCol = sh.getLastColumn();
    const hdr = sh.getRange(1, 1, 1, lastCol).getValues()[0].map(v => String(v).trim());
    const cCode = hdr.indexOf('자재코드'), cCtry = hdr.indexOf('국가'), cDate = hdr.indexOf('수정일'), cUser = hdr.indexOf('수정자');
    const user = (e.user && e.user.getEmail && e.user.getEmail()) || Session.getActiveUser().getEmail() || '';
    const now = new Date();
    const r0 = e.range.getRow(), c0 = e.range.getColumn(), nr = e.range.getNumRows(), nc = e.range.getNumColumns();
    const rows = sh.getRange(r0, 1, nr, lastCol).getValues();
    const log = [];
    for (let i = 0; i < nr; i++) {
      for (let j = 0; j < nc; j++) {
        const c = c0 - 1 + j, h = hdr[c];
        if (!h || c === cDate || c === cUser) continue;
        if (log.length < 200) log.push([now, user, tab, cCode !== -1 ? rows[i][cCode] : '', cCtry !== -1 ? rows[i][cCtry] : '', h,
          nr === 1 && nc === 1 && e.oldValue !== undefined ? e.oldValue : '', rows[i][c]]);
      }
      if (cDate !== -1) sh.getRange(r0 + i, cDate + 1).setValue(Utilities.formatDate(now, 'Asia/Seoul', 'yyyy-MM-dd'));
      if (cUser !== -1) sh.getRange(r0 + i, cUser + 1).setValue(user);
    }
    if (log.length) { const lg = e.source.getSheetByName(UM_LOG_TAB); lg.getRange(lg.getLastRow() + 1, 1, log.length, UM_LOG_HEAD.length).setValues(log); }
    if (tab === UM_CTRY_TAB) umRefreshUsage_(e.source);
    umClearCache_();
  } catch (err) { Logger.log('umOnEdit: ' + err.message); }
}

/* ───── 읽기 (다른 앱도 이 함수만 복사해 쓰면 됨: 시트 ID 만 다름) ─────
 *  반환: { items: { 자재코드: {머리글: 값} }, ctry: { '국가|자재코드': {머리글: 값} }, at }  — 6시간 캐시, 마스터를 고치면 바로 지움 */
function umReadMaster_(ssId) {
  const cache = CacheService.getScriptCache();
  const id = ssId || PropertiesService.getScriptProperties().getProperty(UM_PROP);
  if (!id) return { items: {}, ctry: {}, at: '', error: '통합 자재마스터 없음 (setupUnifiedMaster 를 먼저 실행)' };
  const n = Number(cache.get('UM_N') || 0);
  if (n) {
    try { const s = []; for (let i = 0; i < n; i++) { const p = cache.get('UM_' + i); if (p == null) throw 0; s.push(p); } return JSON.parse(s.join('')); } catch (e) {}
  }
  const ss = SpreadsheetApp.openById(id);
  const read = (tab, keyFn) => {
    const sh = ss.getSheetByName(tab); const o = {};
    if (!sh || sh.getLastRow() < 2) return o;
    const v = sh.getDataRange().getValues(), hdr = v[0].map(x => String(x).trim());
    v.slice(1).forEach(r => { const obj = {}; hdr.forEach((h, i) => { if (h && r[i] !== '' && r[i] != null) obj[h] = r[i] instanceof Date ? Utilities.formatDate(r[i], 'Asia/Seoul', 'yyyy-MM-dd') : r[i]; });
      const k = keyFn(obj); if (k) o[k] = obj; });
    return o;
  };
  const res = { items: read(UM_ITEM_TAB, o => String(o['자재코드'] || '').trim()),
    ctry: read(UM_CTRY_TAB, o => (o['법인'] || o['국가']) && o['자재코드'] ? umCorpName_(o['법인'] || o['국가']) + '|' + String(o['자재코드']).trim() : ''),
    at: Utilities.formatDate(new Date(), 'Asia/Seoul', 'yyyy-MM-dd HH:mm') };
  try {
    const s = JSON.stringify(res), size = 90000, parts = Math.ceil(s.length / size), put = {};
    for (let i = 0; i < parts; i++) put['UM_' + i] = s.slice(i * size, (i + 1) * size);
    put['UM_N'] = String(parts);
    if (parts < 90) cache.putAll(put, 21600);
  } catch (e) {}
  return res;
}
function umClearCache_() { try { const c = CacheService.getScriptCache(); const n = Number(c.get('UM_N') || 0); const k = ['UM_N']; for (let i = 0; i < n; i++) k.push('UM_' + i); c.removeAll(k); } catch (e) {} }
/** 한 제품의 기준 정보 (법인을 주면 그 법인의 단가·상태까지 — '태국', '미국 방판', '네코아' …) */
function umItem_(code, country) {
  const m = umReadMaster_();
  const it = m.items[String(code).trim()] || null;
  const ct = country ? (m.ctry[country + '|' + String(code).trim()] || null) : null;
  return it || ct ? Object.assign({}, it || {}, ct ? { 국가: ct } : {}) : null;
}

/* ───── [2026-11-27] 법인 · 국가코드 · 사용 국가 · 단종 여부 ───── */
function umHdr_(sh) { const c = {}; sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0].forEach((h, i) => { c[String(h).trim()] = i; }); return c; }
/** [국가별] 빈 법인 = 국가, 빈 국가 = 법인의 국가, 빈 국가코드 채우기 */
/* [2026-12-11] 국가·법인 칸에 법인코드(700002 …)나 국가코드(TH …)가 들어온 줄 → 이름으로 (FOB산출 등록 줄이 '700002'·'TH' 로 따로 나오던 문제) */
const UM_CORP_ALIAS = { '700002': '태국', '701412': '인니', '701437': '베트남', 'TH': '태국', 'ID': '인니', 'VN': '베트남', 'MY': '말련', 'IN': '인도',
  '인도네시아': '인니', '말레이시아': '말련', '미국방판': '미국 방판', '미국시판': '미국 시판', 'NECOA': '네코아' };
function umCorpName_(v) { const s = String(v == null ? '' : v).trim(); return UM_CORP_ALIAS[s.toUpperCase()] || UM_CORP_ALIAS[s.replace(/\s+/g, '')] || s; }
function umFillCorp_(sh) {
  if (sh.getLastRow() < 2) return 0;
  const c = umHdr_(sh);
  if (!('법인' in c) || !('국가' in c) || !('국가코드' in c)) return 0;
  const rg = sh.getRange(2, 1, sh.getLastRow() - 1, sh.getLastColumn()), v = rg.getValues();
  let n = 0;
  v.forEach(r => {
    const before = r[c['법인']] + '|' + r[c['국가']] + '|' + r[c['국가코드']];
    r[c['법인']] = umCorpName_(r[c['법인']]); r[c['국가']] = umCorpName_(r[c['국가']]);
    if (UM_CORP_COUNTRY[String(r[c['국가']]).trim()]) r[c['국가']] = UM_CORP_COUNTRY[String(r[c['국가']]).trim()];
    if (!String(r[c['법인']]).trim() && String(r[c['국가']]).trim()) r[c['법인']] = r[c['국가']];
    if (!String(r[c['국가']]).trim() && String(r[c['법인']]).trim()) r[c['국가']] = UM_CORP_COUNTRY[String(r[c['법인']]).trim()] || r[c['법인']];
    if (!String(r[c['국가코드']]).trim()) r[c['국가코드']] = UM_COUNTRY_CODE[String(r[c['국가']]).trim()] || '';
    if (before !== r[c['법인']] + '|' + r[c['국가']] + '|' + r[c['국가코드']]) n++;
  });
  if (n) rg.setValues(v);
  return n;
}

/** 부품 중분류 추정: ① 같은 자재코드가 다른 법인에 있으면 그 값 ② 한글 품명 앞말(커버-, PBA- …) ③ 영문 품명 앞말 — 같은 앞말의 60% 이상이 한 값일 때만 */
function umMidGuesser_(rows, c) {
  const byCode = {}, kp = {}, ep = {};
  const pre = (s, up) => { s = String(s || '').trim(); if (up) s = s.toUpperCase(); return s ? s.split(/[-(_\s]/)[0] : ''; };
  const add = (m, k, v) => { if (!k) return; m[k] = m[k] || {}; m[k][v] = (m[k][v] || 0) + 1; };
  rows.forEach(r => {
    const mid = String(r[c['중분류']] || '').trim();
    if (!mid || String(r[c['대분류']]).trim() !== '부품') return;
    byCode[String(r[c['자재코드']]).trim()] = mid;
    add(kp, pre(r[c['품명(KOR)']]), mid); add(ep, pre(r[c['품명(ENG)']], true), mid);
  });
  const major = o => { if (!o) return ''; let best = '', n = 0, tot = 0; Object.keys(o).forEach(k => { tot += o[k]; if (o[k] > n) { n = o[k]; best = k; } }); return n >= 2 && n / tot >= 0.6 ? best : ''; };
  return (code, kor, eng) => byCode[code] ? [byCode[code], '같은 코드'] :
    (major(kp[pre(kor)]) ? [major(kp[pre(kor)]), '한글 품명 추정'] : (major(ep[pre(eng, true)]) ? [major(ep[pre(eng, true)]), '영문 품명 추정'] : ['', '']));
}

/** [국가별] → [품목] 집계: 사용 국가 · 사용 국가코드 · 사용 법인 · 단종 여부 · 단종 법인, 빈 분류·품명 채우기, 부품 중분류 추정 */
function umRefreshUsage_(ss) {
  const csh = ss.getSheetByName(UM_CTRY_TAB), ish = ss.getSheetByName(UM_ITEM_TAB);
  if (!csh || !ish || csh.getLastRow() < 2) return '사용 국가 집계: [국가별] 비어 있음';
  umFillCorp_(csh);
  const cc = umHdr_(csh);
  let crg = csh.getRange(2, 1, csh.getLastRow() - 1, csh.getLastColumn()), cv = crg.getValues();
  // 예전 형식으로 들어간 법인 '미국'(방판·시판 구분 없음) 줄 — 같은 코드의 미국 방판/시판/네코아 줄이 있으면 지움
  const usSpec = {};
  cv.forEach(r => { if (UM_CORP_COUNTRY[String(r[cc['법인']]).trim()]) usSpec[String(r[cc['자재코드']]).trim()] = 1; });
  const keep = cv.filter(r => !(String(r[cc['법인']]).trim() === '미국' && usSpec[String(r[cc['자재코드']]).trim()]));
  if (keep.length < cv.length) {
    crg.clearContent();
    cv = keep;
    crg = csh.getRange(2, 1, cv.length, csh.getLastColumn());
    crg.setValues(cv);
  }
  // 부품 중분류 빈 칸 추정 → [국가별]에 쓰고 출처에 표시
  const guess = umMidGuesser_(cv, cc);
  let guessed = 0;
  cv.forEach(r => {
    if (String(r[cc['대분류']]).trim() !== '부품' || String(r[cc['중분류']]).trim()) return;
    const g = guess(String(r[cc['자재코드']]).trim(), r[cc['품명(KOR)']], r[cc['품명(ENG)']]);
    if (!g[0]) return;
    r[cc['중분류']] = g[0]; guessed++;
    if ('출처' in cc) r[cc['출처']] = String(r[cc['출처']] || '') + ' · 중분류 ' + g[1];
  });
  if (guessed) crg.setValues(cv);

  const rank = (list, x) => { const i = list.indexOf(x); return i === -1 ? 99 : i; };
  const agg = {};
  cv.forEach(r => {
    const code = String(r[cc['자재코드']]).trim().replace(/\.0$/, ''), corp = String(r[cc['법인']]).trim(), ctry = String(r[cc['국가']]).trim();
    if (!code || !corp) return;
    const a = agg[code] = agg[code] || { corps: [], ctrys: [], st: {}, disc: [], first: null };
    if (a.corps.indexOf(corp) === -1) a.corps.push(corp);
    if (ctry && a.ctrys.indexOf(ctry) === -1) a.ctrys.push(ctry);
    const st = String(r[cc['공급 상태']] || '').trim() || '표기 없음';
    a.st[st] = (a.st[st] || 0) + 1;
    if (st === '단종') a.disc.push(corp);
    if (!a.first || rank(UM_CORP_ORDER, corp) < rank(UM_CORP_ORDER, String(a.first[cc['법인']]).trim())) a.first = r;
  });
  const ic = umHdr_(ish);
  const last = ish.getLastRow(), lastCol = ish.getLastColumn();
  const iv = last > 1 ? ish.getRange(2, 1, last - 1, lastCol).getValues() : [];
  const have = {};
  iv.forEach((r, i) => { have[String(r[ic['자재코드']]).trim()] = i; });
  let added = 0;
  Object.keys(agg).forEach(code => {
    if (code in have) return;
    const r = new Array(lastCol).fill(''); r[ic['자재코드']] = code;
    if ('수정자' in ic) r[ic['수정자']] = '국가별에서 추가';
    iv.push(r); have[code] = iv.length - 1; added++;
  });
  const COPY = ['품명(KOR)', '품명(ENG)', '대분류', '중분류', '소분류', '사용 모델'];
  iv.forEach(r => {
    const a = agg[String(r[ic['자재코드']]).trim()];
    const set = (h, v) => { if (h in ic) r[ic[h]] = v; };
    if (!a) { ['사용 국가', '사용 국가코드', '사용 법인', '단종 여부', '단종 법인'].forEach(h => set(h, '')); return; }
    a.corps.sort((x, y) => rank(UM_CORP_ORDER, x) - rank(UM_CORP_ORDER, y));
    a.ctrys.sort((x, y) => rank(UM_COUNTRY_ORDER, x) - rank(UM_COUNTRY_ORDER, y));
    set('사용 국가', a.ctrys.join(', '));
    set('사용 국가코드', a.ctrys.map(x => UM_COUNTRY_CODE[x] || x).join(', '));
    set('사용 법인', a.corps.join(', '));
    const n = a.corps.length, d = a.disc.length;
    set('단종 여부', d && d >= n ? '단종' : d ? '일부 단종' : a.st['공급'] ? '공급' : a.st['개발중'] ? '개발중' : '표기 없음');
    set('단종 법인', a.disc.join(', '));
    COPY.forEach(h => { if (h in ic && h in cc && !String(r[ic[h]]).trim() && a.first && String(a.first[cc[h]]).trim()) r[ic[h]] = a.first[cc[h]]; });
  });
  if (iv.length) ish.getRange(2, 1, iv.length, lastCol).setValues(iv);
  return '[품목] 사용 국가·단종 여부 집계 ' + Object.keys(agg).length + '개 (품목 새로 추가 ' + added + ' · 부품 중분류 추정 ' + guessed + ')';
}

/** 미국 방판·시판·네코아 자재마스터 가져오기 (한 번) — 드라이브에 올린 '통합자재마스터_가져오기_미국3종' 파일의 [국가별]·[품목] 탭을 합침.
 *  빈 칸만 채우고 없는 줄만 추가 (재실행 안전) */
function umImportStaged(name) {
  const ss = umSpreadsheet_();
  if (!ss) throw new Error('통합 자재마스터 없음 — setupUnifiedMaster() 를 먼저 실행하세요');
  // [2026-11-27] 드라이브에 따로 올리지 않고 통합 시트 안 [가져오기_국가별]·[가져오기_품목] 탭에 붙여 넣은 걸 합치고, 합친 뒤 그 탭은 지운다
  const lc = ss.getSheetByName('가져오기_국가별'), li = ss.getSheetByName('가져오기_품목');
  let sheets, label;
  if (lc || li) {
    sheets = { '국가별': lc ? lc.getDataRange().getValues() : [], '품목': li ? li.getDataRange().getValues() : [] };
    label = '통합 시트 가져오기 탭';
  } else {
    name = name || '통합자재마스터_가져오기_미국3종';
    const it = DriveApp.searchFiles('title contains "' + name.replace(/"/g, '') + '" and trashed = false');
    if (!it.hasNext()) throw new Error('[가져오기_국가별]·[가져오기_품목] 탭도, 드라이브 "' + name + '" 파일도 없습니다');
    const f = it.next(); sheets = umSheetsByName_(f.getId()); label = f.getName();
  }
  const toObjs = a => { if (!a || a.length < 2) return []; const h = a[0].map(x => String(x).trim());
    return a.slice(1).map(r => { const o = {}; h.forEach((k, i) => { if (k && r[i] !== '' && r[i] != null) o[k] = typeof r[i] === 'number' && (k === '자재코드') ? String(r[i]) : r[i]; }); return o; }); };
  const ctrySh = umEnsureTab_(ss, UM_CTRY_TAB, UM_CTRY_HEAD), itemSh = umEnsureTab_(ss, UM_ITEM_TAB, UM_ITEM_HEAD);
  umFillCorp_(ctrySh);
  const msg = [label];
  msg.push('[국가별] ' + umMergeRows_(ctrySh, UM_CTRY_HEAD, toObjs(sheets['국가별']), ['법인', '자재코드']));
  msg.push('[품목] ' + umMergeRows_(itemSh, UM_ITEM_HEAD, toObjs(sheets['품목']), ['자재코드']));
  msg.push(umRefreshUsage_(ss));
  umSetupFormats_(ss);
  umClearCache_();
  [lc, li].forEach(sh => { if (sh) ss.deleteSheet(sh); });
  Logger.log(msg.join('\n'));
  return msg.join('\n');
}
/** 파일 → { 탭 이름: 2차원 배열 } */
function umSheetsByName_(id) {
  const f = DriveApp.getFileById(id), out = {};
  const read = sid => SpreadsheetApp.openById(sid).getSheets().forEach(s => { out[s.getName()] = s.getDataRange().getValues(); });
  if (f.getMimeType() === MimeType.GOOGLE_SHEETS) { read(id); return out; }
  const tmp = Drive.Files.create({ name: 'tmp_um_' + Date.now(), mimeType: MimeType.GOOGLE_SHEETS }, f.getBlob());
  try { read(tmp.id); } finally { try { Drive.Files.remove(tmp.id); } catch (e) {} }
  return out;
}
/** 편집기에서 수동 실행: [품목] 사용 국가·단종 여부 다시 집계 */
function refreshUnifiedUsage() { const ss = umSpreadsheet_(); if (!ss) throw new Error('통합 자재마스터 없음'); Logger.log(umRefreshUsage_(ss)); umClearCache_(); }

/* ───── 웹앱 [자재마스터] 탭 — 통합 마스터에서 바로 읽기 (국가별 엑셀 대신) ─────
 *  반환: { ok, url, at, countries:[...], rows:[[국가,코드,대,중,소,KOR,ENG,FOB,모델,상태(A/D/U),상태 원문,비고]], pack:{코드:[...]} }
 *  통합 마스터가 아직 없으면 ok:false → 화면이 예전처럼 국가별 엑셀을 읽는다 */
function getMasterUnified() {
  const ss = umSpreadsheet_();
  if (!ss) return { ok: false, why: '통합 자재마스터 없음' };
  const tab = (name) => {
    const sh = ss.getSheetByName(name);
    if (!sh || sh.getLastRow() < 2) return { v: [], c: {} };
    const v = sh.getDataRange().getValues(), c = {};
    v[0].forEach((h, i) => { c[String(h).trim()] = i; });
    return { v: v.slice(1), c: c };
  };
  const t = s => s == null ? '' : String(s).trim();
  const ST = { '공급': 'A', '단종': 'D', '개발중': 'P' };
  const C = tab(UM_CTRY_TAB), g = (r, h) => (h in C.c ? r[C.c[h]] : '');
  const rows = [], seen = {};
  C.v.forEach(r => {
    const ctry = umCorpName_(t(g(r, '법인')) || t(g(r, '국가'))), code = t(g(r, '자재코드')).replace(/\.0$/, '');
    if (!ctry || !code) return;
    seen[ctry] = 1;
    const fob = g(r, '단가(USD)');
    rows.push([ctry, code, t(g(r, '대분류')), t(g(r, '중분류')), t(g(r, '소분류')), t(g(r, '품명(KOR)')), t(g(r, '품명(ENG)')),
      fob === '' || isNaN(Number(fob)) ? null : Number(fob), t(g(r, '사용 모델')), ST[t(g(r, '공급 상태'))] || 'U', t(g(r, '상태 원문')), t(g(r, '비고'))]);
  });
  // [품목] 포장 정보 (CT 입수 · N/W · G/W · W · D · H · CBM · 팔레트당 박스 · HS · 수출품명 · 플랜트 · 생산처)
  const I = tab(UM_ITEM_TAB), PK = ['사용 국가코드', '사용 법인', '단종 여부', 'CT 입수', '박스당 N/W(kg)', '박스당 G/W(kg)', '박스 W(mm)', '박스 D(mm)', '박스 H(mm)', '박스당 CBM', '팔레트당 박스',
    'HS 코드', '수출품명(서류용)', '플랜트', '생산처'];
  const pack = {};
  I.v.forEach(r => {
    const code = t(r[I.c['자재코드']]).replace(/\.0$/, '');
    if (!code) return;
    const p = PK.map(h => (h in I.c ? r[I.c[h]] : ''));
    if (p.some(x => x !== '' && x != null)) pack[code] = p.map(x => (x instanceof Date ? '' : x));
  });
  const order = UM_CORP_ORDER.filter(c => seen[c]).concat(Object.keys(seen).filter(c => UM_CORP_ORDER.indexOf(c) === -1));
  return { ok: true, url: ss.getUrl(), name: ss.getName(), at: Utilities.formatDate(new Date(), 'Asia/Seoul', 'yyyy-MM-dd HH:mm'),
    countries: order, codes: order.map(c => UM_COUNTRY_CODE[UM_CORP_COUNTRY[c] || c] || ''), rows: rows, pack: pack, packHead: PK };
}

/** 확인용: 시트 주소 · 품목/국가별 줄 수 · 포장 정보가 채워진 제품 수 */
function debugUnifiedMaster() {
  const ss = umSpreadsheet_();
  if (!ss) { Logger.log('아직 없음 — setupUnifiedMaster() 를 먼저 실행하세요'); return; }
  umClearCache_();
  const m = umReadMaster_();
  const items = Object.keys(m.items).map(k => m.items[k]);
  const pack = items.filter(o => o['박스당 G/W(kg)'] || o['CT 입수']).length;
  const byC = {}; Object.keys(m.ctry).forEach(k => { const c = k.split('|')[0]; byC[c] = (byC[c] || 0) + 1; });
  Logger.log(ss.getUrl() + '\n[품목] ' + items.length + '개 (포장 정보 있음 ' + pack + ') · [국가별] ' + JSON.stringify(byC));
}
