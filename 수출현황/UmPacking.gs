/* ═════════ [2026-11-27] 선적서류 패킹리스트 → 통합 자재마스터 포장 정보 ═════════
 *  공유 드라이브 "13. 법인별 수출 서류" 아래 법인 폴더(말련·태국·인도네시아·베트남·인도·미국방판·미국시판·NECOA)를 끝까지 뒤져
 *  인보이스 엑셀/시트의 PL(패킹리스트) 탭에서 자재코드별 CT·PLT·수량·N/W·G/W·CBM 을 읽는다.
 *   → [포장_이력]  선적 1건 · 자재 1줄 (박스당 입수·N/W·G/W·CBM, 팔레트당 박스 계산)
 *   → [품목]       자재코드별 가장 많이 나온 입수 기준으로 박스당 N/W·G/W·CBM(중앙값) · 팔레트당 박스 채움
 *  폴더·파일이 많아서 한 번에 5분씩 나눠 실행하고, 남으면 1분 뒤 자동으로 이어서 실행한다 (진행 상황: [선적서류] 탭).
 *
 *  시작: startPackingImport()   진행 확인: debugPackingImport()   다시 집계만: applyPackingToItems()
 *  다시 실행해도 안전: 이미 읽은 파일은 건너뛰고 새로 생긴 선적 폴더만 읽는다 (startPackingImport 를 다시 실행). */

const PK_ROOT = '1g8UQW-GDYp5XE1fRvYYhzy137Bh5Uw38';   // 13. 법인별 수출 서류
const PK_CORP = { 'NECOA': '네코아', '네코아': '네코아', '태국': '태국', '인도네시아': '인니', '인니': '인니', '인도': '인도', '베트남': '베트남',
  '미국시판': '미국 시판', '미국방판': '미국 방판', '말련': '말련' };
const PK_QUEUE_TAB = '선적서류', PK_HIST_TAB = '포장_이력';
const PK_QUEUE_HEAD = ['종류', 'ID', '이름', '법인', '상태', '결과', '일시', '경로'];
const PK_HIST_HEAD = ['법인', '인보이스', '날짜', '자재코드', '품명', 'CT', 'PLT', '수량', 'N/W(kg)', 'G/W(kg)', 'CBM',
  '입수', '박스당 N/W', '박스당 G/W', '박스당 CBM', '팔레트당 박스', '파일', '시트', '파일 ID'];
const PK_BUDGET_MS = 4.6 * 60 * 1000;

/** 시작 (다시 실행하면 새 폴더·새 파일만 추가로 읽음) */
function startPackingImport() {
  const ss = umSpreadsheet_();
  if (!ss) throw new Error('통합 자재마스터 없음 — setupUnifiedMaster() 를 먼저 실행하세요');
  const q = pkTab_(ss, PK_QUEUE_TAB, PK_QUEUE_HEAD);
  pkTab_(ss, PK_HIST_TAB, PK_HIST_HEAD);
  // 법인 폴더는 매번 다시 훑는다(폴더 상태를 대기로) — 파일은 ID 로 이미 읽은 것 건너뜀
  const v = q.getLastRow() > 1 ? q.getRange(2, 1, q.getLastRow() - 1, PK_QUEUE_HEAD.length).getValues() : [];
  v.forEach(r => { if (r[0] === '폴더') r[4] = '대기'; });
  if (v.length) q.getRange(2, 1, v.length, PK_QUEUE_HEAD.length).setValues(v);
  const have = {}; v.forEach(r => { have[r[1]] = 1; });
  const add = [];
  const it = DriveApp.getFolderById(PK_ROOT).getFolders();
  while (it.hasNext()) {
    const f = it.next(), corp = PK_CORP[f.getName().trim()];
    if (!corp || have[f.getId()]) continue;
    add.push(['폴더', f.getId(), f.getName(), corp, '대기', '', '', f.getName()]);
  }
  if (add.length) q.getRange(q.getLastRow() + 1, 1, add.length, PK_QUEUE_HEAD.length).setValues(add);
  pkTrigger_(true);
  return packingImportStep();
}

/** 5분 동안 처리 — 남으면 1분 뒤 이어서 (트리거) */
function packingImportStep() {
  const t0 = Date.now();
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(1000)) return '다른 실행 중';
  try {
    const ss = umSpreadsheet_();
    const q = ss.getSheetByName(PK_QUEUE_TAB), h = ss.getSheetByName(PK_HIST_TAB);
    const n = q.getLastRow() - 1;
    const v = n > 0 ? q.getRange(2, 1, n, PK_QUEUE_HEAD.length).getValues() : [];
    const known = {}; v.forEach(r => { known[r[1]] = 1; });
    const add = [], lines = [];
    let done = 0;
    const now = () => Utilities.formatDate(new Date(), 'Asia/Seoul', 'yyyy-MM-dd HH:mm');
    const work = v.concat(add);   // add 는 아래에서 work 에도 같이 붙인다
    for (let i = 0; i < work.length && Date.now() - t0 < PK_BUDGET_MS; i++) {
      const r = work[i];
      if (r[4] !== '대기') continue;
      try {
        if (r[0] === '폴더') {
          const f = DriveApp.getFolderById(r[1]);
          const fi = f.getFolders();
          while (fi.hasNext()) { const c = fi.next(); if (known[c.getId()]) continue;
            known[c.getId()] = 1; const row = ['폴더', c.getId(), c.getName(), r[3], '대기', '', '', r[7] + ' / ' + c.getName()]; add.push(row); work.push(row); }
          const ff = f.getFiles();
          let nf = 0;
          while (ff.hasNext()) {
            const c = ff.next(), mt = c.getMimeType(), nm = c.getName();
            if (known[c.getId()]) continue;
            if (mt !== MimeType.GOOGLE_SHEETS && !/\.xls[xm]?$/i.test(nm)) continue;
            known[c.getId()] = 1; nf++;
            const big = c.getSize() > 8 * 1024 * 1024;
            const row = ['파일', c.getId(), nm, r[3], big ? '건너뜀' : '대기', big ? '8MB 넘음' : '', '', r[7]];
            add.push(row); work.push(row);
          }
          r[4] = '완료'; r[5] = '파일 ' + nf; r[6] = now();
        } else {
          const res = pkReadFile_(r[1], r[2], r[3]);
          res.lines.forEach(x => lines.push(x));
          r[4] = res.lines.length ? '완료' : 'PL 없음'; r[5] = res.lines.length ? res.lines.length + '줄 (' + res.sheets.join(',') + ')' : res.why; r[6] = now();
        }
      } catch (e) { r[4] = '오류'; r[5] = String(e.message || e).slice(0, 200); r[6] = now(); }
      done++;
    }
    if (v.length) q.getRange(2, 1, v.length, PK_QUEUE_HEAD.length).setValues(v);
    if (add.length) q.getRange(v.length + 2, 1, add.length, PK_QUEUE_HEAD.length).setValues(add);
    if (lines.length) h.getRange(h.getLastRow() + 1, 1, lines.length, PK_HIST_HEAD.length).setValues(lines);
    const left = work.filter(r => r[4] === '대기').length;
    let msg = '처리 ' + done + ' · 새 줄 ' + lines.length + ' · 남은 대기 ' + left;
    if (!left) { pkTrigger_(false); msg += '\n' + applyPackingToItems(); }
    else pkTrigger_(true);
    Logger.log(msg);
    return msg;
  } finally { lock.releaseLock(); }
}

function pkTrigger_(on) {
  ScriptApp.getProjectTriggers().forEach(t => { if (t.getHandlerFunction() === 'packingImportStep') ScriptApp.deleteTrigger(t); });
  if (on) ScriptApp.newTrigger('packingImportStep').timeBased().after(60 * 1000).create();
}
function pkTab_(ss, name, head) {
  let sh = ss.getSheetByName(name);
  if (!sh) { sh = ss.insertSheet(name); sh.getRange(1, 1, 1, head.length).setValues([head]).setFontWeight('bold').setBackground('#1F4E79').setFontColor('#FFFFFF'); sh.setFrozenRows(1);
    const ci = head.indexOf('자재코드'); if (ci !== -1) sh.getRange(2, ci + 1, sh.getMaxRows() - 1, 1).setNumberFormat('@');
    const ii = head.indexOf('인보이스'); if (ii !== -1) sh.getRange(2, ii + 1, sh.getMaxRows() - 1, 1).setNumberFormat('@'); }
  return sh;
}

/** 파일 1개 → PL 줄들. 엑셀이면 잠깐 구글시트로 바꿔 읽고 지움 */
function pkReadFile_(id, name, corp) {
  const f = DriveApp.getFileById(id);
  let sid = id, tmp = null;
  if (f.getMimeType() !== MimeType.GOOGLE_SHEETS) { tmp = Drive.Files.create({ name: 'tmp_pk_' + Date.now(), mimeType: MimeType.GOOGLE_SHEETS }, f.getBlob()); sid = tmp.id; }
  try {
    const book = SpreadsheetApp.openById(sid);
    const inv = (name.match(/[A-Z]{2}\d{6}(?:[-_,][0-9A-Z]+)*/) || [''])[0];
    const ymd = inv ? '20' + inv.slice(2, 4) + '-' + inv.slice(4, 6) + '-' + inv.slice(6, 8) : Utilities.formatDate(f.getLastUpdated(), 'Asia/Seoul', 'yyyy-MM-dd');
    const out = [], used = [];
    const sheets = book.getSheets();
    // 품명 → 자재코드 (PL 에 코드가 없고 CI 에만 있는 양식 — 미국시판 IVPK 등)
    const dmap = {};
    sheets.forEach(s => { if (s.getLastRow() < 2) return;
      s.getRange(1, 1, Math.min(s.getLastRow(), 400), Math.min(s.getLastColumn(), 30)).getValues().forEach(r => pkCodeDesc_(r, dmap)); });
    const cand = sheets.filter(s => /^(P\s*\/?\s*L|PL\d*|PACKING.*|패킹.*)$/i.test(s.getName().trim()));
    (cand.length ? cand : sheets).forEach(s => {
      if (s.getLastRow() < 5) return;
      const a = s.getRange(1, 1, Math.min(s.getLastRow(), 400), Math.min(s.getLastColumn(), 30)).getValues();
      if (!cand.length && !a.slice(0, 5).some(r => r.some(x => /PACKING\s*LIST/i.test(String(x))))) return;
      const rows = pkParsePL_(a, dmap);
      if (!rows.length) return;
      used.push(s.getName());
      rows.forEach(x => out.push([corp, inv || name, ymd, x.code, x.desc, x.ct, x.plt, x.qty, x.nw, x.gw, x.cbm,
        x.per, x.bnw, x.bgw, x.bcbm, x.ppl, name, s.getName(), id]));
    });
    return { lines: out, sheets: used, why: sheets.length ? 'PL 탭/표를 못 찾음 (' + sheets.map(s => s.getName()).join(',') + ')' : '시트 없음' };
  } finally { if (tmp) try { Drive.Files.remove(tmp.id); } catch (e) {} }
}

/** 패킹리스트 2차원 배열 → 자재코드 줄 [{code, desc, ct, plt, qty, nw, gw, cbm, per, bnw, bgw, bcbm, ppl}]
 *  머리글: 수량(Quantity/Q'TY) + 무게(Net/Gross) 가 있는 줄. 그 줄과 다음 줄에서 CT(카톤)·PLT(팔레트) 열을 찾는다 */
/** 한 줄에서 자재코드 + 바로 뒤 품명 → dmap[품명 대문자] = 코드 */
function pkCodeDesc_(r, dmap) {
  for (let j = 0; j < r.length; j++) {
    const t = String(r[j] == null ? '' : r[j]).trim().replace(/\.0$/, '');
    if (!/^\d{6,8}$/.test(t)) continue;
    for (let k = j + 1; k < r.length; k++) { const d = String(r[k] == null ? '' : r[k]).replace(/\s+/g, ' ').trim(); if (d && !/^[\d.,]+$/.test(d)) { const key = d.toUpperCase(); if (!dmap[key]) dmap[key] = t; break; } }
    return;
  }
}
function pkParsePL_(a, dmap) {
  dmap = dmap || {};
  const T = v => String(v == null ? '' : v).replace(/\s+/g, ' ').trim();
  const N = v => { if (typeof v === 'number') return v; const s = T(v).replace(/,/g, ''); const n = parseFloat(s); return isNaN(n) ? 0 : n; };
  let h = -1;
  for (let i = 0; i < Math.min(a.length, 80) && h < 0; i++) {
    const t = a[i].map(T).join(' | ');
    if (/Quantity|Q'?\s*TY|수량/i.test(t) && /Net|Gross|N\/W|G\/W|중량/i.test(t)) h = i;
  }
  if (h < 0) return [];
  const c = {};
  const hit = (j, txt) => {
    if (c.qty == null && /Quantity|Q'?\s*TY|수량/i.test(txt)) c.qty = j;
    else if (c.nw == null && /Net|N\s*\/\s*W|순중량/i.test(txt)) c.nw = j;
    else if (c.gw == null && /Gross|G\s*\/\s*W|총중량/i.test(txt)) c.gw = j;
    else if (c.cbm == null && /CBM|Mea?s|M3|용적/i.test(txt)) c.cbm = j;
  };
  a[h].forEach((v, j) => hit(j, T(v)));
  [h, h + 1, h + 2, h + 3].forEach(i => (a[i] || []).forEach((v, j) => {
    const t = T(v);
    if ([c.qty, c.nw, c.gw, c.cbm].indexOf(j) !== -1) return;
    if (c.ct == null && /^(CT|CTN|CTNS|C\/T|CARTONS?|BOX(ES)?|No\.? of CTN.*)$/i.test(t)) c.ct = j;
    else if (c.plt == null && /^(PLT|PLTS|PALLETS?|P\/T|No\.? of PLT.*)$/i.test(t)) c.plt = j;
  }));
  if (c.qty == null) return [];
  const num = [c.qty, c.nw, c.gw, c.cbm, c.ct, c.plt];
  const out = [];
  for (let i = h + 1; i < a.length; i++) {
    const r = a[i];
    const line = r.map(T).join(' ');
    if (/TOTAL|합계|G\.?\s*TOTAL/i.test(line)) continue;
    let code = '', cj = -1;
    for (let j = 0; j < r.length; j++) {
      if (num.indexOf(j) !== -1) continue;
      const t = T(r[j]).replace(/\.0$/, '');
      if (/^\d{6,8}$/.test(t)) { code = t; cj = j; break; }
    }
    let desc = '';
    for (let j = cj + 1; j < r.length && !desc; j++) if (num.indexOf(j) === -1 && T(r[j]) && !/^[\d.,]+$/.test(T(r[j]))) desc = T(r[j]);
    if (!code && desc && dmap[desc.toUpperCase()]) code = dmap[desc.toUpperCase()];   // PL 에 코드 없음 → CI 품명으로
    if (!code) continue;
    const qty = N(r[c.qty]);
    if (!qty) continue;
    const ct = c.ct == null ? 0 : N(r[c.ct]), plt = c.plt == null ? 0 : N(r[c.plt]);
    const nw = c.nw == null ? 0 : N(r[c.nw]), gw = c.gw == null ? 0 : N(r[c.gw]), cbm = c.cbm == null ? 0 : N(r[c.cbm]);
    const rd = (x, d) => Math.round(x * Math.pow(10, d)) / Math.pow(10, d);
    const per = ct ? qty / ct : '';
    out.push({ code: code, desc: desc, ct: ct || '', plt: plt || '', qty: qty, nw: nw || '', gw: gw || '', cbm: cbm || '',
      per: per === '' ? '' : rd(per, 2), bnw: ct && nw ? rd(nw / ct, 3) : '', bgw: ct && gw ? rd(gw / ct, 3) : '', bcbm: ct && cbm ? rd(cbm / ct, 4) : '',
      ppl: ct && plt ? rd(ct / plt, 1) : '' });
  }
  return out;
}

/** [포장_이력] → [품목] 포장 정보. 자재코드별: 정수 입수 중 가장 많은 값 → 그 입수 줄들의 박스당 N/W·G/W·CBM 중앙값, 팔레트당 박스 최빈값.
 *  [2026-11-27 사용자] 선적서류는 전부가 아니라 참고용 → 빈 칸만 채움 (이미 있는 값은 안 바꿈, 이전에 선적서류로 채운 값만 다시 계산) */
function applyPackingToItems() {
  const ss = umSpreadsheet_();
  const h = ss.getSheetByName(PK_HIST_TAB), ish = ss.getSheetByName(UM_ITEM_TAB);
  if (!h || h.getLastRow() < 2) return '포장_이력 비어 있음';
  const hv = h.getRange(2, 1, h.getLastRow() - 1, PK_HIST_HEAD.length).getValues();
  const C = {}; PK_HIST_HEAD.forEach((k, i) => { C[k] = i; });
  const by = {};
  hv.forEach(r => {
    const code = String(r[C['자재코드']]).trim(), per = Number(r[C['입수']]);
    if (!code) return;
    const b = by[code] = by[code] || { all: 0, lines: [], desc: '' };
    b.all++; if (!b.desc) b.desc = r[C['품명']];
    if (per > 0 && Math.abs(per - Math.round(per)) < 0.01) b.lines.push(r);
  });
  const med = a => { a = a.filter(x => x > 0).sort((x, y) => x - y); return a.length ? a[Math.floor(a.length / 2)] : ''; };
  const mode = a => { const m = {}; let best = '', n = 0; a.forEach(x => { if (!(x > 0)) return; m[x] = (m[x] || 0) + 1; if (m[x] > n) { n = m[x]; best = x; } }); return best; };
  const ic = umHdr_(ish), lastCol = ish.getLastColumn();
  const iv = ish.getLastRow() > 1 ? ish.getRange(2, 1, ish.getLastRow() - 1, lastCol).getValues() : [];
  const at = {}; iv.forEach((r, i) => { at[String(r[ic['자재코드']]).trim()] = i; });
  let upd = 0, added = 0;
  Object.keys(by).forEach(code => {
    const b = by[code];
    if (!b.lines.length) return;
    const per = mode(b.lines.map(r => Math.round(Number(r[C['입수']]))));
    const ls = b.lines.filter(r => Math.round(Number(r[C['입수']])) === per);
    const last = ls.reduce((m, r) => String(r[C['날짜']]) > String(m[C['날짜']]) ? r : m, ls[0]);
    const val = { 'CT 입수': per, '박스당 N/W(kg)': med(ls.map(r => Number(r[C['박스당 N/W']]))), '박스당 G/W(kg)': med(ls.map(r => Number(r[C['박스당 G/W']]))),
      '박스당 CBM': med(ls.map(r => Number(r[C['박스당 CBM']]))), '팔레트당 박스': mode(ls.map(r => Number(r[C['팔레트당 박스']]))) };
    let i = at[code];
    if (i === undefined) {
      const r = new Array(lastCol).fill(''); r[ic['자재코드']] = code;
      if ('품명(ENG)' in ic) r[ic['품명(ENG)']] = b.desc;
      if ('수정자' in ic) r[ic['수정자']] = '선적서류에서 추가';
      iv.push(r); i = at[code] = iv.length - 1; added++;
    }
    const r = iv[i];
    const src = String(r[ic['포장 출처']] || '');
    const over = /^참고: 선적서류/.test(src);   // 선적서류로만 채웠던 줄은 다시 계산
    const base = src.replace(/\s*·?\s*참고: 선적서류.*$/, '');   // 다른 출처 + 선적서류로 빈 칸만 채운 줄은 앞부분 유지
    let ch = false;
    Object.keys(val).forEach(k => { if (!(k in ic) || val[k] === '') return; if (over || r[ic[k]] === '' || r[ic[k]] == null) { if (r[ic[k]] !== val[k]) { r[ic[k]] = val[k]; ch = true; } } });
    if ('포장 출처' in ic && (over || ch || base !== src)) r[ic['포장 출처']] = (base && !over ? base + ' · ' : '') + '참고: 선적서류 PL ' + ls.length + '건' + (b.all > ls.length ? '/' + b.all : '') + ' (최근 ' + last[C['날짜']] + ' ' + last[C['인보이스']] + ')';
    if (ch) upd++;
  });
  if (iv.length) ish.getRange(2, 1, iv.length, lastCol).setValues(iv);
  umClearCache_();
  return '[품목] 포장 정보 반영: 자재 ' + Object.keys(by).length + '개 중 ' + upd + '개 갱신 (새 품목 ' + added + ')';
}

/** 진행 상황 */
function debugPackingImport() {
  const ss = umSpreadsheet_(), q = ss.getSheetByName(PK_QUEUE_TAB);
  if (!q || q.getLastRow() < 2) { Logger.log('아직 시작 안 함 — startPackingImport()'); return; }
  const v = q.getRange(2, 1, q.getLastRow() - 1, PK_QUEUE_HEAD.length).getValues();
  const cnt = {}; v.forEach(r => { const k = r[0] + ' ' + r[4]; cnt[k] = (cnt[k] || 0) + 1; });
  const byCorp = {}; v.filter(r => r[0] === '파일' && r[4] === '완료').forEach(r => { byCorp[r[3]] = (byCorp[r[3]] || 0) + 1; });
  const h = ss.getSheetByName(PK_HIST_TAB);
  Logger.log(JSON.stringify(cnt) + '\nPL 읽은 파일(법인별) ' + JSON.stringify(byCorp) + '\n포장_이력 ' + (h ? h.getLastRow() - 1 : 0) + '줄 · 자동 이어하기 트리거 ' +
    ScriptApp.getProjectTriggers().filter(t => t.getHandlerFunction() === 'packingImportStep').length + '개');
}
/** 멈추기 */
function stopPackingImport() { pkTrigger_(false); Logger.log('자동 이어하기 멈춤'); }
