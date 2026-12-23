/**
 * RateMail.gs — [2026-12-04] 해상운임 요율 메일 → 물동량 파일 [해상운임요율] 탭 자동 반영
 *
 * 메일: 제목에 "해상운임 조정 및 요율표 공유" 가 들어간 메일 (전달·정정본 포함)
 *   예) [글로벌SCM] '26년 12월 해상운임 조정 및 요율표 공유의 件
 *       (말련, 인니 운임 업데이트) Fwd: [글로벌SCM] '26년 12월 해상운임 조정 및 요율표 공유의 件
 *   ※ 포워더별 "해상운임 조정 결과 점검 및 공문 발송 요청" 메일(그 포워더 구간만 든 협의안)은 대상 아님
 * 첨부: "(공유) 코웨이 26년 12월 해상운임 요율_통합본.xlsx" 의 [해상운임 요율표] 시트 — 시트 탭과 같은 양식
 *   위 머리글 줄 = POD · POL · 해상운임 · (25년)(26년) · "26년 11월"(2칸 병합) · "26년 12월" · 전월 比
 *   아래 머리글 줄 = NO · 구분 · Country · POD · Country · POL · I/T · 지불주체 · 포워더 · 포워더 · 담당자 · 20' · 40' …
 *
 * 반영 규칙
 *   · 노선 = 구분 + POD + POL + I/T + 지불주체 (I/T 가 다르면 구분·POD·POL·지불주체로 한 번 더 맞춤, 같은 키 여러 줄은 순서대로 짝)
 *   · 월: 시트에 같은 년월 열이 있으면 첨부 값으로 덮어씀(정정 메일 반영). 없으면 그 앞 달 오른쪽(= "전월 比" 앞)에 20'/40' 2칸을 새로 만듦
 *   · 포워더: 첨부의 (YY년) 열이 시트에 없으면(비딩으로 해가 바뀜) 마지막 포워더 열 오른쪽에 "(YY년) / 포워더" 열을 새로 만듦.
 *             가장 최근 연도는 첨부 값으로 덮어쓰고, 지난 연도는 시트가 빈칸일 때만 채움
 *   · 새 노선: 첨부에서 바로 앞 노선 줄 아래에 줄을 추가(윗줄 서식·수식 복사), "노선 추가" 칸에 YY.MM
 *   · 전월 比: 새 달이 생기면 마지막 두 달의 차이 수식으로 다시 씀
 *   · 첨부 빈칸은 시트 값을 지우지 않음. 수식 칸은 건드리지 않음
 *   · 처리한 메일은 [요율메일_이력] 탭에 메일 ID로 기록 → 같은 메일 두 번 반영 안 함
 *   · 기준월(첨부 마지막 달)이 이미 반영한 메일보다 옛날인 메일(옛 메일을 늦게 전달한 경우)은 빈칸 채우기만 함
 *
 * 처음 한 번: setupRateMailAuto() — 지금까지 온 메일은 이미 시트에 들어간 것으로 보고 이력에만 남기고
 *            (가장 최근 메일은 시트와 차이를 미리보기로 기록) 매일 08·13·18시 확인 트리거를 등록
 * 수동: importRateMailsNow() · 미리보기(시트 안 바꿈): previewRateMail()
 */
const RM_SUBJECT_RE = /해상운임\s*조정\s*및\s*요율표\s*공유/;
const RM_QUERY = 'subject:해상운임 subject:요율표 has:attachment newer_than:400d';
const RM_LOG_SHEET = '요율메일_이력';
const RM_LOG_HEAD = ['처리일시', '메일일시', '보낸사람', '제목', '첨부', '기준월', '결과', '새 연도', '새 월', '새 노선', '값 변경', '상세', '메일ID'];

function rmLbl_(x) { return String(x == null ? '' : x).replace(/[\r\n]+/g, ' ').replace(/\s+/g, ' ').trim(); }
function rmNorm_(x) { return rmLbl_(x).toUpperCase(); }
function rmYY_(y) { return String(y).length === 2 ? '20' + y : String(y); }
function rmNum_(x) {
  if (typeof x === 'number') return x;
  const s = String(x == null ? '' : x).replace(/[$,\s]/g, '');
  if (!s || s === '-') return null;
  const n = Number(s);
  return isNaN(n) ? null : n;
}
function rmCol_(c) { let s = ''; c++; while (c > 0) { const r = (c - 1) % 26; s = String.fromCharCode(65 + r) + s; c = Math.floor((c - 1) / 26); } return s; }

/** 년월 머리글 → {from,to,key}: "26년 11월" · "25년 4월 ~6월" · "25년 10~12월" · "26.09" · 날짜 */
function rmSpan_(x) {
  const p2 = n => ('0' + n).slice(-2);
  const mk = (y, a, y2, b) => {
    if (!(a >= 1 && a <= 12) || (b && !(b >= 1 && b <= 12))) return null;
    const f = y + '-' + p2(a);
    const t = b ? (y2 || (b < a ? String(+y + 1) : y)) + '-' + p2(b) : f;
    return { from: f, to: t, key: f + '~' + t };
  };
  if (x instanceof Date && !isNaN(x)) { const k = Utilities.formatDate(x, 'Asia/Seoul', 'yyyy-MM'); return { from: k, to: k, key: k + '~' + k }; }
  if (typeof x === 'number') return null;
  const t = rmLbl_(x).replace(/[～∼〜—–]/g, '~').replace(/\s*~\s*/g, '~');
  let m = t.match(/^(\d{2}|\d{4})\s*년\s*(\d{1,2})\s*월?(?:~(?:(\d{2}|\d{4})\s*년\s*)?(\d{1,2})\s*월?)?$/);
  if (m && /월/.test(t)) return mk(rmYY_(m[1]), +m[2], m[3] && rmYY_(m[3]), m[4] && +m[4]);
  m = t.match(/^(\d{2}|\d{4})\s*[.\/-]\s*(\d{1,2})(?:~(\d{1,2}))?$/);
  if (m) return mk(rmYY_(m[1]), +m[2], null, m[3] && +m[3]);
  return null;
}

/** 요율표 양식 읽기 (시트 탭·첨부 공통) */
function rmLayout_(v) {
  let hr = -1;
  for (let r = 0; r < Math.min(v.length - 1, 15); r++) {
    const up = v[r].map(rmNorm_), lo = v[r + 1].map(rmNorm_);
    if (up.indexOf('POD') !== -1 && up.indexOf('POL') !== -1 && lo.indexOf('구분') !== -1) { hr = r; break; }
  }
  if (hr === -1) return null;
  const up = v[hr].map(rmLbl_), lo = v[hr + 1].map(rmLbl_);
  const isSz = (s, n) => new RegExp('^' + n + "\\s*(['’′`]|FT|GP|HC|HQ|DC)?$", 'i').test(s || '');
  const L = { up: hr, lo: hr + 1, info: [], col: {}, fwd: {}, months: [], prevCol: -1, addCol: -1, rows: [] };
  let firstMonth = -1;
  for (let c = 0; c < lo.length; c++) {
    const sp = rmSpan_(v[hr][c]);
    if (sp && isSz(lo[c], 20) && isSz(lo[c + 1], 40)) { L.months.push({ c: c, span: sp, label: up[c] }); if (firstMonth === -1) firstMonth = c; c++; continue; }
    if (/전월/.test(up[c])) { if (L.prevCol === -1) L.prevCol = c; continue; }
    const fy = up[c].match(/^\(\s*(\d{2}|\d{4})\s*년\s*\)$/);
    if (fy && /포워더/.test(lo[c])) { L.fwd[rmYY_(fy[1])] = c; continue; }
    if (/노선\s*추가/.test(lo[c])) { L.addCol = c; continue; }
  }
  // 정보 열(월 앞, 포워더 아님): 아래 줄 이름 · 같은 이름은 #2, #3 (Country 두 번)
  const fwdCols = Object.keys(L.fwd).map(k => L.fwd[k]);
  const seen = {};
  for (let c = 0; c < (firstMonth === -1 ? lo.length : firstMonth); c++) {
    if (!lo[c] || fwdCols.indexOf(c) !== -1) continue;
    seen[lo[c]] = (seen[lo[c]] || 0) + 1;
    const name = seen[lo[c]] === 1 ? lo[c] : lo[c] + '#' + seen[lo[c]];
    L.info.push({ c: c, name: name });
    if (L.col[name] === undefined) L.col[name] = c;
  }
  const cPod = L.col['POD'], cPol = L.col['POL'];
  if (cPod === undefined || cPol === undefined) return null;
  const g = (r, n) => L.col[n] === undefined ? '' : rmNorm_(v[r][L.col[n]]);
  for (let r = hr + 2; r < v.length; r++) {
    if (!rmLbl_(v[r][cPod]) || !rmLbl_(v[r][cPol])) continue;
    const loose = [g(r, '구분'), g(r, 'POD'), g(r, 'POL'), g(r, '지불주체')].join('|');
    L.rows.push({ r: r, loose: loose, full: loose + '|' + g(r, 'I/T'),
      desc: rmLbl_(v[r][cPol]) + '→' + rmLbl_(v[r][cPod]) + (L.col['지불주체'] !== undefined ? '(' + rmLbl_(v[r][L.col['지불주체']]) + ')' : '') });
  }
  return L;
}

/** 첨부 xlsx → {v, L, base} (요율표 양식 시트가 없으면 null) */
function rmReadAttachment_(att) {
  const tmp = Drive.Files.create({ name: 'tmp_rate_' + Date.now(), mimeType: MimeType.GOOGLE_SHEETS }, excelBlob_(att));
  try {
    for (const sh of SpreadsheetApp.openById(tmp.id).getSheets()) {
      if (sh.getLastRow() < 5) continue;
      const v = sh.getRange(1, 1, sh.getLastRow(), sh.getLastColumn()).getValues();
      const L = rmLayout_(v);
      if (L && L.months.length && L.rows.length) {
        const base = L.months.reduce((m, x) => x.span.to > m ? x.span.to : m, '');
        return { v: v, L: L, base: base, sheet: sh.getName() };
      }
    }
    return null;
  } finally { Drive.Files.remove(tmp.id); }
}

/**
 * 첨부 표(A) → 시트 [해상운임요율] 반영
 * opts.dry = true: 시트를 바꾸지 않고 바뀔 내용만 계산
 * opts.canOverwrite = false: 값이 있는 칸은 안 바꾸고 빈칸만 채움
 */
function rmApply_(A, opts) {
  opts = opts || {};
  const dry = !!opts.dry, canOverwrite = opts.canOverwrite !== false;
  const ss = SpreadsheetApp.openById(LOGI_SPREADSHEET_ID);
  const sh = ss.getSheetByName(LOGI_RATE_SHEET);
  if (!sh) throw new Error('물동량 파일에 [' + LOGI_RATE_SHEET + '] 탭이 없음');
  const res = { newYears: [], newMonths: [], newLanes: [], changes: [], skipped: [] };
  const read = () => {
    const v = sh.getRange(1, 1, sh.getLastRow(), sh.getLastColumn()).getValues();
    const L = rmLayout_(v);
    if (!L) throw new Error('[' + LOGI_RATE_SHEET + '] 탭 머리글(POD·POL / NO·구분)을 못 찾음');
    return { v: v, L: L };
  };
  const av = A.v, AL = A.L;
  const yy2 = A.base ? A.base.slice(2, 4) + '.' + A.base.slice(5, 7) : '';
  let S = read();
  const maxRows = () => sh.getMaxRows();

  // ① 연도(포워더) 열 — 비딩으로 해가 바뀌면 (YY년) 열 추가
  Object.keys(AL.fwd).sort().forEach(y => {
    if (S.L.fwd[y] !== undefined) return;
    res.newYears.push('(' + y.slice(2) + '년)');
    if (dry) return;
    const ys = Object.keys(S.L.fwd).sort();
    let after = -1;
    ys.forEach(k => { if (k < y) after = Math.max(after, S.L.fwd[k]); });
    if (after === -1) after = ys.length ? S.L.fwd[ys[ys.length - 1]] : (S.L.col['지불주체'] !== undefined ? S.L.col['지불주체'] : S.L.col['POL']);
    sh.insertColumnAfter(after + 1);
    sh.getRange(1, after + 1, maxRows(), 1).copyTo(sh.getRange(1, after + 2, maxRows(), 1), SpreadsheetApp.CopyPasteType.PASTE_FORMAT, false);
    sh.getRange(S.L.up + 1, after + 2).setValue('(' + y.slice(2) + '년)');
    sh.getRange(S.L.lo + 1, after + 2).setValue('포워더');
    S = read();
  });

  // ② 월 열 — 없는 년월은 앞 달 오른쪽에 20'/40' 2칸 추가
  AL.months.slice().sort((a, b) => a.span.from < b.span.from ? -1 : 1).forEach(am => {
    if (S.L.months.some(sm => sm.span.key === am.span.key)) return;
    res.newMonths.push(am.label);
    if (dry) return;
    let ai = -1;
    S.L.months.forEach((sm, i) => { if (sm.span.from < am.span.from) ai = i; });
    let afterCol, srcCol;   // 0-based 기준 열, 1-based 서식 원본
    if (ai >= 0) { afterCol = S.L.months[ai].c + 1; srcCol = S.L.months[ai].c + 1; }
    else if (S.L.months.length) { afterCol = S.L.months[0].c - 1; srcCol = S.L.months[0].c + 3; }
    else { afterCol = S.L.prevCol !== -1 ? S.L.prevCol - 1 : sh.getLastColumn() - 1; srcCol = null; }
    sh.insertColumnsAfter(afterCol + 1, 2);
    const nc = afterCol + 2;   // 1-based 새 첫 칸
    if (srcCol) sh.getRange(1, srcCol, maxRows(), 2).copyTo(sh.getRange(1, nc, maxRows(), 2), SpreadsheetApp.CopyPasteType.PASTE_FORMAT, false);
    const hd = sh.getRange(S.L.up + 1, nc, 1, 2);
    try { hd.breakApart(); } catch (e) {}
    hd.setValues([[am.label, '']]);
    try { hd.merge(); } catch (e) {}
    sh.getRange(S.L.lo + 1, nc, 1, 2).setValues([["20'", "40'"]]);
    S = read();
  });

  // ③ 노선 맞추기 (I/T 까지 같은 줄 먼저, 그다음 I/T 빼고)
  const idx = { full: {}, loose: {} };
  S.L.rows.forEach(x => { (idx.full[x.full] = idx.full[x.full] || []).push(x.r); (idx.loose[x.loose] = idx.loose[x.loose] || []).push(x.r); });
  const used = {};
  const take = arr => { if (!arr) return -1; for (const r of arr) if (!used[r]) { used[r] = 1; return r; } return -1; };
  const ars = AL.rows.map(x => ({ r: x.r, full: x.full, loose: x.loose, desc: x.desc, sr: -1, isNew: false }));
  ars.forEach(a => { a.sr = take(idx.full[a.full]); });
  ars.forEach(a => { if (a.sr === -1) a.sr = take(idx.loose[a.loose]); });

  // ④ 새 노선 줄 추가 — 첨부에서 바로 앞 노선이 있는 줄 아래
  const lastData = () => S.L.rows.length ? S.L.rows[S.L.rows.length - 1].r : S.L.lo;
  for (let i = 0; i < ars.length; i++) {
    const a = ars[i];
    if (a.sr !== -1) continue;
    res.newLanes.push(a.desc);
    if (dry) continue;
    let prev = -1;
    for (let j = i - 1; j >= 0; j--) if (ars[j].sr >= 0) { prev = ars[j].sr; break; }
    if (prev === -1) prev = lastData();
    const lastCol = sh.getLastColumn();
    sh.insertRowAfter(prev + 1);
    const nr = prev + 1;   // 0-based 새 줄
    ars.forEach(x => { if (x.sr >= nr) x.sr++; });
    const srcR = sh.getRange(prev + 1, 1, 1, lastCol), dstR = sh.getRange(nr + 1, 1, 1, lastCol);
    srcR.copyTo(dstR);   // 서식 + 수식(상대 참조 맞춰짐)
    const f = dstR.getFormulas()[0];
    const row = f.map(x => x || '');
    AL.info.forEach(ai => { const sc = S.L.col[ai.name]; if (sc !== undefined && !f[sc]) row[sc] = av[a.r][ai.c]; });
    // 키 열(A열)이 수식이 아니면 POD+POL
    if (!f[0] && S.L.col['POD'] !== 0) row[0] = rmLbl_(av[a.r][AL.col['POD']]) + rmLbl_(av[a.r][AL.col['POL']]);
    if (S.L.addCol !== -1 && !f[S.L.addCol]) row[S.L.addCol] = yy2;
    dstR.setValues([row]);
    a.sr = nr; a.isNew = true;
    S = read();
  }

  // ⑤ 값 쓰기 (포워더·월) — 수식 칸은 건드리지 않음
  const lastR = sh.getLastRow(), lastC = sh.getLastColumn();
  const F = dry ? null : sh.getRange(1, 1, lastR, lastC).getFormulas();
  const latestYear = Object.keys(AL.fwd).sort().pop();
  const touched = {};   // 1-based 열 → true
  const cells = S.v.map(r => r.slice());
  const put = (sr, sc, val, what) => {
    if (F && F[sr][sc]) { res.skipped.push(rmCol_(sc) + (sr + 1) + ' 수식 칸이라 건너뜀(' + what + ')'); return; }
    cells[sr][sc] = val; touched[sc] = true;
  };
  ars.forEach(a => {
    if (a.sr < 0) return;
    // 포워더
    Object.keys(AL.fwd).forEach(y => {
      const sc = S.L.fwd[y];
      if (sc === undefined) return;
      const nv = rmLbl_(av[a.r][AL.fwd[y]]), cv = rmLbl_(S.v[a.sr][sc]);
      if (!nv || nv === cv) return;
      if (cv && !a.isNew && (y !== latestYear || !canOverwrite)) return;
      res.changes.push(a.desc + ' (' + y.slice(2) + '년) 포워더: ' + (cv || '빈칸') + ' → ' + nv);
      put(a.sr, sc, nv, '포워더');
    });
    // 월 요율
    AL.months.forEach(am => {
      const sm = S.L.months.find(x => x.span.key === am.span.key);
      if (!sm) return;   // 미리보기에서 새 달
      [0, 1].forEach(k => {
        const nv = rmNum_(av[a.r][am.c + k]);
        if (nv === null) return;
        const cv = rmNum_(S.v[a.sr][sm.c + k]);
        if (cv !== null && Math.abs(cv - nv) < 0.5) return;
        if (cv !== null && !canOverwrite) { res.skipped.push(a.desc + ' ' + am.label + ' ' + (k ? "40'" : "20'") + ' 값 ' + cv + ' 유지(옛 기준월 메일)'); return; }
        res.changes.push(a.desc + ' ' + am.label + ' ' + (k ? "40'" : "20'") + ': ' + (cv === null ? '빈칸' : Math.round(cv)) + ' → ' + Math.round(nv));
        put(a.sr, sm.c + k, nv, am.label);
      });
    });
  });
  if (!dry) {
    const first = S.L.lo + 1;   // 0-based 첫 데이터 줄
    Object.keys(touched).map(Number).forEach(c => {
      const block = [];
      for (let r = first; r < lastR; r++) block.push([F[r][c] || cells[r][c]]);
      if (block.length) sh.getRange(first + 1, c + 1, block.length, 1).setValues(block);
    });
    // ⑥ 전월 比 — 새 달이 생겼으면 마지막 두 달 차이 수식으로
    if (res.newMonths.length && S.L.prevCol !== -1 && S.L.months.length >= 2) {
      const ms = S.L.months.filter(m => m.c < S.L.prevCol);
      const cur = ms[ms.length - 1], prv = ms[ms.length - 2];
      if (cur && prv) {
        const rowsSet = {};
        S.L.rows.forEach(x => { rowsSet[x.r] = 1; });
        [0, 1].forEach(k => {
          const pc = S.L.prevCol + k, block = [];
          for (let r = first; r < lastR; r++) {
            if (rowsSet[r]) {
              const a1 = rmCol_(cur.c + k) + (r + 1), b1 = rmCol_(prv.c + k) + (r + 1);
              block.push(['=IF(OR(' + a1 + '="",' + b1 + '=""),"",' + a1 + '-' + b1 + ')']);
            } else block.push([F[r][pc] || S.v[r][pc]]);
          }
          if (block.length) sh.getRange(first + 1, pc + 1, block.length, 1).setValues(block);
        });
      }
    }
    SpreadsheetApp.flush();
  }
  return res;
}

/** [요율메일_이력] 탭 */
function rmLogSheet_(ss) {
  let sh = ss.getSheetByName(RM_LOG_SHEET);
  if (!sh) {
    sh = ss.insertSheet(RM_LOG_SHEET);
    sh.getRange(1, 1, 1, RM_LOG_HEAD.length).setValues([RM_LOG_HEAD]).setFontWeight('bold').setBackground('#eef2f7');
    sh.setFrozenRows(1);
    sh.setColumnWidth(4, 360); sh.setColumnWidth(12, 520);
  }
  return sh;
}
function rmLogState_(sh) {
  const st = { ids: {}, maxBase: '' };
  if (sh.getLastRow() < 2) return st;
  sh.getRange(2, 1, sh.getLastRow() - 1, RM_LOG_HEAD.length).getValues().forEach(r => {
    const id = String(r[12] || '');
    if (id) st.ids[id] = 1;
    const b = String(r[5] || '');
    if (/^\d{4}-\d{2}$/.test(b) && /반영|기준선/.test(String(r[6])) && b > st.maxBase) st.maxBase = b;
  });
  return st;
}
function rmLog_(sh, m, att, base, result, res, detail) {
  const fmt = d => Utilities.formatDate(d, 'Asia/Seoul', 'yyyy-MM-dd HH:mm');
  const list = (res && res.changes || []).concat((res && res.skipped || []).map(s => '(건너뜀) ' + s));
  sh.appendRow([fmt(new Date()), fmt(m.getDate()), m.getFrom(), m.getSubject(), att ? att.getName() : '', base || '', result,
    res ? res.newYears.join(', ') : '', res ? res.newMonths.join(', ') : '', res ? res.newLanes.join(', ') : '',
    res ? res.changes.length : '', (detail ? detail + '\n' : '') + list.slice(0, 60).join('\n') + (list.length > 60 ? '\n… 외 ' + (list.length - 60) + '건' : ''), m.getId()]);
}

/** 아직 처리 안 한 요율 메일 목록 (오래된 것부터) */
function rmFindMails_(doneIds) {
  const out = [];
  GmailApp.search(RM_QUERY, 0, 50).forEach(t => t.getMessages().forEach(m => {
    if (doneIds[m.getId()] || !RM_SUBJECT_RE.test(m.getSubject())) return;
    const atts = m.getAttachments({ includeInlineImages: false }).filter(a => /\.xls[xm]?$/i.test(a.getName()));
    if (!atts.length) return;
    const att = atts.find(a => /요율/.test(a.getName())) || atts[0];
    out.push({ m: m, att: att, date: m.getDate() });
  }));
  out.sort((a, b) => a.date - b.date);
  return out;
}

/** 트리거가 부르는 함수: 새 요율 메일을 시트에 반영 */
function importRateMails() {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(30000)) { Logger.log('다른 실행 중 — 건너뜀'); return; }
  try {
    const ss = SpreadsheetApp.openById(LOGI_SPREADSHEET_ID);
    const log = rmLogSheet_(ss);
    const st = rmLogState_(log);
    const cands = rmFindMails_(st.ids);
    if (!cands.length) { Logger.log('새 해상운임 요율 메일 없음'); return; }
    cands.forEach(c => { try { c.A = rmReadAttachment_(c.att); } catch (e) { c.err = e.message; } });
    // 기준월 → 메일 시각 순 (같은 달 정정본은 나중 메일이 이김)
    cands.sort((a, b) => ((a.A && a.A.base) || '') < ((b.A && b.A.base) || '') ? -1 : ((a.A && a.A.base) || '') > ((b.A && b.A.base) || '') ? 1 : a.date - b.date);
    cands.forEach(c => {
      if (!c.A) { rmLog_(log, c.m, c.att, '', '건너뜀: 첨부에서 요율표를 못 읽음' + (c.err ? ' (' + c.err + ')' : ''), null); return; }
      const canOverwrite = !st.maxBase || c.A.base >= st.maxBase;
      try {
        const res = rmApply_(c.A, { canOverwrite: canOverwrite });
        const n = res.changes.length + res.newMonths.length + res.newYears.length + res.newLanes.length;
        rmLog_(log, c.m, c.att, c.A.base, n ? '반영' : '반영(변경 없음)', res, canOverwrite ? '' : '※ 이미 ' + st.maxBase + ' 기준 메일을 반영해서 빈칸만 채움');
        if (c.A.base > st.maxBase) st.maxBase = c.A.base;
        Logger.log(c.m.getSubject() + ' → 새 연도 ' + res.newYears.length + ' · 새 월 ' + res.newMonths.length + ' · 새 노선 ' + res.newLanes.length + ' · 값 변경 ' + res.changes.length);
      } catch (e) {
        rmLog_(log, c.m, c.att, c.A.base, '오류: ' + e.message, null);
        Logger.log('오류: ' + e.stack);
      }
    });
  } finally { lock.releaseLock(); }
}
function importRateMailsNow() { importRateMails(); }

/** 미리보기: 가장 최근 요율 메일을 시트에 넣으면 무엇이 바뀌는지 로그로만 (시트·이력 안 바꿈) */
function previewRateMail() {
  const all = rmFindMails_({});
  if (!all.length) { Logger.log('요율 메일을 못 찾음 (검색: ' + RM_QUERY + ')'); return; }
  const c = all[all.length - 1];
  const A = rmReadAttachment_(c.att);
  Logger.log('메일: ' + c.m.getSubject() + ' (' + c.date + ')\n첨부: ' + c.att.getName() + (A ? ' / 시트 "' + A.sheet + '" · 기준월 ' + A.base + ' · 노선 ' + A.L.rows.length + '개 · 월 ' + A.L.months.map(x => x.label).join(', ') + ' · 포워더 연도 ' + Object.keys(A.L.fwd).join(', ') : ' → 요율표 못 읽음'));
  if (!A) return;
  const res = rmApply_(A, { dry: true });
  Logger.log('새 연도: ' + (res.newYears.join(', ') || '없음') + '\n새 월: ' + (res.newMonths.join(', ') || '없음') + '\n새 노선 ' + res.newLanes.length + '개: ' + res.newLanes.join(', ') +
    '\n값 변경 ' + res.changes.length + '칸' + (res.changes.length ? ':\n  ' + res.changes.slice(0, 80).join('\n  ') : ''));
}

/** 처음 한 번: 지금까지 온 메일은 기준선으로 기록(시트 안 바꿈) + 매일 08·13·18시 트리거 */
function setupRateMailAuto() {
  const ss = SpreadsheetApp.openById(LOGI_SPREADSHEET_ID);
  const log = rmLogSheet_(ss);
  const st = rmLogState_(log);
  const cands = rmFindMails_(st.ids);
  cands.forEach((c, i) => {
    let A = null, res = null, note = '설정 전에 온 메일 — 이미 시트에 들어간 것으로 보고 반영 안 함';
    try { A = rmReadAttachment_(c.att); } catch (e) { note += ' (첨부 읽기 오류: ' + e.message + ')'; }
    if (A && i === cands.length - 1) {
      res = rmApply_(A, { dry: true });
      note += ' · 가장 최근 메일이라 시트와 비교함: 다른 칸 ' + res.changes.length + '개, 없는 월 ' + res.newMonths.length + ', 없는 노선 ' + res.newLanes.length + ' (아래 목록은 미리보기, 시트는 안 바뀜)';
    }
    rmLog_(log, c.m, c.att, A ? A.base : '', '기준선', res, note);
  });
  ScriptApp.getProjectTriggers().forEach(t => { if (t.getHandlerFunction() === 'importRateMails') ScriptApp.deleteTrigger(t); });
  [8, 13, 18].forEach(h => ScriptApp.newTrigger('importRateMails').timeBased().everyDays(1).atHour(h).nearMinute(10).create());
  Logger.log('기준선 ' + cands.length + '건 기록 · 트리거 등록: 매일 08·13·18시 importRateMails');
}
