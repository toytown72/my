/* ═════════ [2026-11-16] 해외공장 출하계획 메일 (Joyce · Midea / Donlim China·Indonesia / Raymond) ═════════
 *  메일: joyce_0325@coway-china.com "[공장] Update ex-factory plan …" — 첨부 없이 본문 표로 온다.
 *        받는 사람 Lucia(이은별님)·아현님·지현님. 회신으로 이어지며 아래쪽에 예전 표가 인용된다 → 맨 위(새로 쓴 부분)의 표만 읽는다.
 *  표 열 (공장마다 조금 다름): SO · (NOC) · PJT · Spec · Code · Dest · Qty · (Ex-factory) · CRD · Size   (Donlim 은 앞에 "Donlim order NO.")
 *        값 예: Qty "6048->5744", CRD "9/7->TBD" → 화살표 뒤 값이 최신
 *  저장: 원장 시트 [해외공장출하계획] 탭 — 최근 FEX_DAYS 일 메일을 오래된 것부터 읽어 같은 SO·코드·PJT 는 최신 메일 값으로 (매번 통째로 다시 씀)
 *  쓰는 곳: 생산현황 — 출하 실적·계획이 없는 줄에 같은 SO 의 CRD(공장 출하 가능일)를 "출하 예정"으로 · NpiCheck(16페이지)
 *  실행: importTrackingReportsNow(매일 07·18시)와 업데이트 버튼. 확인: debugFactoryExfPlan() */
const FEX_QUERY = 'from:(joyce_0325@coway-china.com) (subject:"ex-factory plan" OR subject:"ex-factroy plan" OR subject:"ex-facory plan")';
const FEX_DAYS = 150;
const FEX_SHEET = '해외공장출하계획';
const FEX_HEAD = ['SO', 'PJT', 'Spec', '코드', '목적지', '수량', 'Ex-factory', 'CRD', 'CRD 원문', '컨테이너', '공장', 'Donlim/NOC', '메일일자', '메일 제목'];

function fexFactoryOf_(subject) {
  const s = String(subject || '');
  if (/midea/i.test(s)) return 'Midea';
  if (/donlim\s*indonesia/i.test(s)) return 'Donlim Indonesia';
  if (/donlim\s*china/i.test(s)) return 'Donlim China';
  if (/donlim/i.test(s)) return 'Donlim';
  if (/raymond/i.test(s)) return 'Raymond';
  return '';
}
function fexText_(h) {
  return String(h || '').replace(/<br\s*\/?>/gi, ' ').replace(/<[^>]+>/g, ' ')
    .replace(/&nbsp;/gi, ' ').replace(/&amp;/gi, '&').replace(/&lt;/gi, '<').replace(/&gt;/gi, '>').replace(/&#39;|&apos;/gi, "'").replace(/&quot;/gi, '"')
    .replace(/&#(\d+);/g, (m, n) => String.fromCharCode(Number(n))).replace(/[ \s]+/g, ' ').trim();
}
/** HTML 표 → 2차원 배열 (rowspan·colspan 반영) */
function fexTableGrid_(tableHtml) {
  const grid = [], carry = [];   // carry[col] = { text, left }
  (tableHtml.match(/<tr[\s\S]*?<\/tr>/gi) || []).forEach(tr => {
    const row = [];
    let col = 0;
    const take = () => { while (carry[col] && carry[col].left > 0) { row[col] = carry[col].text; carry[col].left--; col++; } };
    const cellRe = /<t([dh])([^>]*)>([\s\S]*?)<\/t[dh]>/gi;
    let m;
    while ((m = cellRe.exec(tr))) {
      take();
      const attrs = m[2], text = fexText_(m[3]);
      const rs = Number((attrs.match(/rowspan\s*=\s*["']?(\d+)/i) || [])[1] || 1), cs = Number((attrs.match(/colspan\s*=\s*["']?(\d+)/i) || [])[1] || 1);
      for (let k = 0; k < cs; k++) {
        row[col] = k === 0 ? text : '';
        if (rs > 1) carry[col] = { text: k === 0 ? text : '', left: rs - 1 };
        col++;
      }
    }
    take();
    if (row.some(x => x)) grid.push(row.map(x => x == null ? '' : x));
  });
  return grid;
}
/** 회신 인용 앞(새로 쓴 부분)만 */
function fexTopHtml_(html) {
  const re = /(-{3,}\s*(Replied|Original)\s*Message|回复的原邮件|原始邮件|<blockquote|class=["']?(gmail_quote|ntes-mailmaster-quote|reply-quote)|发件人\s*[:：])/i;
  const i = html.search(re);
  return i > 0 ? html.slice(0, i) : html;
}
/** "2026/11/25", "10/15", "9/7->TBD" → yyyy-MM-dd (TBD·빈칸이면 '') */
function fexDate_(raw, mailDate) {
  const last = String(raw || '').split(/->|→|>/).pop().trim();
  if (!last || /tbd|tbc/i.test(last)) return '';
  let m = last.match(/(20\d{2})[\/.\-](\d{1,2})[\/.\-](\d{1,2})/);
  if (m) return m[1] + '-' + ('0' + m[2]).slice(-2) + '-' + ('0' + m[3]).slice(-2);
  m = last.match(/^(\d{1,2})[\/.\-](\d{1,2})$/);
  if (!m) return '';
  let y = mailDate.getFullYear();
  if (Number(m[1]) < mailDate.getMonth() + 1 - 6) y++;   // 11월 메일에 "1/10" → 내년
  return y + '-' + ('0' + m[1]).slice(-2) + '-' + ('0' + m[2]).slice(-2);
}
/** 메일 1통 → 줄 목록 */
function fexParseMessage_(mg) {
  const html = String(mg.getBody() || ''), mailDate = mg.getDate();
  let tables = fexTopHtml_(html).match(/<table[\s\S]*?<\/table>/gi) || [];
  if (!tables.length) tables = (html.match(/<table[\s\S]*?<\/table>/gi) || []).slice(0, 1);
  const out = [], factory = fexFactoryOf_(mg.getSubject()), ymd = Utilities.formatDate(mailDate, 'Asia/Seoul', 'yyyy-MM-dd');
  tables.forEach(t => {
    const g = fexTableGrid_(t);
    const h = g.findIndex(r => r.some(c => /^SO\s*(#|No\.?)?$/i.test(c)) && r.some(c => /CRD|Ex-?fact|Q['’]?ty/i.test(c)));
    if (h === -1) return;
    const head = g[h], f = re => head.findIndex(c => re.test(c));
    const C = { so: f(/^SO\s*(#|No\.?)?$/i), pjt: f(/^PJT|^Project/i), spec: f(/^Spec/i), code: f(/^Code/i), dest: f(/^Dest/i), qty: f(/^Q['’]?ty/i),
      exf: f(/^Ex-?fact/i), crd: f(/^CRD/i), size: f(/^Size|^Cont/i), noc: f(/^NOC|order\s*no/i) };
    const v = (r, k) => C[k] === -1 ? '' : String(r[C[k]] || '').trim();
    for (let i = h + 1; i < g.length; i++) {
      const r = g[i], sos = (v(r, 'so').match(/\d{10}/g) || []);
      if (!sos.length) continue;
      const qtyNums = v(r, 'qty').match(/\d[\d,]*/g) || [];
      out.push({ sos: sos, pjt: v(r, 'pjt'), spec: v(r, 'spec'), code: v(r, 'code').replace(/\.0$/, ''), dest: v(r, 'dest'),
        qty: qtyNums.length ? Number(qtyNums[qtyNums.length - 1].replace(/,/g, '')) : '', exf: v(r, 'exf'), crdRaw: v(r, 'crd'), crd: fexDate_(v(r, 'crd'), mailDate),
        size: v(r, 'size'), noc: v(r, 'noc'), factory: factory, mail: ymd, subject: mg.getSubject() });
    }
  });
  return out;
}
function fexMessages_() {
  const msgs = [];
  GmailApp.search(FEX_QUERY + ' newer_than:' + FEX_DAYS + 'd', 0, 60).forEach(th => th.getMessages().forEach(mg => {
    if (/joyce_0325/i.test(mg.getFrom()) && /ex-?fact|ex-?factroy|ex-?facory/i.test(mg.getSubject())) msgs.push(mg);
  }));
  return msgs.sort((a, b) => a.getDate() - b.getDate());   // 오래된 것부터 → 뒤 메일이 덮어씀
}
function updateFactoryExfPlan() {
  const msgs = fexMessages_();
  if (!msgs.length) return { message: '공장 출하계획 메일 없음' };
  const byKey = {}, order = [];
  let parsed = 0;
  msgs.forEach(mg => fexParseMessage_(mg).forEach(e => {
    parsed++;
    const k = e.sos.join(',') + '|' + e.code + '|' + e.pjt.toUpperCase();
    if (!byKey[k]) order.push(k);
    byKey[k] = e;
  }));
  const rows = order.map(k => byKey[k]).sort((a, b) => b.mail.localeCompare(a.mail) || String(a.crd).localeCompare(String(b.crd)));
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  let sh = ss.getSheetByName(FEX_SHEET);
  if (!sh) { sh = ss.insertSheet(FEX_SHEET); sh.setFrozenRows(1); }
  sh.clearContents();
  const vals = [FEX_HEAD].concat(rows.map(e => [e.sos.join(', '), e.pjt, e.spec, e.code, e.dest, e.qty, e.exf, e.crd, e.crdRaw, e.size, e.factory, e.noc, e.mail, e.subject]));
  sh.getRange(1, 1, vals.length, FEX_HEAD.length).setNumberFormat('@').setValues(vals.map(r => r.map(c => c == null ? '' : String(c))));
  sh.getRange(1, 1, 1, FEX_HEAD.length).setFontWeight('bold');
  const last = msgs[msgs.length - 1];
  return { message: '공장 출하계획 메일 ' + msgs.length + '통 · ' + rows.length + '줄 (최신 ' + Utilities.formatDate(last.getDate(), 'Asia/Seoul', 'MM/dd') + ' ' + fexFactoryOf_(last.getSubject()) + ')' };
}
/** "w38", "w47->w49" → { week, from, to } (마지막 주차 · 일~토 주, 공급점검 현황과 같은 기준). 메일보다 20주 넘게 앞선 주차는 내년 */
function fexExfWeek_(exf, mailYmd) {
  const ws = String(exf || '').match(/w\s*(\d{1,2})/gi);
  if (!ws || !mailYmd) return null;
  const week = Number(ws[ws.length - 1].replace(/\D/g, ''));
  let year = Number(mailYmd.slice(0, 4));
  const p = mailYmd.split('-').map(Number), md = new Date(p[0], p[1] - 1, p[2]), jan1 = new Date(p[0], 0, 1);
  const mailWeek = Math.floor((md - new Date(p[0], 0, 1 - jan1.getDay())) / (7 * 86400000)) + 1;
  if (week < mailWeek - 20) year++;
  const rg = supplyWeekRange_(year, week);
  return { week: week, from: rg.from, to: rg.to };
}
/** [해외공장출하계획] 탭 → { SO: [ {code, pjt, crd, …} ] } */
function readFactoryExf_() {
  const sh = SpreadsheetApp.openById(SPREADSHEET_ID).getSheetByName(FEX_SHEET);
  const out = {};
  if (!sh || sh.getLastRow() < 2) return out;
  sh.getRange(2, 1, sh.getLastRow() - 1, FEX_HEAD.length).getValues().forEach(r => {
    const e = { code: String(r[3]).trim(), pjt: String(r[1] || ''), spec: String(r[2] || ''), dest: String(r[4] || ''), qty: r[5], exf: String(r[6] || ''),
      crd: String(r[7] || ''), crdRaw: String(r[8] || ''), size: String(r[9] || ''), factory: String(r[10] || ''), mail: String(r[12] || '') };
    // [2026-11-16] Raymond 은 CRD 칸이 비고 Ex-factory 주차(w38)만 있다 → 그 주 기간
    e.exfW = fexExfWeek_(e.exf, e.mail);
    (String(r[0]).match(/\d{10}/g) || []).forEach(so => { (out[so] = out[so] || []).push(e); });
  });
  return out;
}
/** 생산현황 줄에 붙이기: 같은 SO + 같은 코드 → 없으면 같은 SO 줄이 하나뿐(또는 CRD 가 모두 같음)일 때 */
function applyFactoryExf_(rows) {
  let fex = {};
  try { fex = readFactoryExf_(); } catch (e) { Logger.log('공장 출하계획 읽기 실패: ' + e.message); return 0; }
  let n = 0;
  rows.forEach(r => {
    const list = fex[r.so];
    if (!list || !list.length) return;
    let e = list.find(x => x.code && x.code === r.code);
    if (!e) { const crds = list.map(x => x.crd + '|' + x.crdRaw).filter((v, i, a) => a.indexOf(v) === i); if (crds.length === 1) e = list[0]; }
    if (!e) return;
    r.fexCrd = e.crd; r.fexCrdRaw = e.crdRaw; r.fexFactory = e.factory; r.fexPjt = e.pjt; r.fexSize = e.size; r.fexExf = e.exf; r.fexMail = e.mail;
    if (e.exfW) { r.fexExfWeek = e.exfW.week; r.fexExfFrom = e.exfW.from; r.fexExfTo = e.exfW.to; }
    n++;
  });
  return n;
}
/** 확인용: 메일을 읽어 탭을 갱신하고, 메일별 줄 수와 생산현황 연결 수를 로그로 */
function debugFactoryExfPlan() {
  fexMessages_().forEach(mg => {
    const p = fexParseMessage_(mg);
    Logger.log(Utilities.formatDate(mg.getDate(), 'Asia/Seoul', 'yyyy-MM-dd') + ' "' + mg.getSubject() + '" → ' + p.length + '줄');
    p.slice(0, 4).forEach(e => Logger.log('   SO ' + e.sos.join('/') + ' · ' + e.pjt + ' ' + e.spec + ' · ' + e.code + ' · ' + e.dest + ' · ' + e.qty + ' · Ex-f ' + (e.exf || '-') + ' · CRD ' + (e.crd || e.crdRaw || '-') + ' · ' + e.size));
  });
  Logger.log(updateFactoryExfPlan().message);
  const rows = getMalaysiaPoRows_(true), n = applyFactoryExf_(rows);
  Logger.log('생산현황 ' + rows.length + '줄 중 공장 출하계획 연결 ' + n + '줄');
  const pick = rows.filter(r => r.fexFactory);
  pick.filter(r => !r.fexCrd).slice(0, 5).concat(pick.filter(r => r.fexCrd).slice(0, 8)).forEach(r => Logger.log('   ' + r.so + ' ' + r.code + ' ' + r.name + ' → ' + r.fexFactory + ' ' +
    (r.fexCrd ? 'CRD ' + r.fexCrd : r.fexExfWeek ? 'Ex-factory W' + r.fexExfWeek + ' (' + r.fexExfFrom + '~' + r.fexExfTo + ')' : 'CRD ' + (r.fexCrdRaw || 'TBD'))));
}
