/* ═════════ [2026-11-16] 삼국간 선적 (해외공장 → 해외법인 직송) — 한솔 "[한솔] 삼국간 신규안내" 메일 ═════════
 *  예: "[한솔] 삼국간 신규안내 / HAIPHONG-PORT KLANG, PENANG, PASIR GUDANG / S/POWERNET/ CRD :11/8 / SO_2700007597 … / BK# 237600713639 …"
 *      → 회신으로 "DELAY // …"(ETD 11/15 > 11/18), "CHK B/L // …"(B/L 번호) 가 이어진다.
 *  본문 표 2종 (회신 인용 앞, 새로 쓴 부분만 읽는다):
 *    ① 부킹 표: TERMS · 담당자 · SSL · 20FT · 40HQ · Vessel/Voyage · POL · POD · ETD · ETA · BOOKING# · T/T · 출하지 · 출하일(CRD) · S/O (· BL · INV NO.)
 *    ② 품목 표(첫 안내): ETD · CRD · CY CUT OFF · DSTN · CTNS · PJT · MODEL · CODE · Q'TY · SO# · COWAY SYSTEM INV# · REMARK
 *  저장: 원장 시트 [삼국간선적] 탭 — 부킹 × 품목 1줄. 메일을 오래된 것부터 읽어 같은 부킹은 최신 값으로, 최초 ETD/ETA 는 처음 값 유지.
 *  쓰는 곳: 생산현황(SO+제품코드) — 출하(출하지 CRD) · 출항(ETD) · 도착(ETA) · 부킹 · B/L / 말련 Open PO 시트 동기화
 *  컨테이너 번호는 메일에 없어 포워더 트래킹과는 못 잇는다(트래킹에 컨테이너가 실리면 그쪽이 우선).
 *  실행: importTrackingReportsNow(매일 07·18시)와 업데이트 버튼. 확인: debugTriSchedule() */
const TRI_QUERY = 'subject:삼국간 newer_than:150d';
const TRI_SHEET = '삼국간선적';
const TRI_HEAD = ['부킹번호', 'SO', '제품코드', '모델', 'PJT', '수량', '출하지', '출하일(CRD)', 'POL', 'POD', '선사', '선명', '최초 ETD', 'ETD', '최초 ETA', 'ETA',
  '20FT', '40HQ', 'B/L', '메일일자', '메일 제목'];

/** 메일 본문을 "새로 쓴 부분 + 인용된 예전 메일들"로 나눈다 (한솔 "------------- 원본 메일", Gmail 회신 인용).
 *  처음 안내·지연 안내는 받은편지함에 따로 없고 최신 메일 아래 인용으로만 있는 경우가 많다 → 인용까지 모두 읽되 오래된 것부터.
 *  반환: [{ html, ymd }] 오래된 것 → 최신 순. ymd = 인용 머리의 "보낸시간 : 2026-10-30" / "2026년 11월 16일 …님이 작성" (없으면 앞 조각 날짜 → 메일 날짜) */
function triSegments_(html, mailYmd) {
  const re = /(-{3,}\s*원본\s*메일|-{3,}\s*(Original|Replied)\s*Message|class=["']?gmail_quote|<blockquote)/gi;
  const cuts = [0];
  let m;
  while ((m = re.exec(html))) if (m.index > cuts[cuts.length - 1] + 20) cuts.push(m.index);
  const segs = cuts.map((c, i) => ({ html: html.slice(c, i + 1 < cuts.length ? cuts[i + 1] : html.length) }));
  let prev = mailYmd;
  segs.forEach((s, i) => {
    if (i === 0) { s.ymd = mailYmd; return; }
    const t = fexText_(s.html.slice(0, 3000));
    let d = t.match(/보낸\s*시간\s*:\s*(20\d{2})[-.\/](\d{1,2})[-.\/](\d{1,2})/) || t.match(/(20\d{2})년\s*(\d{1,2})월\s*(\d{1,2})일/) || t.match(/Sent\s*:?\s*\w*,?\s*(20\d{2})[-.\/](\d{1,2})[-.\/](\d{1,2})/i);
    s.ymd = d ? d[1] + '-' + ('0' + d[2]).slice(-2) + '-' + ('0' + d[3]).slice(-2) : prev;
    prev = s.ymd;
  });
  return segs.reverse();
}
/** 날짜 칸 "11/15 > 11/18" → { first, last } */
function triDates_(raw, mailYmd) {
  const s = String(raw || '').trim();
  if (!s) return { first: '', last: '' };
  const parts = s.split(/\s*(?:->|=>|>|→)\s*/).filter(x => /\d{1,2}\s*[\/\-.]\s*\d{1,2}/.test(x));
  const d = x => bkDate_(String(x).replace(/(\d{1,2})\s*-\s*(\d{1,2})/, '$1/$2'), mailYmd);
  return { first: parts.length ? d(parts[0]) : '', last: parts.length ? d(parts[parts.length - 1]) : '' };
}
/** 메일 1통 → { bookings: [...], items: [...] } */
function triParseMessage_(mg) {
  return triParseHtml_(String(mg.getBody() || ''), Utilities.formatDate(mg.getDate(), 'Asia/Seoul', 'yyyy-MM-dd'), mg.getSubject());
}
/** 본문 HTML → { bookings, items } (오래된 인용부터 차례로 — 뒤 값이 최신) */
function triParseHtml_(html, msgYmd, subject) {
  const out = { bookings: [], items: [] };
  triSegments_(html, msgYmd).forEach(seg => {
    const mailYmd = seg.ymd;
    const mg = { getSubject: () => subject };
    (seg.html.match(/<table[\s\S]*?<\/table>/gi) || []).forEach(tb => {
    const g = fexTableGrid_(tb);
    // ① 부킹 표
    let h = g.findIndex(r => r.some(c => /BOOKING/i.test(c)) && r.some(c => /^POL$/i.test(c)) && r.some(c => /^POD$/i.test(c)));
    if (h !== -1) {
      const head = g[h], f = re => head.findIndex(c => re.test(String(c).replace(/\s+/g, ' ').trim()));
      const C = { ssl: f(/^SSL$/i), c20: f(/^20/), c40: f(/^40/), vessel: f(/^Vessel/i), pol: f(/^POL$/i), pod: f(/^POD$/i), etd: f(/^ETD$/i), eta: f(/^ETA$/i),
        bk: f(/^BOOKING/i), tt: f(/^T\s*\/\s*T$/i), origin: f(/^출하지/), crd: f(/^출하일|CRD/i), so: f(/^S\s*\/\s*O$|^SO/i), bl: f(/^B\s*\/?\s*L$/i), inv: f(/^INV/i) };
      const v = (r, k) => C[k] === -1 ? '' : String(r[C[k]] || '').trim();
      for (let i = h + 1; i < g.length; i++) {
        const r = g[i], bk = (v(r, 'bk').match(/[A-Z0-9]{8,}/i) || [''])[0].toUpperCase();
        if (!bk) continue;
        const etd = triDates_(v(r, 'etd'), mailYmd), eta = triDates_(v(r, 'eta'), mailYmd);
        out.bookings.push({ bk: bk, ssl: v(r, 'ssl'), c20: Number(v(r, 'c20')) || 0, c40: Number(v(r, 'c40')) || 0, vessel: v(r, 'vessel'), pol: v(r, 'pol'), pod: v(r, 'pod'),
          etdFirst: etd.first, etd: etd.last, etaFirst: eta.first, eta: eta.last, origin: v(r, 'origin'), crd: triDates_(v(r, 'crd'), mailYmd).last,
          sos: v(r, 'so').match(/\d{10}/g) || [], bl: (v(r, 'bl').match(/[A-Z]{3,}\d{5,}/i) || [''])[0].toUpperCase(), mail: mailYmd, subject: mg.getSubject() });
      }
      return;
    }
    // ② 품목 표
    h = g.findIndex(r => r.some(c => /^CODE$/i.test(String(c).trim())) && r.some(c => /^Q['’]?TY$/i.test(String(c).trim())));
    if (h === -1) return;
    const head = g[h], f = re => head.findIndex(c => re.test(String(c).replace(/\s+/g, ' ').trim()));
    const C = { crd: f(/^CRD$/i), dstn: f(/^DSTN/i), pjt: f(/^PJT/i), model: f(/^MODEL/i), code: f(/^CODE$/i), qty: f(/^Q['’]?TY$/i), so: f(/^SO/i), ctns: f(/^CTNS/i) };
    const v = (r, k) => C[k] === -1 ? '' : String(r[C[k]] || '').trim();
    let lastSo = '', lastDstn = '';
    for (let i = h + 1; i < g.length; i++) {
      const r = g[i], code = (v(r, 'code').match(/\d{6,7}/) || [''])[0];
      const so = (v(r, 'so').match(/\d{10}/) || [''])[0] || lastSo;
      if (v(r, 'dstn')) lastDstn = v(r, 'dstn');
      if (so) lastSo = so;
      if (!code || !so) continue;
      out.items.push({ so: so, code: code, model: v(r, 'model'), pjt: v(r, 'pjt'), qty: qtyNum_(v(r, 'qty')), dstn: lastDstn, crd: triDates_(v(r, 'crd'), mailYmd).last, mail: mailYmd });
    }
    });
  });
  return out;
}
function triMessages_() {
  const msgs = [];
  GmailApp.search(TRI_QUERY, 0, 60).forEach(th => th.getMessages().forEach(mg => { if (/삼국간/.test(mg.getSubject())) msgs.push(mg); }));
  return msgs.sort((a, b) => a.getDate() - b.getDate());   // 오래된 것부터 → 같은 부킹은 뒤(최신) 메일 값
}
/** 메일들을 읽어 부킹·품목을 합친다 */
function triCollect_() {
  const msgs = triMessages_(), bk = {}, itemsBySo = {};
  msgs.forEach(mg => {
    const p = triParseMessage_(mg);
    p.bookings.forEach(b => {
      const o = bk[b.bk] || (bk[b.bk] = { bk: b.bk });
      Object.keys(b).forEach(k => {
        if (k === 'etdFirst' || k === 'etaFirst') { if (!o[k] && b[k]) o[k] = b[k]; return; }   // 최초 값은 처음 본 것 유지
        if (k === 'sos') { if (b.sos.length) o.sos = b.sos; return; }
        if (b[k] !== '' && b[k] !== 0 && b[k] != null) o[k] = b[k];
      });
    });
    const seen = {};
    p.items.forEach(it => {
      if (!seen[it.so]) { seen[it.so] = 1; itemsBySo[it.so] = []; }   // 이 메일에 품목이 있는 SO 는 이 메일 값으로 통째 교체
      itemsBySo[it.so].push(it);
    });
  });
  return { msgs: msgs, bookings: Object.keys(bk).map(k => bk[k]), itemsBySo: itemsBySo };
}
function updateTriSchedule() {
  const c = triCollect_();
  if (!c.msgs.length) return { message: '삼국간 안내 메일 없음' };
  const rows = [];
  const usedSo = {};
  c.bookings.forEach(b => {
    const sos = b.sos && b.sos.length ? b.sos : [''];
    sos.forEach(so => {
      usedSo[so] = 1;
      const items = (so && c.itemsBySo[so]) || [];
      const base = [b.bk, so];
      const tail = [b.origin || '', b.crd || '', b.pol || '', b.pod || '', b.ssl || '', b.vessel || '', b.etdFirst || '', b.etd || '', b.etaFirst || '', b.eta || '',
        b.c20 || '', b.c40 || '', b.bl || '', b.mail || '', b.subject || ''];
      if (!items.length) rows.push(base.concat(['', '', '', '']).concat(tail));
      items.forEach(it => rows.push(base.concat([it.code, it.model, it.pjt, it.qty]).concat(tail)));
    });
  });
  // 부킹 표 없이 품목만 있는 SO (부킹 전 안내)
  Object.keys(c.itemsBySo).filter(so => !usedSo[so]).forEach(so => c.itemsBySo[so].forEach(it =>
    rows.push(['', so, it.code, it.model, it.pjt, it.qty, '', it.crd, '', it.dstn, '', '', '', '', '', '', '', '', '', it.mail, ''])));
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  let sh = ss.getSheetByName(TRI_SHEET);
  if (!sh) { sh = ss.insertSheet(TRI_SHEET); sh.setFrozenRows(1); }
  sh.clearContents();
  const vals = [TRI_HEAD].concat(rows);
  sh.getRange(1, 1, vals.length, TRI_HEAD.length).setNumberFormat('@').setValues(vals.map(r => r.map(x => x == null ? '' : String(x))));
  sh.getRange(1, 1, 1, TRI_HEAD.length).setFontWeight('bold');
  const last = c.msgs[c.msgs.length - 1];
  return { message: '삼국간 메일 ' + c.msgs.length + '통 · 부킹 ' + c.bookings.length + '건 · ' + rows.length + '줄 (최신 ' + Utilities.formatDate(last.getDate(), 'Asia/Seoul', 'MM/dd') + ')' };
}
/** [삼국간선적] 탭 → { 'SO||제품코드': [rec] } */
function readTriSchedule_() {
  const out = {};
  const sh = SpreadsheetApp.openById(SPREADSHEET_ID).getSheetByName(TRI_SHEET);
  if (!sh || sh.getLastRow() < 2) return out;
  sh.getRange(2, 1, sh.getLastRow() - 1, TRI_HEAD.length).getValues().forEach(r => {
    const s = i => String(r[i] == null ? '' : r[i]).trim();
    const e = { bk: s(0), so: s(1), code: s(2), model: s(3), pjt: s(4), qty: qtyNum_(r[5]), origin: s(6), crd: s(7), pol: s(8), pod: s(9), ssl: s(10), vessel: s(11),
      etdFirst: s(12), etd: s(13), etaFirst: s(14), eta: s(15), c20: s(16), c40: s(17), bl: s(18), mail: s(19) };
    if (!e.so || !e.code) return;
    (out[e.so + '||' + e.code] = out[e.so + '||' + e.code] || []).push(e);
  });
  return out;
}
/** 생산현황 출하 목록에 넣기: 출하지 CRD 가 오늘까지면 출하(실적), 이후면 출하 예정 — 수량은 메일 품목 수량 */
function addTriShipments_(shipIndex) {
  const tri = readTriSchedule_(), today = Utilities.formatDate(new Date(), 'Asia/Seoul', 'yyyy-MM-dd');
  let n = 0;
  Object.keys(tri).forEach(key => {
    const x = shipIndex[key] || (shipIndex[key] = { actualQty: 0, actualDate: '', planQty: 0, planDate: '', planBy: {}, ents: [], dropped: 0 });
    tri[key].forEach(e => {
      const date = e.crd || e.etd;
      if (!date) return;
      const kind = date <= today ? 'actual' : 'plan';
      x.ents.push({ kind: kind, date: date, qty: e.qty, cntr: '', type: '40FT', tab: date, src: 'tri', plant: e.origin || '삼국간',
        unit: '부킹 ' + e.bk + ' · ' + (e.pol || '') + '→' + (e.pod || ''), tri: e });
      if (kind === 'actual') { x.actualQty += e.qty; if (date > x.actualDate) x.actualDate = date; }
      else { x.planQty += e.qty; if (date > x.planDate) x.planDate = date; x.planBy[date] = (x.planBy[date] || 0) + e.qty; }
      n++;
    });
  });
  return n;
}
/** 줄(SO·제품) 단위 출항·도착: 컨테이너 트래킹으로 못 이은 줄만 — 가장 최근 부킹의 ETD/ETA (지연되면 최초 값과 비교 표시) */
function applyTriRows_(rows) {
  let tri = {};
  try { tri = readTriSchedule_(); } catch (e) { Logger.log('삼국간 선적 읽기 실패: ' + e.message); return 0; }
  let n = 0;
  rows.forEach(r => {
    const list = tri[r.so + '||' + r.code];
    if (!list || !list.length) return;
    const e = list.slice().sort((a, b) => String(b.etd).localeCompare(String(a.etd)))[0];
    r.triOrigin = e.origin; r.triPol = e.pol; r.triPod = e.pod; r.triBl = e.bl; r.triCrd = e.crd;
    n++;
    if (r.etaSrc === 'cntr') return;   // 컨테이너 트래킹이 있으면 그쪽 우선
    r.bk = e.bk; r.vessel = e.vessel; r.firstEtd = e.etdFirst || e.etd; r.firstEta = e.etaFirst || e.eta; r.bkHow = 'tri';
    r.etd = e.etd || r.etd; r.eta = e.eta || r.eta; r.etaWeek = r.eta ? isoWeekNumberOf_(r.eta) : '';
    r.etdSrc = 'bk'; r.etaSrc = 'bk'; r.atd = '';
    r.bkChanged = !!(e.etdFirst && e.etd && e.etdFirst !== e.etd) || !!(e.etaFirst && e.eta && e.etaFirst !== e.eta);
  });
  return n;
}
/** 확인용: 메일별로 읽힌 부킹·품목, 탭 갱신, 생산현황 연결 수 */
function debugTriSchedule() {
  triMessages_().forEach(mg => {
    const p = triParseMessage_(mg);
    Logger.log(Utilities.formatDate(mg.getDate(), 'Asia/Seoul', 'yyyy-MM-dd HH:mm') + ' "' + mg.getSubject().slice(0, 80) + '" → 부킹 ' + p.bookings.length + ' · 품목 ' + p.items.length);
    p.bookings.forEach(b => Logger.log('   BK ' + b.bk + ' · ' + b.pol + '→' + b.pod + ' · ETD ' + (b.etdFirst !== b.etd ? b.etdFirst + '>' : '') + b.etd + ' · ETA ' + (b.etaFirst !== b.eta ? b.etaFirst + '>' : '') + b.eta +
      ' · 출하지 ' + (b.origin || '-') + ' CRD ' + (b.crd || '-') + ' · SO ' + b.sos.join('/') + (b.bl ? ' · B/L ' + b.bl : '')));
    p.items.slice(0, 6).forEach(it => Logger.log('   품목 SO ' + it.so + ' · ' + it.code + ' ' + it.model + ' · ' + it.qty));
  });
  Logger.log(updateTriSchedule().message);
  const tri = readTriSchedule_(), rows = getMalaysiaPoRows_(true);
  const hit = rows.filter(r => tri[r.so + '||' + r.code]);
  Logger.log('생산현황 ' + rows.length + '줄 중 삼국간 연결 ' + hit.length + '줄: ' + hit.slice(0, 10).map(r => r.so + '/' + r.code).join(', '));
}

/* ═════════ [2026-11-16] 삼국간 — 현대글로비스 (중국·베트남 공장 → 미국 등) ═════════
 *  글로비스 중국 지사 부킹 메일 제목에 코웨이 SO 와 배 정보가 같이 있다 (본문은 안 봄, Joyce 참조 · 라벨 3.6 선적관련):
 *    "NEW SO#W226869473/W226869471: Glovis US booking for COWAY SO#2700016966 & 270008578 113317 2x40HQ (CRD 28-Sep) WK2640"
 *    "HBL#JWCQ26110185: NEW SO#181AY26S2580389D1/…: [Donlim China]Update ex-factory plan for w39 - … SO#2700004984/2500009245 Model No. : 4101296"
 *    → 코웨이 SO · 선사 부킹(NEW SO#) · H/BL · 제품코드 · CRD · 컨테이너 수
 *  글로비스 트래킹 레포트(현대글로비스_수출 탭)의 Booking No. / H/BL No. 와 정확히 맞는다 → 컨테이너 · ETD/ETA · 상태
 *  저장: 원장 시트 [글로비스부킹] 탭 — 메일이 올 때마다(매일 07·18시 + 업데이트) 다시 만든다. 같은 부킹/H/BL 은 최신 메일 값.
 *  확인: debugGlvBooking() */
// [2026-11-17] "Glovis US booking" 뿐 아니라 "Glovis Canada booking" 등 나라 상관없이 — 첫 부킹 요청(아직 선사 부킹·H/BL 없음)도 출하 예정으로
const GLV_QUERY = '(subject:(Glovis booking) OR subject:"NEW SO" OR subject:HBL) newer_than:150d';
const GLV_SHEET = '글로비스부킹';
const GLV_HEAD = ['코웨이 SO', '제품코드', '공장', '선사 부킹', 'H/BL', 'CRD', '컨테이너 수', '메일일자', '메일 제목'];
const GLV_MON = { JAN: 1, FEB: 2, MAR: 3, APR: 4, MAY: 5, JUN: 6, JUL: 7, AUG: 8, SEP: 9, OCT: 10, NOV: 11, DEC: 12 };

/** 제목 1개 → { sos, codes, bookings, hbl, crd, size, factory } (코웨이 SO 가 없으면 null) */
function glvParseSubject_(subject, mailYmd) {
  const s = String(subject || '');
  const nb = s.match(/NEW\s*SO\s*#\s*([A-Z0-9\/\s]+?)\s*:/i);
  const bookings = nb ? nb[1].split(/[\/\s]+/).map(x => x.trim().toUpperCase()).filter(x => x.length >= 8) : [];
  // H/BL: "HBL#JWCQ…", "HBL:JWCQ…", 또는 앞말 없이 "JWCQ26100210" (영문 4 + 숫자 8 — 컨테이너 번호는 숫자 7자리라 안 겹침)
  const hm = s.match(/HBL\s*[#:]*\s*:?\s*([A-Z]{3,5}\d{6,})/i) || s.match(/\b([A-Z]{4}\d{8})\b/);
  const hbl = hm ? hm[1].toUpperCase() : '';
  let rest = s;
  bookings.concat(hbl ? [hbl] : []).forEach(b => { rest = rest.split(b).join(' '); });
  // 코웨이 SO: "COWAY SO#…" 또는 "SO#27…/25…" 뒤 (9자리 오타 "270008578" 도 같이)
  const soPart = (rest.match(/(?:COWAY\s*)?SO\s*#\s*[0-9\s&\/+,]+/gi) || []).join(' ');
  const sos = (soPart.match(/\b2[57]\d{7,8}\b/g) || []).filter((v, i, a) => a.indexOf(v) === i);
  if (!sos.length) return null;
  let rest2 = rest; sos.forEach(x => { rest2 = rest2.split(x).join(' '); });
  const codes = (rest2.match(/\b(1[01]\d{4}|41\d{5})\b/g) || []).filter((v, i, a) => a.indexOf(v) === i);
  let crd = '';
  const cm = s.match(/CRD\s*:?\s*(\d{1,2})\s*-\s*([A-Za-z]{3})/i), cm2 = s.match(/CRD\s*:?\s*(\d{1,2})\s*\/\s*(\d{1,2})/i);
  if (cm && GLV_MON[cm[2].toUpperCase()]) crd = bkDate_(GLV_MON[cm[2].toUpperCase()] + '/' + cm[1], mailYmd);
  else if (cm2) crd = bkDate_(cm2[1] + '/' + cm2[2], mailYmd);
  const sz = s.match(/(\d+)\s*x\s*40\s*H[QC]/i);
  return { sos: sos, codes: codes, bookings: bookings, hbl: hbl, crd: crd, size: sz ? Number(sz[1]) : '', factory: fexFactoryOf_(s) };
}
function glvMessages_() {
  const msgs = [];
  GmailApp.search(GLV_QUERY, 0, 100).forEach(th => th.getMessages().forEach(mg => {
    if (/COWAY\s*SO|SO\s*#\s*2[57]\d/i.test(mg.getSubject()) && /NEW\s*SO|HBL|Glovis/i.test(mg.getSubject())) msgs.push(mg);
  }));
  return msgs.sort((a, b) => a.getDate() - b.getDate());
}
/** 메일 제목들 → 부킹 목록 (같은 선사 부킹·H/BL 이 겹치면 한 건, 뒤 메일 값으로) */
function glvCollect_() {
  const msgs = glvMessages_(), recs = [];
  msgs.forEach(mg => {
    const ymd = Utilities.formatDate(mg.getDate(), 'Asia/Seoul', 'yyyy-MM-dd');
    const p = glvParseSubject_(mg.getSubject(), ymd);
    if (!p) return;
    const same = x => x.sos.join(',') === p.sos.join(',') && x.codes.join(',') === p.codes.join(',');
    let r = recs.find(x => (p.hbl && x.hbl === p.hbl) || p.bookings.some(b => x.bookings.indexOf(b) !== -1)) ||
      recs.find(x => same(x) && (!x.bookings.length && !x.hbl || !p.bookings.length && !p.hbl));   // 첫 요청 ↔ 이후 NEW SO#/HBL 회신
    if (!r) { r = { sos: [], codes: [], bookings: [], hbl: '', crd: '', size: '', factory: '' }; recs.push(r); }
    if (p.bookings.length) r.bookings = p.bookings;
    ['hbl', 'crd', 'size', 'factory'].forEach(k => { if (p[k]) r[k] = p[k]; });
    p.sos.forEach(x => { if (r.sos.indexOf(x) === -1) r.sos.push(x); });
    p.codes.forEach(x => { if (r.codes.indexOf(x) === -1) r.codes.push(x); });
    r.mail = ymd; r.subject = mg.getSubject();
  });
  return { msgs: msgs, recs: recs };
}
function updateGlvBooking() {
  const c = glvCollect_();
  if (!c.msgs.length) return { message: '글로비스 삼국간 부킹 메일 없음' };
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  let sh = ss.getSheetByName(GLV_SHEET);
  if (!sh) { sh = ss.insertSheet(GLV_SHEET); sh.setFrozenRows(1); }
  sh.clearContents();
  const vals = [GLV_HEAD].concat(c.recs.map(r => [r.sos.join(', '), r.codes.join(', '), r.factory, r.bookings.join(', '), r.hbl, r.crd, r.size, r.mail, r.subject]));
  sh.getRange(1, 1, vals.length, GLV_HEAD.length).setNumberFormat('@').setValues(vals.map(r => r.map(x => x == null ? '' : String(x))));
  sh.getRange(1, 1, 1, GLV_HEAD.length).setFontWeight('bold');
  return { message: '글로비스 삼국간 부킹 메일 ' + c.msgs.length + '통 · ' + c.recs.length + '건 (H/BL 있는 건 ' + c.recs.filter(r => r.hbl).length + ')' };
}
function readGlvBooking_() {
  const sh = SpreadsheetApp.openById(SPREADSHEET_ID).getSheetByName(GLV_SHEET);
  if (!sh || sh.getLastRow() < 2) return [];
  return sh.getRange(2, 1, sh.getLastRow() - 1, GLV_HEAD.length).getValues().map(r => {
    const sp = v => String(v || '').split(/\s*,\s*/).map(x => x.trim()).filter(Boolean);
    return { sos: sp(r[0]), codes: sp(r[1]), factory: String(r[2] || ''), bookings: sp(r[3]).map(bkNorm_), hbl: String(r[4] || '').trim().toUpperCase(),
      crd: String(r[5] || ''), size: Number(r[6]) || 0, mail: String(r[7] || '') };
  }).filter(x => x.sos.length);
}
/** 공장 이름 짧게 (PO 실 공급업체명) */
function glvFactoryShort_(sup) {
  const s = String(sup || '');
  return /RAYMOND/i.test(s) ? 'Raymond' : /MIDEA/i.test(s) ? 'Midea' : /XINBAO|DRAGON|DONLIM/i.test(s) ? 'Donlim' : /파워넷|POWERNET/i.test(s) ? 'Powernet' : /3AC/i.test(s) ? '3AC' : '';
}
function glvYmd_(v) { return !v ? '' : (v instanceof Date ? Utilities.formatDate(v, 'Asia/Seoul', 'yyyy-MM-dd') : String(v).slice(0, 10)); }
/** 부킹 1건 → 트래킹 줄들 (H/BL 우선, 없으면 선사 부킹) */
function glvTracks_(m, trackingRecords) {
  return (trackingRecords || []).filter(t => (m.hbl && String(t.hbl || '').trim().toUpperCase() === m.hbl) || (m.bookings.length && m.bookings.indexOf(bkNorm_(t.booking)) !== -1));
}
/** 생산현황 출하 목록에 넣기 — 부킹 메일 SO(+제품코드)와 맞는 줄, 트래킹(같은 H/BL·부킹)의 컨테이너 번호를 같이 넣어 출항·도착이 이어지게.
 *  수량은 메일에 없어 PO 수량을 이 SO 의 부킹들 컨테이너 수 비율로 나눔 (부킹 1건이면 PO 수량 그대로) */
function addGlvShipments_(shipIndex, poRows, trackingRecords) {
  const recs = readGlvBooking_();
  if (!recs.length) return 0;
  const today = Utilities.formatDate(new Date(), 'Asia/Seoul', 'yyyy-MM-dd');
  let n = 0;
  poRows.forEach(r => {
    const mine = recs.filter(x => x.sos.indexOf(r.so) !== -1 && (!x.codes.length || x.codes.indexOf(r.code) !== -1));
    if (!mine.length) return;
    const key = r.so + '||' + r.code;
    const x = shipIndex[key] || (shipIndex[key] = { actualQty: 0, actualDate: '', planQty: 0, planDate: '', planBy: {}, ents: [], dropped: 0 });
    if (x.ents.length) return;   // 다른 자료(유구 출하·한솔 삼국간 등)로 이미 출하가 있으면 그대로
    const total = mine.reduce((s, m) => s + (m.size || 1), 0);
    mine.forEach(m => {
      const trs = glvTracks_(m, trackingRecords), t0 = trs[0] || null;
      const etd = t0 ? glvYmd_(t0.revEtd || t0.origEtd || t0.atd) : '';
      // [2026-11-17] 트래킹에 컨테이너가 잡히면 트래킹이 우선 — RTP·공장 출하계획(CRD·Ex-factory)이 없거나 달라도 공장 출하 완료로 본다.
      //   출하일 = CRD(지났으면) → 아니면 실제 출항(ATD) → 오늘 (컨테이너가 이미 실렸으므로)
      const done = !!t0;
      const atd = t0 ? glvYmd_(t0.atd) : '';
      const date = done ? ((m.crd && m.crd <= today) ? m.crd : (atd && atd <= today ? atd : today)) : (m.crd || etd);
      if (!date) return;
      const qty = Math.round((Number(r.poQty) || 0) * (m.size || 1) / total);
      const cntrs = trs.map(t => String(t.cntr || '').trim()).filter((v, i, a) => v && a.indexOf(v) === i);
      const fac = m.factory || glvFactoryShort_(r.supplier) || '해외공장';
      const unit = (m.hbl ? 'H/BL ' + m.hbl : '부킹 ' + m.bookings.join('/')) + (cntrs.length ? ' · 컨테이너 ' + cntrs.length + '대' : ' · 트래킹 아직 없음');
      // 컨테이너마다 1줄(수량은 첫 줄) — 컨테이너 번호로 트래킹 ETD/ETA 가 이어진다
      (cntrs.length ? cntrs : ['']).forEach((c, i) => {
        x.ents.push({ kind: done ? 'actual' : 'plan', date: date, qty: i === 0 ? qty : 0, cntr: c, type: '40FT', tab: date, src: 'glv', plant: fac, unit: unit });
      });
      if (done) { x.actualQty += qty; if (date > x.actualDate) x.actualDate = date; }
      else { x.planQty += qty; if (date > x.planDate) x.planDate = date; x.planBy[date] = (x.planBy[date] || 0) + qty; }
      n++;
    });
  });
  return n;
}
/** 줄(SO·제품) 단위 출항·도착: 같은 H/BL(없으면 선사 부킹) 트래킹 — 컨테이너 번호 기준이라 정확(추정 아님) */
function applyGlvRows_(rows, trackingRecords) {
  const recs = readGlvBooking_();
  if (!recs.length) return 0;
  let n = 0;
  rows.forEach(r => {
    if (r.etaSrc === 'cntr') return;
    const mine = recs.filter(x => x.sos.indexOf(r.so) !== -1 && (!x.codes.length || x.codes.indexOf(r.code) !== -1))
      .sort((a, b) => String(b.crd).localeCompare(String(a.crd)));
    for (let i = 0; i < mine.length; i++) {
      const m = mine[i], t = glvTracks_(m, trackingRecords)[0];
      r.glvHbl = m.hbl; r.glvBk = m.bookings.join('/');
      if (!t) continue;
      r.etd = glvYmd_(t.revEtd || t.origEtd || t.atd); r.eta = glvYmd_(t.revEta || t.origEta || t.ata); r.etaWeek = r.eta ? isoWeekNumberOf_(r.eta) : '';
      r.atd = glvYmd_(t.atd); r.cntr = String(t.cntr || ''); r.inv = String(t.invoice || ''); r.bk = m.hbl || m.bookings[0] || '';
      r.etdSrc = r.atd ? 'atd' : 'trk'; r.etaSrc = 'cntr'; r.bkHow = 'glv'; r.bkChanged = false;
      r.tk = { atd: glvYmd_(t.atd), ata: glvYmd_(t.ata), revEta: glvYmd_(t.revEta), origEta: glvYmd_(t.origEta), revEtd: glvYmd_(t.revEtd), status: t.status || '', forwarder: t.forwarder || '', est: false };
      n++;
      break;
    }
  });
  return n;
}
/** 확인용: 제목에서 읽은 부킹, 트래킹 연결, 생산현황 연결 */
function debugGlvBooking() {
  const c = glvCollect_();
  Logger.log('검색 ' + GLV_QUERY + ' → 제목에 코웨이 SO 가 있는 메일 ' + c.msgs.length + '통 · 부킹 ' + c.recs.length + '건');
  const tr = getTrackingRecords_();
  c.recs.forEach(r => {
    const hit = glvTracks_(r, tr);
    Logger.log('   SO ' + r.sos.join('/') + (r.codes.length ? ' · ' + r.codes.join('/') : '') + ' · ' + (r.factory || '-') + ' · 부킹 ' + r.bookings.join('/') + ' · H/BL ' + (r.hbl || '-') +
      ' · CRD ' + (r.crd || '-') + ' · ' + (r.size || '?') + '대 → 트래킹 ' + hit.length + '줄' + (hit[0] ? ' (' + hit[0].pol + '→' + hit[0].pod + ' ETA ' + glvYmd_(hit[0].revEta || hit[0].origEta) + ')' : ''));
  });
  Logger.log(updateGlvBooking().message);
  const rows = getMalaysiaPoRows_(true), recs = readGlvBooking_();
  const linked = rows.filter(r => recs.some(x => x.sos.indexOf(r.so) !== -1 && (!x.codes.length || x.codes.indexOf(r.code) !== -1)));
  Logger.log('생산현황 ' + rows.length + '줄 중 글로비스 부킹 연결 ' + linked.length + '줄: ' + linked.slice(0, 12).map(r => r.so + '/' + r.code).join(', '));
}
