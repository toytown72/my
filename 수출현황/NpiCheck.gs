/* ═════════ [2026-11-16] 신제품(NPI) 생산·선적 일정 확인 — S&OP 보고서 16페이지용 ═════════
 *  목적: 16페이지 8개 모델이 웹앱 자료에서 실제로 잡히는지 점검 (시트에 아무것도 쓰지 않음, 로그만)
 *  찾는 곳
 *   ① 생산현황(PO 파일 전체 수출국) — 제품명·제품코드에 모델명이 있는 줄 → 생산계획 주차(공급점검 현황) · 출하/부킹/트래킹
 *   ② "공급점검 현황(공유)" 시트 원본 — 모델명이 든 줄 (모델 → 자재코드 대응 확인용)
 *   ③ [RTP생산계획] 탭 — 해외공장(Joyce) 제품
 *  선적 일정 규칙 (사용자 2026-11-16)
 *   - 선적 확인됨 = 트래킹 Revised ETD 또는 부킹 메일 ETD → 그 날짜
 *   - 미정 = 생산계획 주차의 "다음 주차" (주 = 일~토, 1월 1일이 든 주 = 1주차 — 공급점검 현황과 같은 기준)
 *  실행: Apps Script 편집기에서 debugNpiSchedule 선택 → 실행 → 실행 로그 복사 */

// re = 모델 계열, nw = 신제품 SKU만 (색상·파생 코드). nw 가 있으면 그 줄만 신제품으로 본다 — 없으면 같은 모델의 기존 주문이 섞인다(2026-11-16 1차 실행 결과)
const NPI_MODELS = [
  { sub: '태국',     name: '위너2',            re: /AP-?3525I/i,        cty: /태국/ },
  { sub: '미국방판', name: '페블체어2.0',      re: /MC-?C02AT/i,        cty: /미국/ },
  { sub: '미국방판', name: '척추베드',         re: /MB-?R02/i,          cty: /미국/ },
  { sub: '미국방판', name: '네온',             re: /CHP-?6220N/i,       cty: /미국/ },
  { sub: '미국시판', name: 'Airmega400(CS)',   re: /AP-?2015E/i,        cty: /미국/, nw: /AP-?2015E[\s_\-]*\(?(CS|CR|SL|SV|CH)\b/i },
  { sub: '미국시판', name: '뉴마이티 색파생',  re: /AP-?1512N(?!S)/i,   cty: /미국/, nw: /AP-?1512N[\s_\-]*\(?(LG|MG)\b/i },
  { sub: '미국시판', name: 'Airmega250(G)',    re: /AP-?1720H/i,        cty: /미국/, nw: /AP-?1720H[\s_\-]*\(?(G|GR|GN)\b/i },
  { sub: '네코아',   name: 'RO 3종 TDS',       re: /CHP-?1[135]0\d/i,   cty: /미국/, nw: /TDS|CHP-?1[135]0[1-9]/i }
];
const NPI_RECENT_DAYS = 45;   // 신제품 SKU가 없을 때 참고로 보여줄 기존 주문: 생산이 오늘-45일 이후인 것만
// 제품명에 모델명이 없어서 못 찾으면 여기에 자재코드를 적는다. 예: '네온': ['113758', '113881']
const NPI_EXTRA_CODES = {};

function npiYmd_(v) {
  if (!v) return '';
  if (v instanceof Date) return Utilities.formatDate(v, 'Asia/Seoul', 'yyyy-MM-dd');
  const m = String(v).match(/(\d{4})[-.\/](\d{1,2})[-.\/](\d{1,2})/);
  return m ? m[1] + '-' + ('0' + m[2]).slice(-2) + '-' + ('0' + m[3]).slice(-2) : '';
}
function npiAddDays_(ymd, n) {
  const p = ymd.split('-').map(Number), d = new Date(p[0], p[1] - 1, p[2] + n);
  return Utilities.formatDate(d, 'Asia/Seoul', 'yyyy-MM-dd');
}
/** 공급점검 현황과 같은 주차 기준: 일~토, 1월 1일이 든 주 = 1주차 */
function npiWeekOf_(ymd) {
  const p = ymd.split('-').map(Number), d = new Date(p[0], p[1] - 1, p[2]);
  const jan1 = new Date(p[0], 0, 1), start = new Date(p[0], 0, 1 - jan1.getDay());
  return Math.floor((d - start) / (7 * 86400000)) + 1;
}
function npiMd_(ymd) { return ymd ? Number(ymd.slice(5, 7)) + '/' + Number(ymd.slice(8, 10)) : ''; }
/** 공급점검 현황 판매처·바이어명으로 나라 확인 (비어 있으면 통과) */
const NPI_CTY_BUYER = { '태국': /태국|THAI/i, '미국': /미국|USA|NECOA|U\.S\./i };
function npiCtyOk_(m, who) {
  if (!String(who || '').trim()) return true;
  const re = NPI_CTY_BUYER[m.cty.source];
  return re ? re.test(who) : true;
}
function npiHit_(m, text, code) {
  if (m.re.test(String(text || ''))) return true;
  const extra = NPI_EXTRA_CODES[m.name] || [];
  return extra.indexOf(String(code || '').trim()) !== -1;
}

/** 생산현황 한 줄 → { prod:'48W (11/22~11/28)', ship:'12/2 ETD', how:'확정|출고계획|추정|미정' } */
function npiScheduleOf_(r) {
  const out = { prod: '', ship: '', how: '미정', src: '' };
  // 생산: 공급점검 현황(또는 RTP) 주차 → 없으면 PO 파일 생산종료일
  if (r.planFrom) out.prod = (r.planWeekTxt || npiWeekOf_(r.planFrom) + 'W') + ' (' + npiMd_(r.planFrom) + '~' + npiMd_(r.planTo || r.planFrom) + ')' + (r.planSrc === 'rtp' ? ' RTP' : '');
  else if (r.prodEndAt) out.prod = '생산종료 ' + npiMd_(npiYmd_(r.prodEndAt));
  // 선적 확정: 출하 건 중 트래킹/부킹 ETD → 줄 단위 ETD
  const conf = (r.shipments || []).filter(x => x.etd && (x.src === 'trk' || x.src === 'bk')).map(x => ({ etd: npiYmd_(x.etd), src: x.src === 'trk' ? '트래킹' : '부킹 ' + (x.bk || '') }));
  if (!conf.length && r.etd) conf.push({ etd: npiYmd_(r.etd), src: r.bk ? '부킹 ' + r.bk : '트래킹' });
  if (conf.length) {
    conf.sort((a, b) => a.etd.localeCompare(b.etd));
    out.ship = conf.map(c => npiMd_(c.etd)).filter((v, i, a) => a.indexOf(v) === i).join(', ') + ' ETD';
    out.how = '확정'; out.src = conf[0].src;
    return out;
  }
  // 해외공장 출하계획 메일(Joyce) CRD — FactoryExf.gs
  if (r.fexFactory) {
    out.ship = r.fexCrd ? npiMd_(r.fexCrd) + ' CRD' : r.fexExfWeek ? 'Ex-factory W' + r.fexExfWeek + ' (' + npiMd_(r.fexExfFrom) + '~' + npiMd_(r.fexExfTo) + ')' : (r.fexCrdRaw || 'TBD') + ' CRD';
    out.how = '공장출하'; out.src = r.fexFactory; return out;
  }
  // 출고 계획(원장: 조성원님/인천) — 컨테이너 상차 예정일, 배는 아직
  const plan = (r.shipments || []).filter(x => x.kind === 'plan' && x.date).map(x => x.date).sort();
  if (plan.length) { out.ship = '출고계획 ' + plan.map(npiMd_).join(', '); out.how = '출고계획'; out.src = '원장'; return out; }
  // 추정: 생산 주차 다음 주
  const base = r.planFrom || '';
  if (base) {
    const f = npiAddDays_(base, 7), t = npiAddDays_(r.planTo || base, 7);
    out.ship = npiWeekOf_(f) + 'W (' + npiMd_(f) + '~' + npiMd_(t) + ') 추정'; out.how = '추정'; out.src = '생산주차+1';
    return out;
  }
  if (r.rtpShipFrom) { out.ship = r.rtpShipWeek + 'W (' + npiMd_(r.rtpShipFrom) + '~' + npiMd_(r.rtpShipTo) + ') Ex-factory'; out.how = '추정'; out.src = 'RTP'; return out; }
  return out;
}

/* ── Joyce 메일 전체 검색 (강타이·미디아·3AC 등 해외공장)
 *  기존 RTP 연결(updateRtpSchedule)은 제목 "RTP Production" 최신 1건 · 첫 SO#/Product 표 · SO 있는 줄만 읽는다.
 *  신제품은 SO가 없거나 다른 시트·다른 메일에 있을 수 있어서, 여기서는 최근 메일 첨부의 모든 시트·모든 줄과 본문을 모델명으로 찾는다. */
const NPI_JOYCE_QUERY = 'from:(joyce_0325@coway-china.com) newer_than:90d';
const NPI_JOYCE_MAX_FILES = 8;   // 최근 첨부 파일 몇 개까지 열지 (파일마다 시트 변환에 몇 초씩 걸림)

function npiScanJoyce_() {
  const hits = {};   // 모델명 → [{ when, where, text, factory, exf, prodFrom, prodTo, days, weeks }]
  const add = (m, e) => { (hits[m.name] = hits[m.name] || []).push(e); };
  const msgs = [];
  GmailApp.search(NPI_JOYCE_QUERY, 0, 40).forEach(th => th.getMessages().forEach(mg => {
    if (/joyce_0325/i.test(mg.getFrom())) msgs.push(mg);
  }));
  msgs.sort((a, b) => b.getDate() - a.getDate());
  Logger.log('Joyce 메일 ' + msgs.length + '통 (최근 90일) · 최신: ' + (msgs[0] ? Utilities.formatDate(msgs[0].getDate(), 'Asia/Seoul', 'yyyy-MM-dd') + ' "' + msgs[0].getSubject() + '"' : '없음'));

  // 본문 — 모델명이 나온 줄
  msgs.slice(0, 20).forEach(mg => {
    const when = Utilities.formatDate(mg.getDate(), 'Asia/Seoul', 'MM/dd');
    String(mg.getPlainBody() || '').split(/\r?\n/).forEach(line => {
      const t = line.replace(/\s+/g, ' ').trim();
      if (!t || t.length > 300 || /^>/.test(t)) return;
      NPI_MODELS.forEach(m => { if (m.re.test(t)) add(m, { when: when, where: '본문 "' + mg.getSubject() + '"', text: t }); });
    });
  });

  // 첨부 — 파일 이름이 같으면 최신 것만
  const seen = {}, files = [];
  msgs.forEach(mg => xlsxAttachmentsOf_(mg).forEach(att => {
    const key = att.getName().replace(/[\s_\-]*\(?\d{4,8}\)?[\s_\-]*/g, '').toLowerCase();
    if (seen[key] || files.length >= NPI_JOYCE_MAX_FILES) return;
    seen[key] = 1; files.push({ mg: mg, att: att });
  }));
  files.forEach(f => {
    const when = Utilities.formatDate(f.mg.getDate(), 'Asia/Seoul', 'MM/dd');
    const tmp = Drive.Files.create({ name: 'tmp_npi_joyce_' + Date.now(), mimeType: MimeType.GOOGLE_SHEETS }, excelBlob_(f.att));
    try {
      SpreadsheetApp.openById(tmp.id).getSheets().forEach(sh => {
        if (/자재\s*마스터|master/i.test(sh.getName())) return;   // 부품 목록 시트(2차 실행 때 "복합필터(AP-1512N)" 같은 부품 줄이 잡힘)
        const v = sh.getDataRange().getValues();
        if (!v.length) return;
        // 머리글 줄: 앞쪽 20줄 중 글자 칸이 가장 많은 줄
        let h = 0, best = -1;
        for (let i = 0; i < Math.min(v.length, 20); i++) {
          const n = v[i].filter(x => typeof x === 'string' && x.trim()).length;
          if (n > best) { best = n; h = i; }
        }
        const head = v[h].map(x => x instanceof Date ? '' : String(x == null ? '' : x).replace(/\s+/g, ' ').trim());
        const fc = re => head.findIndex(x => re.test(x));
        const cFac = fc(/factory|공장|vendor|supplier/i), cExf = fc(/ex-?factory|ex-?work|etd|ship/i);
        const dateCols = v[h].map((x, i) => ({ i: i, d: x instanceof Date ? npiYmd_(x) : '' })).filter(x => x.d);
        const weekCols = head.map((x, i) => { const m = x.match(/^w\s*(\d{1,2})$|^(\d{1,2})\s*w$|^wk\s*(\d{1,2})$/i); return m ? { i: i, w: Number(m[1] || m[2] || m[3]) } : null; }).filter(Boolean);
        for (let r = 0; r < v.length; r++) {
          if (r === h) continue;
          const row = v[r], txt = row.map(x => x instanceof Date ? '' : String(x == null ? '' : x)).join(' | ');
          NPI_MODELS.forEach(m => {
            if (!m.re.test(txt)) return;
            const days = dateCols.map(c => ({ d: c.d, q: Number(row[c.i]) || 0 })).filter(x => x.q > 0);
            const weeks = weekCols.map(c => ({ w: c.w, q: Number(row[c.i]) || 0 })).filter(x => x.q > 0);
            add(m, {
              when: when, where: f.att.getName() + ' / ' + sh.getName() + ' ' + (r + 1) + '행',
              text: row.map(x => x instanceof Date ? npiYmd_(x) : String(x == null ? '' : x).replace(/\s+/g, ' ').trim()).filter(Boolean).slice(0, 10).join(' · '),
              factory: cFac === -1 ? '' : String(row[cFac] || '').trim(), exf: cExf === -1 ? '' : (row[cExf] instanceof Date ? npiYmd_(row[cExf]) : String(row[cExf] || '').trim()),
              prodFrom: days.length ? days[0].d : '', prodTo: days.length ? days[days.length - 1].d : '',
              days: days.map(x => npiMd_(x.d) + ' ' + x.q).join(', '), weeks: weeks.map(x => x.w + 'W ' + x.q).join(', ')
            });
          });
        }
      });
    } catch (e) { Logger.log('  첨부 읽기 실패 ' + f.att.getName() + ': ' + e.message); }
    finally { Drive.Files.remove(tmp.id); }
  });
  Logger.log('Joyce 첨부 ' + files.length + '개 열어봄: ' + files.map(f => f.att.getName()).join(', '));
  return hits;
}
/** Joyce 줄 → 생산·선적 (Ex-factory 주차/날짜가 있으면 그것, 없으면 생산 다음 주) */
function npiJoyceSchedule_(e) {
  const out = { prod: '', ship: '', how: '미정' };
  if (e.prodFrom) out.prod = npiWeekOf_(e.prodFrom) + 'W (' + npiMd_(e.prodFrom) + '~' + npiMd_(e.prodTo) + ')';
  else if (e.weeks) out.prod = e.weeks.split(',')[0].split(' ')[0];
  const exfYmd = npiYmd_(e.exf), exfW = (String(e.exf).match(/w\s*(\d{1,2})/gi) || []).pop();
  if (exfYmd) { out.ship = 'Ex-factory ' + npiMd_(exfYmd) + ' (' + npiWeekOf_(exfYmd) + 'W)'; out.how = '공장출하'; }
  else if (exfW) { out.ship = 'Ex-factory ' + exfW.replace(/\s/g, '').toUpperCase(); out.how = '공장출하'; }
  else if (e.prodFrom) { const f = npiAddDays_(e.prodFrom, 7), t = npiAddDays_(e.prodTo, 7); out.ship = npiWeekOf_(f) + 'W (' + npiMd_(f) + '~' + npiMd_(t) + ') 추정'; out.how = '추정'; }
  return out;
}

/** 확인용: Joyce 메일 목록 — 제목·첨부(이름·형식·크기)·본문 앞부분·본문에 나오는 자재코드(11xxxx)·주차(Wnn)
 *  2차 실행(2026-11-16): 21통 중 엑셀 첨부는 RTP 파일 1개뿐, 최신 "【Midea China】Update ex-factory plan to US"는 본문/이미지로 보임 */
function debugJoyceMails() {
  const msgs = [];
  GmailApp.search(NPI_JOYCE_QUERY, 0, 40).forEach(th => th.getMessages().forEach(mg => { if (/joyce_0325/i.test(mg.getFrom())) msgs.push(mg); }));
  msgs.sort((a, b) => b.getDate() - a.getDate());
  Logger.log('Joyce 메일 ' + msgs.length + '통');
  msgs.forEach(mg => {
    const body = String(mg.getPlainBody() || '').replace(/\s+/g, ' ').trim();
    const html = String(mg.getBody() || '');
    const atts = mg.getAttachments({ includeInlineImages: true }).map(a => a.getName() + ' [' + a.getContentType() + ', ' + Math.round(a.getSize() / 1024) + 'KB]');
    const codes = (body.match(/\b11\d{4}\b/g) || []).filter((v, i, a) => a.indexOf(v) === i);
    const models = (body.match(/\b[A-Z]{2,3}-[A-Z0-9]{3,8}\b/g) || []).filter((v, i, a) => a.indexOf(v) === i);
    const weeks = (body.match(/\bW\s?\d{1,2}\b/gi) || []).filter((v, i, a) => a.indexOf(v) === i);
    Logger.log('── ' + Utilities.formatDate(mg.getDate(), 'Asia/Seoul', 'yyyy-MM-dd HH:mm') + ' "' + mg.getSubject() + '"' +
      ' · 표 ' + (html.match(/<table/gi) || []).length + '개 · 이미지 ' + (html.match(/<img/gi) || []).length + '개');
    Logger.log('   첨부: ' + (atts.length ? atts.join(', ') : '없음'));
    Logger.log('   본문 앞: ' + body.slice(0, 220));
    if (codes.length || models.length || weeks.length) Logger.log('   자재코드 ' + codes.slice(0, 15).join(' ') + ' | 모델 ' + models.slice(0, 15).join(' ') + ' | 주차 ' + weeks.slice(0, 15).join(' '));
  });
}

function debugNpiSchedule() {
  const t0 = Date.now();
  const st = getMalaysiaOpenPoStatus_(getContainerPartIndex_(), getTrackingRecords_(), true);
  const rows = st.rows;
  Logger.log('생산현황 전체 ' + rows.length + '줄 (수출국 전체) · ' + Math.round((Date.now() - t0) / 1000) + '초');

  // ② 공급점검 현황 원본 — 모델명이 든 줄
  const supplyHits = {};
  try {
    const v = sheetValsMemo_(SpreadsheetApp.openById(SUPPLY_SPREADSHEET_ID).getSheets()[0]);
    const head = v[0].map(x => String(x == null ? '' : x).replace(/\s+/g, ' ').trim());
    const fc = (re, d) => { const i = head.findIndex(x => re.test(x)); return i === -1 ? d : i; };
    const cCode = fc(/^제품\s*코드$/, 6), cPo = fc(/^PO\s*번호$/, 9), cSo = fc(/^S\/?O\s*No\.?$/i, 10);
    const weekCols = head.map((x, i) => { const m = x.match(/^(\d{1,2})\s*W$/i); return m ? { i: i, w: Number(m[1]) } : null; }).filter(Boolean);
    Logger.log('공급점검 현황: ' + (v.length - 1) + '줄 · 머리글 ' + JSON.stringify(head.slice(0, 16)) + ' … 주차 열 ' + (weekCols.length ? weekCols[0].w + 'W~' + weekCols[weekCols.length - 1].w + 'W' : '없음'));
    const cSeller = fc(/^판매처$/, 1), cBuyer = fc(/^바이어\s*명$/, 2), cName = fc(/^제품\s*명$/, 7), cPj = fc(/^프로젝트$/, 8);
    for (let r = 1; r < v.length; r++) {
      const row = v[r], txt = row.map(x => x instanceof Date ? '' : String(x == null ? '' : x)).join(' | '), code = String(row[cCode] || '').replace(/\.0$/, '');
      const who = String(row[cSeller] || '') + ' ' + String(row[cBuyer] || '');
      NPI_MODELS.forEach(m => {
        if (!npiHit_(m, txt, code)) return;
        if (!npiCtyOk_(m, who)) return;   // 다른 나라 주문 제외 (1차 실행 때 위너2에 말련 줄이 섞였음)
        const wks = weekCols.filter(c => Number(row[c.i]) > 0);
        (supplyHits[m.name] = supplyHits[m.name] || []).push({
          nw: !!(m.nw && m.nw.test(txt)), lastW: wks.length ? wks[wks.length - 1].w : 0,
          text: code + ' ' + String(row[cName] || '') + (row[cPj] ? ' [' + row[cPj] + ']' : '') + ' · ' + String(row[cBuyer] || '') + ' · SO ' + row[cSo] + ' · PO ' + row[cPo] + ' · ' +
            (wks.length ? wks.map(c => c.w + 'W:' + row[c.i]).join(' ') : '주차 수량 없음')
        });
      });
    }
  } catch (e) { Logger.log('공급점검 현황 읽기 실패: ' + e.message); }

  // ③ RTP 탭 — 해외공장
  const rtpHits = {};
  try {
    const sh = SpreadsheetApp.openById(SPREADSHEET_ID).getSheetByName(RTP_SHEET);
    if (sh && sh.getLastRow() > 1) sh.getRange(2, 1, sh.getLastRow() - 1, RTP_HEAD.length).getValues().forEach(r => {
      NPI_MODELS.forEach(m => {
        if (!npiHit_(m, r[2] + ' ' + r[1], r[1])) return;
        (rtpHits[m.name] = rtpHits[m.name] || []).push(r[1] + ' ' + r[2] + ' · ' + r[4] + ' · 생산 ' + npiYmd_(r[5]) + '~' + npiYmd_(r[6]) + ' · Ex-factory ' + r[8]);
      });
    });
  } catch (e) { Logger.log('RTP 탭 읽기 실패: ' + e.message); }

  // ④ Joyce 메일 전체 (강타이·미디아·3AC)
  let joyHits = {};
  try { joyHits = npiScanJoyce_(); } catch (e) { Logger.log('Joyce 메일 검색 실패: ' + e.message); }

  // ① 생산현황 줄 + 요약
  const today = Utilities.formatDate(new Date(), 'Asia/Seoul', 'yyyy-MM-dd'), recentFrom = npiAddDays_(today, -NPI_RECENT_DAYS);
  const summary = [];
  NPI_MODELS.forEach(m => {
    const hit = rows.filter(r => npiHit_(m, r.name + ' ' + r.code, r.code));
    const inCty = hit.filter(r => m.cty.test(String(r.country || '')));
    // 신제품 SKU(nw)가 정해진 모델은 그 SKU 줄만. 없으면 "SKU 아직 없음" + 참고로 최근 기존 주문만
    const nwRows = m.nw ? inCty.filter(r => m.nw.test(r.name + ' ' + r.code)) : inCty;
    const isNew = !m.nw || nwRows.length > 0;
    const use = (isNew ? nwRows : inCty.filter(r => (r.planFrom || npiYmd_(r.prodEndAt) || '9999') >= recentFrom))
      .slice().sort((a, b) => String(a.planFrom || npiYmd_(a.prodEndAt) || '9999').localeCompare(String(b.planFrom || npiYmd_(b.prodEndAt) || '9999')));
    Logger.log('━━ [' + m.sub + '] ' + m.name + ' — 생산현황 ' + hit.length + '줄 · ' + m.sub.replace(/방판|시판/, '') + ' ' + inCty.length + '줄 · ' +
      (isNew ? '신제품 ' + use.length + '줄' : '신제품 SKU 없음 (참고: 최근 ' + NPI_RECENT_DAYS + '일 기존 주문 ' + use.length + '줄)'));
    use.slice(0, 12).forEach(r => {
      const s = npiScheduleOf_(r);
      Logger.log('   ' + (isNew ? '' : '(기존) ') + (r.buyer || r.country) + ' · SO ' + r.so + ' · PO ' + r.po + ' · ' + r.code + ' ' + r.name + ' · ' + r.poQty + '대' +
        ' | 생산 ' + (s.prod || '-') + ' | 선적 ' + (s.ship || '미정') + ' [' + s.how + (s.src ? '·' + s.src : '') + ']' +
        (r.planReason ? ' | 사유: ' + r.planReason : ''));
    });
    if (use.length > 12) Logger.log('   … 외 ' + (use.length - 12) + '줄');
    const sup = (supplyHits[m.name] || []), supUse = m.nw ? sup.filter(x => x.nw) : sup;
    supUse.slice(0, 6).forEach(x => Logger.log('   [공급점검] ' + x.text));
    if (m.nw && !supUse.length && sup.length) Logger.log('   [공급점검] 신제품 SKU 없음 (기존 모델 ' + sup.length + '줄)');
    (rtpHits[m.name] || []).slice(0, 6).forEach(x => Logger.log('   [RTP탭] ' + x));
    const joy = (joyHits[m.name] || []), joyNw = m.nw ? joy.filter(x => m.nw.test(x.text)) : joy, joyUse = joyNw.length ? joyNw : joy;
    joyUse.slice(0, 8).forEach(x => { const s = npiJoyceSchedule_(x);
      Logger.log('   [Joyce ' + x.when + '] ' + x.where + ' — ' + x.text + (x.factory ? ' · 공장 ' + x.factory : '') + (x.exf ? ' · Ex-factory ' + x.exf : '') +
        (x.days ? ' · 생산 ' + x.days : '') + (x.weeks ? ' · ' + x.weeks : '') + (s.prod || s.ship ? ' → 생산 ' + (s.prod || '-') + ' / 선적 ' + (s.ship || '-') : '')); });
    if (joyUse.length > 8) Logger.log('   … Joyce 외 ' + (joyUse.length - 8) + '건');

    // 요약: 신제품 초도(가장 이른 생산) PO 기준. 생산현황에 없으면 Joyce 메일
    let line;
    if (isNew && use.length) {
      const first = use[0], s = npiScheduleOf_(first), pos = use.map(r => r.po).filter((v, i, a) => a.indexOf(v) === i);
      line = '생산 ' + (s.prod || '-') + ' / 선적 ' + (s.ship || '미정') + ' [' + s.how + '] · 초도 PO ' + first.po + ' (' + use.filter(r => r.po === first.po).reduce((a, r) => a + r.poQty, 0) + '대)' +
        (pos.length > 1 ? ' · PO ' + pos.length + '건' : '');
    } else {
      const j = joyUse.map(x => ({ x: x, s: npiJoyceSchedule_(x) })).find(o => o.s.prod || o.s.ship);
      line = j ? 'Joyce 메일: 생산 ' + (j.s.prod || '-') + ' / 선적 ' + (j.s.ship || '미정') + ' [' + j.s.how + ']' + (j.x.factory ? ' · ' + j.x.factory : '') + ' (' + j.x.when + ')'
        : (joyUse.length ? 'Joyce 메일에 ' + joyUse.length + '건 있으나 일정 칸 못 읽음 — 로그 확인' : '자료 없음 (생산현황·공급점검·Joyce 모두)');
      if (m.nw && !isNew) line = '신제품 SKU 아직 없음 · ' + line;
    }
    summary.push('[' + m.sub + '] ' + m.name + ' : ' + line);
  });
  Logger.log('════ 요약 (16페이지용) ════');
  summary.forEach(s => Logger.log(s));
  Logger.log('끝 · ' + Math.round((Date.now() - t0) / 1000) + '초');
}
