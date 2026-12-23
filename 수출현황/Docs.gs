/**
 * [2026-11-20] 수출 > 서류작성 — 선적서류(인보이스 IV · 패킹리스트 PL · SR · PO LIST) 엑셀 만들기
 *
 *  흐름: 부킹 고르기 → getDocDraft(부킹) 미리보기 → makeDocXlsx(부킹, 인보이스번호)
 *        → 구글시트 양식(선적서류_양식) 복사 → 칸 채우기 → 엑셀(.xlsx)로 내보내기
 *        → 드라이브 폴더(23.AX 이한상)에 저장 + 브라우저에서 바로 내려받기 (임시 구글시트 사본은 휴지통)
 *
 *  어디서 가져오나
 *   - 부킹: [부킹스케줄] 탭 (선명·ETD·도착항·서류마감·출하일별 대수)
 *   - 실린 제품: 그 부킹의 출하일·도착항으로 나간 줄 — 오늘까지 = 명재완님 출하 파일(컨테이너 번호), 앞으로 = 조성원님 원장(계획), 인천 = 박명환님 출고계획
 *     같은 날·같은 항구에 부킹이 여럿이면 웹앱 생산현황과 같은 규칙(bkPick_)으로 이 부킹에 붙는 줄만
 *   - 수출품명·구분·단가·CT 입수·무게·CBM: 구글시트 "통합 자재마스터" (단가·수출품명·구분 = [국가별] 법인+코드, 포장·무게 = [품목])
 *     (없는 제품은 그 법인 줄을 자동 추가 → 시트에서 값만 채우면 됨. '선적 마스터데이터'·원장 [서류마스터] 탭은 더 이상 읽지 않음)
 *   - DN 번호: SAP 에서 내려받는 값 — 아직 연결 전 (PO LIST 의 DN 칸은 비워 둠)
 */
const DOC_TEMPLATE_ID = '1l6f4cFgJGE8mKVJ38YerwXI921UPRcztjNLyz105uBA';   // 선적서류_양식 (구글시트)
const DOC_FOLDER_ID = '1MeMU-SucB0I9FkPg9UNXPFecYl8z4Cla';               // 23.AX 이한상 > 선적서류 → 그 안에 연도 / 포트 폴더 자동 생성
// 인보이스 구분 순서 (양식 오른쪽 목록과 같은 순서)
const DOC_CATS = ['WATER FILTRATION APPLIANCES', 'WATER FILTRATION APPLIANCE FILTERS', 'WATER FILTRATION APPLIANCE PARTS',
  'AIR PURIFIERS', 'AIR PURIFIER FILTERS', 'AIR PURIFIER PARTS', 'WATER SOFTENING SYSTEMS', 'WATER SOFTENING SYSTEM FILTERS',
  'WATER SOFTENING SYSTEM PARTS', 'BIDETS', 'BIDET FILTERS', 'BIDET PARTS', 'STERILIZER'];
/* [2026-11-23] 서류작성 대상 = 법인 (거래선 제외)
 *   말련 · 인도네시아 · 베트남 · 미국 방판 · 미국 시판(캐나다 포함) · 인도 법인(인도 거래선 제외) · 태국 · (예정) 대만 · 몽골
 *   ship = 출하 파일 D열 포트 글자로 법인 판단 ("말련 켈랑", "인도네시아 법인", "미국 시판 LA" …). 위에서부터 먼저 맞는 것
 *   cc = 인보이스 앞 글자 (MY261120-01KO00). MY 외에는 임시 — 실제 번호 규칙 확인 필요 */
const DOC_ENTS = [
  { key: 'MY', name: '말련', cc: 'MY', ship: /말련|말레이|MALAYSIA/i },
  { key: 'ID', name: '인니', cc: 'ID', ship: /인도네시아|인니|INDONESIA/i },
  { key: 'VN', name: '베트남', cc: 'VN', ship: /베트남|VIETNAM/i },
  { key: 'US_DS', name: '미국 방판', cc: 'US', ship: /방판/ },
  { key: 'US_RT', name: '미국 시판', cc: 'US', ship: /시판|캐나다|토론토|밴쿠버|CANADA|TORONTO|VANCOUVER/i },
  { key: 'US', name: '미국(방판/시판 확인)', cc: 'US', ship: /미국|USA|\bLA\b|\bNY\b/i, unsure: true },
  { key: 'IN', name: '인도 법인', cc: 'IN', ship: /인도\s*법인|INDIA\s*(SUB|법인)/i },
  { key: 'TH', name: '태국', cc: 'TH', ship: /태국|THAILAND/i },
  { key: 'TW', name: '대만', cc: 'TW', ship: /대만|TAIWAN/i, future: true },
  { key: 'MN', name: '몽골', cc: 'MN', ship: /몽골|MONGOLIA/i, future: true }
];
/** 출하 파일 포트 글자 → 법인 (없으면 null = 거래선 등 서류작성 대상 아님) */
function docEntOf_(port) {
  const s = String(port || '');
  if (/인도/.test(s) && !/인도네시아/.test(s) && !/법인/.test(s)) return null;   // 인도 거래선
  if (/네코아|NECO/i.test(s)) return null;   // 미국 네코아(NECO) = 거래선
  return DOC_ENTS.find(e => e.ship.test(s)) || null;
}
// 도착항 → 인보이스 포트 코드 · Final destination · 폴더 이름(short)
//   re = 부킹 도착항(POD) · ship = 출하 파일 D열 포트 글자. 말련 외 포트 코드는 임시
const DOC_PORTS = [
  { re: /KLANG|KELANG/i, ship: /켈랑|클랑|KLANG|KELANG/i, code: 'KE', dest: 'PORT KLANG, MALAYSIA', short: '켈랑' },
  { re: /PENANG/i, ship: /페낭|PENANG/i, code: 'PE', dest: 'PENANG, MALAYSIA', short: '페낭' },
  { re: /PASIR\s*GUDANG/i, ship: /파시|PASIR/i, code: 'PA', dest: 'PASIR GUDANG, MALAYSIA', short: '파시르구당' },
  { re: /KUCHING/i, ship: /쿠칭|KUCHING/i, code: 'KU', dest: 'KUCHING, MALAYSIA', short: '쿠칭' },
  { re: /KOTA\s*KINABALU|KINABALU/i, ship: /코타|KINABALU|KOTA/i, code: 'KO', dest: 'KOTA KINABALU, MALAYSIA', short: '코타키나발루' },
  { re: /JAKARTA|TANJUNG\s*PRIOK/i, ship: /자카르타|JAKARTA|PRIOK|인도네시아|인니/i, code: 'JK', dest: 'JAKARTA, INDONESIA', short: '자카르타' },
  { re: /HAI\s*PHONG/i, ship: /하이퐁|HAI\s*PHONG/i, code: 'HP', dest: 'HAIPHONG, VIETNAM', short: '하이퐁' },
  { re: /HO\s*CHI\s*MINH|CAT\s*LAI|^VNSGN/i, ship: /호치민|HO\s*CHI|CAT\s*LAI|HCM/i, code: 'HC', dest: 'HO CHI MINH, VIETNAM', short: '호치민' },
  { re: /LOS\s*ANGELES|LONG\s*BEACH|^USLAX|^USLGB/i, ship: /\bLA\b|엘에이|로스|롱비치|LOS\s*ANGELES|LONG\s*BEACH/i, code: 'LA', dest: 'LOS ANGELES, USA', short: 'LA' },
  { re: /NEW\s*YORK|NEWARK|^USNYC|^USEWR/i, ship: /\bNY\b|뉴욕|뉴저지|NEW\s*YORK|NEWARK/i, code: 'NY', dest: 'NEW YORK, USA', short: 'NY' },
  { re: /TORONTO/i, ship: /토론토|TORONTO|캐나다/i, code: 'TO', dest: 'TORONTO, CANADA', short: '토론토' },
  { re: /VANCOUVER/i, ship: /밴쿠버|VANCOUVER/i, code: 'VA', dest: 'VANCOUVER, CANADA', short: '밴쿠버' },
  { re: /NHAVA\s*SHEVA|JNPT|MUMBAI/i, ship: /나바|NHAVA|JNPT|뭄바이|MUMBAI/i, code: 'NS', dest: 'NHAVA SHEVA, INDIA', short: '나바셰바' },
  { re: /CHENNAI/i, ship: /첸나이|CHENNAI/i, code: 'CH', dest: 'CHENNAI, INDIA', short: '첸나이' },
  { re: /LAEM\s*CHABANG/i, ship: /람차방|LAEM|CHABANG|태국/i, code: 'LC', dest: 'LAEM CHABANG, THAILAND', short: '람차방' },
  { re: /KEELUNG/i, ship: /기륭|지룽|KEELUNG/i, code: 'KL', dest: 'KEELUNG, TAIWAN', short: '기륭' },
  { re: /KAOHSIUNG/i, ship: /가오슝|KAOHSIUNG/i, code: 'KH', dest: 'KAOHSIUNG, TAIWAN', short: '가오슝' },
  { re: /TAICHUNG/i, ship: /타이중|TAICHUNG/i, code: 'TC', dest: 'TAICHUNG, TAIWAN', short: '타이중' },
  { re: /ULAANBAATAR|ULAN\s*BATOR/i, ship: /울란바|ULAANBAATAR/i, code: 'UB', dest: 'ULAANBAATAR, MONGOLIA', short: '울란바토르' }
];
// 법인별 수입자(Consignee) — 양식(IV·PL)의 A10~A14. MY = 양식에 적힌 그대로 둠. 나머지는 주소를 받으면 lines 에 5줄로 넣기
const DOC_CONSIGNEE = {
  MY: null,
  ID: { lines: [] }, VN: { lines: [] }, US_DS: { lines: [] }, US_RT: { lines: [] }, US: { lines: [] }, IN: { lines: [] }, TH: { lines: [] }, TW: { lines: [] }, MN: { lines: [] }
};
/** 출하 파일 포트 글자 → 도착항 정규식 (말련은 기존 규칙, 새 나라는 DOC_PORTS.ship) */
function docPortRe_(port) {
  const re = portPodRe_(port);
  if (re) return re;
  const hit = DOC_PORTS.find(p => p.ship.test(String(port || '')));
  return hit ? hit.re : null;
}

/* ═════════ [2026-11-23] 출하 줄 목록 (오더현황처럼 표로 보고 체크해서 서류 만들기) ═════════ */
/** 웹앱: 기간(출하일) 안의 출하 줄 — 명재완님 실적 · 조성원님 원장 계획 · 인천 출고계획. 줄마다 붙는 부킹(웹앱 규칙)도 같이 */
function getDocShipLines(from, to) {
  const today = cyYmd_(new Date());
  from = from || docAddDays_(today, -7); to = to || docAddDays_(today, 21);
  const warn = [];
  const sched = readBookingSchedule_();
  const rows = docScanRows_(from, to, sched, warn);
  return { from: from, to: to, warn: warn, rows: rows.map(r => ({ id: r.id, kind: r.kind, date: r.date, plant: r.kind === 'inc' ? '인천' : '유구',
    port: r.port, cntr: r.cntr || r.unit || '', type: r.type, po: r.po, so: r.so, code: r.code, name: r.name, qty: r.qty, box: r.box, plt: r.plt,
    bk: r.bk, pod: r.bkPod, doc: r.bkDoc, etd: r.bkEtd, ent: r.ent, entName: r.entName })),
    ents: DOC_ENTS.map(e => ({ key: e.key, name: e.name + (e.future ? '(예정)' : '') })) };
}

/** 웹앱: 부킹 하나의 서류 미리보기 (메일 "서류작성" 링크용) */
function getDocDraft(bk) {
  const key = bkNorm_(bk);
  const sched = readBookingSchedule_();
  const b = sched[key];
  if (!b) throw new Error('[부킹스케줄]에 없는 부킹입니다: ' + bk);
  const dates = (b.dates || []).slice().sort();
  const warn = [];
  const rows = dates.length ? docScanRows_(dates[0], dates[dates.length - 1], sched, warn).filter(r => r.bk === b.bk) : [];
  if (!rows.length) warn.unshift('이 부킹(출하일 ' + (dates.join(', ') || '없음') + ' · ' + b.pod + ')으로 나간 출하 줄을 찾지 못했습니다.');
  return docBuild_(rows, b, warn);
}
/** 웹앱: 표에서 고른 줄로 서류 미리보기. sel = { ids:[…], from, to } */
function getDocDraftSel(sel) {
  const sched = readBookingSchedule_();
  const warn = [];
  const want = {}; (sel.ids || []).forEach(id => { want[id] = 1; });
  const rows = docScanRows_(sel.from, sel.to, sched, warn).filter(r => want[r.id]);
  if (!rows.length) throw new Error('고른 줄을 다시 찾지 못했습니다 — 목록을 새로고침해 주세요.');
  const bks = [...new Set(rows.map(r => r.bk).filter(Boolean))];
  const ents = [...new Set(rows.map(r => r.entName || '(대상 외)'))];
  if (ents.length > 1) warn.unshift('법인이 다른 줄이 섞여 있습니다 (' + ents.join(', ') + ') — 수입자·인보이스 번호는 가장 많은 법인 기준입니다.');
  const ports = [...new Set(rows.map(r => (DOC_PORTS.find(p => p.re.test(r.bkPod || '') || p.ship.test(r.port || '')) || {}).code || r.port))];
  if (ports.length > 1) warn.unshift('도착항이 다른 줄이 섞여 있습니다 (' + ports.join(', ') + ') — 인보이스는 보통 도착항 하나에 한 장입니다.');
  if (bks.length > 1) warn.unshift('부킹이 ' + bks.length + '개 섞여 있습니다 (' + bks.join(', ') + ') — 선명·출항일은 첫 부킹 기준입니다.');
  const b = bks.length ? sched[bks[0]] : null;
  if (!b) warn.unshift('고른 줄에 연결된 부킹이 없습니다 — 선명·출항일·서류마감일이 비어 있습니다.');
  const pod = b ? b.pod : ((DOC_PORTS.find(p => p.ship.test(rows[0].port || '')) || {}).dest || rows[0].port);
  return docBuild_(rows, b || { bk: '', pod: pod, vessel: '', doc: '', dates: [...new Set(rows.map(r => r.date))].sort() }, warn);
}

/** 출하 줄 + 부킹 → 서류 내용 (IV·PL·SR·PO) */
function docBuild_(rows, b, warn) {
  // 법인 = 줄의 포트 글자로 (가장 많은 것). 줄이 없으면 부킹 도착항 나라
  const cnt = {}; rows.forEach(r => { if (r.ent) cnt[r.ent] = (cnt[r.ent] || 0) + 1; });
  let ent = DOC_ENTS.find(e => e.key === Object.keys(cnt).sort((x, y) => cnt[y] - cnt[x])[0]) || null;
  const port = DOC_PORTS.find(p => p.re.test(b.pod || '')) || (rows.length && DOC_PORTS.find(p => p.ship.test(rows[0].port || ''))) || { code: '', dest: b.pod || '', short: '' };
  if (!ent) ent = docEntOf_(port.dest);
  if (!ent && rows.length) warn.unshift('서류작성 대상 법인이 아닌 줄입니다 (포트 "' + rows[0].port + '") — 거래선 건은 대상이 아닙니다.');
  else if (ent && ent.unsure) warn.unshift('미국 방판/시판을 포트 글자로 구분하지 못했습니다 ("' + (rows[0] || {}).port + '") — 수입자를 확인해 주세요.');
  else if (ent && ent.future) warn.unshift(ent.name + ' 법인은 서류작성 준비 중(예정)입니다 — 수입자·번호 규칙이 아직 없습니다.');
  const cc = ent ? ent.cc : 'MY';
  const dir = (ent ? ent.name.replace(/\(.*\)/, '') : '기타') + (port.short ? ' ' + port.short + '(' + port.code + ')' : '');
  const etd = b.lastEtd || b.firstEtd || '', eta = b.lastEta || b.firstEta || '';
  const docYmd = b.doc || cyYmd_(new Date());
  const inv = cc + docYmd.slice(2).replace(/-/g, '') + '-01' + port.code + '00';
  if (!port.code) warn.push('도착항 "' + (b.pod || '') + '" 이 포트 목록(DOC_PORTS)에 없습니다 — 인보이스 포트 코드가 비고, 폴더 이름에 포트가 빠집니다.');
  else if (cc !== 'MY') warn.push(dir + ': 인보이스 번호 규칙(' + cc + '…' + port.code + ')은 임시입니다. 실제 규칙을 확인해 주세요.');
  const cons = DOC_CONSIGNEE[ent ? ent.key : 'MY'];
  if (cons && !(cons.lines || []).length) warn.push('수입자(Consignee) 주소가 아직 없습니다 (' + (ent ? ent.name : '') + ') — 엑셀의 수입자 칸이 "(수입자 정보 입력 필요)"로 나옵니다.');

  const master = docMaster_(rows, warn, ent ? ent.key : 'MY');

  // ── IV · PL: 제품별 합계 (구분 순서 → 코드)
  const byCode = {}, codeOrder = [];
  rows.forEach(r => {
    if (!byCode[r.code]) { byCode[r.code] = { code: r.code, name: r.name, qty: 0, ct: 0, plt: 0, ctKnown: true }; codeOrder.push(r.code); }
    const x = byCode[r.code];
    x.qty += r.qty; x.plt += r.plt;
    const ct = docCt_(r, master[r.code]);
    if (ct === null) x.ctKnown = false; else x.ct += ct;
  });
  const lines = codeOrder.map(c => {
    const x = byCode[c], m = master[c] || {};
    const cat = m.cat || docGuessCat_(x.name);
    const ct = x.ctKnown ? x.ct : null, w = docLineW_(x.qty, ct, m);
    return { code: c, desc: m.desc || x.name, cat: cat, price: m.price === '' || m.price == null ? null : Number(m.price), qty: x.qty, ct: ct,
      plt: x.plt, pkg: x.plt || ct || 0, nw: w.nw, gw: w.gw, cbm: w.cbm };
  }).sort((a, c) => docCatIdx_(a.cat) - docCatIdx_(c.cat) || a.code.localeCompare(c.code));
  lines.forEach(l => { l.amount = l.price == null ? null : Math.round(l.price * l.qty * 100) / 100; });

  // ── SR: 컨테이너별 → 제품별
  const byCntr = {}, cntrOrder = [];
  rows.forEach(r => {
    const ck = r.cntr || r.unit || ('번호없음 ' + r.date.slice(5).replace('-', '/') + ' #' + r.seq);
    if (!byCntr[ck]) { byCntr[ck] = { cntr: ck, type: docCntrType_(r.type), date: r.date, items: {}, order: [] }; cntrOrder.push(ck); }
    const c = byCntr[ck];
    if (!c.items[r.code]) { c.items[r.code] = { code: r.code, qty: 0, ct: 0, plt: 0, ctKnown: true }; c.order.push(r.code); }
    const it = c.items[r.code];
    it.qty += r.qty; it.plt += r.plt;
    const ct = docCt_(r, master[r.code]);
    if (ct === null) it.ctKnown = false; else it.ct += ct;
  });
  const sr = cntrOrder.map(k => {
    const c = byCntr[k];
    return { cntr: c.cntr, type: c.type, date: c.date, items: c.order.sort().map(code => {
      const it = c.items[code], m = master[code] || {}, ct = it.ctKnown ? it.ct : null, w = docLineW_(it.qty, ct, m);
      return { code: code, desc: m.desc || (byCode[code] || {}).name || '', qty: it.qty, ct: ct, plt: it.plt, pkg: it.plt || ct || 0,
        nw: w.nw, gw: w.gw, cbm: w.cbm };
    }) };
  });

  // ── PO LIST: MY PO · SO · 제품
  const byPo = {}, poOrder = [];
  rows.forEach(r => {
    const k = r.po + '|' + r.so + '|' + r.code;
    if (!byPo[k]) { byPo[k] = { po: r.po, so: r.so, dn: '', dnItem: '', code: r.code, name: r.name, qty: 0 }; poOrder.push(k); }
    byPo[k].qty += r.qty;
  });
  const po = poOrder.map(k => byPo[k]).sort((a, c) => a.po.localeCompare(c.po) || a.so.localeCompare(c.so) || a.code.localeCompare(c.code));

  if (rows.some(r => !r.cntr && !r.unit)) warn.push('컨테이너 번호가 아직 없는 줄이 있습니다 (계획 단계) — SR 의 컨테이너 칸이 "번호없음"으로 나옵니다.');
  warn.push('PO LIST 의 DN 번호·DN 항목은 아직 비어 있습니다 (SAP 에서 내려받는 값 — 연결 예정).');

  return { bk: b.bk || '', inv: inv, invDate: docYmd, vessel: String(b.vessel || '').replace(/\s+/g, ' ').trim(), etd: etd, eta: eta,
    pod: b.pod, dest: port.dest, portCode: port.code, portDir: dir, cc: cc, ent: ent ? ent.key : '', entName: ent ? ent.name : '', dates: b.dates || [], lines: lines, sr: sr, po: po, warn: warn,
    srcCount: { actual: rows.filter(r => r.kind === 'actual').length, plan: rows.filter(r => r.kind === 'plan').length, inc: rows.filter(r => r.kind === 'inc').length },
    masterUrl: docMasterUrl_(), folderUrl: 'https://drive.google.com/drive/folders/' + DOC_FOLDER_ID };
}

/** 웹앱: 엑셀 만들기 → { name, b64, url } (b64 = 브라우저가 바로 내려받을 파일). bk = 부킹번호 또는 표에서 고른 줄 { ids, from, to } */
function makeDocXlsx(bk, invNo) {
  const d = (bk && typeof bk === 'object') ? getDocDraftSel(bk) : getDocDraft(bk);
  const inv = String(invNo || d.inv).trim() || d.inv;
  // 저장 위치: 선적서류 / 연도(서류마감일 기준) / 포트  — 폴더가 없으면 만든다
  const folder = docSubFolder_(docSubFolder_(DriveApp.getFolderById(DOC_FOLDER_ID), d.invDate.slice(0, 4)), d.portDir || '기타');
  const tmp = DriveApp.getFileById(DOC_TEMPLATE_ID).makeCopy(inv + '_작성중', folder);
  try {
    const ss = SpreadsheetApp.openById(tmp.getId());
    ss.setSpreadsheetTimeZone('Asia/Seoul');
    const day = s => s ? Utilities.parseDate(s, 'Asia/Seoul', 'yyyy-MM-dd') : '';
    docFillIv_(ss.getSheetByName('IV'), d, inv, day);
    docFillPl_(ss.getSheetByName('PL'), d);
    docFillSr_(ss.getSheetByName('SR'), d);
    docFillPo_(ss.getSheetByName('PO'), d);
    SpreadsheetApp.flush();
    const res = UrlFetchApp.fetch('https://docs.google.com/spreadsheets/d/' + tmp.getId() + '/export?format=xlsx',
      { headers: { Authorization: 'Bearer ' + ScriptApp.getOAuthToken() }, muteHttpExceptions: true });
    if (res.getResponseCode() !== 200) throw new Error('엑셀 내보내기 실패 (' + res.getResponseCode() + ')');
    const name = inv + '.xlsx';
    // 같은 이름 파일이 있으면 휴지통으로 (최신 1개만)
    try { const old = folder.getFilesByName(name); while (old.hasNext()) old.next().setTrashed(true); } catch (e) { Logger.log('예전 파일 휴지통 실패: ' + e.message); }
    const blob = res.getBlob().setName(name);
    const f = folder.createFile(blob);
    return { name: name, b64: Utilities.base64Encode(blob.getBytes()), url: f.getUrl(), path: '선적서류 / ' + d.invDate.slice(0, 4) + ' / ' + (d.portDir || '기타'), folderUrl: folder.getUrl() };
  } finally {
    try { tmp.setTrashed(true); } catch (e) {}
  }
}

/** 수입자(Consignee) A10~A14 — 말련은 양식 그대로, 다른 나라는 DOC_CONSIGNEE 값(없으면 입력 필요 표시) */
function docFillConsignee_(sh, d) {
  const c = DOC_CONSIGNEE[d.ent || 'MY'];
  if (!c) return;
  const lines = (c.lines || []).length ? c.lines : ['(수입자 정보 입력 필요)'];
  sh.getRange('A10:A14').setValues([0, 1, 2, 3, 4].map(i => [lines[i] || '']));
}

/** parent 안의 name 폴더 (없으면 만들기) */
function docSubFolder_(parent, name) {
  const it = parent.getFoldersByName(name);
  return it.hasNext() ? it.next() : parent.createFolder(name);
}

/* ───────── 출하 줄 모으기 ───────── */
/** 출하일 from~to 의 출하 줄 전부. 줄마다 id(다시 찾기용) · 붙는 부킹(bk, 웹앱 생산현황과 같은 규칙 bkPick_) */
function docScanRows_(from, to, sched, warn) {
  const list = Object.keys(sched).map(k => sched[k]);
  const lo = docAddDays_(from, -10), hi = docAddDays_(to, 3);
  const tabYmd = name => {
    const m = String(name).match(/^(\d+)월(\d+)일$/); if (!m) return '';
    const y = inferLedgerTabYear_(name, new Date());
    return y + '-' + ('0' + m[1]).slice(-2) + '-' + ('0' + m[2]).slice(-2);
  };
  const take = (ss, kind) => {
    const out = [];
    ss.getSheets().forEach(sh => {
      const ty = tabYmd(sh.getName());
      if (!ty || ty < lo || ty > hi) return;
      const v = sheetValsMemo_(sh);
      let i = 0, seq = 0;
      while (i < v.length) {
        if (String(v[i][0]).trim() !== '플랜트') { i++; continue; }
        let end = i + 1;
        while (end < v.length && !v[end].slice(0, 7).every(x => x === '' || x === null || x === undefined)) end++;
        let curDate = '', curCntr = '', curType = '', curPort = '';
        for (let r = i + 1; r < end; r++) {
          const row = v[r];
          if (String(row[3] || '').trim()) curPort = String(row[3]).trim();
          if (row[2] !== '' && row[2] !== null && row[2] !== undefined) curDate = shipCellDate_(row[2], ty);
          if (String(row[1] || '').trim()) {
            curType = normCntrType_(row[1]).type; curCntr = ''; seq++;
            for (let c = 0; c < row.length; c++) { const s = String(row[c] || '').trim(); if (CNTR_ID_RE.test(s)) { curCntr = s; break; } }
          }
          const code = String(row[6] == null ? '' : row[6]).trim().replace(/\.0$/, '');
          const qty = Number(row[9]);
          if (!code || !(qty > 0)) continue;
          const date = curDate || ty;
          if (date < from || date > to) continue;
          out.push({ id: kind + '|' + sh.getName() + '|' + r, kind: kind, date: date, port: curPort, cntr: curCntr, type: curType, seq: seq,
            po: String(row[4] || '').trim(), code: code, name: String(row[7] || '').trim(), qty: qty, box: Number(row[10]) || 0, plt: Number(row[11]) || 0,
            so: String(row[12] == null ? '' : row[12]).trim().replace(/\.0$/, '') });
        }
        i = end;
      }
    });
    return out;
  };
  let actual = [], plan = [];
  try { actual = take(getOrCreateContainerTrackSpreadsheet_(), 'actual'); } catch (e) { warn.push('명재완님 출하 파일 읽기 실패: ' + e.message); }
  try { plan = take(SpreadsheetApp.openById(SPREADSHEET_ID), 'plan'); } catch (e) { warn.push('원장 읽기 실패: ' + e.message); }
  // 같은 출하일·항구에 실적이 있으면 실적만 (계획은 버림)
  const pk = r => r.date + '|' + (portKey_(r.port) || String(r.port).replace(/\s+/g, ''));
  const hasAct = {}; actual.forEach(r => { hasAct[pk(r)] = 1; });
  const rows = actual.concat(plan.filter(r => !hasAct[pk(r)]));
  // 인천공장 출고계획
  try {
    readIncheonRows_().forEach((x, i) => {
      if (!(x.qty > 0) || x.date < from || x.date > to) return;
      rows.push({ id: 'inc|' + x.date + '|' + x.so + '|' + x.code + '|' + i, kind: 'inc', date: x.date, port: x.port, cntr: '', unit: x.unit, type: '40FT', seq: 0,
        po: x.po || '', code: x.code, name: x.desc || '', qty: x.qty, box: x.box || 0, plt: x.pal || 0, so: x.so || '' });
    });
  } catch (e) { warn.push('인천 출고계획 읽기 실패: ' + e.message); }
  // 줄마다 부킹
  rows.forEach(r => {
    const b = bkPick_(list, docPortRe_(r.port), r.date, r.kind === 'inc' ? '인천' : '유구').b;
    const e = docEntOf_(r.port); r.ent = e ? e.key : ''; r.entName = e ? e.name : '';
    r.bk = b ? b.bk : ''; r.bkPod = b ? b.pod : ''; r.bkDoc = b ? b.doc : ''; r.bkEtd = b ? (b.lastEtd || b.firstEtd || '') : '';
  });
  return rows.sort((a, c) => a.date.localeCompare(c.date) || String(a.port).localeCompare(String(c.port)) || String(a.cntr || a.unit || '').localeCompare(String(c.cntr || c.unit || '')));
}

/* ═════════ [2026-12-04] 마스터 = 구글시트 "통합 자재마스터" (UnifiedMaster.gs) ═════════
 *  자재 기준정보는 통합 자재마스터 하나에서만 읽는다 (예전 '선적 마스터데이터'·원장 [서류마스터] 탭은 안 읽음 — umImportShipMaster() 로 옮겨 담음)
 *   [국가별] 법인 + 자재코드 줄: 단가(USD) · 수출품명(서류용) · 서류 구분 (그 법인 줄이 없으면 다른 법인 줄의 품명·구분만 빌림)
 *   [품목]   자재코드 줄: CT 입수 · 박스당 N/W · G/W · CBM · 단품 N/W · 단품 G/W · 빈 박스 무게 · 무게 기준(박스/단품)
 *  무게 기준 "단품" → N/W = 수량 × 단품 N/W, G/W = N/W + 박스 수 × 빈 박스 무게 (박스 수 모르면 수량 × 단품 G/W)
 *  어디에도 없는 제품은 [국가별](그 법인)·[품목]에 줄을 자동 추가 → 시트에서 값만 채우면 됨
 */
// 서류 법인(DOC_ENTS key) → 통합 자재마스터 [국가별] 법인 이름 (앞에서부터 먼저 있는 줄)
const DOC_ENT_CORP = { MY: ['말련'], ID: ['인니'], VN: ['베트남'], US_DS: ['미국 방판'], US_RT: ['미국 시판'], US: ['미국 방판', '미국 시판'],
  IN: ['인도'], TH: ['태국'], TW: ['대만'], MN: ['몽골'] };
function docMasterUrl_() {
  try { const ss = umSpreadsheet_(); const sh = ss.getSheetByName(UM_CTRY_TAB); return ss.getUrl() + (sh ? '#gid=' + sh.getSheetId() : ''); } catch (e) { return ''; }
}
/** 마스터 읽기 (entKey = DOC_ENTS key). 반환 { 자재코드: {desc, cat, price, perCt, nw, gw, cbm, unw, ugw, tare, basis} } */
function docMaster_(rows, warn, entKey) {
  const corps = DOC_ENT_CORP[entKey] || DOC_ENT_CORP.MY, corp = corps[0];
  const um = umReadMaster_();
  if (um.error) { warn.unshift(um.error + ' — 품명·단가·무게가 비어 나옵니다.'); return {}; }
  const t = x => x == null ? '' : String(x).trim();
  const num = x => (x === '' || x == null || isNaN(Number(x))) ? null : Number(x);
  const peers = {};
  Object.keys(um.ctry).forEach(k => { const c = k.slice(k.indexOf('|') + 1); (peers[c] = peers[c] || []).push(um.ctry[k]); });
  const m = {}, borrowed = [], addC = [], addI = [], miss = [], seen = {};
  rows.forEach(r => {
    const c = r.code;
    if (seen[c]) return; seen[c] = 1;
    const it = um.items[c] || null;
    let own = null; corps.some(p => (own = um.ctry[p + '|' + c] || null));
    const ps = peers[c] || [], other = ps.find(o => t(o['수출품명(서류용)'])) || ps[0] || null;
    const g = (o, h) => o ? t(o[h]) : '';
    if (!it) addI.push({ '자재코드': c, '품명(KOR)': r.name });
    if (!own) {
      addC.push({ '자재코드': c, '품명(KOR)': g(it, '품명(KOR)') || g(other, '품명(KOR)') || r.name, '품명(ENG)': g(it, '품명(ENG)') || g(other, '품명(ENG)'),
        '대분류': g(it, '대분류') || g(other, '대분류'), '수출품명(서류용)': g(other, '수출품명(서류용)'), '서류 구분': g(other, '서류 구분') });
      if (it || other) borrowed.push(c);
    }
    const p = it || {};
    const rec = {
      desc: g(own, '수출품명(서류용)') || g(it, '수출품명(서류용)') || g(other, '수출품명(서류용)') || g(own, '품명(ENG)') || g(it, '품명(ENG)'),
      cat: (g(own, '서류 구분') || g(other, '서류 구분')).toUpperCase() || docGuessCat_([r.name, g(it, '품명(ENG)'), g(it, '대분류')].join(' ')),
      price: own ? num(own['단가(USD)']) : null,
      perCt: num(p['CT 입수']) || 0, nw: num(p['박스당 N/W(kg)']), gw: num(p['박스당 G/W(kg)']), cbm: num(p['박스당 CBM']),
      unw: num(p['단품 N/W(kg)']), ugw: num(p['단품 G/W(kg)']), tare: num(p['빈 박스 무게(kg)']),
      basis: /단품/.test(t(p['무게 기준'])) ? '단품' : '박스' };
    m[c] = rec;
    if (own && (rec.price == null || (rec.basis === '단품' ? rec.unw == null : (!rec.perCt || rec.nw == null)))) miss.push(c);
  });
  if (addC.length || addI.length) {
    try {
      const ss = umSpreadsheet_(), now = cyYmd_(new Date());
      const cty = UM_CORP_COUNTRY[corp] || corp;
      docUmAppend_(ss.getSheetByName(UM_CTRY_TAB), addC.map(o => Object.assign({ '국가코드': UM_COUNTRY_CODE[cty] || '', '국가': cty, '법인': corp,
        '출처': '서류작성 자동 추가', '수정일': now, '수정자': '서류작성(웹앱)' }, o)));
      docUmAppend_(ss.getSheetByName(UM_ITEM_TAB), addI.map(o => Object.assign({ '수정일': now, '수정자': '서류작성(웹앱)' }, o)));
      umClearCache_();
    } catch (e) { warn.push('통합 자재마스터에 줄 추가 실패: ' + e.message); }
    const fresh = addC.filter(o => borrowed.indexOf(o['자재코드']) === -1).map(o => o['자재코드']);
    if (fresh.length) warn.push('통합 자재마스터에 없는 제품 ' + fresh.length + '개를 [국가별](' + corp + ')·[품목]에 추가했습니다 — 수출품명·단가·CT 입수·무게를 채워 주세요: ' + fresh.join(', '));
  }
  if (borrowed.length) warn.push('통합 자재마스터 [국가별]에 ' + corp + ' 줄이 없어 줄을 추가하고 다른 법인의 품명·구분을 빌렸습니다 — 단가를 채워 주세요: ' + borrowed.join(', '));
  if (miss.length) warn.push('통합 자재마스터(' + corp + ')에 값이 비어 있는 제품: ' + miss.join(', ') + ' (단가 = [국가별], CT 입수·무게 = [품목])');
  return m;
}
/** 통합 자재마스터 탭 맨 아래에 {머리글: 값} 줄 추가 (자재코드는 글자로) */
function docUmAppend_(sh, objs) {
  if (!sh || !objs.length) return;
  const lastCol = sh.getLastColumn(), hdr = sh.getRange(1, 1, 1, lastCol).getValues()[0].map(h => String(h).trim());
  const out = objs.map(o => hdr.map(h => (h in o && o[h] != null ? o[h] : '')));
  const r0 = sh.getLastRow() + 1, ci = hdr.indexOf('자재코드');
  if (ci !== -1) sh.getRange(r0, ci + 1, out.length, 1).setNumberFormat('@');
  sh.getRange(r0, 1, out.length, lastCol).setValues(out);
}
/** 줄 무게: 무게 기준 "단품"이면 수량 × 단품 무게, 아니면 박스 수 × 박스당 무게 */
function docLineW_(qty, ct, m) {
  m = m || {};
  const cbm = docW_(ct, m.cbm, 3);
  if (m.basis === '단품' && m.unw != null) {
    const nw = Math.round(qty * m.unw * 100) / 100;
    const gw = (ct != null && m.tare != null) ? Math.round((nw + ct * m.tare) * 100) / 100
      : m.ugw != null ? Math.round(qty * m.ugw * 100) / 100 : null;
    return { nw: nw, gw: gw, cbm: cbm };
  }
  return { nw: docW_(ct, m.nw, 2), gw: docW_(ct, m.gw, 2), cbm: cbm };
}

/* ───────── 양식 채우기 ───────── */
// IV: E4 인보이스번호 · G4 날짜 · D21 도착지 · A24 선명 · D24 출항일 · 28~37줄 품목(38줄 합계 SUM)
function docFillIv_(sh, d, inv, day) {
  sh.getRange('E4').setValue(inv);
  docFillConsignee_(sh, d);
  sh.getRange('G4').setValue(day(d.invDate));
  sh.getRange('D21').setValue(d.dest);
  sh.getRange('A24').setValue(d.vessel);
  sh.getRange('D24').setValue(day(d.etd));
  const out = docGroupRows_(d.lines, l => ['', '', l.code, l.desc, l.price == null ? '' : l.price, l.qty, ''], cat => ['', '', '', cat, '', '', '']);
  const last = docMakeRoom_(sh, 28, 37, out.length);
  sh.getRange(28, 1, last - 27, 7).clearContent();
  if (out.length) sh.getRange(28, 1, out.length, 7).setValues(out.map(x => x.v));
  out.forEach((x, i) => { if (x.item) sh.getRange(28 + i, 7).setFormula('=F' + (28 + i) + '*E' + (28 + i)); });
}
// PL: 28~37줄 품목 (A CT · B PLT · C PKG · D 코드 · E 품명 · F 수량 · G N/W · H G/W · I CBM), 38줄 합계 SUM
function docFillPl_(sh, d) {
  docFillConsignee_(sh, d);
  const n = x => x == null ? '' : x;
  const out = docGroupRows_(d.lines, l => [n(l.ct), l.plt || '', l.pkg || '', l.code, l.desc, l.qty, n(l.nw), n(l.gw), n(l.cbm)], cat => ['', '', '', '', cat, '', '', '', '']);
  const last = docMakeRoom_(sh, 28, 37, out.length);
  sh.getRange(28, 1, last - 27, 9).clearContent();
  if (out.length) sh.getRange(28, 1, out.length, 9).setValues(out.map(x => x.v));
}
// SR: 8줄부터 컨테이너별 품목 + 컨테이너 소계, 끝에 전체 합계와 "////"
function docFillSr_(sh, d) {
  const n = x => x == null ? '' : x;
  const rows = [], bold = [];
  const tot = [0, 0, 0, 0, 0, 0, 0];
  const add = (acc, it) => { acc[0] += it.qty; acc[1] += it.ct || 0; acc[2] += it.plt || 0; acc[3] += it.pkg || 0; acc[4] += it.nw || 0; acc[5] += it.gw || 0; acc[6] += it.cbm || 0; };
  const fin = a => [a[0], a[1], a[2] || '', a[3] || '', Math.round(a[4] * 100) / 100, Math.round(a[5] * 100) / 100, Math.round(a[6] * 1000) / 1000];
  d.sr.forEach(c => {
    const sub = [0, 0, 0, 0, 0, 0, 0];
    c.items.forEach((it, i) => {
      rows.push([i === 0 ? c.cntr : '', i === 0 ? c.type : '', it.code, it.desc, it.qty, n(it.ct), it.plt || '', it.pkg || '', n(it.nw), n(it.gw), n(it.cbm)]);
      add(sub, it); add(tot, it);
    });
    bold.push(rows.length); rows.push([' ', '', '', ''].concat(fin(sub)));
  });
  bold.push(rows.length); rows.push(['', '', '', ''].concat(fin(tot)));
  rows.push(['///////////////', '', '', '', '', '', '', '', '', '', '']);
  const lastOld = Math.max(sh.getLastRow(), 21);
  const last = docMakeRoom_(sh, 8, lastOld, rows.length);
  sh.getRange(8, 1, last - 7, 11).clearContent().setFontWeight('normal');
  sh.getRange(8, 1, rows.length, 11).setValues(rows);
  bold.forEach(i => sh.getRange(8 + i, 1, 1, 11).setFontWeight('bold'));
}
// PO: 5줄부터 MY PO · KOR SO · DN CODE · DN 항목 · 코드 · 국문 품명 · 수량
function docFillPo_(sh, d) {
  const rows = d.po.map(p => [p.po, p.so, p.dn, p.dnItem, p.code, p.name, p.qty]);
  const lastOld = Math.max(sh.getLastRow(), 12);
  const last = docMakeRoom_(sh, 5, lastOld, rows.length);
  sh.getRange(5, 1, last - 4, 7).clearContent();
  if (rows.length) sh.getRange(5, 1, rows.length, 7).setValues(rows);
}
/** 구분 머리줄 + 품목 줄 */
function docGroupRows_(lines, itemRow, catRow) {
  const out = []; let cur = null;
  lines.forEach(l => {
    if (l.cat !== cur) { cur = l.cat; out.push({ v: catRow(cur || '(구분 미정)'), item: false }); }
    out.push({ v: itemRow(l), item: true });
  });
  return out;
}
/** first~last 줄 안에 need 줄이 들어가도록 (모자라면 last 위에 줄 끼워 넣기 → 아래 SUM 범위도 같이 늘어남). 새 last 반환 */
function docMakeRoom_(sh, first, last, need) {
  const have = last - first + 1;
  if (need > have) { sh.insertRowsBefore(last, need - have); last += need - have; }
  return last;
}

/* ───────── 작은 도움 함수 ───────── */
function docCt_(r, m) {
  if (r.box > 0) return r.box;                               // 출하 파일 박스 수
  if (m && m.perCt > 0) return Math.ceil(r.qty / m.perCt);   // 마스터 CT 입수로 계산
  return null;
}
function docW_(ct, per, dp) {
  if (ct == null || per == null || isNaN(per)) return null;
  const k = Math.pow(10, dp);
  return Math.round(ct * per * k) / k;
}
function docCatIdx_(cat) { const i = DOC_CATS.indexOf(String(cat || '').toUpperCase().replace(/\s+/g, ' ').trim()); return i === -1 ? 99 : i; }
/** 국문/모델명으로 구분 추정 (마스터에 구분이 있으면 그 값) */
function docGuessCat_(name) {
  const s = String(name || '').toUpperCase();
  const air = /^AP-|AIR|공기/.test(s), bidet = /^BA|^BID|비데/.test(s), soft = /연수|SOFTEN/.test(s);
  const filt = /FILTER|필터/.test(s), part = /부품|PART/.test(s);
  const base = air ? 'AIR PURIFIER' : bidet ? 'BIDET' : soft ? 'WATER SOFTENING SYSTEM' : 'WATER FILTRATION APPLIANCE';
  if (filt) return base + ' FILTERS';
  if (part) return base + ' PARTS';
  if (air) return 'AIR PURIFIERS';
  if (bidet) return 'BIDETS';
  if (soft) return 'WATER SOFTENING SYSTEMS';
  if (/^C[HP]|정수/.test(s)) return 'WATER FILTRATION APPLIANCES';
  return '';
}
function docCntrType_(t) {
  const s = String(t || '').toUpperCase();
  if (/^40/.test(s)) return '40FT HQ';
  if (/^20/.test(s)) return '20FT';
  return String(t || '');
}
function docAddDays_(ymd, n) { return cyYmd_(new Date(new Date(ymd + 'T00:00:00+09:00').getTime() + n * 86400000)); }

/** 편집기 확인용: 서류마감이 다가온 첫 부킹(또는 지정 부킹)의 미리보기 로그 — 파일은 안 만듦 */
function debugDocDraft(bk) {
  if (!bk) { const l = getDocCutoffList(); if (!l.length) { Logger.log('서류마감 다가온 부킹 없음'); return; } bk = l[0].bk; }
  const d = getDocDraft(bk);
  Logger.log('부킹 ' + d.bk + ' → 인보이스 ' + d.inv + ' · ' + d.dest + ' · ' + d.vessel + ' · ETD ' + d.etd + ' · 출하일 ' + d.dates.join(','));
  Logger.log('출하 줄: 실적 ' + d.srcCount.actual + ' / 계획 ' + d.srcCount.plan + ' / 인천 ' + d.srcCount.inc);
  d.lines.forEach(l => Logger.log('  IV ' + l.cat + ' | ' + l.code + ' ' + l.desc + ' | 단가 ' + l.price + ' × ' + l.qty + ' | CT ' + l.ct + ' PLT ' + l.plt + ' | N/W ' + l.nw + ' G/W ' + l.gw + ' CBM ' + l.cbm));
  d.sr.forEach(c => Logger.log('  SR ' + c.cntr + ' (' + c.type + ') ' + c.items.map(i => i.code + '×' + i.qty).join(', ')));
  d.po.forEach(p => Logger.log('  PO ' + p.po + ' / ' + p.so + ' / ' + p.code + ' ' + p.qty));
  d.warn.forEach(w => Logger.log('  ⚠ ' + w));
}
