/**
 * FedEx 미납 관리 탭 (SCM Workbench) — 서버 코드
 * 데이터 시트: FedEx관련 (FX_ID)
 *   미납장부    : 청구서번호 1행 = 1건, 상태·안내 이력 누적 (지워지지 않음)
 *   월별내역    : 업로드할 때마다 그 달 청구서 목록을 쌓음 (같은 달 재업로드 시 그 달만 교체)
 *   담당자마스터 : 담당자 영문명 → 한글명 / 이메일 / 참조(CC)
 *   업로드이력 · 발송이력 · 설정 · 월별현황(수식)
 */
var FX_ID = '11FyL1IMTdSDHHJeDDCIgI2pk_4Zltr8NuAM8RqsspJA';
var FX_SH = { LED: '미납장부', MON: '월별내역', MAS: '담당자마스터', UP: '업로드이력', LOG: '발송이력', CFG: '설정' };
// 미납장부 열 번호 (0부터)
var FXL = { INV: 0, ST: 1, TYPE: 2, DATE: 3, DUE: 4, AMT: 5, PARTY: 6, SC: 7, SN: 8, CC: 9, CN: 10,
  ENG: 11, KOR: 12, MAIL: 13, FIRST: 14, LAST: 15, PAID: 16, SENT: 17, CNT: 18, NOTE: 19 };
var FX_NCOL = 20;
var FX_STATUS = ['미납', '확인중', '결제완료', '안내제외'];

// ---------- 공통 ----------
function fxSS_() { return SpreadsheetApp.openById(FX_ID); }
function fxSh_(n) { var s = fxSS_().getSheetByName(n); if (!s) throw new Error('시트 없음: ' + n); return s; }
function fxTz_() { return Session.getScriptTimeZone() || 'Asia/Seoul'; }
function fxNow_() { return Utilities.formatDate(new Date(), fxTz_(), 'yyyy-MM-dd HH:mm'); }
function fxToday_() { return Utilities.formatDate(new Date(), fxTz_(), 'yyyy-MM-dd'); }
function fxStr_(v) { return v instanceof Date ? Utilities.formatDate(v, fxTz_(), 'yyyy-MM-dd') : String(v == null ? '' : v).trim(); }
function fxMon_(v) { // 2026-06 형태로 통일 (시트가 날짜로 바꿔도 처리)
  if (v instanceof Date) return Utilities.formatDate(v, fxTz_(), 'yyyy-MM');
  var m = String(v || '').match(/(\d{4})\D?(\d{1,2})/);
  return m ? m[1] + '-' + ('0' + m[2]).slice(-2) : String(v || '').trim();
}
function fxInv_(v) { return String(v == null ? '' : v).trim().replace(/\.0+$/, ''); }
function fxNum_(v) { if (typeof v === 'number') return v; var n = Number(String(v || '').replace(/[^0-9.\-]/g, '')); return isNaN(n) ? 0 : n; }
// 담당자 이름 키: 대문자 + 호칭 제거 + 단어 정렬 (YOUNGJAE LEE = LEE YOUNGJAE)
function fxKey_(s) {
  return String(s || '').toUpperCase().replace(/^(MR|MS|MRS|EN)\.?\s+/, '')
    .split(/[^A-Z0-9]+/).filter(String).sort().join('');
}
// 한국 쪽 담당자를 우선 선택 (없으면 요금 청구 대상 기준)
function fxPick_(party, sc, sn, cc, cn) {
  sc = String(sc).trim(); cc = String(cc).trim();
  if (sc === 'KR' && cc !== 'KR') return String(sn).trim();
  if (cc === 'KR' && sc !== 'KR') return String(cn).trim();
  if (String(party).indexOf('수취인') !== -1) return String(cn).trim();
  return String(sn || cn).trim();
}
function fxDate_(v) { // 07-Jul-2026 / 2026-07-07 / Date → 2026-07-07
  if (v instanceof Date) return Utilities.formatDate(v, fxTz_(), 'yyyy-MM-dd');
  var s = String(v || '').trim(), M = { JAN: 1, FEB: 2, MAR: 3, APR: 4, MAY: 5, JUN: 6, JUL: 7, AUG: 8, SEP: 9, OCT: 10, NOV: 11, DEC: 12 };
  var a = s.match(/^(\d{1,2})-([A-Za-z]{3})-(\d{2,4})$/);
  if (a) { var y = a[3].length === 2 ? '20' + a[3] : a[3]; return y + '-' + ('0' + M[a[2].toUpperCase()]).slice(-2) + '-' + ('0' + a[1]).slice(-2); }
  var b = s.match(/^(\d{4})[.\-\/](\d{1,2})[.\-\/](\d{1,2})/);
  if (b) return b[1] + '-' + ('0' + b[2]).slice(-2) + '-' + ('0' + b[3]).slice(-2);
  var c = s.match(/^(\d{1,2})\/(\d{1,2})\/(\d{2,4})$/); // 7/7/26 (미국식)
  if (c) { var yy = c[3].length === 2 ? '20' + c[3] : c[3]; return yy + '-' + ('0' + c[1]).slice(-2) + '-' + ('0' + c[2]).slice(-2); }
  return s;
}
function fxRows_(name) { var v = fxSh_(name).getDataRange().getValues(); return v.slice(1); }

function fxReadLedger_() {
  var rows = fxRows_(FX_SH.LED).filter(function (r) { return fxInv_(r[FXL.INV]); });
  rows.forEach(function (r) {
    while (r.length < FX_NCOL) r.push('');
    r[FXL.INV] = fxInv_(r[FXL.INV]);
    [FXL.DATE, FXL.DUE, FXL.PAID, FXL.SENT].forEach(function (i) { r[i] = fxDate_(r[i]); });
    r[FXL.FIRST] = fxMon_(r[FXL.FIRST]); r[FXL.LAST] = fxMon_(r[FXL.LAST]);
    r[FXL.AMT] = fxNum_(r[FXL.AMT]); r[FXL.CNT] = fxNum_(r[FXL.CNT]);
    r[FXL.ST] = String(r[FXL.ST] || '미납').trim();
  });
  var idx = {}; rows.forEach(function (r, i) { idx[r[FXL.INV]] = i; });
  return { rows: rows, idx: idx };
}
function fxWriteLedger_(led) {
  var sh = fxSh_(FX_SH.LED), n = led.rows.length;
  if (sh.getLastRow() > 1) sh.getRange(2, 1, sh.getLastRow() - 1, FX_NCOL).clearContent();
  if (n) {
    sh.getRange(2, FXL.INV + 1, n, 1).setNumberFormat('@');
    sh.getRange(2, FXL.FIRST + 1, n, 2).setNumberFormat('@');
    sh.getRange(2, 1, n, FX_NCOL).setValues(led.rows.map(function (r) { return r.slice(0, FX_NCOL); }));
    sh.getRange(2, FXL.AMT + 1, n, 1).setNumberFormat('#,##0');
    sh.getRange(2, FXL.ST + 1, n, 1).setDataValidation(
      SpreadsheetApp.newDataValidation().requireValueInList(FX_STATUS, true).build());
  }
}
function fxReadMaster_() {
  var map = {};
  fxRows_(FX_SH.MAS).forEach(function (r, i) {
    var k = fxKey_(r[0]); if (!k) return;
    if (!map[k] || (!map[k].email && String(r[2]).trim()))
      map[k] = { row: i + 2, eng: String(r[0]).trim(), kor: String(r[1]).trim(), email: String(r[2]).trim(), cc: String(r[3] || '').trim(), note: String(r[4] || '').trim() };
  });
  return map;
}
function fxCfg_() {
  var c = {};
  fxRows_(FX_SH.CFG).forEach(function (r) { if (r[0]) c[String(r[0]).trim()] = String(r[1] == null ? '' : r[1]).trim(); });
  var me = Session.getEffectiveUser().getEmail();
  return {
    name: c['발신자명'] || '이한상', dept: c['부서'] || '', tel: c['전화'] || '', mobile: c['휴대폰'] || '',
    email: c['서명 이메일'] || me, addr: c['주소'] || '', me: c['나에게 보내기 주소'] || me,
    cc: c['참조(CC)'] || '', subject: c['메일 제목'] || '[안내] FedEx 항공 특송 미납 청구 내역 확인 요청 ({건수}건)'
  };
}

// ---------- 화면 데이터 ----------
function fxGetData() {
  var led = fxReadLedger_(), mas = fxReadMaster_();
  var mon = fxRows_(FX_SH.MON).filter(function (r) { return fxInv_(r[1]); });
  var monthInv = {}; // 월 → 청구서 목록
  mon.forEach(function (r) { var m = fxMon_(r[0]); (monthInv[m] = monthInv[m] || []).push(fxInv_(r[1])); });
  var ups = fxRows_(FX_SH.UP).filter(function (r) { return r[0]; }).map(function (r) {
    return { month: fxMon_(r[0]), at: fxStr_(r[1]), file: fxStr_(r[2]), total: fxNum_(r[3]), added: fxNum_(r[4]) };
  });
  var logs = fxRows_(FX_SH.LOG).filter(function (r) { return r[0]; }).slice(-30).reverse().map(function (r) {
    return { at: fxStr_(r[0]), month: fxMon_(r[1]), type: fxStr_(r[2]), to: fxStr_(r[3]), kor: fxStr_(r[4]), cnt: fxNum_(r[6]), amt: fxNum_(r[7]), result: fxStr_(r[8]) };
  });
  return {
    ledger: led.rows.map(fxRowObj_),
    months: Object.keys(monthInv).sort().reverse(),
    monthInv: monthInv,
    uploads: ups,
    master: Object.keys(mas).map(function (k) { var m = mas[k]; return { eng: m.eng, kor: m.kor, email: m.email, cc: m.cc, note: m.note }; })
      .sort(function (a, b) { return (a.email ? 1 : 0) - (b.email ? 1 : 0) || a.kor.localeCompare(b.kor); }),
    logs: logs,
    cfg: fxCfg_(),
    sheetUrl: 'https://docs.google.com/spreadsheets/d/' + FX_ID + '/edit'
  };
}
function fxRowObj_(r) {
  return { inv: r[FXL.INV], st: r[FXL.ST], type: fxStr_(r[FXL.TYPE]), date: r[FXL.DATE], due: r[FXL.DUE], amt: r[FXL.AMT],
    party: fxStr_(r[FXL.PARTY]), eng: fxStr_(r[FXL.ENG]), kor: fxStr_(r[FXL.KOR]), email: fxStr_(r[FXL.MAIL]),
    first: r[FXL.FIRST], last: r[FXL.LAST], paid: r[FXL.PAID], sent: r[FXL.SENT], cnt: r[FXL.CNT], note: fxStr_(r[FXL.NOTE]) };
}

// ---------- 업로드 ----------
// items: 화면에서 엑셀/CSV를 읽어 필요한 열만 보낸 배열
//   [{type, inv, date, due, amt, party, sc, sn, cc, cn}]
// dryRun=true 이면 저장하지 않고 요약만 돌려줌
function fxUpload(month, fileName, items, dryRun) {
  month = fxMon_(month);
  if (!/^\d{4}-\d{2}$/.test(month)) throw new Error('업로드 월 형식이 잘못되었습니다: ' + month);
  var lock = LockService.getScriptLock(); lock.waitLock(30000);
  try {
    var led = fxReadLedger_(), mas = fxReadMaster_();
    var seen = {}, list = [];
    items.forEach(function (it) { var k = fxInv_(it.inv); if (k && !seen[k]) { seen[k] = true; it.inv = k; list.push(it); } });

    var added = 0, existing = 0, newPeople = [], today = fxToday_();
    list.forEach(function (it) {
      var eng = fxPick_(it.party, it.sc, it.sn, it.cc, it.cn), k = fxKey_(eng);
      if (k && !mas[k]) {
        var guess = '';
        if (!dryRun) { try { guess = LanguageApp.translate(eng, 'en', 'ko'); } catch (e) { guess = ''; } }
        mas[k] = { eng: eng, kor: guess, email: '', cc: '', note: '신규 - 한글명/이메일 확인', isNew: true };
        newPeople.push(eng);
      }
      var m = mas[k] || {};
      var i = led.idx[it.inv];
      if (i === undefined) {
        added++;
        led.idx[it.inv] = led.rows.length;
        led.rows.push([it.inv, '미납', it.type, fxDate_(it.date), fxDate_(it.due), fxNum_(it.amt), it.party, it.sc, it.sn, it.cc, it.cn,
          eng, m.kor || '', m.email || '', month, month, '', '', 0, '']);
      } else {
        existing++;
        var r = led.rows[i];
        r[FXL.LAST] = month > r[FXL.LAST] ? month : r[FXL.LAST];
        if (it.due) r[FXL.DUE] = fxDate_(it.due);
        if (!r[FXL.KOR] && m.kor) r[FXL.KOR] = m.kor;
        if (!r[FXL.MAIL] && m.email) r[FXL.MAIL] = m.email;
      }
    });
    var noMail = list.filter(function (it) { var r = led.rows[led.idx[it.inv]]; return r[FXL.ST] === '미납' && String(r[FXL.MAIL]).indexOf('@') === -1; }).length;
    var already = fxRows_(FX_SH.MON).some(function (r) { return fxMon_(r[0]) === month; });
    var res = { month: month, total: list.length, added: added, existing: existing, newPeople: newPeople, noMail: noMail, replaceMonth: already };
    if (dryRun) return res;

    // 1) 미납장부
    fxWriteLedger_(led);
    // 2) 담당자마스터 신규 추가
    var masSh = fxSh_(FX_SH.MAS);
    Object.keys(mas).forEach(function (k) { var x = mas[k]; if (x.isNew) masSh.appendRow([x.eng, x.kor, '', '', x.note]); });
    // 3) 월별내역: 같은 달은 교체
    var monSh = fxSh_(FX_SH.MON), monAll = fxRows_(FX_SH.MON).filter(function (r) { return fxInv_(r[1]) && fxMon_(r[0]) !== month; });
    list.forEach(function (it) {
      var r = led.rows[led.idx[it.inv]];
      monAll.push([month, it.inv, r[FXL.ST], r[FXL.TYPE], r[FXL.DATE], r[FXL.AMT], r[FXL.ENG], r[FXL.KOR], r[FXL.MAIL]]);
    });
    monAll = monAll.map(function (r) { r[0] = fxMon_(r[0]); r[1] = fxInv_(r[1]); return r; });
    if (monSh.getLastRow() > 1) monSh.getRange(2, 1, monSh.getLastRow() - 1, 9).clearContent();
    if (monAll.length) {
      monSh.getRange(2, 1, monAll.length, 2).setNumberFormat('@');
      monSh.getRange(2, 1, monAll.length, 9).setValues(monAll);
    }
    // 4) 업로드이력
    var upSh = fxSh_(FX_SH.UP), ups = fxRows_(FX_SH.UP).filter(function (r) { return r[0] && fxMon_(r[0]) !== month; })
      .map(function (r) { r[0] = fxMon_(r[0]); return r.slice(0, 8); });
    ups.push([month, fxNow_(), fileName || '', list.length, added, '', existing, Session.getEffectiveUser().getEmail()]);
    ups.sort(function (a, b) { return a[0] < b[0] ? -1 : 1; });
    if (upSh.getLastRow() > 1) upSh.getRange(2, 1, upSh.getLastRow() - 1, 8).clearContent();
    upSh.getRange(2, 1, ups.length, 1).setNumberFormat('@');
    upSh.getRange(2, 1, ups.length, 8).setValues(ups);
    return res;
  } finally { lock.releaseLock(); }
}

// ---------- 메일 초안 ----------
// month: 업로드 월. 그 달 파일에 있던 청구서 중 현재 상태가 '미납'인 건을 이메일별로 묶음
function fxDrafts(month) {
  month = fxMon_(month);
  var led = fxReadLedger_(), mas = fxReadMaster_(), cfg = fxCfg_();
  var invs = {};
  fxRows_(FX_SH.MON).forEach(function (r) { if (fxMon_(r[0]) === month) invs[fxInv_(r[1])] = true; });
  var groups = {}, noMail = [];
  led.rows.forEach(function (r) {
    if (!invs[r[FXL.INV]] || r[FXL.ST] !== '미납') return;
    var mail = String(r[FXL.MAIL]).trim();
    if (mail.indexOf('@') === -1) { noMail.push(fxRowObj_(r)); return; }
    var g = mail.toLowerCase().replace(/\s+/g, '');
    if (!groups[g]) groups[g] = { key: g, email: mail, names: [], cc: [], items: [] };
    var G = groups[g];
    if (r[FXL.KOR] && G.names.indexOf(r[FXL.KOR]) === -1) G.names.push(r[FXL.KOR]);
    var m = mas[fxKey_(r[FXL.ENG])];
    if (m && m.cc && G.cc.indexOf(m.cc) === -1) G.cc.push(m.cc);
    G.items.push(r);
  });
  var list = Object.keys(groups).map(function (k) {
    var G = groups[k], total = G.items.reduce(function (s, r) { return s + fxNum_(r[FXL.AMT]); }, 0);
    var lastSent = G.items.map(function (r) { return r[FXL.SENT]; }).filter(String).sort().pop() || '';
    return { key: G.key, email: G.email, names: G.names.join(', ') || '담당자', cc: fxCcList_(cfg.cc, G.cc.join(',')),
      count: G.items.length, total: total, lastSent: lastSent,
      invs: G.items.map(function (r) { return r[FXL.INV]; }),
      subject: fxSubject_(cfg, G.items.length), html: fxMailHtml_(cfg, G.names.join(', ') || '담당자', G.items) };
  }).sort(function (a, b) { return a.names.localeCompare(b.names); });
  return { month: month, drafts: list, noMail: noMail, me: cfg.me };
}
function fxSubject_(cfg, n) { return cfg.subject.replace('{건수}', n); }
function fxCcList_(a, b) {
  var seen = {}, out = [];
  (String(a || '') + ',' + String(b || '')).split(/[,;\s]+/).forEach(function (x) { x = x.trim(); if (x.indexOf('@') > 0 && !seen[x.toLowerCase()]) { seen[x.toLowerCase()] = true; out.push(x); } });
  return out.join(',');
}
function fxWon_(n) { n = Math.round(fxNum_(n)); var neg = n < 0, t = String(Math.abs(n)).replace(/\B(?=(\d{3})+(?!\d))/g, ','); return (neg ? '-' : '') + t; }
function fxEsc_(s) { return String(s == null ? '' : s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;'); }
function fxMailHtml_(cfg, names, items) {
  var total = 0;
  var rows = items.map(function (r) {
    var amt = fxNum_(r[FXL.AMT]); total += amt;
    return "<tr><td style='padding:8px;border-bottom:1px solid #E5E7EB;color:#555'>" + fxEsc_(r[FXL.TYPE]) + "</td>" +
      "<td style='padding:8px;border-bottom:1px solid #E5E7EB;color:#0B4DA2;font-weight:bold'>" + fxEsc_(r[FXL.INV]) + "</td>" +
      "<td style='padding:8px;border-bottom:1px solid #E5E7EB;color:#555'>" + fxEsc_(r[FXL.DATE]) + "</td>" +
      "<td style='padding:8px;border-bottom:1px solid #E5E7EB;color:#555'>" + fxEsc_(r[FXL.DUE] || '-') + "</td>" +
      "<td style='padding:8px;border-bottom:1px solid #E5E7EB;text-align:right;font-weight:bold;color:#B45309'>" + fxWon_(amt) + " 원</td></tr>";
  }).join('');
  var contact = [cfg.tel ? 'T : ' + fxEsc_(cfg.tel) : '', cfg.mobile ? 'M : ' + fxEsc_(cfg.mobile) : '',
    cfg.email ? "E : <a href='mailto:" + fxEsc_(cfg.email) + "' style='color:#0B4DA2;text-decoration:none'>" + fxEsc_(cfg.email) + "</a>" : '']
    .filter(String).join(' &nbsp; ');
  return "<div style='font-family:\"맑은 고딕\",Malgun Gothic,sans-serif;max-width:680px;line-height:1.6;color:#333;border:1px solid #e0e0e0;padding:24px;border-radius:8px'>" +
    "<h3 style='color:#1F3A5F;border-bottom:2px solid #0B4DA2;padding-bottom:10px;margin-top:0'>✈️ FedEx 항공 특송 미납 청구 안내</h3>" +
    "<p style='font-size:15px'><strong>" + fxEsc_(names) + " 님</strong>, 안녕하세요.</p>" +
    "<p style='font-size:14px;color:#555'>업무에 노고가 많으십니다.<br>FedEx 청구 내역 확인 결과, 담당하신 건 중 아래 <strong>총 " + items.length +
    "건</strong>이 미납 상태로 확인되어 안내드립니다.</p>" +
    "<table style='width:100%;border-collapse:collapse;margin:18px 0;font-size:13.5px;text-align:left'>" +
    "<tr style='background:#0B4DA2;color:#fff'><th style='padding:8px'>청구서 유형</th><th style='padding:8px'>청구서 번호</th><th style='padding:8px'>청구 날짜</th><th style='padding:8px'>결제 기한</th><th style='padding:8px;text-align:right'>금액</th></tr>" +
    rows +
    "<tr style='background:#FFF4CC'><td colspan='4' style='padding:8px;font-weight:bold'>합계</td><td style='padding:8px;text-align:right;font-weight:bold'>" + fxWon_(total) + " 원</td></tr></table>" +
    "<p style='font-size:14px;color:#555'>결제 기한 전에 정산 절차를 진행해 주시기 바랍니다.<br>이미 처리하셨거나 문의 사항이 있으시면 본 메일로 회신 부탁드립니다.</p>" +
    "<p style='font-size:14px;color:#555'>감사합니다.</p>" +
    "<div style='border-top:1px solid #e2e8f0;padding-top:14px;font-size:12px;color:#4b5563'>" +
    "<p style='margin:0 0 4px;font-size:13px;color:#1f2937'><strong>" + fxEsc_(cfg.name) + "</strong>" + (cfg.dept ? " ㅣ " + fxEsc_(cfg.dept) : '') + "</p>" +
    (contact ? "<p style='margin:0 0 4px'>" + contact + "</p>" : '') +
    (cfg.addr ? "<p style='margin:0;color:#6b7280'>A : " + fxEsc_(cfg.addr) + "</p>" : '') + "</div></div>";
}

// ---------- 발송 ----------
// mode: 'send' = 실제 담당자에게 / 'me' = 나에게(확인용)
// keys: 보낼 초안의 key 목록 (개별 발송이면 1개, 단체 발송이면 여러 개)
function fxSend(month, keys, mode) {
  var lock = LockService.getScriptLock(); lock.waitLock(30000);
  try {
    var d = fxDrafts(month), cfg = fxCfg_(), want = {}, me = Session.getEffectiveUser().getEmail();
    keys.forEach(function (k) { want[k] = true; });
    var targets = d.drafts.filter(function (g) { return want[g.key]; });
    if (!targets.length) throw new Error('보낼 초안이 없습니다. 화면을 새로고침해 주세요.');
    var led = fxReadLedger_(), logSh = fxSh_(FX_SH.LOG), today = fxToday_(), ok = 0, fail = [];
    targets.forEach(function (g) {
      try {
        if (mode === 'me') {
          var note = "<div style='font-family:sans-serif;font-size:12px;background:#F5F7FA;border:1px dashed #9AA8B8;padding:8px 12px;margin-bottom:12px;color:#555'>" +
            "[확인용] 실제 수신자: <b>" + fxEsc_(g.email) + "</b>" + (g.cc ? " / 참조: " + fxEsc_(g.cc) : '') + "</div>";
          GmailApp.sendEmail(cfg.me, '[확인용] ' + g.subject, '', { htmlBody: note + g.html, name: cfg.name });
        } else {
          var opt = { htmlBody: g.html, name: cfg.name };
          if (g.cc) opt.cc = g.cc;
          GmailApp.sendEmail(g.email, g.subject, '', opt);
          g.invs.forEach(function (inv) {
            var i = led.idx[inv]; if (i === undefined) return;
            led.rows[i][FXL.SENT] = today; led.rows[i][FXL.CNT] = fxNum_(led.rows[i][FXL.CNT]) + 1;
          });
        }
        ok++;
        logSh.appendRow([fxNow_(), d.month, mode === 'me' ? '나에게(확인용)' : (keys.length > 1 ? '단체' : '개별'),
          mode === 'me' ? cfg.me : g.email, g.names, g.invs.join(', '), g.count, g.total, '성공', me]);
      } catch (e) {
        fail.push(g.names + ': ' + e.message);
        logSh.appendRow([fxNow_(), d.month, mode === 'me' ? '나에게(확인용)' : '발송', g.email, g.names, g.invs.join(', '), g.count, g.total, '실패: ' + e.message, me]);
      }
    });
    if (mode !== 'me') fxWriteLedger_(led);
    return { ok: ok, fail: fail, to: mode === 'me' ? cfg.me : '' };
  } finally { lock.releaseLock(); }
}

// ---------- 미납 관리 ----------
function fxSetStatus(invs, status, note) {
  if (FX_STATUS.indexOf(status) === -1) throw new Error('상태 값 오류: ' + status);
  var led = fxReadLedger_(), n = 0, today = fxToday_();
  invs.forEach(function (inv) {
    var i = led.idx[fxInv_(inv)]; if (i === undefined) return;
    var r = led.rows[i];
    r[FXL.ST] = status;
    r[FXL.PAID] = status === '결제완료' ? (r[FXL.PAID] || today) : '';
    if (note) r[FXL.NOTE] = (r[FXL.NOTE] ? r[FXL.NOTE] + ' / ' : '') + note;
    n++;
  });
  fxWriteLedger_(led);
  return n;
}

// ---------- 담당자 ----------
// 저장하면 장부에서 같은 담당자의 이메일 없는 건(미납/확인중)도 함께 채움
function fxSaveMaster(eng, kor, email, cc) {
  var k = fxKey_(eng); if (!k) throw new Error('영문명이 비었습니다.');
  var sh = fxSh_(FX_SH.MAS), mas = fxReadMaster_(), m = mas[k];
  if (m) sh.getRange(m.row, 2, 1, 4).setValues([[kor, email, cc || '', email ? '' : m.note]]);
  else sh.appendRow([eng, kor, email, cc || '', '']);
  var led = fxReadLedger_(), n = 0;
  led.rows.forEach(function (r) {
    if (fxKey_(r[FXL.ENG]) !== k || r[FXL.ST] === '결제완료') return;
    if (kor) r[FXL.KOR] = kor;
    if (email) { r[FXL.MAIL] = email; n++; }
  });
  fxWriteLedger_(led);
  return n;
}
