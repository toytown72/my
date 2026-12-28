/**
 * PO 검증 탭 — 법인 PO 메일(첨부 xlsx)을 Gmail 에서 긁어, 수불부 재고·출고와 조인해
 *   "PO 반영 후 예상 회전월"이 S&OP 목표(국가×모델)를 넘으면 과다발주로 판정.
 *   첨부 xlsx 파싱은 브라우저(PoApp.html, SheetJS)에서. 서버는 메일·첨부·수불부·판정 담당.
 *
 *   getPoInit(corp)           : 최근 PO 메일 목록 {id,label,date,files}
 *   getPoAttach(corp, msgId)  : 그 메일의 xlsx 첨부 [{name,b64}]
 *   getPoJudge(corp, rows)    : rows=[{code,desc,qty}] → 재고·회전월·목표·판정 표
 *   checkPo()                 : 편집기 실행 → 권한 승인 + 최신 PO 메일·수불부 확인(로그)
 */

function poCfg_(corp) {
  var c = PSI.po && PSI.po.corps[corp];
  if (!c) throw new Error('PO 설정 없는 법인: ' + corp + ' (Code.gs PSI.po.corps)');
  return c;
}

/** 국가 선택 목록 — 설정(보낸사람) 여부 표시 */
function getPoCountries() {
  var corps = PSI.po && PSI.po.corps || {};
  return Object.keys(corps).map(function (k) {
    return { corp: k, configured: !!(corps[k].sender && corps[k].subject) };
  });
}

/** 최근 PO 메일 목록 */
function getPoInit(corp) {
  var c = poCfg_(corp);
  if (!c.sender || !c.subject) {
    return { corp: corp, pos: [], error: corp + ' PO 메일 설정이 아직 없어요(보낸사람·제목 미확인). [⬆ 엑셀 첨부]로 PO 파일을 직접 올려 검증할 수 있어요.' };
  }
  var q = 'from:' + c.sender + ' subject:(' + c.subject + ') has:attachment newer_than:' + (PSI.po.days || 150) + 'd';
  var threads = GmailApp.search(q, 0, 50), list = [];
  threads.forEach(function (t) {
    t.getMessages().forEach(function (msg) {
      var xls = msg.getAttachments().filter(poIsXlsx_);
      if (!xls.length) return;
      list.push({
        id: msg.getId(),
        date: Utilities.formatDate(msg.getDate(), Session.getScriptTimeZone(), 'yyyy-MM-dd'),
        subject: msg.getSubject(),
        files: xls.map(function (a) { return a.getName(); })
      });
    });
  });
  list.sort(function (a, b) { return a.date < b.date ? 1 : a.date > b.date ? -1 : 0; });
  return { corp: corp, pos: list };
}

function poIsXlsx_(a) {
  var n = a.getName().toLowerCase();
  return /\.xlsx?$/.test(n) && a.getSize() > 0;
}

/** PO 메일의 xlsx 첨부 바이트(base64) — 브라우저 SheetJS 파싱용 */
function getPoAttach(corp, msgId) {
  poCfg_(corp);
  var msg = GmailApp.getMessageById(msgId);
  if (!msg) throw new Error('메일을 찾지 못했어요. 새로고침해 주세요.');
  return msg.getAttachments().filter(poIsXlsx_).map(function (a) {
    return { name: a.getName(), b64: Utilities.base64Encode(a.getBytes()) };
  });
}

/** 수불부 최신월 SKU 맵 (코드→{e,t,o,n}) */
function poLedger_(ledgerCorp) {
  var list = listLedgers_(ledgerCorp);
  if (!list || !list.length) return { error: ledgerCorp + ' 수불부를 찾지 못했어요.' };
  var top = list[0], json;
  try { json = getMonth(ledgerCorp, top.id); }
  catch (e) { return { error: '재고·PSI 탭에서 ' + ledgerCorp + '을(를) 한 번 열어 수불부 캐시를 만들어 주세요. (' + e.message + ')' }; }
  var skus; try { skus = JSON.parse(json).skus || []; } catch (e) { return { error: '수불부 요약을 읽지 못했어요.' }; }
  var map = {};
  skus.forEach(function (s) {
    var o = (s.o || []).map(function (v) { return +v || 0; }), n = o.length, sold = 0;
    o.forEach(function (v) { sold += v; });
    var mean = n ? sold / n : 0, cv = null, sigma = null;
    // SKU별 실측 수요 변동성: 월별 출고 표본표준편차 ÷ 평균 (이력 3개월↑·평균>0일 때)
    if (n >= 3 && mean > 0) {
      var ss = 0; o.forEach(function (v) { var d = v - mean; ss += d * d; });
      sigma = Math.sqrt(ss / (n - 1));
      cv = sigma / mean;
      if (cv < 0.05) cv = 0.05; else if (cv > 2) cv = 2;   // 과대/과소 방지
    }
    map[poNorm_(s.c)] = { code: s.c, name: s.n || '', stock: (+s.e || 0) + (+s.t || 0), monthly: mean, cv: cv, sigma: sigma == null ? null : Math.round(sigma), nHist: n };
  });
  return { map: map, name: top.name, ym: top.folderYm, url: top.url };
}

/** 운송중·펜딩PO 요약 읽기 (수출현황 앱이 내보낸 시트) → 제품코드/모델명 정규화 맵 */
function poFlowMaps_(flowCorp) {
  var out = { intransit: {}, pending: {}, asOf: '' };
  if (!flowCorp) return out;
  var sid = PSI.thIntransit && PSI.thIntransit.sheetId;
  if (!sid) return out;
  var ss; try { ss = SpreadsheetApp.openById(sid); } catch (e) { return out; }
  function read(tab, dest) {
    if (!tab) return;
    var sh = ss.getSheetByName(tab); if (!sh) return;
    var vals; try { vals = sh.getDataRange().getValues(); } catch (e) { return; }
    for (var i = 1; i < vals.length; i++) {
      var row = vals[i];
      if (String(row[0]).trim() !== flowCorp) continue;
      var code = poNorm_(row[1]), name = poNorm_(row[2]), qty = +row[3] || 0;
      if (qty <= 0) continue;
      if (code) dest[code] = (dest[code] || 0) + qty;
      if (name && name !== code) dest['N:' + name] = (dest['N:' + name] || 0) + qty;
      if (!out.asOf && row[4]) out.asOf = String(row[4]);
    }
  }
  read(PSI.thIntransit.tab, out.intransit);
  read(PSI.po.pendingTab, out.pending);
  return out;
}
function poFlowGet_(map, code, desc, name) {
  if (!map) return 0;
  var a = poNorm_(code), b = poNorm_(desc), n = poNorm_(name);
  if (a && map[a] != null) return map[a];
  if (b && map[b] != null) return map[b];
  if (n && map['N:' + n] != null) return map['N:' + n];
  return 0;
}

/** PO 판정 — 재고 전개(이번달/다음달/다다음달) + 2027 필달 목표(제품/부품·필터) */
function getPoJudge(corp, rows) {
  var c = poCfg_(corp);
  if (!Array.isArray(rows) || !rows.length) return { error: 'PO 품목을 읽지 못했어요(첨부 파싱 실패).' };
  var led = poLedger_(c.ledgerCorp);
  var warn = '';
  if (led.error) { warn = led.error + ' — PO 품목은 표시하되 재고·회전월은 비워 둬요(수불부 없음).'; led = { map: {}, name: '', ym: '', url: '' }; }
  var flow = poFlowMaps_(c.flowCorp);
  var fillKey = c.fillKey || corp;
  var lag = (c.lead != null ? +c.lead : (PSI.po && PSI.po.inboundLag) || 2);   // 법인 리드(미국=3) 우선

  // 현재고(m0) · 입고 직전달(m1) · 이번 PO 입고달(m2=당월+리드). 판정 목표 = 입고달(m2)의 필달 회전월.
  var now = new Date();
  var m0 = now.getMonth() + 1;
  var mAt = function (add) { return ((m0 - 1 + add) % 12 + 12) % 12 + 1; };
  var m1n = mAt(Math.max(1, lag - 1)), m2n = mAt(lag);   // 입고달 = 당월 + 리드

  var out = [], sum = { items: 0, qty: 0, over: 0, under: 0, nosale: 0, matched: 0, fillHit: 0, intransit: 0, pending: 0 };
  rows.forEach(function (r) {
    var code = r.code || '', desc = r.desc || '', qty = +r.qty || 0;
    if (!qty && !code) return;
    var sku = led.map[poNorm_(code)] || led.map[poNorm_(desc)] || null;
    var name = sku ? sku.name : '';
    var stock = sku ? sku.stock : null, monthly = sku ? sku.monthly : null;
    var cat = r.cat || 'product';
    var intr = poFlowGet_(flow.intransit, code, desc, name);
    var pend = poFlowGet_(flow.pending, code, desc, name);

    // 재고 전개(리드 개월만큼): 매월 −월판매, 1개월째 운송중 도착, 입고달(lag개월째) 펜딩PO+이번PO 도착.
    // s1=입고 직전달, s2=입고달. 리드=2면 기존(당월/다음달/다다음달)과 동일.
    var mo = (monthly > 0) ? monthly : 0;
    var s0 = (stock == null) ? null : stock;
    var s1 = s0, s2 = s0;
    if (s0 == null) { s1 = null; s2 = null; }
    else {
      var sWalk = s0;
      for (var st = 1; st <= lag; st++) {
        sWalk = sWalk - mo + (st === 1 ? intr : 0) + (st === lag ? (pend + qty) : 0);
        if (st === lag - 1) s1 = sWalk;
        if (st === lag) s2 = sWalk;
      }
      if (lag <= 1) s1 = s0;
    }
    var cur = (monthly > 0 && s0 != null) ? s0 / monthly : null;
    var proj = (monthly > 0 && s2 != null) ? s2 / monthly : null;   // 이번 PO 입고 후 예상 회전월

    var t = resolveFillTarget_(fillKey, cat, m2n);
    var verdict;
    if (!sku) verdict = '수불부없음';
    else if (!(monthly > 0)) verdict = '판매없음';
    else if (proj > t.target) verdict = '과다';
    else if (proj < 1.0) verdict = '부족';
    else verdict = '적정';

    sum.items++; sum.qty += qty;
    if (sku) sum.matched++;
    if (t.source.indexOf('필달') === 0) sum.fillHit++;
    if (intr > 0) sum.intransit += intr;
    if (pend > 0) sum.pending += pend;
    if (verdict === '과다') sum.over++;
    else if (verdict === '부족') sum.under++;
    else if (verdict === '판매없음') sum.nosale++;

    out.push({
      code: code, desc: desc, name: name, qty: qty, cat: cat,
      stock: stock, monthly: monthly == null ? null : Math.round(monthly * 10) / 10,
      intransit: intr, pending: pend,
      s0: s0 == null ? null : Math.round(s0), s1: s1 == null ? null : Math.round(s1), s2: s2 == null ? null : Math.round(s2),
      cur: cur == null ? null : Math.round(cur * 10) / 10,
      proj: proj == null ? null : Math.round(proj * 10) / 10,
      target: t.target, targetSrc: t.source, verdict: verdict,
      reason: poReason_(verdict, { qty: qty, s2: s2, monthly: monthly, proj: proj, target: t.target, src: t.source, intr: intr, pend: pend })
    });
  });
  out.sort(function (a, b) {
    var x = String(a.code || ''), y = String(b.code || '');
    return x < y ? -1 : x > y ? 1 : 0;
  });
  return {
    corp: corp, ledger: { name: led.name, ym: led.ym, url: led.url }, warn: warn,
    months: { m0: m0, m1: m1n, m2: m2n }, lag: lag, flowAsOf: flow.asOf,
    summary: sum, rows: out
  };
}

/** 편집기에서 1회: 권한 승인 + 최신 PO 메일·수불부 확인 */
function checkPo() {
  var corp = '태국', c = poCfg_(corp);
  var init = getPoInit(corp);
  Logger.log('PO 메일 %s통 (최근: %s)', init.pos.length, init.pos[0] ? init.pos[0].date + ' ' + init.pos[0].files.join(',') : '-');
  var led = poLedger_(c.ledgerCorp);
  if (led.error) Logger.log('수불부: %s', led.error);
  else Logger.log('수불부 최신: %s (%s) / SKU %s개', led.name, led.ym, Object.keys(led.map).length);
  if (init.pos[0]) {
    var att = getPoAttach(corp, init.pos[0].id);
    Logger.log('첨부: %s', att.map(function (a) { return a.name + ' (' + a.b64.length + 'b64)'; }).join(' / '));
    var rec = getPoRecipients(corp, init.pos[0].id);
    Logger.log('수신자 기본값 — 받는사람: %s / 참조: %s', rec.to, rec.cc || '(없음)');
  }
  // 메일 발송(send_mail) 권한 확인·승인용 — 아무 메일도 보내지 않음, 잔여 발송량만 조회.
  try { Logger.log('메일 발송 권한 OK · 오늘 잔여 발송량: %s통', MailApp.getRemainingDailyQuota()); }
  catch (e) { Logger.log('메일 발송 권한 미승인: %s (이 함수 실행 시 뜨는 승인창에서 허용해 주세요)', e.message); }
}

/* ───────── 비고(판정 사유) ───────── */
function poF1_(n) { return (n == null) ? '-' : (Math.round(n * 10) / 10).toFixed(1); }
function poReason_(verdict, r) {
  var t = r.target, proj = r.proj, monthly = r.monthly, s2 = r.s2;
  var tgt = t + (/기본값/.test(r.src || '') ? '(기본값)' : '');
  var flow = (r.intr ? ' +운송중 ' + Math.round(r.intr) : '') + (r.pend ? ' +펜딩PO ' + Math.round(r.pend) : '');
  var base = '입고달(이번 PO 입고 후) 재고 ' + Math.round(s2 || 0) + ' ÷ 월판매 ' + poF1_(monthly) + flow + '.';
  if (verdict === '과다')
    return '예상 회전월 ' + poF1_(proj) + '개월 > 목표 ' + tgt + '개월 (초과 ' + poF1_(proj - t) + '개월). ' + base;
  if (verdict === '부족')
    return '이번 PO 입고 후에도 예상 회전월 ' + poF1_(proj) + '개월 < 1.0 — 재고 부족 우려. ' + base;
  if (verdict === '적정')
    return '예상 회전월 ' + poF1_(proj) + '개월 (목표 ' + tgt + '개월 이내). ' + base;
  if (verdict === '판매없음')
    return '최근 6개월 출고 실적 0 — 회전월 산정 불가. 수요 확인 필요.';
  if (verdict === '수불부없음')
    return '수불부에서 자재코드 매칭 실패 — 신규/코드 불일치 확인 필요.';
  return '';
}

/* ───────── 메일 발송 ───────── */
function poEmail_(s) {
  var m = String(s || '').match(/<([^>]+)>/);
  var e = (m ? m[1] : String(s || '')).trim();
  return /@/.test(e) ? e : '';
}
function poCleanAddrs_(s) {
  var seen = {}, out = [];
  String(s || '').split(/[,;\s]+/).forEach(function (x) {
    x = x.trim(); if (!/@/.test(x)) return;
    var k = x.toLowerCase(); if (seen[k]) return; seen[k] = 1; out.push(x);
  });
  return out.join(',');
}

/** PO 메일의 보낸사람(→받는사람 기본) + 원래 수신/참조(→참조 기본). 본인 주소는 제외. */
function getPoRecipients(corp, msgId) {
  var c = poCfg_(corp);
  var msg = null; try { msg = GmailApp.getMessageById(msgId); } catch (e) {}
  if (!msg) return { to: c.sender, cc: '' };
  var me = ''; try { me = (Session.getActiveUser().getEmail() || '').toLowerCase(); } catch (e) {}
  var from = poEmail_(msg.getFrom()) || c.sender;
  var seen = {}, cc = [];
  (String(msg.getTo() || '') + ',' + String(msg.getCc() || '')).split(',').forEach(function (p) {
    var e = poEmail_(p); if (!e) return;
    var k = e.toLowerCase();
    if (k === from.toLowerCase() || k === me || seen[k]) return;
    seen[k] = 1; cc.push(e);
  });
  return { to: from, cc: cc.join(', ') };
}

/** 엑셀(클라이언트 SheetJS가 만든 base64) 첨부해 메일 발송. 수신·참조는 화면에서 편집한 값. */
function sendPoMail(corp, to, cc, subject, body, filename, b64) {
  poCfg_(corp);
  to = poCleanAddrs_(to);
  cc = poCleanAddrs_(cc);
  if (!to) return { error: '받는사람(이메일)이 없어요. 주소를 확인해 주세요.' };
  var opts = { name: 'SCM PO 적정성 점검' };
  if (cc) opts.cc = cc;
  if (body) opts.htmlBody = String(body).replace(/\n/g, '<br>');
  if (b64 && filename) {
    opts.attachments = [Utilities.newBlob(
      Utilities.base64Decode(b64),
      'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
      filename)];
  }
  MailApp.sendEmail(to, subject || 'PO 적정성 점검', String(body || '').replace(/<[^>]+>/g, ''), opts);
  return { ok: true, to: to, cc: cc };
}
