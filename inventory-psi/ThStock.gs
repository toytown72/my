/**
 * 태국 일일재고 탭 — "[태국법인] 일일 재고 현황" 메일(본문 HTML 표)을 Gmail 에서 직접 긁어
 *   날짜별 SKU 스냅샷을 누적 시트에 쌓고, 기준일 KPI·SKU표·추이를 돌려줌.
 *   - 상단 KPI 5개는 SKU 행에서 계산으로 도출(에이징 버킷 합 = 가용재고 = 현재고−예약).
 *   - 누적 시트는 앱이 자동 생성(ScriptProperties 'TH_SHEET_ID').
 *
 *   thSync()      : Gmail 스캔 → 파싱 → 신규 (날짜,모델) 누적. {dates, added, latest}
 *   getThAgg(day) : 기준일 KPI + SKU표 + 추이. day 비우면 최신일.
 *   checkTh()     : 편집기에서 실행 → Gmail 권한 승인 + 최신 메일 파싱 테스트(로그).
 */

var TH_PROP = 'TH_SHEET_ID';
var TH_HEAD = ['asof', 'section', 'rank', 'model', 'mshare', 'current', 'reserved',
               'ado', 'doh', 'b03', 'b46', 'b712', 'b12', 'b23', 'b34', 'b4', 'available', 'aged12'];

/* ── 누적 시트: 없으면 자동 생성 ── */
function thSheet_() {
  var props = PropertiesService.getScriptProperties();
  var id = props.getProperty(TH_PROP), ss = null;
  if (id) { try { ss = SpreadsheetApp.openById(id); } catch (e) { ss = null; } }
  if (!ss) {
    ss = SpreadsheetApp.create(PSI.th.sheetName);
    props.setProperty(TH_PROP, ss.getId());
  }
  var sh = ss.getSheetByName(PSI.th.sheetTab);
  if (!sh) { sh = ss.getSheets()[0]; sh.setName(PSI.th.sheetTab); }
  if (sh.getLastRow() < 1) sh.getRange(1, 1, 1, TH_HEAD.length).setValues([TH_HEAD]);
  return sh;
}

/* ── HTML 유틸 ── */
function thStrip_(s) {
  return String(s == null ? '' : s)
    .replace(/<[^>]*>/g, ' ')
    .replace(/&nbsp;/gi, ' ').replace(/&amp;/gi, '&').replace(/&lt;/gi, '<')
    .replace(/&gt;/gi, '>').replace(/&quot;/gi, '"').replace(/&#39;/gi, "'")
    .replace(/\s+/g, ' ').trim();
}
function thNum_(s) {
  var t = String(s == null ? '' : s).replace(/[,\s]/g, '').replace(/[–—]/g, '');
  if (t === '' || t === '-') return 0;
  var n = parseFloat(t.replace(/[^0-9.\-]/g, ''));
  return isNaN(n) ? 0 : n;
}

/* ── 메일 본문 HTML → {asof, rows[]} ── */
function thParseBody_(html) {
  if (!html) return null;
  var md = html.match(/Data as of\s*(\d{4})-(\d{2})-(\d{2})/);
  var asof = md ? (md[1] + '-' + md[2] + '-' + md[3]) : '';
  var longPos = html.search(/LONG[\s\-]*TAIL/i);   // 이 위치 이후 = 롱테일
  if (longPos < 0) longPos = Infinity;

  var rows = [], trRe = /<tr\b[^>]*>([\s\S]*?)<\/tr>/gi, m;
  while ((m = trRe.exec(html))) {
    var inner = m[1], cells = [], tdRe = /<t[dh]\b[^>]*>([\s\S]*?)<\/t[dh]>/gi, c;
    while ((c = tdRe.exec(inner))) cells.push(thStrip_(c[1]));
    if (cells.length < 14) continue;
    var rk = cells[0].trim();
    if (!/^#?\d+$/.test(rk)) continue;             // 데이터 행만 (#1 …)
    // 14칸: #순위, 모델, M/SHARE, 현재고, 예약, 일평균주문, DOH, 7개 버킷
    var b = cells.slice(7, 14).map(thNum_);
    var avail = b[0] + b[1] + b[2] + b[3] + b[4] + b[5] + b[6];
    var aged12 = b[3] + b[4] + b[5] + b[6];
    rows.push({
      section: m.index < longPos ? 'core' : 'long',
      rank: thNum_(rk), model: cells[1].trim(), mshare: thNum_(cells[2]),
      current: thNum_(cells[3]), reserved: thNum_(cells[4]), ado: thNum_(cells[5]), doh: thNum_(cells[6]),
      b03: b[0], b46: b[1], b712: b[2], b12: b[3], b23: b[4], b34: b[5], b4: b[6],
      available: avail, aged12: aged12
    });
  }
  if (!asof || !rows.length) return null;
  return { asof: asof, rows: rows };
}

/* ── Gmail 스캔 → 누적 ── */
function thSync() {
  var lock = LockService.getScriptLock();
  try { lock.waitLock(20000); } catch (e) {}
  try {
    var sh = thSheet_();
    var last = sh.getLastRow();
    var seen = {};   // "asof||model" 이미 있는 것
    if (last >= 2) {
      var ex = sh.getRange(2, 1, last - 1, 4).getValues();   // asof,section,rank,model
      // ⚠ asof 열은 시트가 Date 로 자동변환 → String(Date)!='2026-11-24' 라 과거엔 중복 거르기가 매번 실패했음.
      //   salesThDay_ 로 'YYYY-MM-DD' 표준화해 신규 키(p.asof)와 형식을 맞춤.
      ex.forEach(function (r) { seen[salesThDay_(r[0]) + '||' + String(r[3])] = 1; });
    }
    var q = 'from:' + PSI.th.sender + ' subject:(' + PSI.th.subject + ') newer_than:' + PSI.th.days + 'd';
    var threads = GmailApp.search(q, 0, 100), add = [];
    threads.forEach(function (t) {
      t.getMessages().forEach(function (msg) {
        var p = thParseBody_(msg.getBody());
        if (!p) return;
        p.rows.forEach(function (r) {
          var key = p.asof + '||' + r.model;
          if (seen[key]) return;
          seen[key] = 1;
          add.push([p.asof, r.section, r.rank, r.model, r.mshare, r.current, r.reserved,
                    r.ado, r.doh, r.b03, r.b46, r.b712, r.b12, r.b23, r.b34, r.b4, r.available, r.aged12]);
        });
      });
    });
    if (add.length) sh.getRange(sh.getLastRow() + 1, 1, add.length, TH_HEAD.length).setValues(add);
    return { added: add.length, dates: thDates_(sh), latest: thLatest_(sh), sheetUrl: sh.getParent().getUrl() };
  } finally {
    try { lock.releaseLock(); } catch (e) {}
  }
}

/* ── 편집기에서 1회: 누적 시트의 중복행 정리 (날짜+모델당 1행, 마지막 값 유지) ──
 *   과거 중복버그로 불어난 행을 제거. 집계는 이미 중복제거하지만, 시트도 깔끔히·가볍게. */
function thDedupe() {
  var lock = LockService.getScriptLock();
  try { lock.waitLock(20000); } catch (e) {}
  try {
    var sh = thSheet_();
    var last = sh.getLastRow();
    if (last < 3) return { before: Math.max(0, last - 1), after: Math.max(0, last - 1), removed: 0 };
    var V = sh.getRange(2, 1, last - 1, TH_HEAD.length).getValues();
    var keep = {}, order = [];   // key=asof||model, 마지막 행이 이김
    V.forEach(function (r) {
      var key = salesThDay_(r[0]) + '||' + String(r[3]);
      if (!(key in keep)) order.push(key);
      keep[key] = r;
    });
    var out = order.map(function (k) {
      var r = keep[k].slice();
      r[0] = salesThDay_(r[0]);   // 날짜를 문자열로 재기록(이후 중복방지 키 일치)
      return r;
    });
    sh.getRange(2, 1, V.length, TH_HEAD.length).clearContent();
    if (out.length) sh.getRange(2, 1, out.length, TH_HEAD.length).setValues(out);
    Logger.log('thDedupe: %s → %s행 (%s 제거)', V.length, out.length, V.length - out.length);
    return { before: V.length, after: out.length, removed: V.length - out.length };
  } finally {
    try { lock.releaseLock(); } catch (e) {}
  }
}

function thDates_(sh) {
  var last = sh.getLastRow(); if (last < 2) return [];
  var col = sh.getRange(2, 1, last - 1, 1).getValues(), set = {};
  col.forEach(function (r) { if (r[0]) set[String(r[0])] = 1; });
  return Object.keys(set).sort();
}
function thLatest_(sh) { var d = thDates_(sh); return d.length ? d[d.length - 1] : ''; }

/* ── 기준일 집계 ── */
function getThAgg(day) {
  var sh = thSheet_();
  var last = sh.getLastRow();
  if (last < 2) return { empty: true, sheetUrl: sh.getParent().getUrl(), dates: [], date: '', kpi: thKpi0_(), skus: [], trend: [] };
  var V = sh.getRange(2, 1, last - 1, TH_HEAD.length).getValues();
  var dates = {}, byDate = {}, seen = {};
  // 날짜는 'YYYY-MM-DD' 표준화 + (날짜,모델) 중복 제거(마지막 값) — 과거 중복누적 버그 방어
  V.forEach(function (r) {
    var d = salesThDay_(r[0]); if (!d) return;
    dates[d] = 1;
    var key = d + '||' + String(r[3]);
    if (seen[key] != null) { byDate[d][seen[key]] = r; return; }
    byDate[d] = byDate[d] || [];
    seen[key] = byDate[d].length;
    byDate[d].push(r);
  });
  var allDates = Object.keys(dates).sort();
  var target = day && dates[day] ? day : allDates[allDates.length - 1];

  // 추이: 날짜별 KPI
  var trend = allDates.map(function (d) { var k = thCalc_(byDate[d]); return { date: d, avail: k.avail, aged: k.aged, agedShare: k.agedShare, slow: k.slow, skus: k.skuN, current: k.current }; });

  // 기준일 SKU 표
  var rows = (byDate[target] || []).slice().sort(function (a, b) { return a[2] - b[2]; });   // rank asc
  var skus = rows.map(function (r) {
    return {
      section: r[1], rank: r[2], model: r[3], mshare: r[4], current: r[5], reserved: r[6],
      ado: r[7], doh: r[8], b03: r[9], b46: r[10], b712: r[11], b12: r[12], b23: r[13], b34: r[14], b4: r[15],
      available: r[16], aged12: r[17]
    };
  });
  return { sheetUrl: sh.getParent().getUrl(), dates: allDates, date: target, kpi: thCalc_(rows), skus: skus, trend: trend };
}

function thKpi0_() { return { avail: 0, current: 0, reserved: 0, aged: 0, agedShare: 0, skusAged: 0, slow: 0, skuN: 0 }; }
function thCalc_(rows) {
  var k = thKpi0_();
  (rows || []).forEach(function (r) {
    var avail = r[16], aged = r[17], doh = r[8];
    k.avail += avail; k.current += r[5]; k.reserved += r[6]; k.aged += aged; k.skuN++;
    if (aged > 0) k.skusAged++;
    if (doh >= 90 && avail > 0 && aged / avail >= 0.3) k.slow++;
  });
  k.agedShare = k.avail ? Math.round(k.aged / k.avail * 1000) / 10 : 0;
  return k;
}

/* ── 편집기에서 실행: Gmail 권한 승인 + 최신 메일 파싱 확인 ── */
function checkTh() {
  var q = 'from:' + PSI.th.sender + ' subject:(' + PSI.th.subject + ') newer_than:' + PSI.th.days + 'd';
  var th = GmailApp.search(q, 0, 3);
  Logger.log('검색어: %s', q);
  Logger.log('찾은 스레드: %s', th.length);
  if (th.length) {
    var msg = th[0].getMessages()[0];
    Logger.log('최신 메일 제목: %s / 받은날: %s', msg.getSubject(), msg.getDate());
    var p = thParseBody_(msg.getBody());
    if (!p) { Logger.log('⚠ 파싱 실패 — 본문 표 구조가 바뀌었을 수 있어요(thParseBody_ 확인).'); }
    else {
      Logger.log('기준일: %s / SKU 행: %s', p.asof, p.rows.length);
      var k = thCalc_(p.rows.map(function (r) {
        return [r.section, r.section, r.rank, r.model, r.mshare, r.current, r.reserved, r.ado, r.doh,
                r.b03, r.b46, r.b712, r.b12, r.b23, r.b34, r.b4, r.available, r.aged12];
      }));
      Logger.log('총 가용재고: %s / 장기재고>12M: %s (%s%%) / 장기보유SKU: %s / 슬로우무빙: %s',
        k.avail, k.aged, k.agedShare, k.skusAged, k.slow);
    }
  }
  var r = thSync();
  Logger.log('누적 결과 — 추가: %s행 / 날짜수: %s / 최신: %s', r.added, r.dates.length, r.latest);
  Logger.log('누적 시트: %s', r.sheetUrl);
}
