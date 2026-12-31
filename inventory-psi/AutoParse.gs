/* ═══════════════════════════════════════════════════════════════
 * AutoParse.gs — 서버 월간 자동 파싱 (브라우저 없이 수불부 요약을 미리 저장)
 *
 *   수불부 파싱은 원래 브라우저(Parse.html·SheetJS)에서만 돌았다. 그래서 요약 캐시를
 *   만들려면 누군가 재고·PSI 탭을 한 번 열어야 했고, 파서 버전을 올리면 다시 열어야 했다.
 *
 *   여기서는 Apps Script 서버가 직접 파싱한다:
 *     ① 수불부 xlsx → Drive API 로 임시 구글시트로 변환
 *     ② 상세시트 getValues() 2D 배열을 Parse.html 과 동일 로직(SP)으로 파싱
 *     ③ saveMonth 로 캐시 시트에 저장 → 판매현황·재고·PSI 가 바로 읽음 (브라우저 불필요)
 *     ④ 임시 시트 삭제
 *   일간 시간 트리거(psiAutoParse)가 '아직 캐시 안 된(새 달·수정·파서버전)' 파일만 처리.
 *   수불부는 한 달에 한 번 들어오므로 평소엔 할 일이 거의 없다.
 *
 *   SP 는 Parse.html 의 P 를 서버로 이식한 것. 유일한 차이:
 *     - SheetJS raw:true 는 날짜를 serial 숫자로 주지만, SpreadsheetApp getValues() 는 Date 객체로 준다.
 *       → cellYm_ 가 Date·serial·문자열 월표기를 모두 처리.
 *     - XLSX.read(base64) → Drive 변환 + getValues().
 *   파싱 로직(열 찾기·분류·집계)은 Parse.html 과 동일하게 유지할 것. Parse.html 을 고치면 여기도 맞춰야 한다.
 *
 *   ■ 설치:
 *     1) 편집기 서비스에 "Drive API"(고급 서비스, v3) 가 추가돼 있어야 한다(보통 이미 추가됨).
 *     2) appsscript.json 의 oauthScopes 에 .../auth/drive.file 이 있어야 한다(drive.readonly 와 함께).
 *        수불부는 drive.readonly 로 읽고, 변환 임시시트는 drive.file(앱이 만든 파일)로 생성·삭제한다.
 *     3) psiAutoParse() 수동 실행 → (스코프가 바뀌었으면) 1회 승인창 → 승인 → 저장.
 *     4) installPsiAutoParse() 로 매일 1회 트리거 생성.
 *   xlsx→시트 변환은 Drive 고급서비스 v3 의 Drive.Files.create 로 한다
 *   (대상 mimeType=google-apps.spreadsheet + xlsx 업로드 → 자동 변환), 임시시트는 즉시 삭제.
 * ═══════════════════════════════════════════════════════════════ */

var SP = (function () {
  var MON = ['JAN', 'FEB', 'MAR', 'APR', 'MAY', 'JUN', 'JUL', 'AUG', 'SEP', 'OCT', 'NOV', 'DEC'];
  var DETAIL_SHEET = /상세\s*(?:재고\s*)?수불|inventory\s*report\s*detail|stock\s*details/i;
  var GOAL_SHEET = /판매\s*계획\s*점검|sales\s*planning\s*review/i;
  var STOCK_SHEET = /재고\s*현황|stock\s*status/i;
  var CODE_RE = /^\d{5,18}(?:_[A-Z0-9]+)?$/i;

  function num(v) { if (v == null) return 0; if (typeof v === 'number') return isFinite(v) ? v : 0; if (v instanceof Date) return 0; var s = String(v).replace(/[,\s%]/g, ''); if (s === '' || s === '-') return 0; var n = +s; return isNaN(n) ? 0 : n; }
  function norm(s) { if (s instanceof Date) return ymOfDate_(s); return String(s == null ? '' : s).replace(/\s+/g, ' ').trim(); }
  function ym(y, m) { return y + '-' + ('0' + m).slice(-2); }
  function ymOfDate_(d) { return ym(d.getFullYear(), d.getMonth() + 1); }
  function addM(s, k) { var y = +s.slice(0, 4), m = +s.slice(5, 7) - 1 + k; y += Math.floor(m / 12); m = ((m % 12) + 12) % 12; return ym(y, m + 1); }

  /** 셀 값이 날짜(Date 객체 또는 엑셀 serial)면 'YYYY-MM', 아니면 null */
  function cellYm_(v) {
    if (v instanceof Date) return ymOfDate_(v);
    if (typeof v === 'number' && v > 30000 && v < 90000) {   // 엑셀 serial (혹시 변환이 숫자로 남긴 경우)
      var base = new Date(Date.UTC(1899, 11, 30)); base.setUTCDate(base.getUTCDate() + Math.floor(v));
      return ym(base.getUTCFullYear(), base.getUTCMonth() + 1);
    }
    return null;
  }

  /** 글자 안 월 표기 전부 → ['2026-08', …]  (26년 9월 · 2026년 7월 · 8월-26 · Jan'26 · Aug-26 · 날짜셀) */
  function mons(s) {
    var dym = cellYm_(s); if (dym) return [dym];
    s = norm(s); var out = [], m, re = /(\d{4}|\d{2})년\s*(\d{1,2})월|(\d{1,2})월\s*-\s*(\d{2})\b|\b(JAN|FEB|MAR|APR|MAY|JUN|JUL|AUG|SEP|OCT|NOV|DEC)[A-Z]*\s*['\-]?\s*(\d{2,4})\b|(20\d{2})\s*-\s*(\d{1,2})(?:\s*-\s*\d{1,2})?/gi;
    while ((m = re.exec(s))) {
      if (m[1]) out.push(ym(m[1].length === 2 ? 2000 + +m[1] : +m[1], +m[2]));
      else if (m[3]) out.push(ym(2000 + +m[4], +m[3]));
      else if (m[5]) out.push(ym(m[6].length === 2 ? 2000 + +m[6] : +m[6], MON.indexOf(m[5].toUpperCase().slice(0, 3)) + 1));
      else if (m[7]) out.push(ym(+m[7], +m[8]));
    }
    return out;
  }
  function lastMon(s) { var a = mons(s); return a.length ? a[a.length - 1] : null; }
  function colText(A, j, r0, r1) { var t = []; for (var i = r0; i < r1; i++) { var v = A[i] && A[i][j]; var cy = cellYm_(v); if (cy) { t.push(cy); continue; } v = norm(v); if (v && !/^[\d,.\s%-]+$/.test(v)) t.push(v); } return t.join(' '); }

  function findAging(A, first, w, re) {
    for (var i = 0; i < first; i++) for (var j = 0; j < w; j++) {
      if (!re.test(norm(A[i][j]))) continue;
      var cols = [], labels = [];
      for (var k = j; k < Math.min(w, j + 8); k++) {
        if (k > j && norm(A[i][k])) break;
        var lab = colText(A, k, i + 1, first);
        if (!/개월|년|month|year|\bM\b|\bY\b|~|>|over/i.test(lab)) { if (cols.length) break; else continue; }
        cols.push(k); labels.push(lab);
      }
      if (cols.length) return { cols: cols, labels: labels, title: norm(A[i][j]) };
    }
    return null;
  }
  function ageMonths(lab) {
    var s = norm(lab), m;
    if ((m = s.match(/(\d+)\s*(?:년|years?|y)\s*(?:초과|over|이상|\+)/i)) || (m = s.match(/>\s*(\d+)\s*(?:년|year|y)/i))) return +m[1] * 12 + 1;
    var all = [], re = /(\d+)\s*(개월|month|m\b|년|year|y\b)/gi;
    while ((m = re.exec(s))) all.push(/개월|month|m/i.test(m[2]) ? +m[1] : +m[1] * 12);
    return all.length ? Math.max.apply(null, all) : null;
  }

  function category(g, f) {
    var s = g + ' ' + f;
    if (/필터|filter/i.test(s)) return 'filter';
    if (/부품|part|service|소모/i.test(s)) return 'part';
    if (/제품|product|상품|goods|merchandise/i.test(s)) return 'product';
    return 'etc';
  }

  /** 상세 재고수불부 2D 배열(A) → { ym, outM, planM, skus, cols, ... } */
  function parseDetail(A, corp, channel) {
    var top = Math.min(A.length, 25), w = 0, i, j, r, first = -1;
    for (i = 0; i < top; i++) w = Math.max(w, A[i].length);
    var code = -1;
    for (j = 0; j < w && code < 0; j++) { var t0 = colText(A, j, 0, top); if (/자재\s*코드|Item\s*Code|(^|\s)Code(\s|$)/i.test(t0) && !/병합/.test(t0)) code = j; }
    if (code < 0) throw new Error('자재코드(Item Code) 열을 찾지 못했어요.');
    for (r = 0; r < A.length && r < 50; r++) if (CODE_RE.test(norm(A[r][code]))) { first = r; break; }
    if (first < 0) throw new Error('자재 행을 찾지 못했어요.');
    var hdr = []; for (j = 0; j < w; j++) hdr.push(colText(A, j, 0, first));
    var find = function (re, from) { for (var k = from || 0; k < w; k++) if (re.test(hdr[k]) && !/병합/.test(hdr[k])) return k; return -1; };
    var subTotal = function (parentRe) {
      var p = find(parentRe); if (p < 0) return -1;
      for (var k = p; k < Math.min(p + 6, w); k++) { var h = hdr[k].replace(/^(?:수식|입력)\s+/i, '').trim(); if (/^(?:Total|합계)$/i.test(h)) return k; }
      return p;
    };

    var c = {
      code: code,
      gubun: find(/구분|(^|\s)Cat(\s|$)|(^|\s)Type(\s|$)/i), grp: find(/제품군|(^|\s)Group(\s|$)|Category/i),
      name: find(/자재\s*품명|Model\s*Name|Descr?iption/i), grade: find(/재고\s*등급|Availability|(^|\s)Grade(\s|$)/i),
      beg: find(/기초재고\s*\(\s*수량|Opening\s*(?:Stock\s*)?\(\s*Qty|Beginning\s*Stock(?!\s*\(\s*Amt)/i),
      inq: find(/(^|[\s)])입고\s*(?:합계\s*)?\(\s*수량|(?:Receipt|Receiving|Stock\s*In|Inbound|GR)\s*(?:Total\s*)?\(\s*Qty/i),
      end: find(/기말재고\s*\(\s*수량\s*\)|Ending\s*Stock\s*\(\s*Qty\s*\)|Closing\s*\(\s*QTY\s*\)/i),
      amt: find(/총재고\s*\(\s*금액|Total\s*Inventory\s*\(\s*Amt|총재고\s*[-–]\s*실제원가/i),
      endAmt: find(/기말재고\s*\(\s*금액|Ending\s*Stock\s*\(\s*Amt|Closing\s*\(\s*AMT/i),
      plan: find(/판매계획\s*\(\s*수량|Sales\s*Plan\s*\(\s*Qty|GI\s*Plan/i),
      out: find(/고객\s*\/\s*주문\s*출고\s*\(\s*수량|Sales\s*Progress|GI\s*Result/i),
      ch: find(/방판\s*\/\s*시판/)
    };
    if (c.inq < 0) c.inq = subTotal(/Received\s*\(\s*Qty|(^|[\s)])입고(?!\s*\/)/i);
    if (c.out < 0) c.out = find(/주문\s*출고\s*및\s*기타\s*출고/i);
    c.it = c.end < 0 ? -1 : find(/In-?\s*Transit/i, c.end + 1);
    if (c.end < 0) throw new Error('기말재고(수량) 열을 찾지 못했어요.');
    if (channel && c.ch < 0) throw new Error('방판/시판 구분 열을 찾지 못했어요.');
    var amtCol = c.amt >= 0 ? c.amt : c.endAmt, amtIncIt = c.amt >= 0;

    var engOutYm = null;
    if (c.out < 0 && find(/Delivery\s*\(\s*Qty/i) >= 0) {
      var instCol = find(/Installation/i);
      if (instCol >= 0) { c.out = instCol; for (var mk = 0; mk < w && !engOutYm; mk++) engOutYm = lastMon(hdr[mk]); }
    }

    var outC, outM;
    if (engOutYm) { outC = [c.out]; outM = [engOutYm]; }
    else {
      outC = c.out < 0 ? [] : [0, 1, 2, 3, 4, 5].map(function (k) { return c.out + k; }).filter(function (k) { return k < w; });
      outM = outC.map(function (k) { return lastMon(hdr[k]); });
    }
    var planC = c.plan < 0 ? [] : [0, 1, 2].map(function (k) { return c.plan + k; }).filter(function (k) { return k < w; });
    var planM = planC.map(function (k) { return lastMon(hdr[k]); });
    var fill = function (M) { for (var k = 0; k < M.length; k++) if (!M[k]) { for (var z = 0; z < M.length; z++) if (M[z]) { M[k] = addM(M[z], k - z); break; } } };
    fill(outM); fill(planM);

    var dataYm = null;
    for (j = 0; j < w && !dataYm; j++) { var mt = hdr[j].match(/((?:\d{4}|\d{2})년\s*\d{1,2}월)[^▣]*?재고\s*수불/); if (mt) dataYm = lastMon(mt[1]); }
    if (!dataYm) dataYm = outM[outM.length - 1] || null;

    var ageQ = findAging(A, first, w, /aging\s*재고\s*\(\s*수량|inventory\s*aging\s*\(\s*qty|aging\s*\(\s*qty/i);
    var ageA = findAging(A, first, w, /aging\s*재고\s*\(\s*금액|inventory\s*aging\s*\(\s*amt|aging\s*\(\s*amt/i);

    var by = {}, rows = 0, val = function (R, k) { return k < 0 ? 0 : num(R[k]); };
    for (r = first; r < A.length; r++) {
      var R = A[r], raw = norm(R[code]);
      if (!CODE_RE.test(raw)) continue;
      if (channel && norm(R[c.ch]) !== channel) continue;
      rows++;
      var base = raw.replace(/_.*$/, ''), suf = (raw.match(/_(.+)$/) || [])[1] || '';
      var grade = (c.grade >= 0 ? norm(R[c.grade]) : '') || suf || 'A';
      grade = grade.toUpperCase();
      var x = by[base];
      if (!x) {
        x = by[base] = { c: base, n: '', g: c.gubun < 0 ? '' : norm(R[c.gubun]), f: c.grp < 0 ? '' : norm(R[c.grp]), gr: {},
          b: 0, i: 0, e: 0, t: 0, a: amtCol < 0 ? null : 0, o: outC.map(function () { return 0; }), p: planC.map(function () { return 0; }), pA: false,
          q: ageQ ? ageQ.cols.map(function () { return 0; }) : [], m: ageA ? ageA.cols.map(function () { return 0; }) : [] };
      }
      if (!x.n && c.name >= 0) x.n = norm(R[c.name]);
      var e = val(R, c.end), t = val(R, c.it);
      x.b += val(R, c.beg); x.i += val(R, c.inq); x.e += e; x.t += t;
      if (amtCol >= 0) x.a += val(R, amtCol);
      x.gr[grade] = (x.gr[grade] || 0) + e + t;
      outC.forEach(function (k, z) { x.o[z] += val(R, k); });
      if (ageQ) ageQ.cols.forEach(function (k, z) { x.q[z] += val(R, k); });
      if (ageA) ageA.cols.forEach(function (k, z) { x.m[z] += val(R, k); });
      var pv = planC.map(function (k) { return val(R, k); });
      if (grade === 'A') { x.p = pv; x.pA = true; }
      else if (!x.pA) x.p = x.p.map(function (v, z) { return Math.max(v, pv[z]); });
    }
    var skus = Object.keys(by).map(function (k) {
      var x = by[k]; delete x.pA;
      x.cat = category(x.g, x.f);
      x.gr = Object.keys(x.gr).sort().map(function (g) { return g + ':' + Math.round(x.gr[g]); }).join(' ');
      return x;
    });
    var label = function (k) { return k < 0 ? '' : hdr[k]; };
    return {
      ym: dataYm, outM: outM, planM: planM, skus: skus, rows: rows,
      ageL: ageQ ? ageQ.labels : (ageA ? ageA.labels : []), ageAL: ageA ? ageA.labels : [],
      ageMon: (ageQ ? ageQ.labels : (ageA ? ageA.labels : [])).map(ageMonths),
      amtIncIt: amtIncIt,
      cols: { '자재코드': label(c.code), '구분': label(c.gubun), '제품군': label(c.grp), '품명': label(c.name), '등급': label(c.grade),
        '기초재고': label(c.beg), '입고': label(c.inq), '기말재고': label(c.end), 'Intransit': label(c.it),
        '재고금액': label(amtCol) + (amtCol >= 0 && !amtIncIt ? ' (Intransit 제외)' : ''),
        '판매실적(6개월)': c.out < 0 ? '' : label(c.out) + ' → ' + outM.join(', '),
        '판매계획(3개월)': c.plan < 0 ? '' : label(c.plan) + ' → ' + planM.join(', '),
        '에이징(수량)': ageQ ? ageQ.title + ' → ' + ageQ.labels.join(' / ') : '', '에이징(금액)': ageA ? ageA.title + ' → ' + ageA.labels.join(' / ') : '',
        '방판/시판': channel ? label(c.ch) + ' = ' + channel : '' }
    };
  }

  function parseGoals(a) {
    var out = [];
    for (var i = 0; i < a.length; i++) {
      var t = (a[i] || []).map(norm).join(' '),
          m = t.match(/(?:^|\D)(20\d{2}|\d{2})\s*년.*(?:판매실적|판매\s*계획).*수량/) || t.match(/(?:^|\D)(20\d{2})\s+sales\s+performance/i);
      if (!m) continue;
      var year = +(m[1].length === 2 ? '20' + m[1] : m[1]), head = a[i + 1] || [], row = null;
      for (var k = i + 2; k < Math.min(i + 8, a.length); k++) if ((a[k] || []).some(function (x) { return /경영\s*계획|^sales\s*plan$|^target$/i.test(norm(x)); })) { row = a[k]; break; }
      if (!row) continue;
      head.forEach(function (v, j) {
        var s = norm(v), mm = s.match(/^(\d{1,2})\s*월$/), mi = mm ? +mm[1] : MON.indexOf(s.toUpperCase().slice(0, 3)) + 1;
        var x = row[j];
        if (mi < 1 || mi > 12 || x === '' || x == null || x === '-') return;
        out.push({ ym: ym(year, mi), n: num(x) });
      });
    }
    return out;
  }

  function parseKrwTotal(a) {
    for (var i = 0; i < a.length; i++) {
      if (!(a[i] || []).some(function (v) { return /단위\s*[:：]?\s*백만\s*원|unit\s*[:：]?\s*m(?:il(?:lion)?)?\s*(?:won|krw)|million\s*(?:won|krw)/i.test(norm(v)); })) continue;
      var hi = -1, col = -1;
      for (var k = i; k < Math.min(i + 6, a.length) && col < 0; k++) { col = (a[k] || []).findIndex(function (x) { return /당월\s*총\s*재고|current\s*month\s*(?:total\s*)?stock/i.test(norm(x)); }); if (col >= 0) hi = k; }
      if (col < 0) continue;
      for (var r = hi + 1; r < Math.min(hi + 50, a.length); r++) {
        var row = a[r] || [];
        if (row.slice(0, Math.min(col, 5)).some(function (x) { return /^(계|합계|총계|total|grand\s*total)$/i.test(norm(x)); })) { var n = num(row[col]); return n > 0 ? n : null; }
      }
    }
    return null;
  }

  function aggregate(L) {
    var cats = {};
    ['all', 'product', 'filter', 'part', 'etc'].forEach(function (k) {
      cats[k] = { n: 0, b: 0, i: 0, e: 0, t: 0, inv: 0, a: L.skus.some(function (s) { return s.a != null; }) ? 0 : null,
        outs: {}, plans: {}, q: L.ageL.map(function () { return 0; }), m: L.ageAL.map(function () { return 0; }) };
    });
    L.skus.forEach(function (s) {
      ['all', s.cat].forEach(function (k) {
        var x = cats[k];
        x.n++; x.b += s.b; x.i += s.i; x.e += s.e; x.t += s.t; x.inv += s.e + s.t;
        if (x.a != null && s.a != null) x.a += s.a;
        L.outM.forEach(function (mm, z) { if (mm) x.outs[mm] = (x.outs[mm] || 0) + (s.o[z] || 0); });
        L.planM.forEach(function (mm, z) { if (mm) x.plans[mm] = (x.plans[mm] || 0) + (s.p[z] || 0); });
        s.q.forEach(function (v, z) { x.q[z] += v; });
        s.m.forEach(function (v, z) { x.m[z] += v; });
      });
    });
    return cats;
  }

  /** 변환된 구글시트(ss) → { agg, skusJson } (Parse.html parseFile 과 동일 산출물) */
  function parseConverted(ss, corpName, channel, folderYm) {
    var sheets = ss.getSheets(), detailSh = null, goalSh = null, stockSh = null;
    sheets.forEach(function (sh) {
      var nm = sh.getName();
      if (!detailSh && DETAIL_SHEET.test(nm)) detailSh = sh;
      if (!goalSh && GOAL_SHEET.test(nm)) goalSh = sh;
      if (!stockSh && STOCK_SHEET.test(nm)) stockSh = sh;
    });
    if (!detailSh) throw new Error('상세 재고수불부 시트가 없어요 (시트: ' + sheets.map(function (s) { return s.getName(); }).join(', ') + ')');
    var L = parseDetail(detailSh.getDataRange().getValues(), corpName, channel);
    if (!L.ym) L.ym = folderYm;
    var goals = [], krw = null;
    try { if (goalSh) goals = parseGoals(goalSh.getDataRange().getValues()); } catch (e) {}
    try { if (!channel && stockSh) krw = parseKrwTotal(stockSh.getDataRange().getValues()); } catch (e) {}
    var agg = { ym: L.ym, folderYm: folderYm, sheet: detailSh.getName(), rows: L.rows, outM: L.outM, planM: L.planM,
      ageL: L.ageL, ageAL: L.ageAL, ageMon: L.ageMon, amtIncIt: L.amtIncIt, cols: L.cols, goals: goals, krwTotal: krw, cats: aggregate(L) };
    var store = { ym: L.ym, outM: L.outM, planM: L.planM, ageL: L.ageL, ageAL: L.ageAL, ageMon: L.ageMon, skus: L.skus };
    return { agg: agg, skusJson: JSON.stringify(store) };
  }

  return { parseConverted: parseConverted };
})();

/** 수불부 1개 → xlsx Blob (xlsx 파일이면 그대로, 시트거나 제한이면 export) */
function psiFileBlob_(id, name) {
  try { var f = DriveApp.getFileById(id); if (f.getMimeType() !== MimeType.GOOGLE_SHEETS) return f.getBlob(); } catch (e) {}
  var r = UrlFetchApp.fetch('https://docs.google.com/spreadsheets/d/' + id + '/export?format=xlsx',
    { headers: { Authorization: 'Bearer ' + ScriptApp.getOAuthToken() }, muteHttpExceptions: true, followRedirects: true });
  if (r.getResponseCode() === 200) { var b = r.getBlob(); b.setName((name || id) + '.xlsx'); return b; }
  throw new Error('파일 바이트를 못 읽음(' + r.getResponseCode() + '): ' + (name || id));
}

/** xlsx Blob → 임시 구글시트로 변환하고 그 파일 id 반환. Drive 고급서비스 v3(Drive.Files.create). */
function psiXlsxToSheet_(blob) {
  if (typeof Drive === 'undefined' || !Drive.Files || !Drive.Files.create)
    throw new Error('Drive 고급서비스(v3)가 없어요 — 편집기 서비스+에서 "Drive API"를 추가해 주세요.');
  var created = Drive.Files.create(
    { name: 'tmp_psi_' + Date.now(), mimeType: 'application/vnd.google-apps.spreadsheet' }, blob);
  return created.id;
}
function psiDeleteFile_(id) {
  try { Drive.Files.remove(id); }
  catch (e) { try { DriveApp.getFileById(id).setTrashed(true); } catch (e2) {} }
}

/** 수불부 1개를 서버에서 파싱 → {agg, skusJson}. xlsx→임시 구글시트 변환 후 읽고 삭제. */
function psiParseFileServer_(corp, x) {
  var channel = (PSI.corps[corp] && PSI.corps[corp].channel) || '';
  var blob = psiFileBlob_(x.id, x.name);
  var tmpId = psiXlsxToSheet_(blob);
  try {
    var ss = SpreadsheetApp.openById(tmpId);
    return SP.parseConverted(ss, corp, channel, x.folderYm);
  } finally {
    psiDeleteFile_(tmpId);
  }
}

/** 트리거 본체: 전 법인에서 아직 캐시 안 된(새 달·수정·파서버전) 수불부를 서버 파싱·저장.
 *   ★ 너비 우선(breadth-first): 모든 법인의 최신월을 먼저 채우고, 그 다음 라운드에서 과거월.
 *     (판매현황은 법인별 최신월이 핵심 — 한 법인의 옛 이력으로 예산을 다 쓰지 않게)
 *   6분 한도 대비 한 번에 PSI_AUTO_BUDGET 개만. 못 끝낸 과거월은 다음 실행이 이어 감. */
var PSI_AUTO_BUDGET = 12;
function psiAutoParse() {
  var corps = Object.keys(PSI.corps), budget = PSI_AUTO_BUDGET, done = [], fail = [];
  // 법인별 미캐시 목록(최신월 먼저) 수집
  var todoByCorp = [], maxLen = 0;
  for (var ci = 0; ci < corps.length; ci++) {
    var corp = corps[ci], init;
    try { init = getInit(corp, true); } catch (e) { fail.push(corp + ':목록(' + e.message + ')'); continue; }
    var todo = (init.ledgers || []).filter(function (v) { return !v.cached; });   // 월 내림차순 → [0]=최신월
    if (todo.length) { todoByCorp.push({ corp: corp, todo: todo }); maxLen = Math.max(maxLen, todo.length); }
  }
  // 라운드별 interleave: pass 0 = 각 법인 최신월, pass 1 = 각 법인 2번째 최신월, …
  for (var pass = 0; pass < maxLen && budget > 0; pass++) {
    for (var t = 0; t < todoByCorp.length && budget > 0; t++) {
      var x = todoByCorp[t].todo[pass]; if (!x) continue;
      var c = todoByCorp[t].corp;
      try {
        var r = psiParseFileServer_(c, x);
        saveMonth(c, { id: x.id, mod: x.mod, name: x.name }, r.agg, r.skusJson);
        done.push(c + ' ' + x.folderYm); budget--;
      } catch (e) { fail.push(c + ' ' + x.folderYm + ': ' + e.message); budget--; }
    }
  }
  var msg = 'psiAutoParse 저장 ' + done.length + '개' + (done.length ? ' [' + done.join(', ') + ']' : '') + (fail.length ? ' · 실패 ' + fail.length + ' [' + fail.join(' / ') + ']' : '');
  Logger.log(msg);
  return { done: done, fail: fail, msg: msg };
}

/** 매일 1회 자동 파싱 트리거 설치(1회 실행). 기존 동일 트리거는 지우고 새로 만든다. */
function installPsiAutoParse() {
  removePsiAutoParse();
  ScriptApp.newTrigger('psiAutoParse').timeBased().everyDays(1).atHour(6).create();
  Logger.log('psiAutoParse 일간 트리거 설치됨 (매일 06시경). 즉시 한 번 채우려면 psiAutoParse() 를 실행하세요.');
}
function removePsiAutoParse() {
  ScriptApp.getProjectTriggers().forEach(function (t) { if (t.getHandlerFunction() === 'psiAutoParse') ScriptApp.deleteTrigger(t); });
}
