/* RTP Production & Shipping schedule 자동 작성 - 핵심 로직
 * 브라우저: XLSX(SheetJS), JSZip 전역 사용 / Node: require 로 주입 (테스트용)
 *
 * 흐름
 *  1) 이번 주 SAP(ZMMR2110) 시트 + 직전 주 SAP 시트 읽기
 *  2) 직전 주에 없는 SO = New  (모델명에 FILTER 포함 행 제외)
 *  3) 바이어·도착지·PJT·자재·모델·요청주차로 묶어 SO/PR 이어붙이기, 수량 합계
 *  4) 기준 파일(중국 GPT 또는 지난주 SCM)의 Product 시트 맨 아래에 행 추가
 *     → 원본 XML 에 행만 끼워 넣으므로 서식·이미지·외부링크 그대로 유지
 */
(function (root, factory) {
  if (typeof module === 'object' && module.exports) module.exports = factory(require('xlsx'), require('jszip'));
  // 브라우저: 라이브러리를 나중에 불러와도 되도록 호출 시점에 전역 XLSX / JSZip 을 찾음
  else root.RTP = factory(
    { get SSF() { return root.XLSX.SSF; }, get utils() { return root.XLSX.utils; } },
    { loadAsync: function (b) { return root.JSZip.loadAsync(b); } });
})(this, function (XLSX, JSZip) {
  'use strict';

  var PRODUCT = 'Product', MASTER = '업체자재마스터';

  function norm(s) { return String(s == null ? '' : s).replace(/\s+/g, '').toLowerCase(); }
  function str(v) { return String(v == null ? '' : v).replace(/^[\s\t]+|[\s\t]+$/g, ''); }

  /* ---------- 날짜 / 주차 ---------- */
  function toDate(v) {
    if (v instanceof Date) return new Date(v.getFullYear(), v.getMonth(), v.getDate());
    if (typeof v === 'number' && v > 20000 && v < 80000) {
      var d = XLSX.SSF.parse_date_code(v); return new Date(d.y, d.m - 1, d.d);
    }
    var m = str(v).match(/^(\d{4})[.\-\/](\d{1,2})[.\-\/](\d{1,2})/);
    return m ? new Date(+m[1], +m[2] - 1, +m[3]) : null;
  }
  // 엑셀 WEEKNUM(날짜) 기본형 (일요일 시작, 1월 1일이 속한 주 = 1주)
  function weeknum(d) {
    var jan1 = new Date(d.getFullYear(), 0, 1);
    var doy = Math.round((d - jan1) / 864e5);
    return Math.floor((doy + jan1.getDay()) / 7) + 1;
  }

  /* ---------- SAP 시트 읽기 ---------- */
  var COLS = {
    week: ['수립주차'], so: ['SO No'], pr: ['PR No'], buyer: ['Buyer Code'], buyerName: ['Buyer Name'],
    dest: ['Destination'], pjt: ['PJT'], mat: ['Material Code'], model: ['Model Name'],
    qty: ['Requested Qty'], date: ['Requested Date']
  };
  function findHeader(rows) {
    for (var r = 0; r < Math.min(rows.length, 15); r++) {
      var R = (rows[r] || []).map(norm);
      if (R.indexOf(norm('SO No')) >= 0 && R.indexOf(norm('Material Code')) >= 0) {
        var c = {};
        Object.keys(COLS).forEach(function (k) {
          c[k] = -1;
          COLS[k].some(function (n) { var j = R.indexOf(norm(n)); if (j >= 0) { c[k] = j; return true; } });
        });
        return { row: r, col: c };
      }
    }
    return null;
  }
  // wb.__rows 가 있으면 구글 시트에서 받은 2차원 배열 사용 (웹앱), 없으면 엑셀 파일(SheetJS)
  function sheetRows(wb, name) {
    if (wb.__rows) { if (!wb.__rows[name]) throw new Error('"' + name + '" 시트 데이터가 없습니다.'); return wb.__rows[name]; }
    return XLSX.utils.sheet_to_json(wb.Sheets[name], { header: 1, raw: true, defval: null, blankrows: false });
  }
  // SAP 데이터 행 → 객체 배열
  function readSap(wb, name) {
    var rows = sheetRows(wb, name), h = findHeader(rows);
    if (!h) throw new Error('"' + name + '" 시트에서 머리글(SO No, Material Code)을 찾지 못했습니다.');
    var c = h.col, out = [];
    ['so', 'mat', 'qty', 'date'].forEach(function (k) { if (c[k] < 0) throw new Error('"' + name + '" 시트에 "' + COLS[k][0] + '" 열이 없습니다.'); });
    for (var i = h.row + 1; i < rows.length; i++) {
      var r = rows[i] || [], g = function (k) { return c[k] >= 0 ? r[c[k]] : null; };
      var so = str(g('so')); if (!so) continue;
      out.push({ week: str(g('week')), so: so, pr: str(g('pr')), buyer: str(g('buyer')), dest: str(g('dest')), pjt: str(g('pjt')),
                 mat: str(g('mat')), model: str(g('model')), qty: Number(String(g('qty') == null ? 0 : g('qty')).replace(/,/g, '')) || 0,
                 date: toDate(g('date')) });
    }
    return out;
  }
  // 직전 주 비교용 SO 목록 (머리글 없으면 I열 = SO No)
  function readSoSet(wb, name) {
    var rows = sheetRows(wb, name), h = findHeader(rows), set = {};
    var col = h ? h.col.so : 8, start = h ? h.row + 1 : 0;
    for (var i = start; i < rows.length; i++) { var v = str((rows[i] || [])[col]); if (v) set[v] = 1; }
    return set;
  }

  // 시트 이름 중 기본값 추천: 이번 주 = '이번주차' 또는 첫 시트 / 직전 주 = 날짜가 가장 최근인 '확정' 시트
  function sheetDate(n) {
    var m = String(n).match(/(\d{6,8})/); if (!m) return 0;
    var s = m[1]; return +(s.length === 8 ? s.slice(2) : s);
  }
  // 기본 선택: 시트 이름의 날짜가 가장 최근 = 이번 주, 그 다음 = 직전 주 (날짜 시트가 없으면 '이번주차')
  function datedSheets(names) {
    return names.filter(function (n) { return sheetDate(n); }).sort(function (a, b) { return sheetDate(b) - sheetDate(a); });
  }
  function guessSheets(names) {
    var d = datedSheets(names);
    if (d.length >= 2) return { cur: d[0], prev: d[1] };
    var cur = names.indexOf('이번주차') >= 0 ? '이번주차' : names[0];
    return { cur: cur, prev: d[0] || names.filter(function (n) { return n !== cur; })[0] || '' };
  }
  // 시트 선택 목록: 이번주차 → 날짜 시트(최신순) → 나머지, 날짜는 '26.10.15' 형태로 표시
  function sheetOptions(names) {
    function lab(n) { var d = String(sheetDate(n)); return d.slice(0, 2) + '.' + d.slice(2, 4) + '.' + d.slice(4) + '  ' + n; }
    var d = datedSheets(names);
    return d.map(function (n) { return { name: n, label: lab(n) }; })
      .concat(names.filter(function (n) { return d.indexOf(n) < 0; }).map(function (n) { return { name: n, label: n }; }));
  }

  /* ---------- 신규 판정 + 묶기 (RAW 'SO, PR No' 시트와 동일) ---------- */
  function buildNew(cur, prevSet) {
    var groups = [], idx = {};
    cur.forEach(function (r) {
      if (prevSet[r.so]) return;                       // 직전 주에 있던 SO
      if (/filter/i.test(r.model)) return;              // 필터 제외
      if (!r.date) return;
      var wk = weeknum(r.date) + 1;
      var key = [r.buyer, r.dest, r.pjt, r.mat, r.model, wk].join('|');
      var g = idx[key];
      if (!g) { g = idx[key] = { buyer: r.buyer, dest: r.dest, pjt: r.pjt, mat: r.mat, model: r.model, wk: wk, sos: [], prs: [], qty: 0, week: r.week }; groups.push(g); }
      if (g.sos.indexOf(r.so) < 0) g.sos.push(r.so);
      if (r.pr && g.prs.indexOf(r.pr) < 0) g.prs.push(r.pr);
      g.qty += r.qty;
    });
    return groups.map(function (g) {
      var w = String(g.week).match(/(\d{2})$/);
      return { so: g.sos.join(', '), pr: g.prs.join(', '), pjt: g.pjt, mat: g.mat, dest: g.dest, model: g.model, qty: g.qty,
               soWeek: w ? 'W' + (+w[1]) : '', etd: 'W' + g.wk, buyer: g.buyer };
    });
  }

  /* ---------- 기준 파일 읽기 (Product 기존 행, 업체자재마스터) ---------- */
  function okFac(v) { v = str(v); return v && !/^#/.test(v) ? v : ''; }
  // 기존 행에서 자재별·PJT별 생산처 모으기 (Product: E=PJT, F=자재, M=생산처 / Finished Production: D, E, L)
  function collectFac(rows, start, cPjt, cMat, cFac, byMat, byPjt) {
    for (var i = start; i < rows.length; i++) {
      var r = rows[i] || [], f = okFac(r[cFac]); if (!f) continue;
      var m = str(r[cMat]), p = norm(r[cPjt]);
      if (m) byMat[m] = f;
      if (p) (byPjt[p] = byPjt[p] || {})[f] = ((byPjt[p] || {})[f] || 0) + 1;
    }
  }
  function readBase(wb) {
    if (!wb.Sheets[PRODUCT]) throw new Error('기준 파일에 "Product" 시트가 없습니다.');
    var prod = sheetRows(wb, PRODUCT), have = [], master = {}, supName = {}, alias = {}, byMat = {}, byPjt = {};
    for (var i = 7; i < prod.length; i++) { var r = prod[i] || []; if (str(r[5])) have.push({ so: str(r[2]), mat: str(r[5]) }); }
    if (wb.Sheets['Finished Production']) collectFac(sheetRows(wb, 'Finished Production'), 1, 3, 4, 11, byMat, byPjt);
    collectFac(prod, 7, 4, 5, 12, byMat, byPjt);   // Product 가 최신이므로 나중에 덮어씀
    if (wb.Sheets[MASTER]) sheetRows(wb, MASTER).forEach(function (r, i) {
      if (!i || !r) return;
      if (str(r[24]) && str(r[25])) alias[norm(r[24])] = str(r[25]);   // Y:Z 공급처명 → 약칭 표
      var m = str(r[1]); if (!m) return;
      if (okFac(r[21])) master[m] = okFac(r[21]); else if (str(r[4])) supName[m] = str(r[4]);
    });
    return { have: have, master: master, supName: supName, alias: alias, byMat: byMat, byPjt: byPjt };
  }
  /* 생산처 찾기 (순서대로)
   *  master  : 업체자재마스터 B→V            → 엑셀 수식으로 기록
   *  alias   : 마스터에 공급처명은 있는데 약칭(Y:Z)에 없음 → 앞 단어가 같은 약칭으로 추정
   *  history : Product / Finished Production 에 같은 자재가 있던 생산처
   *  pjt     : 같은 PJT 에서 가장 많이 쓴 생산처 (추정)
   *  none    : 못 찾음 → 직접 입력 */
  function findFactory(it, base) {
    if (base.master[it.mat]) return { v: base.master[it.mat], src: 'master' };
    var sup = base.supName[it.mat];
    if (sup) {
      var w = norm(sup.split(/[\s(,.]/)[0]), hit = '';
      Object.keys(base.alias).some(function (k) { if (w.length > 2 && k.indexOf(w) === 0) { hit = base.alias[k]; return true; } });
      if (hit) return { v: hit, src: 'alias', note: sup };
    }
    if (base.byMat[it.mat]) return { v: base.byMat[it.mat], src: 'history' };
    var p = base.byPjt[norm(it.pjt)];
    if (p) { var best = Object.keys(p).sort(function (a, b) { return p[b] - p[a]; })[0]; return { v: best, src: 'pjt' }; }
    return { v: sup || '', src: 'none', note: sup };
  }
  // 같은 자재 + SO 가 하나라도 겹치면 이미 있는 행으로 표시
  function markExisting(items, base) {
    items.forEach(function (it) {
      var sos = it.so.split(/,\s*/), f = findFactory(it, base);
      it.master = base.master[it.mat] || '';      // 마스터 값과 같으면 수식, 다르면 값으로 기록
      it.factory = f.v; it.facSrc = f.src; it.facNote = f.note || '';
      it.exists = base.have.some(function (h) { return h.mat === it.mat && sos.some(function (s) { return h.so.indexOf(s) >= 0; }); });
    });
    return items;
  }

  /* ---------- Product 시트 XML 에 행 추가 ---------- */
  function esc(s) { return String(s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;'); }
  function colOf(ref) { return ref.replace(/\d+$/, ''); }
  async function sheetPath(zip, name) {
    var wbx = await zip.file('xl/workbook.xml').async('string');
    var m = wbx.match(new RegExp('<sheet [^>]*name="' + name.replace(/[.*+?^${}()|[\]\\]/g, '\\$&') + '"[^>]*>'));
    if (!m) throw new Error('"' + name + '" 시트를 찾지 못했습니다.');
    var rid = m[0].match(/r:id="([^"]+)"/)[1];
    var rels = await zip.file('xl/_rels/workbook.xml.rels').async('string');
    var t = rels.match(new RegExp('<Relationship [^>]*Id="' + rid + '"[^>]*>'))[0].match(/Target="([^"]+)"/)[1];
    return t.charAt(0) === '/' ? t.slice(1) : 'xl/' + t.replace(/^\.\//, '');
  }
  var ROW_RE = /<row [^>]*?(?:\/>|>[\s\S]*?<\/row>)/g;
  function hasValue(rowXml, onlyBO) {
    var re = /<c r="([A-Z]+)\d+"[^>]*?(?:\/>|>([\s\S]*?)<\/c>)/g, m;
    while ((m = re.exec(rowXml))) {
      if (!m[2] || !/<(v|is|f)[\s>]/.test(m[2])) continue;
      if (!onlyBO) return true;
      var c = m[1]; if (c.length === 1 && c >= 'B' && c <= 'O') return true;
    }
    return false;
  }
  function makeRow(tpl, n, it) {
    var open = tpl.match(/^<row [^>]*?>/)[0].replace(/ r="\d+"/, ' r="' + n + '"').replace(/\/>$/, '>');
    var cells = [], re = /<c r="([A-Z]+)\d+"([^>]*?)(?:\/>|>[\s\S]*?<\/c>)/g, m;
    var val = { C: it.so, D: it.pr, E: it.pjt, F: it.mat, G: it.dest, H: it.model, I: it.qty, K: it.soWeek, L: it.etd };
    while ((m = re.exec(tpl))) {
      var col = m[1], sm = m[2].match(/ s="\d+"/), s = sm ? sm[0] : '', ref = col + n, v = val[col];
      if (col === 'M' && it.factory && it.factory !== it.master) cells.push('<c r="' + ref + '"' + s + ' t="inlineStr"><is><t>' + esc(it.factory) + '</t></is></c>');
      else if (col === 'M') cells.push('<c r="' + ref + '"' + s + ' t="str"><f>VLOOKUP(F' + n + ',' + MASTER + '!B:V,21,0)</f><v>' + esc(it.factory || '#N/A') + '</v></c>');
      else if (v === undefined || v === '') cells.push('<c r="' + ref + '"' + s + '/>');
      else if (typeof v === 'number' || (col === 'F' && /^\d+$/.test(v))) cells.push('<c r="' + ref + '"' + s + '><v>' + Number(v) + '</v></c>');
      else cells.push('<c r="' + ref + '"' + s + ' t="inlineStr"><is><t>' + esc(v) + '</t></is></c>');
    }
    return open + cells.join('') + '</row>';
  }
  async function appendRows(zip, items) {
    var path = await sheetPath(zip, PRODUCT), xml = await zip.file(path).async('string');
    var a = xml.indexOf('<sheetData'), b = xml.indexOf('</sheetData>');
    var head = xml.slice(0, a), body = xml.slice(a, b), tail = xml.slice(b);
    var rows = body.match(ROW_RE) || [];
    // 맨 아래 비어 있는 행(서식만 있는 행) 제거
    while (rows.length && !hasValue(rows[rows.length - 1], false)) rows.pop();
    // 마지막 데이터 행 = 서식 틀
    var t = rows.length - 1; while (t >= 0 && !hasValue(rows[t], true)) t--;
    if (t < 7) throw new Error('Product 시트에서 데이터 행을 찾지 못했습니다.');
    var tpl = rows[t], last = +rows[rows.length - 1].match(/ r="(\d+)"/)[1];
    items.forEach(function (it, k) { rows.push(makeRow(tpl, last + 1 + k, it)); });
    var end = last + items.length;
    var open = body.match(/^<sheetData[^>]*>/)[0];
    head = head.replace(/<dimension ref="([A-Z]+\d+):([A-Z]+)\d+"\/>/, function (_, s, c) { return '<dimension ref="' + s + ':' + c + end + '"/>'; });
    zip.file(path, head + open + rows.join('') + tail);
    return { from: last + 1, to: end };
  }

  /* ---------- 전체 실행 ---------- */
  // files: { cur: {wb, sheet}, prev: {wb, sheet}, base: {wb, buf} }
  function analyze(cur, prev, baseWb) {
    var rows = readSap(cur.wb, cur.sheet), prevSet = readSoSet(prev.wb, prev.sheet);
    var items = markExisting(buildNew(rows, prevSet), readBase(baseWb));
    // 이번 주 SO 가 직전 주와 완전히 같으면 SAP 데이터를 아직 안 붙여넣은 것으로 판단
    var cs = {}; rows.forEach(function (r) { cs[r.so] = 1; });
    var ck = Object.keys(cs), pk = Object.keys(prevSet);
    items.same = ck.length > 0 && ck.length === pk.length && ck.every(function (k) { return prevSet[k]; });
    return items;
  }
  async function build(baseBuf, items) {
    var zip = await JSZip.loadAsync(baseBuf);
    var r = items.length ? await appendRows(zip, items) : null;
    var out = await zip.generateAsync({ type: typeof window === 'undefined' ? 'nodebuffer' : 'blob', compression: 'DEFLATE',
      mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
    return { file: out, rows: r };
  }

  return { guessSheets: guessSheets, sheetOptions: sheetOptions, readSap: readSap, readSoSet: readSoSet, buildNew: buildNew, readBase: readBase,
           markExisting: markExisting, analyze: analyze, build: build, weeknum: weeknum };
});
