/**
 * 미국 판매현황 — "미국법인 영업본부 실적현황" 메일(본문 HTML 표, 월간 집계)을 Gmail 에서 직접 긁어
 *   (월, 모델)별 실적을 누적 시트에 upsert 하고, 태국·베트남과 같은 범용 계약을 돌려줌.
 *   - 메일 1통 = 당월(누계)+전월(확정). 당월은 매일 갱신(최신 asof 승), 전월은 확정값.
 *   - 판매실적 = 실적 = 방문 + 자가. 재고 데이터는 없어 총재고선 대신 목표선을 함께 그림.
 *   - 제품코드(자재코드)는 통합 자재마스터(FOB_BOOK '국가별' 탭, 국가코드 US)의 사용 모델로 매칭.
 *   - 누적 시트는 앱이 자동 생성(ScriptProperties 'US_SHEET_ID').
 *
 *   usSync()        : Gmail 스캔 → 파싱 → (월,모델) upsert. {months, rows, latest}
 *   getSalesUsInit_ : 기간 목록(월/년)
 *   getSalesUs_     : 범용 계약(KPI·추이·표)
 *   checkUs()       : 편집기에서 실행 → Gmail 권한 승인 + 최신 메일 파싱 확인(로그).
 */

var US_PROP = 'US_SHEET_ID';
var US_HEAD = ['ym', 'model', 'section', 'target', 'actual', 'visit', 'self', 'kind', 'asof'];
var US_DAY_HEAD = ['asof', 'ym', 'model', 'section', 'cum'];     // 일별: 날짜별 당월 누계 실적 스냅샷
var US_CATS = { '정수기': 1, '청정기': 1, '비데': 1, '기타': 1 };
/* 메일 표에 섞여 들어오는 비제품(조직·등급) 행 제외 — 예: D-3 ~ D-12 */
function usSkipModel_(m) { return /^\s*D\s*-?\s*\d{1,2}\s*$/i.test(String(m == null ? '' : m)); }

/* ── 누적 시트: 없으면 자동 생성 ── */
function usSheet_() {
  var props = PropertiesService.getScriptProperties();
  var id = props.getProperty(US_PROP), ss = null;
  if (id) { try { ss = SpreadsheetApp.openById(id); } catch (e) { ss = null; } }
  if (!ss) { ss = SpreadsheetApp.create(PSI.us.sheetName); props.setProperty(US_PROP, ss.getId()); }
  var sh = ss.getSheetByName(PSI.us.sheetTab);
  if (!sh) { sh = ss.getSheets()[0]; sh.setName(PSI.us.sheetTab); }
  if (sh.getLastRow() < 1) sh.getRange(1, 1, 1, US_HEAD.length).setValues([US_HEAD]);
  sh.getRange(1, 1, sh.getMaxRows(), 1).setNumberFormat('@');   // ym 칸이 Date 로 변환되지 않도록 텍스트 고정
  return sh;
}

/* ── 일별 스냅샷 시트(같은 스프레드시트의 별도 탭): 없으면 자동 생성 ── */
function usDaySheet_() {
  var ss = usSheet_().getParent(), tab = PSI.us.sheetTab + '_일별';
  var sh = ss.getSheetByName(tab);
  if (!sh) { sh = ss.insertSheet(tab); }
  if (sh.getLastRow() < 1) sh.getRange(1, 1, 1, US_DAY_HEAD.length).setValues([US_DAY_HEAD]);
  sh.getRange(1, 1, sh.getMaxRows(), 2).setNumberFormat('@');   // asof·ym 칸 텍스트 고정
  return sh;
}

/* ── HTML 유틸 ── */
function usStrip_(s) {
  return String(s == null ? '' : s)
    .replace(/<[^>]*>/g, ' ')
    .replace(/&nbsp;/gi, ' ').replace(/&amp;/gi, '&').replace(/&lt;/gi, '<')
    .replace(/&gt;/gi, '>').replace(/&quot;/gi, '"').replace(/&#39;/gi, "'")
    .replace(/\s+/g, ' ').trim();
}
/** 숫자 셀 → 숫자. 빈칸/대시는 null(병합·미표기 구분용), %·콤마 제거 */
function usNum_(s) {
  var t = String(s == null ? '' : s).replace(/[,\s%]/g, '').replace(/[–—]/g, '-');
  if (t === '' || t === '-') return null;
  var n = parseFloat(t.replace(/[^0-9.\-]/g, ''));
  return isNaN(n) ? null : n;
}
function usNum0_(v) { return v == null ? 0 : v; }
function usNorm_(s) { return String(s || '').toUpperCase().replace(/[^A-Z0-9]/g, ''); }
function usIsModel_(s) {
  if (!s) return false;
  if (US_CATS[s]) return false;
  if (/계$|합계|총/.test(s)) return false;
  if (/^(제품군|제품|목표|실적|방문|자가|당월|전월|전월비|달성)/.test(s)) return false;
  if (s === '안마의자') return true;
  return /[A-Za-z]/.test(s) && /\d/.test(s);
}
function usPrevYm_(ym) {
  var p = String(ym).split('-'), y = +p[0], m = +p[1] - 1;
  if (m < 1) { m = 12; y -= 1; }
  return y + '-' + ('0' + m).slice(-2);
}
/* 시트가 'YYYY-MM'/'YYYY-MM-DD' 칸을 Date 로 자동변환해 와도 문자열 키로 되돌림(안 하면 String(Date)로 깨짐). */
function usYmStr_(v) {
  if (Object.prototype.toString.call(v) === '[object Date]') {
    if (isNaN(v.getTime())) return '';
    return v.getFullYear() + '-' + ('0' + (v.getMonth() + 1)).slice(-2);
  }
  var s = String(v == null ? '' : v).trim(), m = s.match(/(\d{4})\D+(\d{1,2})/);
  return m ? (m[1] + '-' + ('0' + (+m[2])).slice(-2)) : s;
}
function usDayStr_(v) {
  if (Object.prototype.toString.call(v) === '[object Date]') {
    if (isNaN(v.getTime())) return '';
    return v.getFullYear() + '-' + ('0' + (v.getMonth() + 1)).slice(-2) + '-' + ('0' + v.getDate()).slice(-2);
  }
  var s = String(v == null ? '' : v).trim(), m = s.match(/(\d{4})\D+(\d{1,2})\D+(\d{1,2})/);
  return m ? (m[1] + '-' + ('0' + (+m[2])).slice(-2) + '-' + ('0' + (+m[3])).slice(-2)) : s;
}

/* ── 메일 본문 HTML → {curYm, prevYm, rows[]} ──
 *   제품행 제품 뒤 논리열 9개: [목표, 실적, 방문, 자가, %, 실적(전월), 방문(전월), 자가(전월), 전월비%]
 *   목표가 rowspan 병합된 행(P-2201N 쌍 등)은 값셀 8개 → 목표는 앵커행에만 귀속(합계 중복 방지). */
function usParseBody_(html, mailYm) {
  if (!html) return null;
  var curYm = mailYm, prevYm = usPrevYm_(mailYm);
  var rows = [], section = '', trRe = /<tr\b[^>]*>([\s\S]*?)<\/tr>/gi, m;
  while ((m = trRe.exec(html))) {
    var inner = m[1], cells = [], tdRe = /<t[dh]\b[^>]*>([\s\S]*?)<\/t[dh]>/gi, c;
    while ((c = tdRe.exec(inner))) cells.push(usStrip_(c[1]));
    if (!cells.length) continue;
    // 제품군(카테고리) 갱신 — 같은 행에 모델이 와도 함께 처리
    for (var i = 0; i < cells.length; i++) if (US_CATS[cells[i]]) { section = cells[i]; break; }
    // 모델 셀 찾기
    var mi = -1;
    for (var j = 0; j < cells.length; j++) if (usIsModel_(cells[j])) { mi = j; break; }
    if (mi < 0) continue;
    var vc = cells.slice(mi + 1);
    // 목표열 위치(off): 보통 제품 다음 첫 셀이 목표(off=1). 단 목표가 rowspan 병합된 행(색상변형 쌍)은
    //   첫 셀이 곧 실적(off=0). 셀 개수에 의존하면 메일이 끝 빈칸 <td>를 생략할 때 오판 → '실적=방문+자가'
    //   항등식으로 판정: off=1 이 성립하면 목표 있음, 아니면서 off=0 이 성립하면 병합행으로 봄.
    function fits_(o) { var a = usNum_(vc[o]), v = usNum_(vc[o + 1]), s = usNum_(vc[o + 2]); return a != null && a === usNum0_(v) + usNum0_(s); }
    var off, target;
    if (fits_(1) || !fits_(0)) { off = 1; target = usNum_(vc[0]); }   // 기본: 첫 셀=목표
    else { off = 0; target = null; }                                  // 병합행 → 목표는 앵커행에만 귀속
    var actCur = usNum_(vc[off + 0]), visitCur = usNum_(vc[off + 1]), selfCur = usNum_(vc[off + 2]);
    if (actCur == null && (visitCur != null || selfCur != null)) actCur = usNum0_(visitCur) + usNum0_(selfCur);
    var actPrev = usNum_(vc[off + 4]), visitPrev = usNum_(vc[off + 5]), selfPrev = usNum_(vc[off + 6]);
    if (actPrev == null && (visitPrev != null || selfPrev != null)) actPrev = usNum0_(visitPrev) + usNum0_(selfPrev);
    rows.push({
      section: section, model: cells[mi].trim(), target: target,
      actCur: actCur, visitCur: visitCur, selfCur: selfCur,
      actPrev: actPrev, visitPrev: visitPrev, selfPrev: selfPrev,
      hasPrev: actPrev != null
    });
  }
  if (!rows.length) return null;
  return { curYm: curYm, prevYm: prevYm, rows: rows };
}

/* ── Gmail 스캔 → (월,모델) upsert ── */
function usSync() {
  var lock = LockService.getScriptLock();
  try { lock.waitLock(20000); } catch (e) {}
  try {
    var sh = usSheet_();
    var last = sh.getLastRow(), map = {}, data = [], changed = false;
    if (last >= 2) {
      sh.getRange(2, 1, last - 1, US_HEAD.length).getValues().forEach(function (r) {
        var ym = usYmStr_(r[0]); if (!ym || !r[1]) return; r[0] = ym;      // Date 변환분 문자열로 복원
        map[ym + '||' + r[1]] = data.length; data.push(r);
      });
    }
    function upsert(ym, model, section, target, actual, visit, self, kind, asof) {
      if (!ym || !model) return;
      var rec = [ym, model, section || '', (target == null ? '' : target), usNum0_(actual), usNum0_(visit), usNum0_(self), kind, asof];
      var key = ym + '||' + model, idx = map[key];
      if (idx == null) { map[key] = data.length; data.push(rec); changed = true; return; }
      var old = data[idx];
      if (String(asof) > String(old[8])) {                       // 최신 스냅샷 승
        if ((rec[3] === '' || rec[3] == null) && old[3] !== '') rec[3] = old[3];   // 목표는 유지(전월행엔 없음)
        data[idx] = rec; changed = true;
      }
    }

    // 일별: 날짜별 당월 누계 실적 스냅샷 upsert (같은 (asof,model)은 덮어쓰기)
    var daySh = usDaySheet_(), dlast = daySh.getLastRow(), dmap = {}, ddata = [], dchanged = false;
    if (dlast >= 2) {
      daySh.getRange(2, 1, dlast - 1, US_DAY_HEAD.length).getValues().forEach(function (r) {
        var asof = usDayStr_(r[0]); if (!asof || !r[2]) return; r[0] = asof; r[1] = usYmStr_(r[1]);
        dmap[asof + '||' + r[2]] = ddata.length; ddata.push(r);
      });
    }
    function dupsert(asof, ym, model, section, cum) {
      if (!asof || !model) return;
      var rec = [asof, ym || '', model, section || '', usNum0_(cum)];
      var key = asof + '||' + model, idx = dmap[key];
      if (idx == null) { dmap[key] = ddata.length; ddata.push(rec); dchanged = true; return; }
      var old = ddata[idx];
      if (String(usNum0_(cum)) !== String(old[4])) { ddata[idx] = rec; dchanged = true; }   // 값 바뀐 재수신만 갱신
    }

    var q = 'from:' + PSI.us.sender + ' subject:(' + PSI.us.subject + ') newer_than:' + PSI.us.days + 'd';
    var threads = GmailApp.search(q, 0, 150), parsed = 0;
    threads.forEach(function (t) {
      t.getMessages().forEach(function (msg) {
        var mailYm = Utilities.formatDate(msg.getDate(), 'Asia/Seoul', 'yyyy-MM');
        var asof = Utilities.formatDate(msg.getDate(), 'Asia/Seoul', 'yyyy-MM-dd');
        var p = usParseBody_(msg.getBody(), mailYm);
        if (!p) return;
        parsed++;
        p.rows.forEach(function (r) {
          upsert(p.curYm, r.model, r.section, r.target, r.actCur, r.visitCur, r.selfCur, 'cur', asof);
          if (r.hasPrev) upsert(p.prevYm, r.model, r.section, null, r.actPrev, r.visitPrev, r.selfPrev, 'prev', asof);
          dupsert(asof, p.curYm, r.model, r.section, r.actCur);   // 당월 누계만 일별 스냅샷에
        });
      });
    });
    if (changed) {
      if (last >= 2) sh.getRange(2, 1, last - 1, US_HEAD.length).clearContent();
      if (data.length) sh.getRange(2, 1, data.length, US_HEAD.length).setValues(data);
    }
    if (dchanged) {
      if (dlast >= 2) daySh.getRange(2, 1, dlast - 1, US_DAY_HEAD.length).clearContent();
      if (ddata.length) daySh.getRange(2, 1, ddata.length, US_DAY_HEAD.length).setValues(ddata);
    }
    return { parsed: parsed, rows: data.length, days: ddata.length, months: usMonths_(data), latest: usLatest_(data), sheetUrl: sh.getParent().getUrl() };
  } finally {
    try { lock.releaseLock(); } catch (e) {}
  }
}
function usMonths_(data) { var s = {}; data.forEach(function (r) { if (r[0]) s[r[0]] = 1; }); return Object.keys(s).sort(); }
function usLatest_(data) { var m = usMonths_(data); return m.length ? m[m.length - 1] : ''; }

/* ── 통합 자재마스터 '국가별'(국가코드 US) → 사용모델 → 자재코드 맵 (6h 캐시) ── */
function usMatMap_() {
  var cache = CacheService.getUserCache(), hit = cache.get('us_matmap2');
  if (hit) { try { return JSON.parse(hit); } catch (e) {} }
  var exact = {}, list = [];
  try {
    var sh = SpreadsheetApp.openById(FOB_BOOK).getSheetById(FOB_GID);
    var V = sh.getDataRange().getDisplayValues();
    for (var r = 1; r < V.length; r++) {
      var row = V[r];
      if (usNorm_(row[15]) !== 'US') continue;                  // 국가코드
      var code = String(row[1] || '').trim();                   // 자재코드
      if (!code) continue;
      var raw = String(row[7] || '');                           // 사용 모델(복수/장식어 포함 가능)
      raw.split(/[,\n/]/).concat([code]).forEach(function (mm) { var k = usNorm_(mm); if (k && exact[k] == null) exact[k] = code; });
      // 부분매칭용: 사용모델이 '미주향 윈디3 CHP-6330L'·'CHPI-5820L_WT'·'BAS42-BEUS'·'CHP-5710L(US-700076)'처럼 장식돼 정확일치가 깨지는 경우 대비
      if (raw && !/DUMMY/i.test(raw)) { var lk = usNorm_(raw); if (lk.length >= 5) list.push([lk, code]); }
    }
  } catch (e) { /* 마스터 접근 실패 → 빈 맵(모델명만 표시) */ }
  var out = { exact: exact, list: list };
  try { cache.put('us_matmap2', JSON.stringify(out), 21600); } catch (e) {}
  return out;
}
function usCodeOf_(mm, model) {
  var map = (mm && mm.exact) || mm || {}, list = (mm && mm.list) || [];
  var k = usNorm_(model);
  if (map[k]) return map[k];
  // 사용모델열이 판매모델명을 '포함'하면 그 코드(장식어 _WT·US·(US-xxx)·미주향 등 대응). 오매칭 방지로 5자 이상만.
  if (k.length >= 5) { for (var i = 0; i < list.length; i++) { if (list[i][0].indexOf(k) >= 0) return list[i][1]; } }
  var k2 = k.replace(/\([^)]*\)/g, '').replace(/(W|B|G|GR|GN|WT|BK)$/, '');   // 색상 접미 제거 후 재시도
  return map[k2] || '';
}

/* ── 집계용: 시트 → (월,모델) 정규화 ── */
function usRows_() {
  var sh = usSheet_(), url = sh.getParent().getUrl(), last = sh.getLastRow();
  if (last < 2) return { url: url, recs: [] };
  var V = sh.getRange(2, 1, last - 1, US_HEAD.length).getValues(), recs = [];
  V.forEach(function (r) {
    if (!r[0] || !r[1]) return;
    recs.push({ ym: usYmStr_(r[0]), model: String(r[1]), section: String(r[2] || ''),
      target: r[3] === '' || r[3] == null ? null : +r[3], actual: +r[4] || 0 });
  });
  return { url: url, recs: recs };
}

/* ── 일별: 날짜별 당월 누계 스냅샷 → (asof,model)별 증분(=그날 판매) ── */
function usDayRows_() {
  var sh = usDaySheet_(), url = sh.getParent().getUrl(), last = sh.getLastRow();
  if (last < 2) return { url: url, recs: [] };
  var V = sh.getRange(2, 1, last - 1, US_DAY_HEAD.length).getValues(), recs = [];
  V.forEach(function (r) {
    if (!r[0] || !r[2]) return;
    recs.push({ asof: usDayStr_(r[0]), ym: usYmStr_(r[1]), model: String(r[2]), section: String(r[3] || ''), cum: +r[4] || 0 });
  });
  return { url: url, recs: recs };
}
/** (model,ym)별로 날짜 정렬 후 전일 대비 증분.
 *   첫 관측일이 그 달 1일이면 그 값이 곧 하루치. 1일이 아니면(= 그 이전 일자 메일이 없어 누계가 통째로 잡히는 날)
 *   '누계 기준일'로만 쓰고 일별 막대에서는 제외(오해 방지). → 10일부터 진짜 하루치만 나옴. */
function usDailyDeltas_(recs) {
  var g = {};
  recs.forEach(function (r) { var k = r.model + '||' + r.ym; (g[k] = g[k] || []).push(r); });
  var out = [];
  Object.keys(g).forEach(function (k) {
    var arr = g[k].sort(function (a, b) { return a.asof < b.asof ? -1 : a.asof > b.asof ? 1 : 0; });
    var prev = 0;
    arr.forEach(function (r, i) {
      if (i === 0) {
        prev = r.cum;
        if (+String(r.asof).slice(8, 10) !== 1) return;     // 1일이 아니면 기준일로만(막대 생성 안 함)
        out.push({ asof: r.asof, ym: r.ym, model: r.model, section: r.section, sales: r.cum });
        return;
      }
      var sales = r.cum - prev; prev = r.cum;
      out.push({ asof: r.asof, ym: r.ym, model: r.model, section: r.section, sales: sales });
    });
  });
  return out;
}

function getSalesUsDaily_(filter) {
  var raw = usDayRows_();
  if (!raw.recs.length) {
    return { ok: true, country: 'us', empty: true, sheetUrl: raw.url, rows: 0, periodLabel: '자료 없음',
      kpi: [], trend: { labels: [], series: [] }, table: { cols: [], rows: [] },
      basis: '아직 일별 누적이 없어요. 새로고침하면 매일 받은 "미국법인 영업본부 실적현황" 메일의 당월 누계를 날짜별로 쌓아요(메일 보관 기간 안의 날짜부터).' };
  }
  var deltas = usDailyDeltas_(raw.recs);
  var keys = salesKeys_({ unit: 'd', mode: filter.mode, values: filter.values, from: filter.from, to: filter.to });
  var keySet = {}; keys.forEach(function (k) { keySet[k] = 1; });
  var model = filter.model || '';
  var perKey = {}; keys.forEach(function (k) { perKey[k] = 0; });
  var bySku = {}, secSku = {}, total = 0, rows = 0;
  deltas.forEach(function (r) {
    if (usSkipModel_(r.model)) return;              // D-3~D-12 등 비제품(조직) 행 제외
    if (!keySet[r.asof]) return;
    bySku[r.model] = (bySku[r.model] || 0) + r.sales;
    if (r.section) secSku[r.model] = r.section;
    rows += r.sales;
    if (!model || r.model === model) { total += r.sales; perKey[r.asof] += r.sales; }
  });

  var matMap = usMatMap_();
  var skuRows = Object.keys(bySku).sort(function (a, b) { return bySku[b] - bySku[a]; }).map(function (s, i) {
    return { rank: i + 1, name: s, code: usCodeOf_(matMap, s), cat: secSku[s] || '', sales: bySku[s] };
  });
  var series = [{ name: '일별 판매(증분)', data: keys.map(function (k) { return perKey[k] || 0; }), color: '#185FA5', type: 'bar', axis: 'y' }];

  return {
    ok: true, stockCold: !stock.cached, country: 'us', sheetUrl: raw.url, rows: rows, model: model,
    periodLabel: salesPeriodLabel_('d', keys),
    kpi: [
      { k: '일별 판매 합', v: total, s: '선택 기간 증분' + (model ? ' · ' + model : '') },
      { k: '일평균', v: keys.length ? Math.round(total / keys.length) : 0, s: '선택일 평균' },
      { k: '판매 모델 수', v: skuRows.length, s: '선택 기간' }
    ],
    trend: { labels: keys, series: series },
    table: {
      cols: [
        { key: 'code', label: '자재코드', align: 'left', mute: true },
        { key: 'name', label: '제품', align: 'left', em: true },
        { key: 'cat', label: '제품군', align: 'left', mute: true },
        { key: 'sales', label: '일별판매', align: 'right' }
      ],
      rows: salesCatRows_(skuRows, null, filter.cat)
    },
    basis: '· <b>일별 판매</b> = 매일 받은 "미국법인 영업본부 실적현황" 메일의 <b>당월 누계 실적</b>의 전일(직전 스냅샷) 대비 증분.<br>· 주말 등 메일이 없는 날의 판매는 다음 스냅샷 날짜에 합산돼요.<br>· 데이터가 <b>달 중간부터</b> 시작하면 그 첫날은 <b>누계 기준일</b>로만 쓰고 막대에선 빼서, 그 다음날부터 진짜 하루치만 보여줘요(그만큼 그달 일별 합은 월 실적보다 적을 수 있어요).<br>· 제품을 누르면 그 제품만 일별로 봐요.'
  };
}

function getSalesUsInit_() {
  try { usSync(); } catch (e) { /* Gmail 실패해도 기존 누적으로 진행 */ }
  var raw = usRows_();
  var ys = {}, ms = {};
  raw.recs.forEach(function (r) { var p = r.ym.split('-'); if (p[0]) { ys[p[0]] = 1; ms[r.ym] = 1; } });
  var ds = {};
  usDayRows_().recs.forEach(function (r) { if (r.asof) ds[r.asof] = 1; });   // 일별 스냅샷 날짜
  var res = salesPeriods_(ys, ms, ds, raw.url);
  res.empty = Object.keys(ms).length === 0;
  return res;
}

function getSalesUs_(filter) {
  filter = filter || {};
  if ((filter.unit || 'm') === 'd') return getSalesUsDaily_(filter);     // 일별은 날짜별 증분 경로
  var raw = usRows_();
  if (!raw.recs.length) {
    return { ok: true, country: 'us', empty: true, sheetUrl: raw.url, rows: 0, periodLabel: '자료 없음',
      kpi: [], trend: { labels: [], series: [] }, table: { cols: [], rows: [] },
      basis: '아직 누적된 미국 실적이 없어요. 새로고침하면 Gmail("미국법인 영업본부 실적현황")에서 읽어와요.' };
  }
  var unit = filter.unit || 'm';          // 월/년 집계
  var keys = salesKeys_({ unit: unit, mode: filter.mode, values: filter.values, from: filter.from, to: filter.to });
  var keySet = {}; keys.forEach(function (k) { keySet[k] = 1; });
  var model = filter.model || '';
  function ymKey(ym) { return unit === 'y' ? ym.slice(0, 4) : ym; }

  var perKey = {}, tgtKey = {}; keys.forEach(function (k) { perKey[k] = 0; tgtKey[k] = 0; });
  var bySku = {}, tgtSku = {}, secSku = {}, instByMonthM = {}, total = 0, tgtTotal = 0, rows = 0;
  raw.recs.forEach(function (r) {
    if (usSkipModel_(r.model)) return;              // D-3~D-12 등 비제품(조직) 행 제외
    instByMonthM[r.ym] = (instByMonthM[r.ym] || 0) + (+r.actual || 0);   // 총재고 차감 투영용(월별 실적)
    var k = ymKey(r.ym); if (!keySet[k]) return;
    bySku[r.model] = (bySku[r.model] || 0) + r.actual;
    if (r.target != null) tgtSku[r.model] = (tgtSku[r.model] || 0) + r.target;
    if (r.section) secSku[r.model] = r.section;
    rows += r.actual;
    if (!model || r.model === model) {
      total += r.actual; perKey[k] += r.actual;
      if (r.target != null) { tgtTotal += r.target; tgtKey[k] += r.target; }
    }
  });

  var usSkuMonth = {};   // 최근 3개월 월평균(실적)
  raw.recs.forEach(function (r) { if (usSkipModel_(r.model)) return; (usSkuMonth[r.model] = usSkuMonth[r.model] || {})[r.ym] = (usSkuMonth[r.model][r.ym] || 0) + (+r.actual || 0); });
  var usA3 = avg3BySku_(usSkuMonth, Utilities.formatDate(new Date(), 'Asia/Seoul', 'yyyy-MM'));

  var stock = corpStockSeries_('미국 방판');
  var latestMm = (stock.cached && stock.byMonthModel) ? (stock.byMonthModel[stock.latestYm] || {}) : {};
  var latestMmT = (stock.cached && stock.byMonthModelT) ? (stock.byMonthModelT[stock.latestYm] || {}) : {};   // 수불부 운송중 → 재고는 순수 기말
  var matMap = usMatMap_();
  var uitr = getThIntransit('미국 방판'), uilk = (uitr && uitr.lookup) || {};   // 수출현황 운송중(실시간, 참고)
  var uarr = getThArrival('미국 방판'), ualk = (uarr && uarr.lookup) || {};     // 수출현황 당월 도착(월 리셋, 참고)
  var skuRows = Object.keys(bySku).sort(function (a, b) { return bySku[b] - bySku[a]; }).map(function (s, i) {
    var nk = tsNorm_(s), t = tgtSku[s] || 0, st = (stock.cached && latestMm[nk] != null) ? (latestMm[nk] - (latestMmT[nk] || 0)) : null, code = usCodeOf_(matMap, s);   // 기말재고
    var tr = (stock.cached && latestMmT[nk] != null) ? latestMmT[nk] : null;   // 이동중 = 수불부 In-Transit
    var ex = uilk[nk]; if (ex == null && code) ex = uilk[tsNorm_(code)];   // 수출운송중
    var ar = ualk[nk]; if (ar == null && code) ar = ualk[tsNorm_(code)];   // 도착(당월)
    return { rank: i + 1, name: s, code: code, cat: secSku[s] || '', sales: bySku[s], avg3: usA3.avg[s] || 0,
      target: t || null, rate: t ? Math.round(bySku[s] / t * 1000) / 10 : null, stock: (st == null ? null : st), transit: (tr == null ? null : tr), exTransit: (ex == null ? null : ex), arrival: (ar == null ? null : ar) };
  });

  var series = [{ name: '판매실적', data: keys.map(function (k) { return perKey[k] || 0; }), color: '#185FA5', type: 'bar', axis: 'y' }];
  var hasTgt = keys.some(function (k) { return tgtKey[k] > 0; });
  if (hasTgt) series.push({ name: '목표', data: keys.map(function (k) { return tgtKey[k] || null; }), color: '#F5A623', type: 'line', axis: 'y' });
  var stockNote = stockLine_(series, keys, unit, model, stock, instByMonthM, '미국 방판');

  var rate = tgtTotal ? Math.round(total / tgtTotal * 1000) / 10 : null;
  return {
    ok: true, country: 'us', sheetUrl: raw.url, rows: rows, model: model,
    periodLabel: salesPeriodLabel_(unit, keys),
    kpi: [
      { k: '판매실적', v: total, s: '실적(방문+자가)' + (model ? ' · ' + model : '') },
      { k: '목표', v: tgtTotal, s: '선택 기간 합' },
      { k: '달성률(%)', v: rate, s: '실적 / 목표', color: rate == null ? 'mute' : (rate >= 100 ? 'over' : (rate < 60 ? 'under' : null)) },
      { k: '판매 모델 수', v: skuRows.length, s: '선택 기간' }
    ],
    trend: { labels: keys, series: series },
    table: {
      cols: [
        { key: 'code', label: '자재코드', align: 'left', mute: true },
        { key: 'name', label: '제품', align: 'left', em: true },
        { key: 'cat', label: '제품군', align: 'left', mute: true },
        { key: 'sales', label: '실적', align: 'right' },
        { key: 'avg3', label: '3개월평균', align: 'right', mute: true },
        { key: 'stock', label: '기말재고', align: 'right', mute: true }
      ],
      rows: salesCatRows_(skuRows, stock, filter.cat)
    },
    basis: '· <b>판매실적</b> = 메일(미국법인 영업본부 실적현황)의 <b>실적</b>(방문+자가), 월 기준. 당월은 매일 누계 갱신·전월은 확정. <b>3개월평균</b> = 최근 3개월(' + (usA3.months.join('·') || '—') + ') 월평균 실적.<br>· <b>목표</b>(주황선) = 메일 당월 목표. <b>기말재고</b> = 미국 방판 수불부 기말(순수) · <b>이동중</b> = 수불부 In-Transit(선적 후 당월 미입고). 기말+이동중 = 재고·PSI 총재고.<br>· <b>수출운송중</b> = 수출현황 실시간 운송중 · <b>도착</b> = 수출현황 당월 도착(월 리셋). 참고용(가용 미반영).<br>· <b>가용 = 기말재고 + 이동중 − 실적</b>, <b>회전월 = 가용 ÷ 월평균 실적</b>. 제품을 누르면 추이로 봐요.' + (stockNote ? '<br>· ' + stockNote : '')
  };
}

/* ── 편집기에서 실행: Gmail 권한 승인 + 최신 메일 파싱 확인 ── */
function checkUs() {
  var q = 'from:' + PSI.us.sender + ' subject:(' + PSI.us.subject + ') newer_than:' + PSI.us.days + 'd';
  var th = GmailApp.search(q, 0, 3);
  Logger.log('검색어: %s', q);
  Logger.log('찾은 스레드: %s', th.length);
  if (th.length) {
    var msg = th[0].getMessages()[0];
    var mailYm = Utilities.formatDate(msg.getDate(), 'Asia/Seoul', 'yyyy-MM');
    Logger.log('최신 메일 제목: %s / 받은날: %s / 당월: %s', msg.getSubject(), msg.getDate(), mailYm);
    var p = usParseBody_(msg.getBody(), mailYm);
    if (!p) { Logger.log('⚠ 파싱 실패 — 본문 표 구조 확인(usParseBody_).'); }
    else {
      Logger.log('당월: %s / 전월: %s / 제품행: %s', p.curYm, p.prevYm, p.rows.length);
      var map = usMatMap_(), tot = 0, tgt = 0;
      p.rows.forEach(function (r) {
        tot += usNum0_(r.actCur); tgt += usNum0_(r.target);
        Logger.log('  [%s] %s  코드=%s  목표=%s 실적=%s(방문%s/자가%s)  전월실적=%s',
          r.section, r.model, usCodeOf_(map, r.model), r.target, r.actCur, r.visitCur, r.selfCur, r.actPrev);
      });
      Logger.log('당월 실적 합: %s / 목표 합: %s', tot, tgt);
    }
  }
  var r = usSync();
  Logger.log('누적 결과 — 파싱 메일: %s / 총 행: %s / 월수: %s / 최신: %s', r.parsed, r.rows, r.months.length, r.latest);
  Logger.log('누적 시트: %s', r.sheetUrl);
}
