/**
 * SCM실 물류기준서 Q&A 챗봇 (검색형)
 * - 드라이브 'Ax용 DB' 폴더의 기준서 Google Docs 를 실시간으로 읽어 조항 단위로 색인
 * - 검색은 브라우저에서 수행 (외부 API 전송 없음)
 * - 문서를 고치면 캐시 만료(10분) 또는 화면의 '기준서 다시 읽기' 후 반영
 */

/* ===================== 설정 ===================== */
// key: 내부 키 / name: 화면 표시명 / title: 다른 기준서에서 「」로 인용할 때 쓰는 이름(복수 가능)
var DOCS = [
  { key: 'op',     id: '1kOr2k8dfpWaDzZpHPK2mSU8P-Gq0Doocil8NIoHdlbQ', name: '물류 운영 관리 기준서(총칙)',
    title: ['물류 운영 관리 기준서'] },
  { key: 'op_cat', id: '12GG2RP6c5_sM0AjzL_XPQLWjdyxoivpaQwxDFqLQacw', name: '분류별 물류 운영 관리 기준서',
    title: ['분류별 물류 운영 관리 기준서', '분류별 물류 운영 관리 지침'] },
  { key: 'claim',  id: '1LjsMumT-cM_jprkJ60Q3qSBphGEYbeOBqb3fYLLmlJE', name: '[별첨] 파손·멸실 배상 기준',
    title: ['물류 파트너사 파손·멸실 배상 기준'] },
  { key: 'bid',    id: '1op6xgqq_zbaiAsrzuV1gDWge031DD1bYIH2LMu3j7Po', name: '물류 입찰 선정 기준서',
    title: ['물류 입찰 선정 기준서'] },
  { key: 'bid_cat', id: '1ht3-7f4bV_78X3T7MppXK12h5zgv2H0gHz4G0KT8DEg', name: '분류별 물류 입찰 선정 기준서',
    title: ['분류별 물류 입찰 선정 기준서'] }
];
var CACHE_KEY = 'stdbot_index_v1';
var CACHE_SEC = 600;
var CHUNK = 30000; // CacheService 값 1개 100KB 제한 (한글 3byte)

/* ===================== 웹앱 ===================== */
function doGet() {
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('SCM실 물류기준서 Q&A')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

/** 화면에서 호출: 색인 JSON 문자열 반환 (force=true 면 캐시 무시) */
function getIndex(force) {
  var cache = CacheService.getScriptCache();
  if (!force) {
    var hit = readCache_(cache);
    if (hit) return hit;
  }
  var json = JSON.stringify(buildIndex_());
  writeCache_(cache, json);
  return json;
}

/** 편집기에서 실행해 권한 허용 + 파싱 결과 확인 */
function boot() {
  var idx = buildIndex_();
  idx.docs.forEach(function (d) {
    var n = idx.articles.filter(function (a) { return a.doc === d.key; }).length;
    Logger.log(d.name + ' : 조항 ' + n + '개 (수정 ' + d.updated + ')');
  });
}

/* ===================== 색인 ===================== */
function buildIndex_() {
  var docs = [], articles = [];
  DOCS.forEach(function (cfg) {
    var doc = DocumentApp.openById(cfg.id);
    var lines = docLines_(doc.getBody());
    parseLines_(lines, cfg.key).forEach(function (a) { articles.push(a); });
    docs.push({
      key: cfg.key, name: cfg.name, title: cfg.title, docName: doc.getName(),
      url: 'https://docs.google.com/document/d/' + cfg.id + '/edit',
      updated: Utilities.formatDate(DriveApp.getFileById(cfg.id).getLastUpdated(), 'Asia/Seoul', 'yyyy-MM-dd HH:mm')
    });
  });
  return { docs: docs, articles: articles, built: Utilities.formatDate(new Date(), 'Asia/Seoul', 'yyyy-MM-dd HH:mm') };
}

/** 문서 본문을 줄 배열로. 표는 행마다 '셀 | 셀' 한 줄, 번호 목록은 번호를 직접 매김 */
function docLines_(body) {
  var out = [], counters = {};
  for (var i = 0; i < body.getNumChildren(); i++) {
    var el = body.getChild(i), type = el.getType();
    if (type === DocumentApp.ElementType.TABLE) {
      counters = {};
      var t = el.asTable();
      for (var r = 0; r < t.getNumRows(); r++) {
        var row = t.getRow(r), cells = [];
        for (var c = 0; c < row.getNumCells(); c++) cells.push(row.getCell(c).getText().replace(/\s*\n\s*/g, ' / ').trim());
        out.push('| ' + cells.join(' | '));
      }
    } else if (type === DocumentApp.ElementType.LIST_ITEM) {
      var li = el.asListItem(), lv = li.getNestingLevel(), key = li.getListId() + ':' + lv;
      Object.keys(counters).forEach(function (k) {
        var p = k.split(':'); if (p[0] === li.getListId() && +p[1] > lv) delete counters[k];
      });
      counters[key] = (counters[key] || 0) + 1;
      var g = li.getGlyphType(), G = DocumentApp.GlyphType;
      var mark = (g === G.BULLET || g === G.HOLLOW_BULLET || g === G.SQUARE_BULLET) ? '·' : counters[key] + '.';
      out.push(new Array(lv + 1).join('  ') + mark + ' ' + li.getText());
    } else if (type === DocumentApp.ElementType.PARAGRAPH) {
      out.push(el.asParagraph().getText());
    }
  }
  return out;
}

/**
 * 줄 배열 → 조항 배열. 장(제N장 제목)·부칙을 따라가며 '제N조(제목)' 줄에서 조항을 나눈다.
 * 순수 함수 (브라우저 테스트에서도 그대로 사용)
 */
function parseLines_(lines, docKey) {
  var arts = [], cur = null, chapter = '', seen = {};
  lines.forEach(function (raw) {
    var line = String(raw).replace(/\r/g, '').replace(/\s+$/, '');
    var t = line.trim();
    var ch = t.match(/^제\s*(\d+)\s*장\s+(\S.*)$/);
    if (ch && t.length < 40) { chapter = '제' + ch[1] + '장 ' + ch[2].replace(/\s+/g, ' '); cur = null; return; }
    if (/^부\s*칙/.test(t)) { chapter = '부칙'; cur = null; return; }
    var ar = t.match(/^제\s*(\d+)\s*조\s*\(/);
    if (ar) {
      var close = matchParen_(t, t.indexOf('('));
      if (close > 0) {
        var no = +ar[1], id = docKey + (chapter === '부칙' ? '-부칙' : '') + '-' + no;
        if (seen[id]) id += '_' + arts.length;
        seen[id] = 1;
        cur = { id: id, doc: docKey, chapter: chapter, no: no, title: t.slice(t.indexOf('(') + 1, close).trim(), lines: [] };
        var rest = t.slice(close + 1).trim();
        if (rest) cur.lines.push(rest);
        arts.push(cur);
        return;
      }
    }
    if (cur && t) cur.lines.push(line);
  });
  return arts.map(function (a) {
    return { id: a.id, doc: a.doc, chapter: a.chapter, no: a.no, title: a.title, body: a.lines.join('\n') };
  });
}

function matchParen_(s, open) {
  var depth = 0;
  for (var i = open; i < s.length; i++) {
    if (s[i] === '(') depth++;
    else if (s[i] === ')' && --depth === 0) return i;
  }
  return -1;
}

/* ===================== 캐시 ===================== */
function readCache_(cache) {
  var n = cache.get(CACHE_KEY + '_n');
  if (!n) return null;
  var keys = [];
  for (var i = 0; i < +n; i++) keys.push(CACHE_KEY + '_' + i);
  var got = cache.getAll(keys), parts = [];
  for (var j = 0; j < keys.length; j++) {
    if (got[keys[j]] == null) return null;
    parts.push(got[keys[j]]);
  }
  return parts.join('');
}

function writeCache_(cache, json) {
  var vals = {}, n = Math.ceil(json.length / CHUNK);
  for (var i = 0; i < n; i++) vals[CACHE_KEY + '_' + i] = json.slice(i * CHUNK, (i + 1) * CHUNK);
  vals[CACHE_KEY + '_n'] = String(n);
  cache.putAll(vals, CACHE_SEC);
}
