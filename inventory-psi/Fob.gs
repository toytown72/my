/**
 * FOB 산출 탭 — 국가·원가(KRW) 입력 → FOB(USD) 자동 산출, 누적 이력 저장, 통합 자재마스터 등록.
 *   계산식(첨부 "FOB산출_…_SPS03" 엑셀과 동일):
 *     원가(USD) = ROUND(원가(KRW) ÷ 환율, 2)
 *     FOB(USD)  = ROUND(원가(USD) ÷ 0.763, 2)        (0.763 = 1 − 판관비 0.157 − 영업이익 0.08)
 *     판관비(USD) = FOB × 0.157,  영업이익(USD) = FOB × 0.08
 *   누적/등록 대상: 통합 자재마스터 스프레드시트(FOB_BOOK). 이력 = 'FOB_산출이력' 시트(없으면 자동 생성),
 *     등록 = '국가별' 탭(gid FOB_GID)의 단가(USD)·출처·수정일·수정자 갱신(없으면 행 추가).
 *
 *   saveFob(batch)          : {id, fx, items[]} → 이력 시트에 누적(같은 id 재저장 방지). 저장 건수 반환.
 *   getFobHistory()         : 최근 100건 이력 [표시문자열 배열] (최신순)
 *   registerFobMaster(id)   : 그 id 이력을 통합 자재마스터 '국가별' 탭에 반영. 갱신/추가한 건수 반환.
 *   checkFob()              : 편집기 1회 실행 → 권한 승인 + 시트 헤더 확인(로그)
 */
var FOB_BOOK = '1AWWayYG0zh5ThxlKSjV4yD2nm_MdsCC6hWMCguFVsRg';   // 통합 자재마스터 스프레드시트
var FOB_GID = 87008438;                                          // '국가별' 탭 (등록 대상)
// 키 → [국가, 법인코드/법인표기, 국가코드(마스터), 법인명(마스터 '법인'열 매칭용)]
// 미국은 법인 3개(방판·시판·네코아)를 각각 별도 키로 둬 행별 선택 — 마스터 '국가별' 탭의 (국가코드 US + 법인) 기준 매칭.
var FOB_COUNTRY = {
  TH: ['태국', '700002', 'TH', ''], ID: ['인니', '701412', 'ID', ''], VN: ['베트남', '701437', 'VN', ''],
  USB: ['미국', '미국 방판', 'US', '미국 방판'], USC: ['미국', '미국 시판', 'US', '미국 시판'], USN: ['미국', '네코아', 'US', '네코아'],
  MY: ['말련', '700010', 'MY', '']
};
// 국가별 FOB 요율 (판관비율 sga · 대당영업이익률 margin). FOB(USD) = 원가(USD) ÷ (1 − sga − margin).
//   말련은 영업이익률 12.5%(상품기획 적용 8~12.5% 준용) → ÷0.718. 그 외 8% → ÷0.763.
var FOB_RATE = {
  TH: { sga: 0.157, margin: 0.08 }, ID: { sga: 0.157, margin: 0.08 }, VN: { sga: 0.157, margin: 0.08 },
  USB: { sga: 0.157, margin: 0.08 }, USC: { sga: 0.157, margin: 0.08 }, USN: { sga: 0.157, margin: 0.08 },
  MY: { sga: 0.157, margin: 0.125 }
};
function fobRate_(country) { return FOB_RATE[country] || { sga: 0.157, margin: 0.08 }; }
var FOB_LOG = 'FOB_산출이력';
var FOB_HEADER = '산출ID|일시|국가코드|법인코드|국가|제품코드|제품명|자재코드|자재명|영문명|구분|원가(KRW)|환율|판관비율|마진율|원가(USD)|판관비(USD)|영업이익(USD)|FOB(USD)|등록일'.split('|');

function fobBook_() { return SpreadsheetApp.openById(FOB_BOOK); }
function fobText_(v) { var t = String(v == null ? '' : v).trim().slice(0, 300); return /^[=+@\-]/.test(t) ? "'" + t : t; }
function fobCheck_(sheet, headers) {
  if (!sheet || sheet.getRange(1, 1, 1, headers.length).getDisplayValues()[0].join('|') !== headers.join('|'))
    throw new Error('시트 헤더를 확인해 주세요. (' + (sheet ? sheet.getName() : '시트 없음') + ')');
}
function fobLocked_(fn) {
  var lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try { var result = fn(fobBook_()); SpreadsheetApp.flush(); return result; }
  finally { lock.releaseLock(); }
}
function fobAppend_(sheet, rows) {
  var start = sheet.getLastRow() + 1, end = start + rows.length - 1;
  if (end > sheet.getMaxRows()) sheet.insertRowsAfter(sheet.getMaxRows(), end - sheet.getMaxRows());
  sheet.getRange(start, 1, rows.length, rows[0].length).setValues(rows);
  return start;
}

/** 통합 자재마스터 '국가별' 탭의 (국가키|자재코드) → 품명 맵. 중복(이미 등록된 부품) 판정용. */
function fobMasterKeySet_(book) {
  var master = book.getSheetById(FOB_GID);
  var columns = '국가|자재코드|품명(KOR)|품명(ENG)|대분류|중분류|소분류|사용 모델|단가(USD)|공급 상태|상태 원문|비고|출처|수정일|수정자|국가코드|법인|생산처'.split('|');
  fobCheck_(master, columns);
  var disp = master.getDataRange().getDisplayValues(), set = {};
  for (var i = 1; i < disp.length; i++) {
    var r = disp[i], k = fobRowKey_(r), code = String(r[1]).trim();
    if (!k || !code) continue;
    set[k + '|' + code] = r[2] || r[3] || '';
  }
  return set;
}

/** FOB 입력 품목 중 자재마스터에 이미 있는 (국가+자재코드) 조합을 반환 — [{country, code, name}] (화면 사전 안내용). */
function fobCheckDupes(items) {
  if (!Array.isArray(items) || !items.length) return [];
  var set = fobMasterKeySet_(fobBook_()), out = [], seen = {};
  items.forEach(function (x) {
    var country = String(x && x.country || '').trim(), code = String(x && x.code || '').trim();
    if (!country || !code) return;
    var key = country + '|' + code;
    if (Object.prototype.hasOwnProperty.call(set, key) && !seen[key]) { seen[key] = 1; out.push({ country: country, code: code, name: set[key] }); }
  });
  return out;
}

/** 산출 이력 저장 — {id, fx, items:[{country,modelCode,model,code,name,english,type,cost}]} */
function saveFob(batch) {
  return fobLocked_(function (book) {
    var id = batch.id, fx = batch.fx, items = batch.items;
    if (!/^[0-9a-f-]{36}$/i.test(id) || !isFinite(fx) || fx <= 0 || fx > 100000 || !Array.isArray(items) || !items.length || items.length > 500)
      throw new Error('산출 조건을 확인해 주세요.');
    var now = new Date(), round = function (n) { return Math.round(n * 100 + 1e-9) / 100; };
    var rows = items.map(function (x) {
      if (!Object.prototype.hasOwnProperty.call(FOB_COUNTRY, x.country) || !isFinite(x.cost) || x.cost < 0 || x.cost > 1e12 ||
        !String(x.code || '').trim() || !String(x.name || '').trim() || ['본품', 'AS자재'].indexOf(x.type) < 0)
        throw new Error('국가·자재코드·자재명·원가를 확인해 주세요.');
      var cc = FOB_COUNTRY[x.country], country = cc[0], company = cc[1];
      var rt = fobRate_(x.country), div = 1 - rt.sga - rt.margin;
      var usd = round(x.cost / fx), fob = round(usd / div);
      return [id, now, x.country, company, country, fobText_(x.modelCode), fobText_(x.model), fobText_(x.code), fobText_(x.name), fobText_(x.english),
        x.type, x.cost, fx, rt.sga, rt.margin, usd, round(fob * rt.sga), round(fob * rt.margin), fob, ''];
    });
    // 자재마스터에 이미 있는 (국가+자재코드)는 FOB 생성 불가 — 중복 등록 방지
    var dupSet = fobMasterKeySet_(book), dups = [];
    items.forEach(function (x) {
      var key = String(x.country) + '|' + String(x.code || '').trim();
      if (Object.prototype.hasOwnProperty.call(dupSet, key))
        dups.push('[' + (FOB_COUNTRY[x.country] ? FOB_COUNTRY[x.country][0] : x.country) + '] ' + String(x.code).trim() + (dupSet[key] ? (' ' + dupSet[key]) : ''));
    });
    if (dups.length) throw new Error('이미 자재마스터에 등록된 부품은 FOB 생성이 안돼요(국가+코드 동일): ' + dups.join(', ') + '. 중복 부품을 빼고 저장해 주세요.');
    var sheet = book.getSheetByName(FOB_LOG);
    if (!sheet) { sheet = book.insertSheet(FOB_LOG); fobAppend_(sheet, [FOB_HEADER]); sheet.setFrozenRows(1); }
    fobCheck_(sheet, FOB_HEADER);
    var last = sheet.getLastRow();
    if (last > 1 && sheet.getRange(2, 1, last - 1, 1).createTextFinder(id).matchEntireCell(true).findNext()) return rows.length;
    var start = fobAppend_(sheet, rows);
    sheet.getRange(start, 14, rows.length, 2).setNumberFormat('0.00%');
    sheet.getRange(start, 16, rows.length, 4).setNumberFormat('0.00');
    return rows.length;
  });
}

/** 최근 산출 이력 (최신순, 최대 100건) — 화면 표시용 문자열 배열 */
function getFobHistory() {
  var sheet = fobBook_().getSheetByName(FOB_LOG);
  if (!sheet) return [];
  fobCheck_(sheet, FOB_HEADER);
  var last = sheet.getLastRow(), count = Math.min(last - 1, 100);
  return count ? sheet.getRange(last - count + 1, 1, count, FOB_HEADER.length).getDisplayValues().reverse() : [];
}

/** 통합 자재마스터 '국가별' 탭에 등록 — 해당 id 이력의 (국가+자재코드) 조합을 갱신/추가 */
function registerFobMaster(id) {
  return fobLocked_(function (book) {
    var log = book.getSheetByName(FOB_LOG), master = book.getSheetById(FOB_GID);
    fobCheck_(log, FOB_HEADER);
    var columns = '국가|자재코드|품명(KOR)|품명(ENG)|대분류|중분류|소분류|사용 모델|단가(USD)|공급 상태|상태 원문|비고|출처|수정일|수정자|국가코드|법인|생산처'.split('|');
    fobCheck_(master, columns);
    var saved = log.getDataRange().getValues().map(function (r, i) { return { r: r, i: i + 1 }; }).filter(function (o) { return o.r[0] === id; });
    if (!saved.length) throw new Error('산출 이력을 먼저 저장해 주세요.');
    var lookup = new Map(), updates = new Map();
    master.getDataRange().getDisplayValues().slice(1).forEach(function (r, i) {
      var code = fobRowKey_(r);
      if (!code || !r[1]) return;
      var key = code + '|' + String(r[1]).trim();
      lookup.set(key, lookup.has(key) ? 0 : i + 2);
    });
    var pending = saved.filter(function (o) { return !o.r[19]; });
    pending.forEach(function (o) {
      var r = o.r, key = r[2] + '|' + r[7];
      if (lookup.get(key) === 0 || (updates.has(key) && updates.get(key)[18] !== r[18]))
        throw new Error('국가·자재 조합 중복을 확인해 주세요. ' + r[7]);
      updates.set(key, r);
    });
    var now = new Date(), email = '';
    try { email = Session.getActiveUser().getEmail() || ''; } catch (e) {}
    var changed = 0;
    updates.forEach(function (r, key) {
      var row = lookup.get(key);
      if (row) {
        master.getRange(row, 9).setValue(r[18]);
        master.getRange(row, 13, 1, 3).setValues([['FOB 산출', now, email]]);
      } else {
        var cc = FOB_COUNTRY[r[2]] || [r[4], r[3], r[2], ''];
        fobAppend_(master, [[fobText_(r[4]), fobText_(r[7]), fobText_(r[8]), fobText_(r[9]), '', '', '', fobText_(r[6]), r[18], '', '', '', 'FOB 산출', now, email, cc[2], fobText_(cc[3] || cc[0] || ''), '']]);   // [2026-12-11] 법인 빈 칸 → 국가 이름(태국·인니·베트남)
      }
      changed++;
    });
    fobEnsureItems_(book, updates, now, email);     // 신규 자재코드를 [품목] 탭에도 추가 → 품목 목록에 바로 뜨게
    SpreadsheetApp.flush();
    if (pending.length) log.getRangeList(pending.map(function (o) { return 'T' + o.i; })).setValue(now);
    return updates.size;
  });
}

/** 등록된 자재코드가 통합 마스터 [품목] 탭에 없으면 최소 행 추가 — 신규 부품이 품목 목록에도 바로 뜨게.
 *   나머지 칸(대/중/소분류·사용국가·단종·포장 등)은 수출현황 집계(umRefreshUsage_)가 자재코드 키로 이후 채움(중복 없음).
 *   updates: Map(key → 이력행 r). r[7]=자재코드, r[8]=자재명, r[9]=영문명, r[6]=제품명(모델). */
function fobEnsureItems_(book, updates, now, email) {
  var item = book.getSheetByName('품목');
  if (!item || item.getLastColumn() < 1) return 0;               // 품목 탭 없으면(구버전) 건너뜀
  var head = item.getRange(1, 1, 1, item.getLastColumn()).getDisplayValues()[0];
  var ci = {}; head.forEach(function (h, i) { ci[String(h).trim()] = i; });
  if (ci['자재코드'] == null) return 0;
  var last = item.getLastRow(), have = {};
  if (last >= 2) item.getRange(2, ci['자재코드'] + 1, last - 1, 1).getDisplayValues().forEach(function (r) {
    var c = String(r[0]).trim(); if (c) have[c] = 1;
  });
  var add = [];
  updates.forEach(function (r) {
    var code = String(r[7]).trim();
    if (!code || have[code]) return;
    have[code] = 1;
    var row = head.map(function () { return ''; });
    row[ci['자재코드']] = fobText_(code);
    if (ci['품명(KOR)'] != null) row[ci['품명(KOR)']] = fobText_(r[8]);
    if (ci['품명(ENG)'] != null) row[ci['품명(ENG)']] = fobText_(r[9]);
    if (ci['사용 모델'] != null) row[ci['사용 모델']] = fobText_(r[6]);
    if (ci['출처'] != null) row[ci['출처']] = 'FOB 산출';     // [품목]엔 보통 '출처' 열이 없어 건너뜀(있으면 표기)
    if (ci['비고'] != null && !row[ci['비고']]) row[ci['비고']] = 'FOB 산출 신규';
    if (ci['수정일'] != null) row[ci['수정일']] = now;
    if (ci['수정자'] != null) row[ci['수정자']] = email;
    add.push(row);
  });
  if (add.length) fobAppend_(item, add);
  return add.length;
}

/** SAP 자재 다운로드(탭구분)를 통합 자재마스터 '국가별' 탭에 보강 — 클라이언트가 파싱해 넘긴 rows 반영.
 *   country: FOB_COUNTRY 키(TH/ID/VN/USB/USC/USN/MY). rows: [{code,kor,eng,big,mid,small,maker,status,note}]
 *   정책(사용자 지정 2026-12-17): 매칭 자재코드의 매핑 칸은 '최신 SAP로 덮어씀'(빈 SAP 값은 기존 보존),
 *     마스터에 없는 코드는 해당 국가로 신규 추가, 신규는 [품목] 탭에도 반영. 출처='SAP'.
 *   HS코드는 이 SAP 양식에 없어 건드리지 않음. 단가(USD)·사용 모델은 SAP에 없어 보존. */
function importSapMaster(country, rows) {
  if (!FOB_COUNTRY[country]) { var a = fobAlias_(country); if (FOB_COUNTRY[a]) country = a; }
  if (!FOB_COUNTRY[country]) throw new Error('국가/법인 구분을 확인해 주세요.');
  if (!Array.isArray(rows) || !rows.length) throw new Error('SAP 데이터가 없습니다.');
  if (rows.length > 20000) throw new Error('한 번에 20000건까지만 반영할 수 있어요.');
  return fobLocked_(function (book) {
    var master = book.getSheetById(FOB_GID);
    var columns = '국가|자재코드|품명(KOR)|품명(ENG)|대분류|중분류|소분류|사용 모델|단가(USD)|공급 상태|상태 원문|비고|출처|수정일|수정자|국가코드|법인|생산처'.split('|');
    fobCheck_(master, columns);
    var now = new Date(), email = '';
    try { email = Session.getActiveUser().getEmail() || ''; } catch (e) {}
    var cc = FOB_COUNTRY[country];
    var data = master.getDataRange().getValues();
    var disp = master.getDataRange().getDisplayValues();
    var idx = {};                                           // 자재코드 → data 인덱스(0-based)
    for (var i = 1; i < disp.length; i++) {
      if (fobRowKey_(disp[i]) !== country || !String(disp[i][1]).trim()) continue;
      idx[String(disp[i][1]).trim()] = i;
    }
    function put(row, cx, v) { if (v !== '' && v != null) row[cx] = fobText_(v); }
    var updated = 0, appends = [], ensure = new Map();
    rows.forEach(function (s) {
      var code = String(s.code == null ? '' : s.code).trim().replace(/^0+/, '');
      if (!code || !/^\d+$/.test(code)) return;
      ensure.set(country + '|' + code, [null, null, null, null, null, null, '', code, s.kor || '', s.eng || '']); // r[6]모델 r[7]코드 r[8]KOR r[9]ENG
      if (Object.prototype.hasOwnProperty.call(idx, code)) {
        var row = data[idx[code]];
        put(row, 2, s.kor); put(row, 3, s.eng);
        put(row, 4, s.big); put(row, 5, s.mid); put(row, 6, s.small);
        put(row, 10, s.status); put(row, 11, s.note); put(row, 17, s.maker);
        row[12] = 'SAP'; row[13] = now; row[14] = email;
        updated++;
      } else {
        idx[code] = -1;     // 같은 파일 내 중복 방지
        appends.push([fobText_(cc[0]), fobText_(code), fobText_(s.kor), fobText_(s.eng), fobText_(s.big), fobText_(s.mid), fobText_(s.small),
          '', '', '', fobText_(s.status), fobText_(s.note), 'SAP', now, email, cc[2], fobText_(cc[3] || cc[0] || ''), fobText_(s.maker)]);
      }
    });
    // 기존 행 일괄 반영(열 1..N만 기록 — N열 뒤 보조열이 있어도 보존). 갱신 건 없으면 생략.
    if (updated) master.getRange(1, 1, data.length, columns.length).setValues(data.map(function (r) {
      var t = r.slice(0, columns.length);
      while (t.length < columns.length) t.push('');
      return t;
    }));
    if (appends.length) fobAppend_(master, appends);
    fobEnsureItems_(book, ensure, now, email);
    return { updated: updated, added: appends.length, total: rows.length };
  });
}

/* ===================== 메일 (확정 통보 / 법인 통보 + 자재마스터 첨부) ===================== */

// 법인 통보 메일 기본 수신자·언어 (사용자 확인 2026-12-10). 화면에서 수정 가능.
var FOB_SUB_RECIPIENTS = {
  TH: { to: 'msm527@coway.com, taehyun@coway.co.th', lang: 'ko', label: '태국' },
  ID: { to: 'nyj1074@coway.com, syahrul.karim@coway.id, scm@coway.id', lang: 'en', label: '인니' },
  VN: { to: '', lang: 'ko', label: '베트남' }
};
// 국가별 마스터 첨부 양식 헤더 (통합 '국가별' 탭에서 재생성)
var FOB_MASTER_HEADER = '국가|대분류|중분류|소분류|자재코드|품명(KOR)|품명(ENG)|단가(USD)|제품상태|공급가능여부'.split('|');

function fobAlias_(v) {
  var a = { TH: 'TH', ID: 'ID', VN: 'VN', US: 'US', USA: 'US', MY: 'MY', '태국': 'TH', '인니': 'ID', '인도네시아': 'ID', '베트남': 'VN', '미국': 'US', '말련': 'MY', '말레이시아': 'MY', '700002': 'TH', '701412': 'ID', '701437': 'VN', '700010': 'MY' };
  var s = String(v == null ? '' : v).trim();
  return a[s.toUpperCase()] || a[s] || '';
}
/** 마스터 '국가별' 행 → 앱 국가/법인 키(TH/ID/VN/USB/USC/USN) 또는 '' (매칭 불가) */
function fobRowKey_(r) {
  var gk = [r[15], r[0], r[16]].map(fobAlias_).filter(Boolean)[0];
  if (gk === 'US') {
    var b = String(r[16] || '');
    if (/방판/.test(b)) return 'USB';
    if (/시판/.test(b)) return 'USC';
    if (/네코아|미신사|NECOA/i.test(b)) return 'USN';
    return '';
  }
  return gk || '';
}
function fobEmails_(s) {
  if (!s) return '';
  var list = String(s).split(/[,;\s]+/).map(function (x) { return x.trim(); }).filter(Boolean);
  var bad = list.filter(function (e) { return !/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(e); });
  if (bad.length) throw new Error('이메일 형식을 확인해 주세요: ' + bad.join(', '));
  return list.join(',');
}

/** 통합 '국가별' 탭에서 한 국가 전체를 국가별 마스터 양식으로 반환 — {label, header, rows, count} */
function fobCountryMasterRows(country) {
  if (!FOB_COUNTRY[country]) { var a = fobAlias_(country); if (FOB_COUNTRY[a]) country = a; }
  if (!FOB_COUNTRY[country]) throw new Error('국가/법인 구분을 확인해 주세요.');
  var master = fobBook_().getSheetById(FOB_GID);
  var columns = '국가|자재코드|품명(KOR)|품명(ENG)|대분류|중분류|소분류|사용 모델|단가(USD)|공급 상태|상태 원문|비고|출처|수정일|수정자|국가코드|법인|생산처'.split('|');
  fobCheck_(master, columns);
  var disp = master.getDataRange().getDisplayValues(), vals = master.getDataRange().getValues();
  var arr = [];
  for (var i = 1; i < disp.length; i++) {
    var r = disp[i], v = vals[i];
    if (fobRowKey_(r) !== country || !String(r[1]).trim()) continue;
    var fob = parseFloat(String(v[8]).replace(/[^0-9.\-]/g, ''));   // 단가(USD)=FOB
    if (!(fob > 0)) continue;                                        // FOB 없는 것은 첨부 자재마스터에서 제외
    var md = (v[13] instanceof Date) ? v[13].getTime() : Date.parse(String(r[13])) || 0;  // 수정일(최신=새로 생성/등록)
    // 출력: 국가|대분류|중분류|소분류|자재코드|품명(KOR)|품명(ENG)|단가(USD)|제품상태|공급가능여부
    arr.push({ md: md, code: String(r[1]), row: [r[0], r[4], r[5], r[6], r[1], r[2], r[3], r[8], r[10] || r[9], r[9]] });
  }
  // 새로 생성/등록된 것(수정일 최신)을 가장 위로, 동일 날짜는 자재코드 오름차순
  arr.sort(function (a, b) { return (b.md - a.md) || a.code.localeCompare(b.code); });
  var rows = arr.map(function (o) { return o.row; });
  var cc = FOB_COUNTRY[country];
  return { label: cc[3] || cc[0], header: FOB_MASTER_HEADER, rows: rows, count: rows.length };
}

/**
 * 메일 발송 — 요청자 확정 통보(첨부 없음) / 법인 통보(자재마스터 첨부).
 *   payload: {to, cc, subject, body, attachName, attachB64}
 *   첨부 xlsx는 클라이언트(xlsx-js-style)에서 생성해 base64로 전달 → 서버는 Blob으로 복원만.
 */
function fobSendMail(payload) {
  payload = payload || {};
  var to = fobEmails_(payload.to), cc = fobEmails_(payload.cc);
  if (!to) throw new Error('받는사람(To)에 유효한 이메일이 없어요.');
  var subject = String(payload.subject || '').trim().slice(0, 300);
  if (!subject) throw new Error('제목을 입력해 주세요.');
  var body = String(payload.body || '');
  if (!body.trim()) throw new Error('본문을 입력해 주세요.');
  var options = {};
  if (cc) options.cc = cc;
  // 발신은 '웹앱을 실행 중인 계정'. 배포 설정이 "실행 계정: 웹 앱에 액세스하는 사용자"면 로그인한 사용자 본인 메일로 나감.
  // 혹시 배포가 소유자 실행이어도 회신은 로그인 사용자에게 가도록 replyTo를 건다.
  var me = fobWhoAmI();
  if (me) options.replyTo = me;
  if (payload.attachB64 && payload.attachName) {
    var bytes = Utilities.base64Decode(String(payload.attachB64));
    if (bytes.length > 24 * 1024 * 1024) throw new Error('첨부 용량이 너무 커요(24MB 초과).');
    options.attachments = [Utilities.newBlob(bytes,
      'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
      String(payload.attachName).slice(0, 120))];
  }
  MailApp.sendEmail(to, subject, body, options);
  return { ok: true, to: to, cc: cc, from: me };
}

/** 지금 웹앱을 실행 중인(로그인한) 사용자 이메일 — 화면 발신 계정 표시용 */
function fobWhoAmI() {
  var email = '';
  try { email = Session.getActiveUser().getEmail() || ''; } catch (e) {}
  if (!email) { try { email = Session.getEffectiveUser().getEmail() || ''; } catch (e) {} }
  return email;
}

/** 산출 이력 1건(산출ID)을 입력표 복원용으로 반환 — {id, fx, registered, items[]} (없으면 null) */
function getFobBatch(id) {
  if (!/^[0-9a-f-]{36}$/i.test(String(id))) throw new Error('산출 ID를 확인해 주세요.');
  var sheet = fobBook_().getSheetByName(FOB_LOG);
  if (!sheet) return null;
  fobCheck_(sheet, FOB_HEADER);
  var last = sheet.getLastRow();
  if (last < 2) return null;
  var vals = sheet.getRange(2, 1, last - 1, FOB_HEADER.length).getValues();
  var fx = 0, registered = false, items = [];
  vals.forEach(function (r) {
    if (r[0] !== id) return;
    if (Number(r[12]) > 0) fx = Number(r[12]);
    if (r[19]) registered = true;
    items.push({
      country: String(r[2] || '').trim(), modelCode: String(r[5] || ''), model: String(r[6] || ''),
      code: String(r[7] || ''), name: String(r[8] || ''), english: String(r[9] || ''),
      type: (String(r[10] || '') === '본품' ? '본품' : 'AS자재'), cost: Number(r[11]) || 0
    });
  });
  if (!items.length) return null;
  return { id: id, fx: fx, registered: registered, items: items };
}

/** 편집기에서 1회 실행 — 권한 승인(시트+메일) + 시트 헤더 확인(아무것도 기록/발송 안 함) */
function checkFob() {
  var book = fobBook_();
  Logger.log('통합 자재마스터 열기 OK: %s', book.getName());
  var log = book.getSheetByName(FOB_LOG);
  Logger.log('이력 시트(%s): %s', FOB_LOG, log ? (log.getLastRow() - 1) + '건' : '아직 없음(첫 저장 시 자동 생성)');
  var master = book.getSheetById(FOB_GID);
  if (!master) { Logger.log('국가별 탭(gid %s)을 찾지 못했어요.', FOB_GID); return; }
  Logger.log('등록 대상 탭: %s (헤더 1열: %s)', master.getName(), master.getRange(1, 1, 1, 18).getDisplayValues()[0].join(' | '));
  Logger.log('메일 발송 잔여 할당량: %s건/일 (MailApp 권한 OK)', MailApp.getRemainingDailyQuota());
}
