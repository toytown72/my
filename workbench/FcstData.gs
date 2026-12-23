/* ===================== FCST 요약 (Confirmed & FCST update_EMS) =====================
 * 구글 시트(FC_ID)에 SAP ZEXR1205 결과를 주차 이름 탭으로 붙여넣음
 *   W44_월별판매계획 : 공급처·프로젝트·판매처별 금주/전주 월 수량 (부분합 * / 합계 ** 행 포함)
 *   W44_세부시트     : 자재별 5행(전주계획·금주계획·전주대비 차이·Sales order·준수율) 평면 데이터
 * 웹앱은 가장 최근 주차를 기본으로 읽고, 고정 양식(맨 아래 FC_TPL: W43 배포 파일 서식) 에 값만 넣어 새 파일을 만듦 */
const FC_ID = '10BMmJjymVymhmDyeRQ9ag0_G04XwXEJdk1hd6lgOpVM';
var FC_CFG = {
  mon: '월별판매계획', det: '세부시트'
};

function fcSS_(){
  try { return SpreadsheetApp.openById(FC_ID); }
  catch (e) { throw new Error('FCST 구글 시트를 열 수 없습니다. 권한을 확인해 주세요. (' + e.message + ')'); }
}
function fcWeek_(n){ var m = String(n).match(/^\s*W\s*(\d{1,2})\s*_\s*(.+?)\s*$/i); return m ? { w: +m[1], kind: norm_(m[2]) } : null; }

// 주차 목록 (두 탭이 모두 있는 주차만, 최신 주차가 앞)
function getFcstWeeks(){
  var ss = fcSS_(), by = {};
  ss.getSheets().forEach(function (s) {
    var x = fcWeek_(s.getName()); if (!x) return;
    var o = by[x.w] || (by[x.w] = { w: x.w });
    if (x.kind === norm_(FC_CFG.mon)) o.mon = s.getName();
    if (x.kind === norm_(FC_CFG.det)) o.det = s.getName();
  });
  var weeks = Object.keys(by).map(function (k) { return by[k]; }).filter(function (o) { return o.mon && o.det; })
    .sort(function (a, b) { return b.w - a.w; });
  return { name: ss.getName(), url: ss.getUrl(), weeks: weeks, updated: Utilities.formatDate(new Date(), 'Asia/Seoul', 'yyyy-MM-dd HH:mm') };
}

// 선택 주차 데이터
//  rows : 월별판매계획의 상세 행 (부분합 *, 합계 **, 구분선 제외) → { sup, pjt, cust, cur[], prev[] }
//  total: '**' 합계 행 (검증용) / det: 세부시트 값 전체 (출력 파일 데이터 시트에 그대로 넣음)
function getFcstData(week){
  var ss = fcSS_(), list = getFcstWeeks().weeks, o = null;
  for (var i = 0; i < list.length; i++) if (!week || list[i].w === +week) { o = list[i]; break; }
  if (!o) throw new Error('W' + week + ' 주차 탭(W' + week + '_월별판매계획 / W' + week + '_세부시트)이 없습니다.');
  var tz = ss.getSpreadsheetTimeZone();
  function vals(name){
    var sh = ss.getSheetByName(name), R = sh.getLastRow(), C = sh.getLastColumn();
    return R && C ? sh.getRange(1, 1, R, C).getValues().map(function (r) {
      return r.map(function (v) { return v instanceof Date ? Utilities.formatDate(v, tz, 'yyyy-MM-dd') : v; });
    }) : [];
  }
  var M = vals(o.mon), D = vals(o.det);
  // SAP 화면을 글자 그대로 붙여넣은 경우: A열에 '|  공급처명 |프로젝트 |…|' 한 줄씩 → '|' 로 나눠 열로 사용
  //  (이때 B열부터 남아 있는 값은 지난주 붙여넣기 잔여분이라 무시)
  var pipe = M.filter(function (r) { return /^\s*\|/.test(String(r[0])); }).length;
  if (pipe >= 5) M = M.map(function (r) {
    var a = String(r[0] == null ? '' : r[0]);
    return /^\s*\|/.test(a) ? a.split('|').map(function (x) { return x.trim(); }) : [a];
  });
  // 세부시트 머리글: 'yyyy.mm(월)' 열 = 월 목록
  var H = (D[0] || []).map(function (x) { return String(x).trim(); }), months = [];
  H.forEach(function (x) { if (/\(월\)$/.test(x)) months.push(x); });
  // 세부시트 머리글 중 월/주 칸이 숫자로 바뀐 경우(2026.1 등) 대비: 표시 값으로 다시 읽기
  if (!months.length) {
    var sh = ss.getSheetByName(o.det);
    H = sh.getRange(1, 1, 1, sh.getLastColumn()).getDisplayValues()[0];
    D[0] = H; H.forEach(function (x) { if (/\(월\)$/.test(x)) months.push(x); });
  }
  var n = months.length || 4;
  // 월별판매계획: 머리글 행(공급처명·프로젝트) 찾기
  var h = -1;
  for (i = 0; i < Math.min(M.length, 30); i++) { var R0 = M[i].map(norm_); if (R0.indexOf('공급처명') >= 0 && R0.indexOf('프로젝트') >= 0) { h = i; break; } }
  if (h < 0) throw new Error(o.mon + ' 에서 머리글(공급처명, 프로젝트)을 찾지 못했습니다.');
  var Hm = M[h].map(norm_), cS = Hm.indexOf('공급처명'), cP = Hm.indexOf('프로젝트'), cU = Hm.indexOf('기본단위'), c0 = cU >= 0 ? cU + 1 : cP + 4;
  var cC = Hm.indexOf('판매처명');
  var rows = [], subs = [], total = null, noProj = { n: 0, cur: [], prev: [] };
  for (var z = 0; z < n; z++) { noProj.cur.push(0); noProj.prev.push(0); }
  for (i = h + 1; i < M.length; i++) {
    var r = M[i], s = String(r[cS] == null ? '' : r[cS]).trim(), p = String(r[cP] == null ? '' : r[cP]).trim();
    if (/^-{5,}/.test(String(r[0]))) continue;
    var cur = [], prev = [];
    for (var k = 0; k < n; k++) { cur.push(num_(r[c0 + k])); prev.push(num_(r[c0 + n + k])); }
    if (s === '**') { total = { cur: cur, prev: prev }; continue; }
    if (s === '*') { subs.push({ pjt: p, cur: cur, prev: prev }); continue; }
    if (!p) {   // 프로젝트 없는 품목: 요약에서 제외 (SAP 합계 ** 에는 포함돼 있어 검증 때 더해서 비교)
      if (cur.some(Boolean) || prev.some(Boolean)) noProj.n++;
      cur.forEach(function (v, q) { noProj.cur[q] += v; }); prev.forEach(function (v, q) { noProj.prev[q] += v; });
      continue;
    }
    rows.push({ sup: s, pjt: p, cust: cC >= 0 ? String(r[cC]).trim() : '', cur: cur, prev: prev });
  }
  var head = String((M[0] || [])[0] || ''), dm = head.match(/(\d{4})\.(\d{2})\.(\d{2})/);
  // 붙여넣은 데이터의 실제 주차 (탭 이름만 이번 주로 바뀌고 데이터는 지난주일 때 알려주기 위함)
  var monWk = null, detWk = null;
  M.slice(0, 12).some(function (r) { var x = String(r[0]).match(/수행\s*주차\s*:\s*\d{4}\s*년\s*(\d{1,2})\s*주/); if (x) monWk = +x[1]; return !!x; });
  D.slice(1).some(function (r) { var x = String(r[7] || '').match(/^금주계획\(\d{4}\.(\d{1,2})\)/); if (x) detWk = +x[1]; return !!x; });
  return { week: o.w, mon: o.mon, det: o.det, months: months, rows: rows, subs: subs, total: total, noProj: noProj, detail: D,
           monWeek: monWk, detWeek: detWk,
           pipe: pipe >= 5, runDate: dm ? dm[1].slice(2) + dm[2] + dm[3] : '', url: ss.getUrl() };
}

/* ---------- 주차 자동 변경: 구글 시트를 열면 탭·제목 주차를 이번 주로 ----------
 * 예) 11/13(46주)에 시트를 열면  W45_월별판매계획 → W46_월별판매계획, W45_세부시트 → W46_세부시트,
 *     파일 제목 'W45 월별판매 계획' → 'W46 월별판매 계획'  (데이터는 그대로 → 이번 주 SAP 결과를 붙여넣으면 됨)
 * 주차 = ISO 주차(월~일, 그 주 목요일 기준) = SAP '수행 주차'와 같음 (2026-11-05 → 45주)
 * installFcstTrigger 를 한 번 실행하면 시트를 열 때마다 자동 실행 */
function fcNowWeek_(){
  var s = Utilities.formatDate(new Date(), 'Asia/Seoul', 'yyyy-MM-dd').split('-');
  var t = new Date(Date.UTC(+s[0], +s[1] - 1, +s[2])), dow = t.getUTCDay() || 7;
  t.setUTCDate(t.getUTCDate() + 4 - dow);   // 그 주 목요일
  return Math.ceil(((t - Date.UTC(t.getUTCFullYear(), 0, 1)) / 864e5 + 1) / 7);
}
function fcRollWeek(e){
  var ss = (e && e.source) || fcSS_(), cur = fcNowWeek_(), by = {};
  ss.getSheets().forEach(function (s) { var x = fcWeek_(s.getName()); if (x) (by[x.w] = by[x.w] || []).push(s); });
  var ws = Object.keys(by).map(Number);
  if (!ws.length) return '';
  var last = Math.max.apply(null, ws);
  if (by[cur]) return '';                                   // 이미 이번 주 탭이 있음
  if (last > cur && last - cur < 40) return '';             // 시트가 더 앞선 주차 (연말→연초가 아니면 그대로)
  by[last].forEach(function (s) { s.setName(s.getName().replace(/^\s*W\s*\d{1,2}/i, 'W' + cur)); });
  var nm = ss.getName(); if (/W\s*\d{1,2}/i.test(nm)) ss.rename(nm.replace(/W\s*\d{1,2}/i, 'W' + cur));
  var msg = 'W' + last + ' → W' + cur + ' 로 탭·제목을 바꿨습니다. 이번 주 SAP 결과를 붙여넣어 주세요.';
  try { ss.toast(msg, 'FCST 주차 변경', 8); } catch (x) {}
  return msg;
}
// Apps Script 편집기에서 한 번 실행 → FCST 구글 시트를 열 때마다 fcRollWeek 자동 실행 (권한 승인 포함)
function installFcstTrigger(){
  ScriptApp.getProjectTriggers().forEach(function (t) { if (t.getHandlerFunction() === 'fcRollWeek') ScriptApp.deleteTrigger(t); });
  ScriptApp.newTrigger('fcRollWeek').forSpreadsheet(FC_ID).onOpen().create();
  Logger.log('설치 완료: FCST 시트를 열면 탭·제목 주차가 이번 주(W' + fcNowWeek_() + ')로 바뀝니다. ' + (fcRollWeek() || '(지금은 바꿀 것 없음)'));
}

// 고정 양식: W43 배포 파일에서 값만 비운 엑셀(base64) — 맨 아래 FC_TPL 상수
//  양식을 바꾸려면 웹앱 [다른 양식 파일 첨부]로 새 양식 파일을 쓰면 됨
function getFcstTemplate(){ return FC_TPL; }

/* ---------- 목요일 배포 메일 (RTP + FCST 첨부) ----------
 * 지난번 내가 보낸 '26년 W43 Confirmed W46 Update FCST_EMS' 메일의 받는 사람·참조·숨은참조·제목·본문(서명 포함)을 그대로 가져옴
 * → 웹앱에서 주차만 바꿔 보여주고, [보내기] 때 새 메일로 발송 (첨부: 웹앱에서 만든 RTP·FCST 엑셀) */
// 제목 'FCST_EMS' 처럼 밑줄로 붙은 단어는 Gmail 구절 검색에 안 걸려서, 넓게 찾은 뒤 제목 규칙으로 거름
var FC_SENDER = '이한상[글로벌SCM팀/han sang lee]';   // 메일 보낸 사람 표시 이름 (고정)
var FC_MAIL = { queries: ['in:sent subject:confirmed newer_than:60d', 'in:sent has:attachment filename:xlsx newer_than:60d'],
                subj: /Confirmed\s*W\d+.*Update\s*FCST/i };
function getFcstMailDraft(){
  var best = null;
  for (var q = 0; q < FC_MAIL.queries.length && !best; q++) {
    GmailApp.search(FC_MAIL.queries[q], 0, 30).forEach(function (th) {
      if (!FC_MAIL.subj.test(th.getFirstMessageSubject())) return;
      th.getMessages().forEach(function (m) {
        if (m.isInTrash()) return;
        var s = m.getSubject();
        if (!FC_MAIL.subj.test(s) || /^\s*(re|fw|fwd|회신|전달)\s*:/i.test(s)) return;
        if (/^\s*\[테스트\]/.test(s)) return;   // 웹앱 [나에게 테스트] 메일은 원본으로 쓰지 않음
        if (!m.getAttachments({ includeInlineImages: false }).length) return;   // 첨부 있는 원본 배포 메일만
        if (!best || m.getDate() > best.getDate()) best = m;
      });
    });
  }
  if (!best) throw new Error('최근 60일 보낸 메일에서 "… Confirmed W.. Update FCST…" 메일을 찾지 못했습니다.');
  // 본문: 이전 메일 인용(gmail_quote)·스크립트·큰 인라인 이미지 데이터 제거 (화면 전송 크기 줄이기)
  var html = String(best.getBody() || '')
    .replace(/<script[\s\S]*?<\/script>/gi, '')
    .replace(/<div[^>]*class="?gmail_quote[\s\S]*$/i, '')
    .replace(/src="data:[^"]{2000,}"/gi, 'src=""');
  if (html.length > 400000) html = html.slice(0, 400000);
  // 보낸 사람 표시 이름: 지난번 메일의 From '"이한상[글로벌SCM팀/han sang lee]" <toytown72@…>' 에서 이름만
  var fromName = String(best.getFrom()).replace(/<[^>]*>/, '').replace(/"/g, '').trim();
  return { to: best.getTo(), cc: best.getCc(), bcc: best.getBcc(), subject: best.getSubject(), html: html, fromName: fromName,
           date: Utilities.formatDate(best.getDate(), 'Asia/Seoul', 'yyyy-MM-dd HH:mm') };
}
// Apps Script 편집기에서 실행 → [실행 로그]에서 지난번 메일을 찾는지·걸린 시간 확인 (Gmail 권한 승인 포함)
function checkFcstMail(){
  var t = Date.now(), m = getFcstMailDraft();
  Logger.log('찾음: ' + m.date + ' | ' + m.subject + ' | 받는 사람 ' + m.to + ' | 참조 ' + m.cc + ' | 본문 ' + m.html.length + '자 | ' + (Date.now() - t) + 'ms');
}
// o: { to, cc, bcc, subject, html, files:[{name, b64}], test }  test=true 이면 나에게만 (제목 앞 [테스트])
function sendFcstMail(o){
  if (!o || !o.files || o.files.length < 2) throw new Error('첨부 파일(RTP, FCST)이 2개 있어야 합니다.');
  var me = Session.getActiveUser().getEmail();
  var att = o.files.map(function (f) {
    return Utilities.newBlob(Utilities.base64Decode(f.b64), 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet', f.name);
  });
  var opt = { htmlBody: o.html, attachments: att };
  opt.name = FC_SENDER;   // 보낸 사람 이름 (지정하지 않으면 메일 주소만 표시됨)
  // 본문 이미지: 이번 주 요약 표 그림 (본문의 <img src="cid:fcsum">)
  if (o.inline && o.inline.b64) opt.inlineImages = { fcsum: Utilities.newBlob(Utilities.base64Decode(o.inline.b64), 'image/png', 'image.png') };
  if (o.test) {
    GmailApp.sendEmail(me, '[테스트] ' + o.subject, '', opt);
    return { to: me, test: true };
  }
  if (!String(o.to || '').trim()) throw new Error('받는 사람이 비어 있습니다.');
  if (o.cc) opt.cc = o.cc;
  if (o.bcc) opt.bcc = o.bcc;
  GmailApp.sendEmail(o.to, o.subject, '', opt);
  return { to: o.to, cc: o.cc || '', at: Utilities.formatDate(new Date(), 'Asia/Seoul', 'yyyy-MM-dd HH:mm') };
}

// Apps Script 편집기에서 실행 → [실행 로그]에서 확인 (최초 1회 권한 승인)
function checkFcst(){
  var w = getFcstWeeks();
  Logger.log(w.name + ' · 주차 ' + w.weeks.map(function (x) { return 'W' + x.w; }).join(', '));
  var d = getFcstData('');
  Logger.log('W' + d.week + ' · 상세 ' + d.rows.length + '행 · 월 ' + d.months.join(', ') + ' · 조회일 ' + d.runDate);
  Logger.log('고정 양식 ' + Math.round(getFcstTemplate().length * 3 / 4 / 1024) + 'KB');
}

// ↓ 고정 양식 데이터 (수정하지 마세요)
var FC_TPL = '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NUFcTRBXE8TVBHE1QVxNEFcTxNUEcTVBXE0QVxPE1QRxNUFcTRBXE8TVBHE1QVxNEFcTxNUEcTVBXE0QVxPE1QRxNUFcTRBXE8TVBHE1QVxNEFcTxNUEcTVBXE0QVxPE1QRxNUVcTRFXU8TVFHE1RVxNEVdTxNUUcTVFXE0RV1PE1RRxNUVcTRFXU8TVFHE1RVxNEVdTxNUUcTVFXE0RV1PE1RRxNUVcTRFXU8TVFHE1RVxNmSM4ModwZI7hCB3EEekucxhH5jiOzIEcmSM5ModyRFxNEVdTxNUUcTVFXE0RV1PE1RRxNUVcTRFXU8TVFHE1RVxNEVdTxNUUcTVFXE0RV1PE1RRxNUVcTRFXU8TVFHE1RVxNEVdTxNUUcTVFXE0RV1PE1RRxNUVcTRFXU8TVFHG19tShQApz4HKku4irKeJqiriaIq6miKsp4mrN+VGJFKS7iKsp4mqKuJoirqaIqyniaoq4miKupoirKeJqiriaIq6miKsp4mqGuJohrmaIqxniaoa4miGuZoirGeJqhriaIa5miKsZ4mqGuJohrmaIqxniaoa4miGuZoirGeJqhriaIa5miKsZ4mqGuJohrmaIqxniaoa4miGuZoirGeJqhriaIa5miKsZ4mqGuJohrmaIqxlzjjTmJGnMWdKY06RB50lDusucKY05VRpzrjTmZGmIqxniaoa4miGuZoirGeJqhriaIa5miKsZ4mqGuJohrmaIqxniaoa4miGuZoirGeJqhriaIa5miKsZ4mqGuJohrmaIqxniaoa4miGuZoirGeJqhriaIa5miKsZ4mqGuJohrmaIqxniaoa4miGuZoirGeJqhriaIa5miKsZ4mqGuJohrmaIqxniaoa4miOu5oirOeJqjriaI67miKs54mqOuJojruaIqzniao64miOu5oirOeJqjriaI67miKs54mqOuJojruaIqzniao64miOu5oirOeJqjriaI67miKs54mqOuJojruaIqzniao64miOu5oirOeJqjriaI67miKs54mqOuJojruaIqzniao64miOu5oirOeJqjriaI67miKs54mqOuJojruaIqzniao64miOu5oirOeJqjriaI67miKs54mqOuJojruaIqzniao64miOu5oirOeJqjriaI67miKs54mqOuJojruaIqzniao64miOu5oirOeJqjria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';
