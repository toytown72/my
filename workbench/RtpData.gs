/* ===================== RTP 작성 =====================
 * @RAW_ZMMR2110++ 구글 시트에서 이번 주 / 직전 주 SAP 시트를 바로 읽음 (파일 첨부 불필요)
 * 매주: 이 시트에 SAP 데이터를 날짜 이름 시트(예: Sheet1_20261022_확정)로 붙여넣기만 하면 됨
 * ※ 엑셀(.xlsx) 파일을 드라이브에 올린 상태면 읽을 수 없음 → 파일 > Google Sheets로 저장 후 그 ID 사용
 */
const RAW_ID = '1mwaO6-zCv0fVjbk0FcnVtGujuVl0sWVCdYkGAhVnN64';

function openRaw_(){
  try { return SpreadsheetApp.openById(RAW_ID); }
  catch (e) { throw new Error('RAW 시트를 열 수 없습니다. 권한을 확인하거나, 엑셀 파일이면 "파일 > Google Sheets로 저장" 후 새 ID를 RtpData.gs 의 RAW_ID 에 넣어 주세요. (' + e.message + ')'); }
}

// 시트 이름 목록 (웹앱에서 날짜순 정렬·자동 선택)
function getRawSheets(){
  var ss = openRaw_();
  return { name: ss.getName(), url: ss.getUrl(), sheets: ss.getSheets().map(function (s) { return s.getName(); }),
           updated: Utilities.formatDate(new Date(), 'Asia/Seoul', 'yyyy-MM-dd HH:mm') };
}

// 고른 시트들의 값 (날짜는 'yyyy-MM-dd' 글자로 변환해서 전달)
function getRawData(names){
  var ss = openRaw_(), tz = ss.getSpreadsheetTimeZone(), out = {};
  (names || []).forEach(function (n) {
    var sh = ss.getSheetByName(n);
    if (!sh) throw new Error('RAW 시트에 "' + n + '" 시트가 없습니다.');
    var R = sh.getLastRow(), C = Math.min(sh.getLastColumn(), 60);
    out[n] = R && C ? sh.getRange(1, 1, R, C).getValues().map(function (row) {
      return row.map(function (v) { return v instanceof Date ? Utilities.formatDate(v, tz, 'yyyy-MM-dd') : v; });
    }) : [];
  });
  return out;
}

/* ---------- 기준 파일: Gmail 첨부에서 자동으로 가져오기 ----------
 * 최근 메일(보낸 메일 + 받은 메일)의 첨부 중 이름이 "RTP Production & Shipping schedule….xlsx" 인 파일을 찾음
 *  - 내가 보낸 지난주 배포 메일의 _SCM.xlsx, 중국공장에서 받은 _GPT.xlsx 모두 후보
 *  - 웹앱에서는 가장 최근 파일이 기본 선택되고, 목록에서 바꿀 수 있음 */
var RTP_MAIL = {
  query: 'has:attachment filename:xlsx newer_than:35d',
  name: /RTP\s*Production.*Shipping\s*schedule.*\.xlsx$/i,
  chunk: 2000000   // 브라우저로 나눠 보낼 크기 (base64 글자 수)
};
function getRtpMailFiles(){
  var me = Session.getActiveUser().getEmail().toLowerCase(), out = [];
  GmailApp.search(RTP_MAIL.query, 0, 40).forEach(function (th) {
    th.getMessages().forEach(function (m) {
      m.getAttachments({ includeInlineImages: false }).forEach(function (a, i) {
        if (!RTP_MAIL.name.test(a.getName())) return;
        var from = m.getFrom();
        out.push({ id: m.getId(), idx: i, name: a.getName(), size: a.getSize(), time: m.getDate().getTime(),
                   date: Utilities.formatDate(m.getDate(), 'Asia/Seoul', 'MM/dd HH:mm'),
                   mine: !!me && from.toLowerCase().indexOf(me) >= 0, from: from.replace(/<.*>/, '').replace(/"/g, '').trim(),
                   subject: m.getSubject() });
      });
    });
  });
  out.sort(function (a, b) { return b.time - a.time; });
  var seen = {}, list = out.filter(function (x) { var k = x.name + '|' + x.size; if (seen[k]) return false; seen[k] = 1; return true; });
  return list.slice(0, 10);
}
// 첨부 1개를 base64 조각으로 전달 (part 0, 1, 2 … / total = 조각 수)
function getRtpMailChunk(id, idx, part){
  var a = GmailApp.getMessageById(id).getAttachments({ includeInlineImages: false })[idx];
  if (!a) throw new Error('메일 첨부파일을 찾지 못했습니다.');
  var b64 = Utilities.base64Encode(a.getBytes()), n = RTP_MAIL.chunk;
  return { data: b64.slice(part * n, (part + 1) * n), total: Math.ceil(b64.length / n), name: a.getName() };
}

// Apps Script 편집기에서 실행 → [실행 로그]에서 메일 첨부 검색 확인 (최초 1회 Gmail 권한 승인)
function checkRtpMail(){
  getRtpMailFiles().forEach(function (x) { Logger.log(x.date + ' | ' + (x.mine ? '보냄' : '받음 ' + x.from) + ' | ' + x.name + ' | ' + Math.round(x.size / 1024) + 'KB'); });
}

// Apps Script 편집기에서 실행 → [실행 로그]에서 RAW 시트 읽기 확인
function checkRaw(){
  var d = getRawSheets();
  Logger.log(d.name + ' · 시트 ' + d.sheets.length + '개: ' + d.sheets.slice(0, 10).join(', '));
}
