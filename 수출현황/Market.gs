/**
 * [2026-11-09] 주간 시황 탭 — 서버
 * 드라이브 "글로벌SCM 시황" 폴더의 주간 시황 HTML(예: 글로벌 SCM 시황 W45.html)을 주차별 목록으로 주고,
 * 고른 주차의 HTML 내용을 그대로 넘겨 웹앱 안에서 바로 보여 준다. 원본 파일은 읽기만 한다.
 *
 * MK_CFG.folder : 폴더 URL 의 folders/ 뒤 문자열 (폴더가 바뀌면 이것만 교체)
 */
var MK_CFG = {
  folder: '1TEEGj_Lp_NvuxfYmmjBAbxdZTXPxrBvr'
};

/** 주차 목록 — 최신 주차가 맨 앞 */
function getMarketList() {
  var folder = DriveApp.getFolderById(MK_CFG.folder);
  var out = [], it = folder.getFiles();
  while (it.hasNext()) {
    var f = it.next(), name = f.getName(), mime = f.getMimeType();
    if (!/\.html?$/i.test(name) && mime !== MimeType.HTML && mime !== 'text/html') continue;
    var wk = name.match(/W\s*(\d{1,2})(?!\d)/i) || name.match(/(\d{1,2})\s*주차/);
    var up = f.getLastUpdated(), cr = f.getDateCreated();
    var ym = name.match(/(20\d{2})/);
    var week = wk ? Number(wk[1]) : mkIsoWeek_(cr).week;
    var year = ym ? Number(ym[1]) : mkWeekYear_(cr, week);
    var range = mkWeekRange_(year, week);
    out.push({
      id: f.getId(), name: name, url: f.getUrl(), week: week, year: year,
      from: range.from, to: range.to,
      updated: Utilities.formatDate(up, 'Asia/Seoul', 'yyyy-MM-dd HH:mm'),
      size: f.getSize()
    });
  }
  out.sort(function (a, b) { return (b.year - a.year) || (b.week - a.week) || (b.updated < a.updated ? -1 : 1); });
  return { list: out, folderName: folder.getName(), folderUrl: 'https://drive.google.com/drive/folders/' + MK_CFG.folder,
           today: Utilities.formatDate(new Date(), 'Asia/Seoul', 'yyyy-MM-dd'), thisWeek: mkIsoWeek_(new Date()).week };
}

/** 주차 1개의 HTML 내용 */
function getMarketHtml(id) {
  var f = DriveApp.getFileById(id);
  return { id: id, name: f.getName(), html: f.getBlob().getDataAsString('UTF-8') };
}

/* ISO 주차 (월요일 시작, 1월 4일이 들어 있는 주가 1주차) */
function mkIsoWeek_(d) {
  var t = new Date(Date.UTC(d.getFullYear(), d.getMonth(), d.getDate()));
  var day = t.getUTCDay() || 7;
  t.setUTCDate(t.getUTCDate() + 4 - day);
  var y0 = new Date(Date.UTC(t.getUTCFullYear(), 0, 1));
  return { year: t.getUTCFullYear(), week: Math.ceil(((t - y0) / 86400000 + 1) / 7) };
}
/** 파일 이름에 연도가 없을 때: 만든 날짜 기준으로 그 주차가 속한 해 (연말·연초 경계 보정) */
function mkWeekYear_(created, week) {
  var iw = mkIsoWeek_(created);
  if (week >= 50 && iw.week <= 3) return iw.year - 1;
  if (week <= 3 && iw.week >= 50) return iw.year + 1;
  return iw.year;
}
/** ISO 주차 → 월요일~일요일 (yyyy-MM-dd) */
function mkWeekRange_(year, week) {
  var jan4 = new Date(Date.UTC(year, 0, 4)), day = jan4.getUTCDay() || 7;
  var mon = new Date(jan4); mon.setUTCDate(jan4.getUTCDate() - day + 1 + (week - 1) * 7);
  var sun = new Date(mon); sun.setUTCDate(mon.getUTCDate() + 6);
  var f = function (x) { return x.toISOString().slice(0, 10); };
  return { from: f(mon), to: f(sun) };
}

/** 편집기에서 1회 실행: 권한 승인 + 목록 확인 */
function checkMarket() {
  var r = getMarketList();
  Logger.log('폴더 "%s" · 주간 시황 %s개', r.folderName, r.list.length);
  r.list.forEach(function (x) { Logger.log('W%s (%s~%s) %s · %s', x.week, x.from, x.to, x.name, x.updated); });
  if (r.list.length) Logger.log('최신 파일 읽기 OK: %s자', getMarketHtml(r.list[0].id).html.length);
}
