/** [S&OP] 탭 — 드라이브 폴더에 올린 S&OP 파일(구글시트·엑셀·HTML·PDF)을 주간 시황처럼 카드로 고르고 뷰어로 보여줘요. */

var SOP_FOLDER_ID = '19ldmBDJTyj8Invbh_I66fG7lH_Kl08Ge';

/** 폴더의 파일 목록(최신순). 각 파일의 임베드 URL·열기 URL 포함. */
function getSopList() {
  var folderUrl = 'https://drive.google.com/drive/folders/' + SOP_FOLDER_ID;
  try {
    var folder = DriveApp.getFolderById(SOP_FOLDER_ID);
    var it = folder.getFiles(), out = [];
    while (it.hasNext()) {
      var f = it.next(), name = f.getName(), mime = f.getMimeType(), id = f.getId();
      var kind =
        mime === MimeType.GOOGLE_SHEETS ? 'sheet' :
        (mime === MimeType.MICROSOFT_EXCEL || mime === MimeType.MICROSOFT_EXCEL_LEGACY || /\.xls[xm]?$/i.test(name)) ? 'excel' :
        (mime === MimeType.HTML || /\.html?$/i.test(name)) ? 'html' :
        mime === MimeType.PDF ? 'pdf' : '';
      if (!kind) continue; // 폴더·이미지 등은 제외
      var embed =
        kind === 'sheet' ? 'https://docs.google.com/spreadsheets/d/' + id + '/preview' :
        'https://drive.google.com/file/d/' + id + '/preview';
      var up = f.getLastUpdated();
      out.push({
        id: id, name: name, kind: kind,
        updated: Utilities.formatDate(up, 'Asia/Seoul', 'yyyy-MM-dd HH:mm'),
        updatedShort: Utilities.formatDate(up, 'Asia/Seoul', 'MM/dd'),
        ts: up.getTime(),
        url: f.getUrl(), embed: embed,
        label: sopLabel_(name)
      });
    }
    out.sort(function (a, b) { return b.ts - a.ts; });
    return JSON.stringify({ files: out, folder: folderUrl });
  } catch (e) {
    return JSON.stringify({ error: String(e && e.message || e), folder: folderUrl });
  }
}

/** HTML 파일은 Drive 미리보기로는 렌더가 안 돼서(빈 화면), 내용을 직접 읽어 iframe srcdoc으로 띄워요. */
function getSopHtml(id) {
  try {
    var html = DriveApp.getFileById(id).getBlob().getDataAsString('UTF-8');
    return JSON.stringify({ ok: true, html: html });
  } catch (e) {
    return JSON.stringify({ ok: false, error: String(e && e.message || e) });
  }
}

/** 파일명에서 카드에 크게 보일 표지(월·주차·버전)를 뽑아요. 없으면 확장자 뗀 이름. */
function sopLabel_(name) {
  var base = String(name).replace(/\.(xls[xm]?|html?|pdf|gsheet)$/i, '').trim();
  var m;
  if ((m = base.match(/(\d{1,2})\s*월/))) return m[1] + '월';                 // 12월
  if ((m = base.match(/\bW\s*0*(\d{1,2})\b/i))) return 'W' + m[1];            // W50
  if ((m = base.match(/(\d{4})[.\-\/](\d{1,2})(?:[.\-\/](\d{1,2}))?/))) {     // 2026-12 / 2026.12.08
    return m[2].replace(/^0/, '') + '월';
  }
  if ((m = base.match(/(\d{2})\s*([1-4])\s*Q/i))) return "'" + m[1] + ' ' + m[2] + 'Q';
  return base.length > 12 ? base.slice(0, 12) + '…' : base;
}
