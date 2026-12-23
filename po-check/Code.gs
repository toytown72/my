/**
 * 법인 PO 검증 — 단독 웹앱 (SCM Workbench 와 별도 Apps Script 프로젝트)
 *   Code.gs    : 웹앱 진입 (doGet) · include
 *   PoData.gs  : 드라이브에서 법인 재고수불부 · PO 파일 찾기 / 파일 읽기
 *   Index.html : 페이지 틀 (상단 바)
 *   Po.html    : 화면 · 계산 (SheetJS 로 브라우저에서 엑셀 읽음)
 */
function doGet() {
  return HtmlService.createTemplateFromFile('Index').evaluate()
    .setTitle('법인 PO 검증')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

function include(name) {
  try { return HtmlService.createHtmlOutputFromFile(name).getContent(); }
  catch (e) {
    return '<div style="margin:24px;padding:12px 16px;border-radius:12px;background:#FFEBEB;color:#D70015;font-size:14px">' +
      'Apps Script 편집기에 HTML 파일 "' + name + '" 이(가) 없습니다. + → HTML → 이름 "' + name + '" 으로 만들어 주세요.</div>';
  }
}
