/**
 * 단독 웹앱 틀 (SCM Workbench · 법인 PO 검증 · 글로벌SCM 수출현황과 별도 Apps Script 프로젝트)
 *   자재마스터 조회는 글로벌SCM 수출현황 웹앱의 [자재마스터] 탭으로 옮김 (저장소 수출현황/MasterData.gs)
 *   Code.gs    : 웹앱 진입 (doGet) · include
 *   Index.html : 페이지 틀 (상단 바) — 새 화면은 HTML 파일로 만들고 Index.html 의 include 자리에 넣음
 */
function doGet() {
  return HtmlService.createTemplateFromFile('Index').evaluate()
    .setTitle('Coway Global SCM')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

function include(name) {
  try { return HtmlService.createHtmlOutputFromFile(name).getContent(); }
  catch (e) {
    return '<div style="margin:24px;padding:12px 16px;border-radius:12px;background:#FFEBEB;color:#D70015;font-size:14px">' +
      'Apps Script 편집기에 HTML 파일 "' + name + '" 이(가) 없습니다. + → HTML → 이름 "' + name + '" 으로 만들어 주세요.</div>';
  }
}
