/**
 * 해외법인 S&OP 보고 장표 웹앱
 * - Index.html = outputs\12월 SOP.html 그대로 (make_12_team.py 가 매번 복사)
 * - 탭 바로가기: 주소 뒤에 ?tab=trip (env, hc, log, npi, trip, cal, team)
 */
function doGet(e) {
  var out = HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('12월 S&OP 회의 · 해외법인 S&OP')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
  var tab = (e && e.parameter && e.parameter.tab) || '';
  if (/^[a-z]+$/.test(tab)) {
    out.append('<script>if(!location.hash&&typeof show==="function")show(' + JSON.stringify(tab) + ');</script>');
  }
  return out;
}
