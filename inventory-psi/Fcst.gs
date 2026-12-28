/**
 * FCST 검증·제시 탭 — 서버
 *   법인이 보내온 FCST(제품 PO FCST / 부품 / 필터)를 올리면 클라이언트가 파싱해 표로 보여주고,
 *   회전율이 2027 필달P 목표에 맞는지 검증 + 우리(HQ) 제시 PO를 산출한다.
 *   서버는 목표 회전월 테이블(법인×{제품,부품·필터}×월)과 법인 목록만 넘긴다.
 *   목표 산출 로직은 PoTargets.gs(PO_FILL_TURN / resolveFillTarget_)를 그대로 재사용.
 */
function getFcstInit() {
  // PO_FILL_TURN 이 있는 법인(태국·인니·베트남) + 기본값 법인(미국 등)
  var corps = [];
  try {
    var seen = {};
    if (typeof PO_FILL_TURN === 'object') {
      Object.keys(PO_FILL_TURN).forEach(function (k) { if (!seen[k]) { corps.push(k); seen[k] = 1; } });
    }
    if (typeof SOP_DEFAULT === 'object') {
      Object.keys(SOP_DEFAULT).forEach(function (k) { if (!seen[k]) { corps.push(k); seen[k] = 1; } });
    }
  } catch (e) {}
  if (!corps.length) corps = ['태국', '인니', '베트남'];

  // 목표 테이블: { corp: { prod:[12], pf:[12] } }  (없는 법인은 기본값 상수로 대체)
  var turn = {};
  corps.forEach(function (c) {
    var t = (typeof PO_FILL_TURN === 'object' && PO_FILL_TURN[c]) ? PO_FILL_TURN[c] : null;
    var def = (typeof SOP_DEFAULT === 'object' && SOP_DEFAULT[c]) ? SOP_DEFAULT[c] : 3.0;
    turn[c] = {
      prod: (t && t.prod) ? t.prod.slice() : fillArr_(def),
      pf: (t && t.pf) ? t.pf.slice() : fillArr_(def * 1.5)
    };
  });
  return { corps: corps.map(function (c) { return { corp: c }; }), turn: turn, defaults: (typeof SOP_DEFAULT === 'object' ? SOP_DEFAULT : {}) };
}

function fillArr_(v) {
  var a = []; for (var i = 0; i < 12; i++) a.push(Math.round((v || 3) * 10) / 10); return a;
}
