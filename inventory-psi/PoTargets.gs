/**
 * PO 적정성 판정 기준 — S&OP 국가×모델 목표 회전월 (출처: 11월 SOP.html, 26년 목표/개월)
 *   PoCheck.gs 가 자재코드/제품코드/품명으로 목표를 찾을 때 사용.
 *   정수기는 S&OP가 마케팅 라인명(NEO PLUS 등)이라 제품코드(CHP-xxx)와 직접 안 맞음 → 매핑표(PO_LINE_MAP)로 보완.
 */
var SOP_TARGETS = [
  { corp: '말련', model: 'VILLAEM 3', target: 3.2 },
  { corp: '말련', model: 'NEON', target: 2.4 },
  { corp: '말련', model: 'CORE PLUS', target: 2.3 },
  { corp: '말련', model: 'NEO PLUS', target: 1.9 },
  { corp: '말련', model: 'LOMBOK 3', target: 2.1 },
  { corp: '말련', model: 'STORM 2', target: 3.3 },
  { corp: '말련', model: '세탁건조기(CWD10-ST01)', target: 3.3 },
  { corp: '미국방판', model: 'WINDY3', target: 5.0 },
  { corp: '미국방판', model: 'MY AIS', target: 5.0 },
  { corp: '미국방판', model: 'NEXT STORM', target: 4.0 },
  { corp: '미국시판', model: 'MIGHTY WHITE', target: 3.5 },
  { corp: '미국시판', model: 'MIGHTY BLACK', target: 4.0 },
  { corp: '미국시판', model: 'WAFFLE CONE', target: 6.0 },
  { corp: 'NECOA', model: 'RO얼음C/T', target: 4.0 },
  { corp: 'NECOA', model: 'RO C/T', target: 4.0 },
  { corp: 'NECOA', model: 'RO 빌트인', target: 4.0 },
  { corp: '태국', model: 'NEO PLUS', target: 3.0 },
  { corp: '태국', model: 'MY AIS', target: 3.5 },
  { corp: '태국', model: 'VILLAEM 3', target: 3.5 },
  { corp: '태국', model: 'NEXT STORM', target: 5.0 },
  { corp: '인니', model: 'CORE', target: 3.0 },
  { corp: '인니', model: 'STORM', target: 3.0 },
  { corp: '인니', model: 'NEO PLUS', target: 3.0 },
  { corp: '베트남', model: 'CORE', target: 4.0 },
  { corp: '베트남', model: 'NEO PLUS', target: 3.0 },
  { corp: '베트남', model: 'STORM', target: 3.0 },
  { corp: '말련', model: 'MASSAGE CHAIR (MC-ST01B)', target: 1.5 },
  { corp: '말련', model: 'BEREX SENNO (MC-DLX01)', target: 2.5 },
  { corp: '말련', model: 'BEREX SENNO PLUS (MC-LUX01)', target: 2.5 },
  { corp: '말련', model: 'MINE (MC-B02)', target: 2.5 },
  { corp: '말련', model: 'PEBBLE (MC-C01)', target: 80.0 },
  { corp: '말련', model: 'MASSAGE BED (MB-B01)', target: 160.0 },
  { corp: '말련', model: 'AC 1.0HP (CAC09-ST01F)', target: 1.5 },
  { corp: '말련', model: 'AC 1.5HP (CAC12-ST01F)', target: 5.0 },
  { corp: '말련', model: 'P SERIES AC 1.5HP (BK) *', target: 2.5 },
  { corp: '말련', model: 'P SERIES AC 1.5HP (WT) *', target: 2.5 },
  { corp: '말련', model: 'P SERIES AC 2.0HP (BK) *', target: 2.5 },
  { corp: '말련', model: 'P SERIES AC 2.0HP (WT) *', target: 2.5 },
  { corp: '태국', model: 'MASSAGE CHAIR (MC-ST01B)', target: 2.2 },
  { corp: '태국', model: '마인플러스', target: 3.5 },
  { corp: '태국', model: '페블체어', target: 3.0 },
  { corp: '태국', model: 'CAC09-ST01F_ID', target: 3.0 },
  { corp: '태국', model: 'CAC12-ST01F_ID', target: 3.0 },
  { corp: '태국', model: 'CAC18-ST02_WT_ID *', target: 3.0 },
  { corp: '태국', model: 'CAC18-ST02_BL_ID *', target: 3.0 }
];

// 국가별 기본 목표(매칭 실패 시) — S&OP 공통값 기준
var SOP_DEFAULT = { '태국': 3.0, '인니': 3.0, '베트남': 3.0, '말련': 2.5, '미국방판': 5.0, '미국시판': 4.0 };

// 마케팅 라인 → 제품코드 접두 매핑(정수기 등). 사용자가 채워가는 표. 예: 'NEO PLUS' 에 해당하는 제품코드 접두들.
//   비어 있으면 정수기 라인은 "매핑 필요"로 표시됨. (코드 접두는 대문자/영숫자만, 부분일치)
var PO_LINE_MAP = {
  'NEO PLUS':   ['CHP-264'],            // 네오플러스  (CHP-264L …)
  'MY AIS':     ['CHPI'],               // 마이아이스  (CHPI… 로 시작)
  'VILLAEM 3':  ['CHP-7320'],           // 빌라엠      (CHP-7320L …)
  'NEXT STORM': ['AP-1523', 'AD-1523']  // 넥스트스톰  (PO 실제 코드는 AP-1523D)
};

/* ───────── 2027 필달P 재고회전개월 (법인 × {제품, 부품·필터} × 27.01~27.12) ─────────
 *   출처: "27년 재고계획(필달값복사).xlsx" > "법인별 재고 요약" > "3) 재고회전개월"(금액 기준) 필달P 열(BF~BQ).
 *   태국 R132~134 · 인니 R135~137 · 베트남 R138~140 (각 전체/제품/부품·필터). 여기엔 제품·부품필터만 사용.
 *   PO검증 목표 = 그 달(month 1~12)의 값. 카테고리: PO엑셀 Product→prod, Filter/Part/Accessory→pf.
 *   (주의: 금액 기준 회전월 목표를 SKU 수량 회전월에 적용 — 재고·PSI 판정과 동일 기준. 사용자 지정.)
 */
var PO_FILL_TURN = {
  '태국': {
    prod: [4.4, 5.2, 4.9, 4.4, 3.7, 3.5, 3.4, 3.2, 3.4, 3.6, 3.7, 3.0],
    pf:   [5.5, 5.0, 4.6, 4.6, 4.6, 4.6, 4.6, 4.6, 4.6, 4.6, 4.6, 4.6]
  },
  '인니': {
    prod: [8.6, 11.2, 12.1, 11.1, 10.3, 8.7, 7.3, 5.7, 4.4, 3.3, 2.5, 3.6],
    pf:   [10.0, 9.3, 9.1, 9.4, 9.8, 9.6, 8.5, 8.6, 7.7, 6.7, 6.8, 6.6]
  },
  '베트남': {
    prod: [3.9, 4.2, 4.9, 5.2, 4.6, 4.0, 4.3, 4.6, 4.1, 3.4, 2.3, 4.8],
    pf:   [7.0, 9.3, 7.2, 7.0, 7.0, 6.9, 6.8, 6.8, 7.0, 6.9, 6.8, 6.6]
  }
};

/** fillKey + 카테고리(cat) + 월(1~12) → { target, source }.  cat: product=제품, 그 외=부품·필터. */
function resolveFillTarget_(fillKey, cat, month) {
  var t = PO_FILL_TURN[fillKey];
  var mi = (Math.max(1, Math.min(12, +month || 1))) - 1;
  var isProd = (cat === 'product' || cat === '제품' || !cat);
  if (!t) return { target: isProd ? 4.0 : 6.0, source: '기본값(' + (isProd ? '제품' : '부품·필터') + ')' };
  var arr = isProd ? t.prod : t.pf;
  var v = arr && arr[mi];
  if (!(v > 0)) return { target: isProd ? 4.0 : 6.0, source: '기본값(' + (isProd ? '제품' : '부품·필터') + ')' };
  return { target: Math.round(v * 10) / 10, source: '필달P(' + (isProd ? '제품' : '부품·필터') + ')' };
}

function poNorm_(s) { return String(s == null ? '' : s).toUpperCase().replace(/[^A-Z0-9]/g, ''); }
// 모델명 안에 코드가 있으면(괄호 안 또는 코드꼴) 그 코드를 반환, 없으면 ''
function poModelCode_(model) {
  var m = String(model).match(/\(([^)]+)\)/);            // 괄호 안 코드
  if (m) return poNorm_(m[1]);
  if (/^[A-Za-z]+[-_ ]?\d/.test(model) && /\d/.test(model) && model.length <= 18) return poNorm_(model); // CAC09-ST01F_ID 류
  return '';
}

/** corp + (자재코드/제품코드/품명) → { target, model, source } */
function resolveSopTarget_(corp, code, desc, name) {
  var nCode = poNorm_(code), nDesc = poNorm_(desc), nName = poNorm_(name);
  var cands = SOP_TARGETS.filter(function (t) { return t.corp === corp; });
  // 1) 코드 기반 일치 (에어컨·안마 등 S&OP가 코드/괄호코드인 경우)
  for (var i = 0; i < cands.length; i++) {
    var mc = poModelCode_(cands[i].model);
    if (!mc) continue;
    // 접미(_ID, 색상 등) 차이를 흡수: 한쪽이 다른쪽으로 시작
    if (nCode && (nCode === mc || nCode.indexOf(mc) === 0 || mc.indexOf(nCode) === 0)) return { target: cands[i].target, model: cands[i].model, source: 'S&OP' };
    if (nDesc && (nDesc === mc || nDesc.indexOf(mc) === 0 || mc.indexOf(nDesc) === 0)) return { target: cands[i].target, model: cands[i].model, source: 'S&OP' };
  }
  // 2) 라인 매핑표(정수기 등): 라인→코드접두
  for (var k = 0; k < cands.length; k++) {
    var pref = PO_LINE_MAP[cands[k].model];
    if (!pref) continue;
    for (var p = 0; p < pref.length; p++) {
      var np = poNorm_(pref[p]);
      if (np && (nCode.indexOf(np) === 0 || nDesc.indexOf(np) === 0)) return { target: cands[k].target, model: cands[k].model, source: 'S&OP' };
    }
  }
  // 3) 품명/설명에 라인명이 들어있으면(라인명이 코드가 아닐 때)
  for (var j = 0; j < cands.length; j++) {
    if (poModelCode_(cands[j].model)) continue;
    var nm = poNorm_(cands[j].model);
    if (nm && nm.length >= 4 && (nName.indexOf(nm) >= 0 || nDesc.indexOf(nm) >= 0)) return { target: cands[j].target, model: cands[j].model, source: 'S&OP' };
  }
  return { target: SOP_DEFAULT[corp] || 3.0, model: '', source: '기본값' };
}
