/**
 * 성수기 분석 — 전법인 수불부(요약 캐시)의 월별 판매실적·판매계획으로 계절지수 산출.
 *   PO제시에서 '발주 입고달'에 가중치로 곱해, 많이 팔리는 달엔 더 받도록 함.
 *
 *   계절지수[월]  = 그 달 평균 실적출고 ÷ 전체월 평균 (제품 / 부품·필터 따로, 1월=idx[0])
 *   초과달성[월]  = 실적 ÷ 판매계획 (>1 = 계획 초과 달성 → 계획이 그 달을 과소추정)
 *   성수기(peak)  = 계절지수 ≥ 1.10 인 달.  각 성수기 달의 주요 품목 Top5(실적 기준).
 *
 *   데이터: readAggs_(agg.ym·outM·planM) + readSkus_(k.o 출고·k.p 계획, outM/planM 에 캘린더월 정렬).
 *     같은 캘린더월이 여러 파일에 겹치면 '가장 최신 파일'(base ym 큰 것) 값만 사용.
 */
function getSeasonality(corp) {
  var aggs = readAggs_(corp), ids = Object.keys(aggs);
  if (!ids.length) return { error: corp + ' 수불부 캐시가 없어요. 재고·PSI 탭에서 한 번 열어주세요.', idxProd: null };
  ids.sort(function (a, b) {
    return String((aggs[b].agg && aggs[b].agg.ym) || '').localeCompare(String((aggs[a].agg && aggs[a].agg.ym) || ''));
  });
  var skusByFile = readSkus_(ids);

  // byYm[캘린더월] = { act:{prod,pf}, plan:{prod,pf}, top:{code:qty} }
  //   실적: 각 월을 '가장 최신 파일'에서만(겹침 방지).  계획: 그 달 '직전(base<ym) 최신 파일'에서(초과달성 비교용).
  var byYm = {}, ownAct = {}, ownPlan = {};
  function slot(ym) { return byYm[ym] || (byYm[ym] = { act: { prod: 0, pf: 0 }, plan: { prod: 0, pf: 0 }, top: {} }); }
  ids.forEach(function (id) {
    var a = aggs[id].agg; if (!a) return;
    var base = String(a.ym || ''), outM = a.outM || [], planM = a.planM || [], skus;
    try { skus = JSON.parse(skusByFile[id] || '[]'); } catch (e) { skus = []; }
    skus.forEach(function (k) {
      var ck = planCat_(k.g || k.cat) === 'filter' ? 'pf' : 'prod';
      (k.o || []).forEach(function (v, z) {
        var ym = outM[z]; if (!ym || (ownAct[ym] && ownAct[ym] !== id)) return;   // 최신 파일만
        ownAct[ym] = id;
        var s = slot(ym), q = +v || 0; s.act[ck] += q;
        if (q > 0 && ck === 'prod') s.top[k.c] = (s.top[k.c] || 0) + q;
      });
      (k.p || []).forEach(function (v, z) {
        var ym = planM[z]; if (!ym || !(base < String(ym))) return;                // 그 달 전에 세운 계획만
        if (ownPlan[ym] && ownPlan[ym] !== id) return;                             // 그 달 직전(가장 최신) 계획만
        ownPlan[ym] = id;
        slot(ym).plan[ck] += (+v || 0);
      });
    });
  });

  // 월(1~12)별 모으기 — 계절지수는 '실적이 있는 달'만, 초과달성은 실적·계획이 둘 다 있는 달만.
  var byMo = {};
  Object.keys(byYm).forEach(function (ym) {
    var mo = +String(ym).slice(4, 6); if (!(mo >= 1 && mo <= 12)) return;
    var s = byYm[ym], g = byMo[mo] || (byMo[mo] = { prodA: [], pfA: [], achA: [], top: {} });
    if (ownAct[ym]) {
      g.prodA.push(s.act.prod); g.pfA.push(s.act.pf);
      Object.keys(s.top).forEach(function (c) { g.top[c] = (g.top[c] || 0) + s.top[c]; });
      if (s.plan.prod > 0) g.achA.push(s.act.prod / s.plan.prod);
    }
  });
  function avg(a) { if (!a.length) return 0; var t = 0; a.forEach(function (x) { t += x; }); return t / a.length; }
  var moProd = {}, moPf = {};
  for (var m = 1; m <= 12; m++) { var g = byMo[m]; moProd[m] = g ? avg(g.prodA) : 0; moPf[m] = g ? avg(g.pfA) : 0; }
  function idxArr(moAvg) {
    var pres = []; for (var m = 1; m <= 12; m++) if (moAvg[m] > 0) pres.push(moAvg[m]);
    var base = avg(pres), out = [];
    for (var m2 = 1; m2 <= 12; m2++) out.push(base > 0 && moAvg[m2] > 0 ? Math.round(moAvg[m2] / base * 100) / 100 : 1);
    return out;
  }
  var idxProd = idxArr(moProd), idxPf = idxArr(moPf), ach = [], peaks = [];
  for (m = 1; m <= 12; m++) {
    var gg = byMo[m];
    ach.push(gg && gg.achA.length ? Math.round(avg(gg.achA) * 100) / 100 : null);
    if (idxProd[m - 1] >= 1.10) peaks.push(m);
  }
  var topByPeak = {};
  peaks.forEach(function (m) {
    var gg = byMo[m]; if (!gg) return;
    topByPeak[m] = Object.keys(gg.top).map(function (c) { return { code: c, q: Math.round(gg.top[c]) }; })
      .sort(function (a, b) { return b.q - a.q; }).slice(0, 5);
  });

  var yms = Object.keys(byYm).sort();
  return {
    corp: corp, nMonths: yms.length, from: yms[0] || '', to: yms[yms.length - 1] || '',
    idxProd: idxProd, idxPf: idxPf, ach: ach, peaks: peaks, topByPeak: topByPeak
  };
}
