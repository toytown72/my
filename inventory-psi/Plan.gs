/**
 * PO 제시 탭 — 법인별 적정 PO(구매) 수량을 "제시".
 *   받던 PO를 본사가 제시하는 방식으로 전환. 수요 기준을 실판매 / 판매계획 / 구매계획 중
 *   골라 같이 볼 수 있음. 서비스수준·리드타임은 앱에서 수기 조정(품목군별).
 *
 *   목표재고(S) = max(목표회전월, 보호기간) × 월수요 + 안전재고(Z·√보호기간·변동)
 *   보호기간   = PO주기(1) + 리드타임(품목군별: 정수기·필터 6, 그 외 2)
 *   제시 PO    = max(0, S − 재고포지션(현재고 + 운송중 + 펜딩PO))
 *
 *   재사용(PoCheck.gs/PoTargets.gs): poLedger_(현재고·월판매), poFlowMaps_/poFlowGet_(운송중·펜딩),
 *     resolveFillTarget_(2027 필달 목표회전월). 계획 소스 = PSI.plan (27년 재고계획 마스터).
 *
 *   getPoProposeInit()         : 법인 목록 + 서비스수준/리드타임 설정값
 *   getPoPropose(corp, opts)   : opts={bases:['live','sell','buy'], cat:'all'|'prod'|'part'} → 제시표
 *   getPoSvc() / savePoSvc(o)  : 서비스수준·리드타임 설정(스크립트 속성, 공용)
 */

/** 서비스수준(%) → 안전계수 Z */
function poZ_(pct) {
  pct = +pct || 95;
  var tbl = [[99, 2.33], [98, 2.05], [97.5, 1.96], [97, 1.88], [95, 1.65], [93, 1.48], [90, 1.28], [85, 1.04], [80, 0.84]];
  for (var i = 0; i < tbl.length; i++) if (pct >= tbl[i][0]) return tbl[i][1];
  return 0.84;
}

/** 품목군(제품군 텍스트)·카테고리 → 기본 서비스수준/리드타임 */
function planCat_(catTxt) {
  return /필터|부품|소모|filter|part/i.test(String(catTxt || '')) ? 'filter' : 'product';
}
function poSvcDefault_(grp, cat) {
  if (cat === 'filter') return 98;
  if (/정수기/.test(grp)) return 95;
  return 90;
}
function poLeadDefault_(grp, cat) {
  // 해외공장 생산(정수기·필터=챔프·메그넘·카트리지류) 6개월, 그 외 2개월
  if (cat === 'filter' || /정수기/.test(grp)) return 6;
  return 2;
}

/** 서비스수준·리드타임 설정 읽기/저장 (스크립트 속성, 전 사용자 공용) */
function getPoSvc() {
  var raw = '';
  try { raw = PropertiesService.getScriptProperties().getProperty('poSvc') || ''; } catch (e) {}
  var s = {}; try { s = JSON.parse(raw) || {}; } catch (e) { s = {}; }
  s.svc = s.svc || {}; s.lead = s.lead || {};
  s.cv = (s.cv != null) ? s.cv : 0.3;   // 수요변동 계수(안전재고용)
  s.cont = s.cont || {};                // 컨테이너 환산: 파렛/CBM 적재 기준
  if (s.cont.mode == null) s.cont.mode = 'plt';          // 'plt'(파렛 기준) | 'cbm'
  if (s.cont.plt40 == null) s.cont.plt40 = 20;           // 40FT 1대 적재 파렛수
  if (s.cont.plt20 == null) s.cont.plt20 = 10;           // 20FT 1대 적재 파렛수
  if (s.cont.cbm40 == null) s.cont.cbm40 = 60;           // 40FT 1대 적재 CBM(실적재)
  if (s.cont.cbm20 == null) s.cont.cbm20 = 28;           // 20FT 1대 적재 CBM
  return s;
}
function savePoSvc(obj) {
  var cin = (obj && obj.cont) || {};
  var cont = {
    mode: /cbm/i.test(cin.mode) ? 'cbm' : 'plt',
    plt40: +cin.plt40 > 0 ? +cin.plt40 : 20, plt20: +cin.plt20 > 0 ? +cin.plt20 : 10,
    cbm40: +cin.cbm40 > 0 ? +cin.cbm40 : 60, cbm20: +cin.cbm20 > 0 ? +cin.cbm20 : 28
  };
  var s = { svc: (obj && obj.svc) || {}, lead: (obj && obj.lead) || {}, cv: (obj && obj.cv != null) ? +obj.cv : 0.3, cont: cont };
  try { PropertiesService.getScriptProperties().setProperty('poSvc', JSON.stringify(s)); }
  catch (e) { return { error: e.message }; }
  return { ok: true, set: s };
}

/** 통합 자재마스터 [품목] 탭 포장정보 → 자재코드별 파렛당 수량·단품 CBM
 *   파렛당 수량 = CT 입수 × 팔레트당 박스 · 단품 CBM = 박스당 CBM ÷ CT 입수 */
var PACK_BOOK = '1AWWayYG0zh5ThxlKSjV4yD2nm_MdsCC6hWMCguFVsRg';   // 통합 자재마스터(=FOB_BOOK)
function packRead_() {
  var ss; try { ss = SpreadsheetApp.openById(PACK_BOOK); } catch (e) { return { map: {}, err: '자재마스터 접근 실패' }; }
  var sh = ss.getSheetByName('품목'); if (!sh) return { map: {}, err: '품목 탭 없음' };
  var vals; try { vals = sh.getDataRange().getValues(); } catch (e) { return { map: {}, err: '품목 읽기 실패' }; }
  var head = vals[0] || [], col = {};
  for (var c = 0; c < head.length; c++) col[String(head[c] == null ? '' : head[c]).trim()] = c;
  var iCode = col['자재코드'], iCt = col['CT 입수'], iCbm = col['박스당 CBM'], iPlt = col['팔레트당 박스'];
  if (iCode == null) return { map: {}, err: '자재코드 열 없음' };
  var map = {}, n = 0;
  for (var r = 1; r < vals.length; r++) {
    var code = String(vals[r][iCode] == null ? '' : vals[r][iCode]).trim(); if (!code) continue;
    var ct = iCt != null ? +vals[r][iCt] : 0, cbm = iCbm != null ? +vals[r][iCbm] : 0, bpp = iPlt != null ? +vals[r][iPlt] : 0;
    var perPlt = (ct > 0 && bpp > 0) ? ct * bpp : 0;
    var unitCbm = (cbm > 0 && ct > 0) ? cbm / ct : 0;
    if (!perPlt && !unitCbm) continue;
    map[poNorm_(code)] = { perPlt: perPlt, unitCbm: unitCbm }; n++;
  }
  return { map: map, n: n };
}

/** 계획 탭 읽기 — '#<법인>_판매계획' / '#<법인>_구매계획' (모델×월). kind='판매'|'구매' */
function planRead_(corp, kind) {
  var pc = PSI.plan || {};
  var tabc = pc.tabCorp && pc.tabCorp[corp];
  if (!tabc) return { map: {}, err: '계획 매핑 없는 법인: ' + corp };
  var ss; try { ss = SpreadsheetApp.openById(pc.sheetId); } catch (e) { return { map: {}, err: '계획시트 접근 실패 — 공유 권한 확인(' + e.message + ')' }; }
  var tab = '#' + tabc + '_' + kind + '계획';
  var sh = ss.getSheetByName(tab);
  if (!sh) return { map: {}, err: '탭 없음: ' + tab, tab: tab };
  var vals; try { vals = sh.getDataRange().getValues(); } catch (e) { return { map: {}, err: '탭 읽기 실패: ' + tab }; }

  // 헤더행 탐지: '법인'·'코드'·'제품명' 포함 행
  var hr = -1, L = {};
  for (var i = 0; i < Math.min(25, vals.length); i++) {
    var row = vals[i], h = {};
    for (var c = 0; c < row.length; c++) {
      var s = String(row[c] == null ? '' : row[c]).trim();
      if (s === '법인') h.corp = c;
      else if (s === '코드') h.code = c;
      else if (s === '제품명') h.model = c;
      else if (s === '제품군') h.cat = c;
    }
    if (h.code != null && h.model != null) { hr = i; L = h; break; }
  }
  if (hr < 0) return { map: {}, err: '헤더(코드·제품명) 못 찾음: ' + tab, tab: tab };

  // 월 컬럼: 헤더행에서 YYYYMM in [ymMin,ymMax] (27년 1~12월)
  var mcols = [], hrow = vals[hr];
  for (var c2 = 0; c2 < hrow.length; c2++) {
    var n = parseInt(hrow[c2], 10);
    if (n >= (pc.ymMin || 202701) && n <= (pc.ymMax || 202712)) mcols.push(c2);
  }
  var map = {}, tot = 0;
  for (var r = hr + 1; r < vals.length; r++) {
    var rr = vals[r];
    var code = String(rr[L.code] == null ? '' : rr[L.code]).trim();
    var model = String(rr[L.model] == null ? '' : rr[L.model]).trim();
    if (!code && !model) continue;
    if (/^(subtotal|총수량|합계)$/i.test(code)) continue;
    var key = poNorm_(code) || poNorm_(model);
    if (!key) continue;
    var sum = 0;
    for (var k = 0; k < mcols.length; k++) { var v = +rr[mcols[k]]; if (v > 0) sum += v; }
    var o = map[key] || (map[key] = { code: code, model: model, cat: (L.cat != null ? String(rr[L.cat] || '').trim() : ''), tot: 0, n: mcols.length || 12 });
    o.tot += sum;
    tot += sum;
  }
  return { map: map, tot: tot, months: mcols.length, tab: tab };
}

/** 법인 목록 + 설정값 */
function getPoProposeInit() {
  var corps = Object.keys((PSI.po && PSI.po.corps) || {}).map(function (k) {
    var tc = PSI.plan && PSI.plan.tabCorp && PSI.plan.tabCorp[k];
    return { corp: k, plan: tc ? ('#' + tc) : '' };
  });
  return { corps: corps, set: getPoSvc(), inboundLag: (PSI.po && PSI.po.inboundLag) || 2 };
}

/** 메인 — 법인별 PO 제시표 */
function getPoPropose(corp, opts) {
  opts = opts || {};
  var bases = (opts.bases && opts.bases.length) ? opts.bases : ['live', 'sell'];
  var c = PSI.po && PSI.po.corps && PSI.po.corps[corp];
  if (!c) return { error: 'PO 설정 없는 법인: ' + corp };

  var led = poLedger_(c.ledgerCorp), warn = '';
  if (led.error) { warn = led.error + ' — 수요(실판매)·현재고는 비워 둬요.'; led = { map: {}, name: '', ym: '', url: '' }; }
  var flow = poFlowMaps_(c.flowCorp);
  var fillKey = c.fillKey || corp;
  var lag = (c.lead != null ? +c.lead : (PSI.po && PSI.po.inboundLag) || 2);   // 법인 리드(미국=3) 우선, 없으면 전역 입고지연
  var now = new Date(), m0 = now.getMonth() + 1, m2 = ((m0 - 1 + lag) % 12) + 1;
  var set = getPoSvc(), cv = (set.cv != null) ? +set.cv : 0.3;
  var cont = set.cont || { mode: 'plt', plt40: 20, plt20: 10, cbm40: 60, cbm20: 28 };
  var pack = packRead_();

  var sell = bases.indexOf('sell') >= 0 ? planRead_(corp, '판매') : { map: {} };
  var buy = bases.indexOf('buy') >= 0 ? planRead_(corp, '구매') : { map: {} };
  var planErr = [sell.err, buy.err].filter(Boolean).join(' / ');

  // SKU별 실측 변동성 사용 여부(기본 ON). 수불부 출고 이력이 있는 품목은 실측 cv, 없으면 전역 기본값.
  var useSkuCv = (opts.skuCv !== false);

  // 성수기 가중치: 발주 입고달(m2)이 많이 팔리는 달이면 수요를 그 계절지수로 키운다.
  var season = opts.season ? getSeasonality(corp) : null;
  var seasonOn = !!(season && !season.error && season.idxProd);
  var sfProd = seasonOn ? (season.idxProd[m2 - 1] || 1) : 1;
  var sfPf = seasonOn ? (season.idxPf[m2 - 1] || 1) : 1;

  var keys = {};
  Object.keys(led.map).forEach(function (k) { keys[k] = 1; });
  Object.keys(sell.map || {}).forEach(function (k) { keys[k] = 1; });
  Object.keys(buy.map || {}).forEach(function (k) { keys[k] = 1; });

  var rows = [], sum = { items: 0, poLive: 0, poSell: 0, poBuy: 0, planBuy: 0, totalPlt: 0, totalCbm: 0, covered: 0, uncovered: 0, cvSku: 0 };
  Object.keys(keys).forEach(function (k) {
    var l = led.map[k], s = (sell.map || {})[k], b = (buy.map || {})[k];
    var code = (l && l.code) || (s && s.code) || (b && b.code) || '';
    var model = (l && l.name) || (s && s.model) || (b && b.model) || '';
    var grp = (s && s.cat) || (b && b.cat) || '기타';
    var cat = planCat_(grp);
    var stock = l ? l.stock : null;
    var intr = poFlowGet_(flow.intransit, code, model, model) || 0;
    var pend = poFlowGet_(flow.pending, code, model, model) || 0;
    var t = resolveFillTarget_(fillKey, cat, m2);
    var svcPct = (set.svc && set.svc[grp] != null) ? +set.svc[grp] : poSvcDefault_(grp, cat);
    var leadM = (set.lead && set.lead[grp] != null) ? +set.lead[grp] : (c.lead != null ? +c.lead : poLeadDefault_(grp, cat));

    var dLive = l ? l.monthly : null;
    var dSell = s ? (s.tot / (s.n || 12)) : null;
    var dBuy = b ? (b.tot / (b.n || 12)) : null;

    var sf = seasonOn ? (cat === 'filter' ? sfPf : sfProd) : 1;
    // 수요 변동계수: SKU 실측(수불부 출고 표준편차/평균) 우선, 없으면 전역 기본(cv)
    var cvEff = (useSkuCv && l && l.cv != null) ? l.cv : cv;
    var cvSrc = (useSkuCv && l && l.cv != null) ? '실측' : '기본';
    function po(d) {
      if (!(d > 0) || stock == null) return null;
      var dw = d * sf;                                  // 성수기 가중 수요
      var protect = 1 + leadM;
      var S = Math.max(t.target, protect) * dw + poZ_(svcPct) * dw * Math.sqrt(protect) * cvEff;
      return Math.max(0, Math.round(S - (stock + intr + pend)));
    }
    if (opts.cat === 'prod' && cat !== 'product') return;
    if (opts.cat === 'part' && cat !== 'filter') return;

    var pk = pack.map[k] || null;
    var row = {
      code: code, model: model, cat: cat, grp: grp,
      stock: stock == null ? null : Math.round(stock), intransit: intr, pending: pend,
      turn: t.target, turnSrc: t.source, svc: svcPct, lead: leadM, season: sf,
      cv: Math.round(cvEff * 100) / 100, cvSrc: cvSrc, sigma: (l && l.sigma != null) ? l.sigma : null, nHist: (l && l.nHist) || 0,
      dLive: dLive == null ? null : Math.round(dLive * 10) / 10,
      dSell: dSell == null ? null : Math.round(dSell),
      dBuy: dBuy == null ? null : Math.round(dBuy),
      poLive: bases.indexOf('live') >= 0 ? po(dLive) : null,
      poSell: bases.indexOf('sell') >= 0 ? po(dSell) : null,
      poBuy: bases.indexOf('buy') >= 0 ? po(dBuy) : null,
      perPlt: pk ? pk.perPlt : 0, unitCbm: pk ? pk.unitCbm : 0
    };
    // 대표 제시 PO(판매계획>실판매>구매계획) → 제품별 파렛수·CBM
    var mainPo = row.poSell != null ? row.poSell : (row.poLive != null ? row.poLive : row.poBuy);
    row.plt = (mainPo > 0 && row.perPlt > 0) ? Math.ceil(mainPo / row.perPlt) : null;
    row.cbm = (mainPo > 0 && row.unitCbm > 0) ? Math.round(mainPo * row.unitCbm * 10) / 10 : null;
    rows.push(row); sum.items++;
    if (cvSrc === '실측') sum.cvSku++;
    if (row.poLive) sum.poLive += row.poLive;
    if (row.poSell) sum.poSell += row.poSell;
    if (row.poBuy) sum.poBuy += row.poBuy;
    if (dBuy > 0) sum.planBuy += Math.round(dBuy);
    if (mainPo > 0) {
      if (row.plt != null || row.cbm != null) { sum.totalPlt += (row.plt || 0); sum.totalCbm += (row.cbm || 0); sum.covered++; }
      else sum.uncovered++;
    }
  });

  // 컨테이너 환산(대표 제시 PO 기준) — 혼재 적재: 총 파렛(or CBM)을 40FT 우선, 나머지 20FT
  sum.cont = containerCount_(cont, sum.totalPlt, sum.totalCbm);

  rows.sort(function (a, b) {
    return (b.poSell || b.poLive || b.poBuy || 0) - (a.poSell || a.poLive || a.poBuy || 0);
  });

  return {
    corp: corp, warn: warn, planErr: planErr, bases: bases, months: { m0: m0, m2: m2 },
    flowAsOf: flow.asOf, ledger: { name: led.name, ym: led.ym, url: led.url },
    sellTab: sell.tab || '', buyTab: buy.tab || '', set: set, summary: sum, rows: rows,
    packErr: pack.err || '', cv: { mode: useSkuCv ? 'sku' : 'flat', global: cv, nSku: sum.cvSku, nTot: sum.items },
    season: seasonOn ? { on: true, m2: m2, sfProd: sfProd, sfPf: sfPf, peaks: season.peaks, idxProd: season.idxProd, idxPf: season.idxPf, ach: season.ach, topByPeak: season.topByPeak, from: season.from, to: season.to, nMonths: season.nMonths } : (opts.season ? { on: false, err: (season && season.error) || '성수기 데이터 없음' } : null)
  };
}

/** 총 파렛(or CBM) → 40FT 우선 채우고 나머지는 20FT 또는 40FT 추가 */
function containerCount_(cont, totalPlt, totalCbm) {
  var mode = (cont && cont.mode === 'cbm') ? 'cbm' : 'plt';
  var cap40 = mode === 'cbm' ? (+cont.cbm40 || 60) : (+cont.plt40 || 20);
  var cap20 = mode === 'cbm' ? (+cont.cbm20 || 28) : (+cont.plt20 || 10);
  var total = mode === 'cbm' ? (totalCbm || 0) : (totalPlt || 0);
  if (!(total > 0) || !(cap40 > 0)) return { mode: mode, c40: 0, c20: 0, total: Math.round(total * 10) / 10 };
  var c40 = Math.floor(total / cap40), rem = total - c40 * cap40, c20 = 0;
  if (rem > 1e-9) { if (cap20 > 0 && rem <= cap20) c20 = 1; else c40 += 1; }
  return { mode: mode, c40: c40, c20: c20, cap40: cap40, cap20: cap20, total: Math.round(total * 10) / 10 };
}
