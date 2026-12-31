/* ═══════════════════════════════════════════════════════════════
 * 미국 시판 판매현황(셀인·셀아웃) → inventory-psi 판매현황[미국 시판] 전송 북마클릿
 *   psi.coway.do 에 로그인한 상태에서 실행하면,
 *     · 셀아웃 : /api/sales/lookup (판매조회) 를 기간별로 받아 (일자×제품) 집계(수량·금액). 전 지역 포함.
 *     · 셀인   : PSI 페이지 3곳(US·US East·Canada) 의 initialSalesBuckets 를 (일자×제품) 집계(수량).
 *                제품코드는 셀아웃으로 만든 product_id→코드 맵으로 해석(활성제품 거의 매칭).
 *   둘 다 일별로 수집기(/exec)에 POST → '미국시판_판매현황' 시트 누적.
 *   비밀번호는 다루지 않음(로그인 세션 그대로). 개인정보 없음(제품·수량·금액만).
 *
 * 쓰는 법
 *   1) URL 은 배포된 /exec 로 이미 채워 둠. (SECRET 도 맞춰 둠)
 *   2) 맨 아래 "북마클릿 한 줄"을 복사 → 브라우저 북마크 하나 만들고 URL 칸에 붙여넣기
 *   3) psi.coway.do 로그인 상태에서 그 북마크를 클릭 (조회 불필요 — 기본 약 6월~오늘 자동)
 *      ※ 범위는 MONTHS_BACK 으로 조절(6=올해 전체). 늘리면 더 과거까지(셀아웃 페이지↑ 느려짐).
 *        구간 교체라 한 번 수집한 과거월은 창을 줄여도 유지됨. 재고(실사)는 창과 무관하게 전체 수집.
 *        (창을 넓히면 셀아웃 페이지 수가 늘어 수집이 느려짐)
 * ═══════════════════════════════════════════════════════════════ */
(async function () {
  var URL = 'https://script.google.com/a/macros/coway.com/s/AKfycbxCY0t1GTQPVUzvF5cKiiywqcJ_5r_hTntvHWY9JBmpBKwTMAukS5mmJzuIqE38Zv-pbQ/exec';   // 배포된 us-retail /exec
  var SECRET = 'us-ret-Zx8kLp4Qmv-2026';       // ← Code.gs USR.secret 과 이미 맞춰 둠
  var MONTHS_BACK = 6;                          // 6=올해 전체(약 6월~). 1이면 전월 1일부터. 구간 교체라 한 번 수집한 과거월은 창이 좁아져도 유지됨.
  var PSI_PAGES = ['/psi/us/products', '/psi/us-east/products', '/psi/canada/products'];  // 셀인 지역 3곳

  if (location.hostname !== 'psi.coway.do') { alert('psi.coway.do 에서 눌러 주세요. 현재: ' + location.hostname); return; }
  function p2(n) { return (String(n).length < 2 ? '0' : '') + n; }
  function ymd(d) { return d.getFullYear() + '-' + p2(d.getMonth() + 1) + '-' + p2(d.getDate()); }
  var now = new Date();
  var FROM = ymd(new Date(now.getFullYear(), now.getMonth() - MONTHS_BACK, 1));
  var TO = ymd(now);

  try {
    // ── 셀아웃: 판매조회 API 페이지네이션 + 제품맵 구축 + 일별 집계 ──
    var pmap = {}, oAgg = {}, page = 1;
    while (page <= 400) {
      var j = await fetch('/api/sales/lookup?page=' + page + '&pageSize=1000&dateFrom=' + FROM + '&dateTo=' + TO, { credentials: 'include' }).then(function (r) { return r.json(); });
      var rows = j.rows || [];
      rows.forEach(function (r) {
        if (r.product_id && !pmap[r.product_id]) pmap[r.product_id] = { code: r.product_code, name: r.product_name, cat: r.category, line: r.product_line };
        var code = r.product_code; if (!code) return;
        var k = r.sale_date + '|' + code;
        if (!oAgg[k]) oAgg[k] = { date: r.sale_date, code: code, name: r.product_name, cat: r.category, line: r.product_line, qty: 0, amt: 0 };
        oAgg[k].qty += (+r.quantity || 0); oAgg[k].amt += (+r.total_amount || 0);
      });
      if (rows.length < 1000) break; page++;
    }
    var selloutRows = Object.keys(oAgg).map(function (k) { return oAgg[k]; });

    // ── 셀인: PSI 페이지 3곳(RSC) initialSalesBuckets 파싱 → 일별 집계(코드는 셀아웃 맵) ──
    var A = function (T, key) {
      var s = T.indexOf('"' + key + '":['); if (s < 0) return [];
      var i = T.indexOf('[', s), d = 0, q = false, e = false, st = i, en = -1;
      for (; i < T.length; i++) { var c = T[i]; if (q) { if (e) e = false; else if (c === '\\') e = true; else if (c === '"') q = false; continue; } if (c === '"') q = true; else if (c === '[') d++; else if (c === ']') { d--; if (d === 0) { en = i + 1; break; } } }
      try { return JSON.parse(T.slice(st, en)); } catch (_) { return []; }
    };
    //   + 실재고: initialProducts(id→코드)로 inventorySnapshots 매핑 → (스냅샷일자×제품) 합산(전 기간, carry-forward용)
    var iAgg = {}, unres = 0, sAgg = {}, sUnres = 0;
    for (var pi = 0; pi < PSI_PAGES.length; pi++) {
      var T = await fetch(PSI_PAGES[pi], { credentials: 'include', headers: { 'RSC': '1' } }).then(function (r) { return r.text(); });
      var sb = A(T, 'initialSalesBuckets');
      sb.forEach(function (x) {
        var dt = x.sale_date; if (!(dt >= FROM && dt <= TO)) return;
        var pm = pmap[x.product_id]; if (!pm) { unres++; return; }
        var k = dt + '|' + pm.code;
        if (!iAgg[k]) iAgg[k] = { date: dt, code: pm.code, name: pm.name, cat: pm.cat, qty: 0 };
        iAgg[k].qty += (+x.quantity || 0);
      });
      var prods = A(T, 'initialProducts'), pm2 = {};
      prods.forEach(function (p) { pm2[p.id] = { code: p.product_code, name: p.name || p.model_name, cat: p.category_large || '' }; });
      A(T, 'inventorySnapshots').forEach(function (x) {
        var p = pm2[x.product_id]; if (!p || !p.code) { sUnres++; return; }
        var dt = x.snapshot_date; if (!dt) return;
        var k = dt + '|' + p.code;
        if (!sAgg[k]) sAgg[k] = { date: dt, code: p.code, name: p.name, cat: p.cat, qty: 0 };
        sAgg[k].qty += (+x.quantity || 0);
      });
    }
    var sellinRows = Object.keys(iAgg).map(function (k) { return iAgg[k]; });
    var stockRows = Object.keys(sAgg).map(function (k) { return sAgg[k]; });

    if (URL === 'PASTE_US_EXEC_URL_HERE') { alert('수집기 /exec 주소를 먼저 넣어 주세요.\n(미리보기) ' + FROM + '~' + TO + '\n셀아웃 ' + selloutRows.length + '행 · 셀인 ' + sellinRows.length + '행 · 재고 ' + stockRows.length + '행' + (unres ? (' · 셀인미매칭 ' + unres) : '')); return; }
    if (!confirm('미국 시판 판매현황으로 보낼까요?\n기간 ' + FROM + ' ~ ' + TO + '\n셀아웃 ' + selloutRows.length + '행 · 셀인 ' + sellinRows.length + '행 · 재고(실사) ' + stockRows.length + '행' + (unres ? ('\n(셀인 미매칭 ' + unres + '건 제외)') : ''))) return;
    await fetch(URL, { method: 'POST', mode: 'no-cors', credentials: 'include', headers: { 'Content-Type': 'text/plain;charset=utf-8' }, body: JSON.stringify({ secret: SECRET, sellout: { from: FROM, to: TO, rows: selloutRows }, sellin: { from: FROM, to: TO, rows: sellinRows }, stock: { rows: stockRows } }) });
    alert('미국 시판 전송 완료 ✓\n기간 ' + FROM + ' ~ ' + TO + '\n셀아웃 ' + selloutRows.length + '행, 셀인 ' + sellinRows.length + '행, 재고 ' + stockRows.length + '행' + (unres ? ('\n(셀인 미매칭 ' + unres + '건 제외)') : '') + '\n\n재고·PSI 앱 판매현황[미국 시판]에서 확인하세요.');
  } catch (e) { alert('미국 시판 전송 오류: ' + (e && e.message || e)); }
})();

/* ─────────────────────────────────────────────────────────────
 * 북마클릿 한 줄 — 아래를 북마크 URL 로 쓰세요. (URL·SECRET 이미 채움)
 *
 * javascript:(async()=>{var U='https://script.google.com/a/macros/coway.com/s/AKfycbxCY0t1GTQPVUzvF5cKiiywqcJ_5r_hTntvHWY9JBmpBKwTMAukS5mmJzuIqE38Zv-pbQ/exec',S='us-ret-Zx8kLp4Qmv-2026',MB=6,PG=['/psi/us/products','/psi/us-east/products','/psi/canada/products'];if(location.hostname!=='psi.coway.do'){alert('psi.coway.do 에서 눌러주세요: '+location.hostname);return;}function p2(n){return(String(n).length<2?'0':'')+n;}function ymd(d){return d.getFullYear()+'-'+p2(d.getMonth()+1)+'-'+p2(d.getDate());}var now=new Date(),F=ymd(new Date(now.getFullYear(),now.getMonth()-MB,1)),T2=ymd(now);try{var pm={},oA={},pg=1;while(pg<=400){var j=await fetch('/api/sales/lookup?page='+pg+'&pageSize=1000&dateFrom='+F+'&dateTo='+T2,{credentials:'include'}).then(r=>r.json());var rs=j.rows||[];rs.forEach(function(r){if(r.product_id&&!pm[r.product_id])pm[r.product_id]={code:r.product_code,name:r.product_name,cat:r.category,line:r.product_line};var c=r.product_code;if(!c)return;var k=r.sale_date+'|'+c;if(!oA[k])oA[k]={date:r.sale_date,code:c,name:r.product_name,cat:r.category,line:r.product_line,qty:0,amt:0};oA[k].qty+=(+r.quantity||0);oA[k].amt+=(+r.total_amount||0);});if(rs.length<1000)break;pg++;}var oR=Object.keys(oA).map(k=>oA[k]);var A=function(T,key){var s=T.indexOf('"'+key+'":[');if(s<0)return[];var i=T.indexOf('[',s),d=0,q=false,e=false,st=i,en=-1;for(;i<T.length;i++){var c=T[i];if(q){if(e)e=false;else if(c==='\\')e=true;else if(c==='"')q=false;continue;}if(c==='"')q=true;else if(c==='[')d++;else if(c===']'){d--;if(d===0){en=i+1;break;}}}try{return JSON.parse(T.slice(st,en));}catch(_){return[];}};var iA={},un=0,sA={},su=0;for(var pi=0;pi<PG.length;pi++){var T=await fetch(PG[pi],{credentials:'include',headers:{RSC:'1'}}).then(r=>r.text());var sb=A(T,'initialSalesBuckets');sb.forEach(function(x){var dt=x.sale_date;if(!(dt>=F&&dt<=T2))return;var p=pm[x.product_id];if(!p){un++;return;}var k=dt+'|'+p.code;if(!iA[k])iA[k]={date:dt,code:p.code,name:p.name,cat:p.cat,qty:0};iA[k].qty+=(+x.quantity||0);});var pr=A(T,'initialProducts'),q2={};pr.forEach(function(p){q2[p.id]={code:p.product_code,name:p.name||p.model_name,cat:p.category_large||''};});A(T,'inventorySnapshots').forEach(function(x){var p=q2[x.product_id];if(!p||!p.code){su++;return;}var dt=x.snapshot_date;if(!dt)return;var k=dt+'|'+p.code;if(!sA[k])sA[k]={date:dt,code:p.code,name:p.name,cat:p.cat,qty:0};sA[k].qty+=(+x.quantity||0);});}var iR=Object.keys(iA).map(k=>iA[k]);var sR=Object.keys(sA).map(k=>sA[k]);if(!confirm('미국 시판: '+F+'~'+T2+'\n셀아웃'+oR.length+'행 셀인'+iR.length+'행 재고'+sR.length+'행'+(un?'(셀인미매칭'+un+' 제외)':'')+' 보낼까요?'))return;await fetch(U,{method:'POST',mode:'no-cors',credentials:'include',headers:{'Content-Type':'text/plain;charset=utf-8'},body:JSON.stringify({secret:S,sellout:{from:F,to:T2,rows:oR},sellin:{from:F,to:T2,rows:iR},stock:{rows:sR}})});alert('미국 시판 전송 완료 ✓\n'+F+'~'+T2+'\n셀아웃'+oR.length+'행 셀인'+iR.length+'행 재고'+sR.length+'행'+(un?'(셀인미매칭'+un+' 제외)':'')+'\n판매현황[미국 시판]에서 확인하세요.');}catch(e){alert('오류: '+(e&&e.message||e));}})();
 * ───────────────────────────────────────────────────────────── */
