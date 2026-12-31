/* ═══════════════════════════════════════════════════════════════
 * 태국 eTrust Order Summary (TH) → inventory-psi 판매현황[태국] 전송 북마클릿
 *   etrust.th.coway.com 의 Order Summary (TH) 화면(SAL01021400)에서 조회한 뒤 실행하면,
 *   화면 표 전체(#grid_sum_list)를 읽어 수집기(/exec)로 보냄. 비밀번호는 다루지 않음.
 *   개인정보(고객명·전화·주소 등)는 보내지 않고, 집계에 필요한 6개 열만 전송한다.
 *     Order No. / Order Status(DD) / Active Month / Product / Gross YM / Order Date
 *   보낸 데이터는 '태국_월중판매_누적' 시트의 Order Date 월별 탭("11월"…)에 누적된다.
 *
 * 쓰는 법
 *   1) 아래 URL 을 배포한 수집기 웹앱 주소(…/exec)로 바꾼다. (SECRET 은 이미 맞춰 둠)
 *   2) 맨 아래 "북마클릿 한 줄"을 복사 → 브라우저 북마크 하나 만들고 URL 칸에 붙여넣기
 *   3) eTrust 에서 Order Summary (TH) 를 원하는 기간으로 조회한 뒤 그 북마크를 클릭
 *      (전월 오더→당월 설치 이월분까지 담으려면 Order Date 를 넉넉히 조회: 예) 전월 1일~)
 * ═══════════════════════════════════════════════════════════════ */
(function () {
  var URL = 'https://script.google.com/a/macros/coway.com/s/AKfycbzKbyyNc10Tmf63dyGAWkO5vGiJfmyQ3B4Av1M2q-jExkIhB82GY_1Ot3JgGjtajXqv/exec';   // 배포된 /exec
  var SECRET = 'th-ord-Qp7mZk3Rtx-2026';     // ← Code.gs TH.secret 과 이미 맞춰 둠

  function grid() {
    var frames = document.querySelectorAll('iframe');
    for (var i = 0; i < frames.length; i++) {
      try {
        var w = frames[i].contentWindow;
        if (w && w.AUIGrid) {
          var rows = w.AUIGrid.getGridData('#grid_sum_list');
          if (rows && rows.length) return rows;
        }
      } catch (e) {}
    }
    try { if (window.AUIGrid) { var r = window.AUIGrid.getGridData('#grid_sum_list'); if (r && r.length) return r; } } catch (e) {}
    return null;
  }

  function numIf(v) { var s = String(v == null ? '' : v).trim(); return /^\d{1,15}$/.test(s) ? +s : (v == null ? '' : v); }
  function pad2(n) { return (String(n).length < 2 ? '0' : '') + n; }
  function toDMY(v) {                                   // eTrust "YYYY/MM/DD" → 시트 "DD/MM/YYYY"
    var s = String(v == null ? '' : v).trim();
    var m = s.match(/^(\d{4})[\/\-.](\d{1,2})[\/\-.](\d{1,2})/);
    if (m) return pad2(+m[3]) + '/' + pad2(+m[2]) + '/' + m[1];
    return s;                                           // 이미 DD/MM/YYYY 면 그대로
  }

  var raw = grid();
  if (!raw) { alert('Order Summary 표를 찾지 못했어요.\neTrust 에서 Order Summary (TH) 를 조회한 화면에서 눌러 주세요.'); return; }

  var rows = raw.map(function (r) {
    return {
      ordNo: numIf(r.orderNo),
      status: r.ordStadd,                 // "Net Order" 등 상태 이름(순주문 판정에 필요)
      activeMonth: numIf(r.atvMnth),      // 설치월 YYYYMM
      product: r.prodName,                // 모델코드
      grossYm: numIf(r.grossYm),          // 주문월 YYYYMM
      ordDt: toDMY(r.salDt)               // 주문일 DD/MM/YYYY (월별 탭 분배)
    };
  });

  if (!confirm('inventory-psi 판매현황[태국]으로 ' + rows.length + '건을 보낼까요?\n(개인정보 제외, 집계용 6개 열만 전송)')) return;

  fetch(URL, { method: 'POST', headers: { 'Content-Type': 'text/plain;charset=utf-8' }, body: JSON.stringify({ secret: SECRET, rows: rows }) })
    .then(function (res) { return res.text(); })
    .then(function (t) {
      var o; try { o = JSON.parse(t); } catch (e) { o = null; }
      if (o && o.ok) {
        var tabs = Object.keys(o.tabs || {}).map(function (k) { return k + ' ' + o.tabs[k]; }).join(', ');
        alert('완료 ✓\n받음 ' + o.received + '건 · 신규 ' + o.added + ' · 갱신 ' + o.updated + ' · 순주문 ' + o.snapshot.net + '\n탭: ' + tabs + '\n\ninventory-psi 판매현황[태국]에서 확인하세요.');
      } else {
        alert('전송 요청 보냄.\n응답 확인은 안 됐지만 보통 저장은 됩니다.\ninventory-psi 판매현황[태국]에서 건수를 확인하세요.\n(' + (o && o.error ? o.error : String(t).slice(0, 200)) + ')');
      }
    })
    .catch(function () {
      alert('전송 요청을 보냈어요 (' + rows.length + '건).\n응답은 브라우저 보안상 못 읽지만, 보통 저장은 됩니다.\ninventory-psi 판매현황[태국]에서 건수를 확인하세요.');
    });
})();

/* ─────────────────────────────────────────────────────────────
 * 북마클릿 한 줄 — 위 URL 을 /exec 로 바꾼 뒤, 아래를 북마크 URL 로 쓰세요.
 *
 * javascript:(function(){var URL='https://script.google.com/a/macros/coway.com/s/AKfycbzKbyyNc10Tmf63dyGAWkO5vGiJfmyQ3B4Av1M2q-jExkIhB82GY_1Ot3JgGjtajXqv/exec',SECRET='th-ord-Qp7mZk3Rtx-2026';function g(){var f=document.querySelectorAll('iframe');for(var i=0;i<f.length;i++){try{var w=f[i].contentWindow;if(w&&w.AUIGrid){var r=w.AUIGrid.getGridData('#grid_sum_list');if(r&&r.length)return r;}}catch(e){}}try{if(window.AUIGrid){var r=window.AUIGrid.getGridData('#grid_sum_list');if(r&&r.length)return r;}}catch(e){}return null;}function ni(v){var s=String(v==null?'':v).trim();return /^\d{1,15}$/.test(s)?+s:(v==null?'':v);}function p2(n){return(String(n).length<2?'0':'')+n;}function dmy(v){var s=String(v==null?'':v).trim();var m=s.match(/^(\d{4})[\/\-.](\d{1,2})[\/\-.](\d{1,2})/);return m?p2(+m[3])+'/'+p2(+m[2])+'/'+m[1]:s;}var raw=g();if(!raw){alert('Order Summary 표를 찾지 못했어요.');return;}var rows=raw.map(function(r){return{ordNo:ni(r.orderNo),status:r.ordStadd,activeMonth:ni(r.atvMnth),product:r.prodName,grossYm:ni(r.grossYm),ordDt:dmy(r.salDt)};});if(!confirm('판매현황[태국]으로 '+rows.length+'건을 보낼까요?(개인정보 제외)'))return;fetch(URL,{method:'POST',headers:{'Content-Type':'text/plain;charset=utf-8'},body:JSON.stringify({secret:SECRET,rows:rows})}).then(function(r){return r.text();}).then(function(t){var o;try{o=JSON.parse(t);}catch(e){}if(o&&o.ok)alert('완료 받음'+o.received+' 신규'+o.added+' 갱신'+o.updated+' 순주문'+o.snapshot.net);else alert('전송 보냄 — 판매현황[태국]에서 확인하세요.');}).catch(function(){alert('전송 보냈어요('+rows.length+'건) — 판매현황[태국]에서 확인하세요.');});})();
 * ───────────────────────────────────────────────────────────── */
