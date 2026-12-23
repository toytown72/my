/* ═══════════════════════════════════════════════════════════════
 * eTrust Order Summary → inventory-psi 판매현황[베트남] 전송 북마클릿
 *   eTrust(로그인된 브라우저)의 Order Summary 화면에서 실행하면,
 *   화면에 조회된 표 전체를 읽어 수집기(/exec)로 보냄. 비밀번호는 다루지 않음.
 *   보내진 데이터는 inventory-psi 가 읽는 'orders' 시트에 바로 누적됨.
 *
 * 쓰는 법
 *   1) 아래 URL 을 배포한 수집기 웹앱 주소(…/exec)로 바꾼다. (SECRET 은 이미 맞춰 둠)
 *   2) 맨 아래 "북마클릿 한 줄"을 복사 → 브라우저 북마크 하나 만들고 URL 칸에 붙여넣기
 *   3) eTrust 에서 Order Summary 를 원하는 조건으로 조회한 뒤 그 북마크를 클릭
 *      (전월 오더→당월 설치 이월분까지 담으려면 오더일을 넉넉히 조회: 예) 전월 1일~)
 * ═══════════════════════════════════════════════════════════════ */
(function () {
  var URL = 'https://script.google.com/a/macros/coway.com/s/AKfycbxmP1Ay6EX9gtSexnXbXZNsaAcaGhRIY7otkxIMWGOBH-P3FgvlG33C7-cn5qjs8lh1/exec';
  var SECRET = 'vn-ord-AGhXDxWkpBr-2026';      // ← Code.gs VN.secret 과 이미 맞춰 둠

  function grid() {
    // Order Summary 는 iframe(frame-SAL01021300) 안 AUIGrid(#grid_sum_list)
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

  var raw = grid();
  if (!raw) { alert('Order Summary 표를 찾지 못했어요.\neTrust 에서 Order Summary 를 조회한 화면에서 눌러 주세요.'); return; }

  var rows = raw.map(function (r) {
    return {
      ordNo: r.ordNo, ordDt: r.ordDt, installDt: r.installDt, status: r.ordStusCode,
      appType: r.appTypeDesc, product: r.productType, stockCode: r.stockCode, stockDesc: r.stockDesc,
      region: r.region, channel: r.channel, salesman: r.ordMemName, netSaleMonth: r.netSaleMonth, rentFee: r.norRntFee
    };
  });

  if (!confirm('inventory-psi 판매현황[베트남]으로 ' + rows.length + '건을 보낼까요?')) return;

  // 응답을 읽을 수 있으면 집계를 보여주고, CORS 로 못 읽어도 전송은 된 것이므로 안내만.
  fetch(URL, { method: 'POST', headers: { 'Content-Type': 'text/plain;charset=utf-8' }, body: JSON.stringify({ secret: SECRET, rows: rows }) })
    .then(function (res) { return res.text(); })
    .then(function (t) {
      var o; try { o = JSON.parse(t); } catch (e) { o = null; }
      if (o && o.ok) alert('완료 ✓\n받음 ' + o.received + '건 · 신규 ' + o.added + ' · 갱신 ' + o.updated + '\n누적 총주문 ' + o.snapshot.tot + ' · 순주문 ' + o.snapshot.net + '\n\ninventory-psi 판매현황[베트남]에서 확인하세요.');
      else alert('전송 요청 보냄.\n응답 확인은 안 됐지만 보통 저장은 됩니다.\ninventory-psi 판매현황[베트남]에서 건수를 확인하세요.\n(' + (o && o.error ? o.error : String(t).slice(0, 200)) + ')');
    })
    .catch(function () {
      // 크로스도메인이라 응답을 못 읽는 경우가 많음 — POST 자체는 서버에 도달함.
      alert('전송 요청을 보냈어요 (' + rows.length + '건).\n응답은 브라우저 보안상 못 읽지만, 보통 저장은 됩니다.\ninventory-psi 판매현황[베트남]에서 건수를 확인하세요.');
    });
})();

/* ─────────────────────────────────────────────────────────────
 * 북마클릿 한 줄 — 위 URL 을 /exec 로 바꾼 뒤, 아래를 북마크 URL 로 쓰세요.
 *
 * javascript:(function(){var URL='https://script.google.com/a/macros/coway.com/s/AKfycbxmP1Ay6EX9gtSexnXbXZNsaAcaGhRIY7otkxIMWGOBH-P3FgvlG33C7-cn5qjs8lh1/exec',SECRET='vn-ord-AGhXDxWkpBr-2026';function g(){var f=document.querySelectorAll('iframe');for(var i=0;i<f.length;i++){try{var w=f[i].contentWindow;if(w&&w.AUIGrid){var r=w.AUIGrid.getGridData('#grid_sum_list');if(r&&r.length)return r;}}catch(e){}}try{if(window.AUIGrid){var r=window.AUIGrid.getGridData('#grid_sum_list');if(r&&r.length)return r;}}catch(e){}return null;}var raw=g();if(!raw){alert('Order Summary 표를 찾지 못했어요.');return;}var rows=raw.map(function(r){return{ordNo:r.ordNo,ordDt:r.ordDt,installDt:r.installDt,status:r.ordStusCode,appType:r.appTypeDesc,product:r.productType,stockCode:r.stockCode,stockDesc:r.stockDesc,region:r.region,channel:r.channel,salesman:r.ordMemName,netSaleMonth:r.netSaleMonth,rentFee:r.norRntFee};});if(!confirm('판매현황[베트남]으로 '+rows.length+'건을 보낼까요?'))return;fetch(URL,{method:'POST',headers:{'Content-Type':'text/plain;charset=utf-8'},body:JSON.stringify({secret:SECRET,rows:rows})}).then(function(r){return r.text();}).then(function(t){var o;try{o=JSON.parse(t);}catch(e){}if(o&&o.ok)alert('완료 받음'+o.received+' 신규'+o.added+' 갱신'+o.updated+' / 누적 총'+o.snapshot.tot+' 순'+o.snapshot.net);else alert('전송 보냄 — 판매현황[베트남]에서 확인하세요.');}).catch(function(){alert('전송 보냈어요('+rows.length+'건) — 판매현황[베트남]에서 확인하세요.');});})();
 * ───────────────────────────────────────────────────────────── */
