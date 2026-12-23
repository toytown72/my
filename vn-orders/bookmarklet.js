/* ═══════════════════════════════════════════════════════════════
 * eTrust Order Summary → 누적 웹앱 전송 북마클릿
 *   eTrust(로그인된 브라우저)의 Order Summary 화면에서 실행하면,
 *   화면에 조회된 표 전체를 읽어 누적 웹앱으로 보냄. 비밀번호는 다루지 않음.
 *
 * 쓰는 법
 *   1) 아래 CONFIG 두 줄을 본인 값으로 바꾼다
 *        URL    : 누적 웹앱 배포 주소 (…/exec)
 *        SECRET : Code.gs 의 VN.secret 과 똑같이
 *   2) 이 파일 맨 아래 "북마클릿 한 줄"을 복사 → 브라우저 북마크 하나 만들고 URL 칸에 붙여넣기
 *   3) eTrust 에서 Order Summary 를 원하는 조건으로 조회한 뒤, 그 북마크를 클릭
 *      (전월 오더→당월 설치 이월분까지 누적하려면 오더일을 넉넉히 조회)
 * ═══════════════════════════════════════════════════════════════ */
(function () {
  var URL = 'PASTE_WEBAPP_EXEC_URL_HERE';     // ← 배포 주소(/exec) 만 넣으면 됨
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
    // 메인 창에도 있을 수 있음
    try { if (window.AUIGrid) { var r = window.AUIGrid.getGridData('#grid_sum_list'); if (r && r.length) return r; } } catch (e) {}
    return null;
  }

  var raw = grid();
  if (!raw) { alert('Order Summary 표를 찾지 못했어요.\neTrust 에서 Order Summary 를 조회한 화면에서 눌러 주세요.'); return; }

  var rows = raw.map(function (r) {
    return {
      ordNo: r.ordNo, ordDt: r.ordDt, installDt: r.installDt, status: r.ordStusCode,
      appType: r.appTypeDesc, product: r.productType, stockCode: r.stockCode, stockDesc: r.stockDesc,
      custName: r.custName, custType: r.custType, region: r.region, channel: r.channel,
      salesman: r.ordMemName, netSaleMonth: r.netSaleMonth, rentFee: r.norRntFee
    };
  });

  if (!confirm('누적 웹앱으로 ' + rows.length + '건을 보낼까요?')) return;

  fetch(URL, { method: 'POST', headers: { 'Content-Type': 'text/plain;charset=utf-8' }, body: JSON.stringify({ secret: SECRET, rows: rows }) })
    .then(function (res) { return res.text(); })
    .then(function (t) {
      var o; try { o = JSON.parse(t); } catch (e) { o = null; }
      if (o && o.ok) alert('완료 ✓\n받음 ' + o.received + '건 · 신규 ' + o.added + ' · 갱신 ' + o.updated + '\n누적 총주문 ' + o.snapshot.tot + ' · 순주문 ' + o.snapshot.net);
      else alert('전송은 됐는데 응답 확인 필요:\n' + (o && o.error ? o.error : t.slice(0, 300)));
    })
    .catch(function (e) { alert('전송 실패: ' + e.message + '\n(배포를 "액세스: 모든 사용자"로 했는지, URL 이 /exec 인지 확인)'); });
})();

/* ─────────────────────────────────────────────────────────────
 * 북마클릿 한 줄 — CONFIG 바꾼 뒤, 아래를 북마크 URL 로 쓰세요.
 * (URL·SECRET 을 바꾸면 이 한 줄도 그에 맞춰 바꿔야 해요)
 *
 * javascript:(function(){var URL='PASTE_WEBAPP_EXEC_URL_HERE',SECRET='vn-ord-AGhXDxWkpBr-2026';function g(){var f=document.querySelectorAll('iframe');for(var i=0;i<f.length;i++){try{var w=f[i].contentWindow;if(w&&w.AUIGrid){var r=w.AUIGrid.getGridData('#grid_sum_list');if(r&&r.length)return r;}}catch(e){}}try{if(window.AUIGrid){var r=window.AUIGrid.getGridData('#grid_sum_list');if(r&&r.length)return r;}}catch(e){}return null;}var raw=g();if(!raw){alert('Order Summary 표를 찾지 못했어요.');return;}var rows=raw.map(function(r){return{ordNo:r.ordNo,ordDt:r.ordDt,installDt:r.installDt,status:r.ordStusCode,appType:r.appTypeDesc,product:r.productType,stockCode:r.stockCode,stockDesc:r.stockDesc,custName:r.custName,custType:r.custType,region:r.region,channel:r.channel,salesman:r.ordMemName,netSaleMonth:r.netSaleMonth,rentFee:r.norRntFee};});if(!confirm('누적 웹앱으로 '+rows.length+'건을 보낼까요?'))return;fetch(URL,{method:'POST',headers:{'Content-Type':'text/plain;charset=utf-8'},body:JSON.stringify({secret:SECRET,rows:rows})}).then(function(r){return r.text();}).then(function(t){var o;try{o=JSON.parse(t);}catch(e){}if(o&&o.ok)alert('완료 받음'+o.received+' 신규'+o.added+' 갱신'+o.updated+' / 누적 총'+o.snapshot.tot+' 순'+o.snapshot.net);else alert('응답확인: '+(o&&o.error?o.error:t.slice(0,200)));}).catch(function(e){alert('전송 실패: '+e.message);});})();
 * ───────────────────────────────────────────────────────────── */
