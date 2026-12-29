/**
 * 법인 재고 · PSI — 단독 웹앱
 *   Code.gs    : 웹앱 진입 · 설정
 *   Data.gs    : 드라이브 수불부 찾기 · 파일 읽기 · 요약 캐시(구글 시트)
 *   Index.html : 화면 틀 · 스타일
 *   Parse.html : 수불부 엑셀 → SKU 요약 (브라우저, SheetJS)
 *   App.html   : 화면 동작 · 그래프 (Chart.js)
 *
 * 빠른 이유: 수불부 엑셀은 "처음 한 번만" 읽어 SKU 요약을 캐시 시트에 저장.
 *           이후에는 요약만 불러오므로 월을 늘려도 바로 뜸. 파일이 수정되면 그 파일만 다시 읽음.
 */
var PSI = {
  root: '12aO9tFGpglt-Hz2i0kHcsEiK1ENG56O1',   // 04.1. 해외법인 재고수불 (하위: "YY년 M월 법인 수불자료")
  parser: 'v6',                                 // Parse.html 계산 방식이 바뀌면 올림 → 캐시 자동 재작성 (v6: 한국 양식 6개월 출고 '주문출고및 기타출고' 블록 인식(미국 등 → 판매없음 해소) / v5: 월 머리글 엑셀날짜(ISO YYYY-MM) 인식 → Sales Progress 판매실적 월 매핑 / v4: 영문 출고 Delivery 보강 / v3: Beginning Stock·Received Total)
  /* 금액은 모두 원화(백만원)로 표시.
   *   1순위: 수불부 '재고현황' 시트의 원화 총재고(백만원) ÷ 상세 수불부 현지통화 총액 → 그 달 환율
   *   2순위: 아래 fx (현지통화 1단위 = 원)  ← 시트가 없거나, 1순위 값이 fx 와 30% 이상 다를 때
   *   fx 는 임시값이에요. 회사 기준 환율로 바꿔 주세요. */
  corps: {
    '태국':       { keys: ['태국'],               cur: 'THB', fx: 42 },
    '인도네시아': { keys: ['인니', '인도네시아'],  cur: 'USD', fx: 1400 },   // 영문 신양식(26.07~) 금액=USD(Price USD·Total Inventory Amt). 과거 IDR 0.085 이었음
    '베트남':     { keys: ['베트남'],             cur: 'VND', fx: 0.055 },
    '말레이시아': { keys: ['말련', '말레이시아'],  cur: 'MYR', fx: 320 },
    '미국 방판':  { keys: ['미국'],               cur: 'USD', fx: 1400, exclude: '시판', channel: '방판' },
    '미국 시판':  { keys: ['미국'],               cur: 'USD', fx: 1400, require: '시판' }
  },
  turn: { target: 2.2, high: 3.0, low: 1.0 },     // 회전월 기준 (po-check 와 동일) — plan2027 없는 법인의 기본값
  // 2027 현업P 월별 재고회전개월 기준 (금액 기준 '전체' 행) — 출처: "27년 재고계획(필달값복사).xlsx" > 법인별 재고 요약 > 3)재고회전개월
  //   판정(과다/부족)을 단일값 대신 법인×그 달의 2027 현업P 목표로. 적정=목표, 상한=목표×band.hi, 하한=목표×band.lo.
  //   배열은 27.01~27.12. 대만·몽골은 수불부 들어오면 배열만 채우면 됨.
  plan2027: {
    band: { hi: 1.3, lo: 0.7 },
    turn: {
      '태국':       [4.62, 5.01, 4.68, 4.22, 3.65, 3.42, 3.24, 3.04, 3.09, 3.18, 3.26, 3.23],
      '인도네시아': [8.88, 10.87, 11.66, 11.00, 10.53, 9.26, 7.87, 6.63, 5.37, 4.33, 4.21, 3.95],
      '베트남':     [5.34, 6.76, 6.68, 7.10, 6.56, 6.13, 6.41, 7.02, 7.00, 6.53, 5.86, 4.95]
      // '대만': [...], '몽골': [...]  ← 수불부 들어오면 추가
    },
    // 총재고 금액 목표 (원화 백만원) — 같은 파일 '법인별 재고 요약' 총재고(원화) 행: 태국 R10·인니 R11·베트남 R12. 27.01~27.12.
    stock: {
      '태국':       [31184, 34473, 35070, 34755, 33275, 32522, 30768, 28671, 28417, 28423, 28508, 28473],
      '인도네시아': [18685, 21873, 21892, 21088, 20377, 19490, 17668, 16366, 14252, 12007, 11746, 10966],
      '베트남':     [1018, 1054, 1049, 1193, 1274, 1312, 1468, 1688, 1841, 1949, 2018, 1727]
    }
  },
  // 월중 판매 탭 — 베트남 eTrust Order Summary 누적 시트 (파이썬 원클릭으로 쌓음)
  vnSheetId: '1Gjy41BgIogGZV-5ry549PuV2hXccOJ2yyIpkQi52WTA',
  vnSheetTab: 'orders',
  vnSalesTypes: ['Rental', 'Outright', 'Outright Plus'],
  // 미국 시판 판매현황 — 별도 수집 웹앱(us-retail)이 psi.coway.do 셀아웃(판매조회)·셀인(PSI 3지역)을
  //   일별로 쌓은 누적 시트 '미국시판_판매현황'(탭 sellout·sellin). UsRetail.gs 가 읽어 범용 계약으로 반환.
  usrSheetId: '1YQT4-sX_lFEqUw6JbQHhfXgLD2Jh48jErT-uPr54rCU',
  // 인니 판매현황(설치 수량) — 별도 수집 웹앱(id-install)이 dashboard.coway.id 월별 설치완료(모델별)를 쌓은 누적 시트.
  //   IdSales.gs 가 install 탭을 읽어 월×모델 설치완료(Complete)·순주문(Net Order)을 집계.
  id: { sheetId: '1GxS129OrFUXidmW4tUXczJtqt0UxvajnImuNrQ4pr3c', sheetTab: 'install' },
  // 태국 월중판매 누적 시트 — 건별 주문(1행=1대), 월별 탭. 설치완료(Active Month, Net Order)를 모델별로 집계해
  //   수불부 기준재고에서 "기준월 이후 설치완료"를 빼 판매 반영 현재고를 산출. 열은 헤더명으로 찾음.
  thSales: {
    id: '1HjvXiIwx_ymisr_wLNBymz8kr-f5Pg2xYPnZCKKS9PU',
    net: 'Net Order',                   // Order Status 가 이 값일 때만(확정 주문)
    colStatus: 'Order Status',          // 헤더 부분일치
    colActive: 'Active Month',          // 설치완료 월 (YYYYMM)
    colProduct: 'Product',              // 모델코드 (정확히 'Product', 'Product Type' 아님)
    colGross: 'Gross YM',               // 주문월 YYYYMM(사전계산) — 판매(순주문) 집계용
    colOrder: 'Order Date'              // 주문일(Date) — Gross YM 없을 때 폴백
  },
  // 전 법인 운송중 — 수출현황 앱이 내보낸 '법인_운송중_요약' 시트(법인·제품코드·모델명·운송중대수). 현재재고에 +운송중.
  //   운송중 = 바이어/수출국이 해당 법인 · ETD 지남 · ETA 전(출발·미도착). 수출현황에서 exportThIntransit 실행으로 갱신됨.
  thIntransit: {
    sheetId: '1ahbBJp9Vknb8U4GCE4Sos2Pvhe0qwpyebudyPQ0SB0E',   // 수출현황 컨테이너 시트(SPREADSHEET_ID)
    tab: '법인_운송중_요약'
  },
  // 전 법인 당월 도착 — 수출현황 앱 exportThArrival() 가 같은 컨테이너 시트에 생성(법인·제품코드·모델명·도착대수·기준일·대상월).
  //   도착 = ETA 이번 달 · 오늘까지 도착(실시간). 월 바뀌면 리셋. 판매현황 '도착' 열(참고, 가용 미반영).
  thArrival: {
    sheetId: '1ahbBJp9Vknb8U4GCE4Sos2Pvhe0qwpyebudyPQ0SB0E',
    tab: '법인_도착_요약'
  },
  // 태국 일일재고 탭 — 매일 오는 "[태국법인] 일일 재고 현황" 본문 HTML 표를 Gmail 에서 직접 긁어 누적.
  //   누적 시트는 앱이 자동 생성(ScriptProperties 'TH_SHEET_ID' 에 ID 저장). 수동 생성 불필요.
  th: {
    sender: 'kimtaehyun@coway.co.th',   // 보낸사람 (태국법인)
    subject: '일일 재고 현황',           // Gmail 검색 제목 일부
    days: 60,                           // 최근 N일 메일 스캔
    sheetName: '태국_일일재고_누적',
    sheetTab: 'rows'
  },
  // 미국 판매현황 탭 — 매일 오는 "미국법인 영업본부 실적현황"(INJI CHUNG) 본문 HTML 표(월간 집계)를
  //   Gmail 에서 직접 긁어 (월,모델) upsert 누적. 당월=매일 누계 갱신, 전월=확정. 누적 시트는 앱이 자동 생성.
  us: {
    sender: 'injichung@coway-usa.com',
    subject: '미국법인 영업본부 실적현황',
    days: 400,                          // 월별 누적 — 과거 월까지 넉넉히 스캔
    sheetName: '미국_판매실적_누적',
    sheetTab: 'rows'
  },
  // PO 검증 탭 — 법인 PO 메일(첨부 xlsx)을 Gmail 에서 긁어 수불부 재고·출고와 조인.
  //   목표 회전월 = 2027 필달P(제품 / 부품·필터, 법인×월) — PoTargets.gs PO_FILL_TURN.
  //   PO 발행 → inboundLag(2)개월 뒤 입고. 재고 전개: 이번달=현재고 / 다음달=−월판매+운송중 / 다다음달=−월판매+펜딩PO+이번PO.
  //   운송중·펜딩PO = 수출현황 앱이 내보낸 요약 시트(법인_운송중_요약 / 법인_펜딩PO_요약).
  po: {
    days: 150,                          // 최근 N일 PO 메일 스캔
    inboundLag: 2,                      // PO 발행 → 입고까지 (개월)
    // ledgerCorp = PSI.corps 키(수불부), fillKey = PO_FILL_TURN 키(필달목표), flowCorp = 운송중·펜딩 요약의 법인명
    corps: {
      '태국':   { sender: 't1604065@partner.coway.com', subject: '정기 PO', ledgerCorp: '태국',       fillKey: '태국',   flowCorp: '태국' },
      '인니':   { sender: 'syahrul.karim@coway.id', subject: 'PO Submission', ledgerCorp: '인도네시아', fillKey: '인니',   flowCorp: '인도네시아' },  // Syahrul Karim, 매월 제목 "PO Submission Dec'26" 형식 → 'PO Submission' 로 검색
      '베트남': { sender: 'hoant@cowayvina.com.vn', subject: 'COWAY', ledgerCorp: '베트남',     fillKey: '베트남', flowCorp: '베트남' },  // Nguyễn Thị Hoa. 제목 예 "...PURCHASE ORDER_FOR COWAY VINA_2ND_..." — 밑줄로 붙어 'PURCHASE ORDER'론 안 잡혀서 공백 토큰 COWAY 로 검색(PO 메일만 매칭 확인)
      '미국':   { sender: '', subject: '', ledgerCorp: '미국 방판',  fillKey: '미국',   flowCorp: '미국', lead: 3 }  // PO 메일 미설정 — [⬆ 엑셀 첨부]로 직접 올려 검증. 우리가 PO 발행, 리드타임 3개월(입고·보호기간). 수불부·필달 없으면 품목만 표시(기본 목표)
    },
    // 펜딩PO(발행했으나 미선적) 요약 — 수출현황 앱 exportThPendingPo() 가 운송중과 같은 컨테이너 시트에 생성.
    pendingTab: '법인_펜딩PO_요약'       // sheetId 는 PSI.thIntransit.sheetId 재사용
  },
  // PO 제시 탭 — 법인별 적정 PO(구매) 수량 제시. 수요 기준(실판매/판매계획/구매계획) 선택·동시보기.
  //   계획 소스 = 27년 재고계획 마스터(경관). 탭 '#<법인>_판매계획' / '#<법인>_구매계획' (모델×월, 헤더 13행 근처, xlsx와 동일 레이아웃).
  plan: {
    sheetId: '1EUvGyDpjFKv1zj-DJr1OwrifjPvn6nSw95mmOYWGSE8',
    tabCorp: { '태국': '태국', '인니': '인니', '베트남': '베트남', '미국': '미국방판', '미국시판': '미국시판', '말련': '말련' },
    ymMin: 202701, ymMax: 202712
  }
};

function doGet() {
  return HtmlService.createTemplateFromFile('Index').evaluate()
    .setTitle('법인 재고 · PSI')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

function include(name) {
  try { return HtmlService.createHtmlOutputFromFile(name).getContent(); }
  catch (e) {
    return '<div style="margin:24px;padding:12px 16px;border-radius:12px;background:#FFEBEB;color:#D70015;font-size:14px">' +
      'Apps Script 편집기에 HTML 파일 "' + name + '" 이(가) 없습니다. + → HTML → 이름 "' + name + '" 으로 만들어 주세요.</div>';
  }
}

/** 화면에 넘길 설정 (정규식 없이) */
function getConfig() {
  var corps = Object.keys(PSI.corps).map(function (k) { return { name: k, cur: PSI.corps[k].cur, fx: PSI.corps[k].fx || null, channel: PSI.corps[k].channel || '' }; });
  return { corps: corps, parser: PSI.parser, turn: PSI.turn, plan2027: PSI.plan2027 };
}
