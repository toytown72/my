# Natta 면담 준비 (2026-12-14)

대상: Natta Sukarom · Data Analyst · 면담: 이한상
기록: 면담 후 `면담_Natta_1214.md` (양식: 면담양식_AI판정.md) → 분석 엑셀 v6에 반영

## 0. 미리 알고 갈 것

**12번 설문 응답 (7개 업무, 모두 "대신할 사람: 없음")**

| # | 업무 | 주당 h | 빈도 | 밀림 | 개선 요청 |
|---|---|---|---|---|---|
| 1 | 재고 흐름·주문 현황 분석 (CDC·RDC 모델별 일일 재고, 월 주문 충족) | 10 | 매일 | N | 일일 재고 점검 데이터 자동 추출 |
| 2 | 서비스센터 출고요청 검토·RDC 배분 계획 | 8 | 매일 | N | 요청이 기준 초과 시 안전재고 자동 경보 |
| 3 | 구매·수입 수요 예측 | 6 | 매주 | **Y** | 영업 판매 예측·프로모션 계획 사전 공유 |
| 4 | 경영진 대시보드·재고 보고 (분기 재고 보고 포함) | 6 | 매주 | N | DB–BI 직접 연동 |
| 5 | RDC 적정 재고·B급 필터 관리 | 4 | 매주 | N | B급 관리 기준·처분 계획 명확화 |
| 6 | LC 부서 데이터 지원 | 4 | 매주 | **Y** | 표준 데이터 요청 양식·사전 통보 |
| 7 | 분기 재고 실사·데이터 대사 | 2 (주 평균) | 매월 | N | 표준 대사 양식 |

- **시간**: 응답이 이미 주 단위라 합계 40h(부하율 100%)예요. 실제 근무시간과 야근만 확인하면 돼요.
- **1인 의존 위험이 가장 커요**: 7개 업무 모두 대신할 사람이 없어요. Natta가 빠지면 재고 분석과 예측이 멈춰요.
- **AI 대체 여지가 가장 커요**: 본사 판정(v5)은 절감 20h(49%)예요. 데이터 자동 추출, BI 연동, 알림 같은 개선을 본인도 이미 요청했어요.
- **다른 면담과 연결되는 부분**
  - Kaweena: 해외 구매 예측을 따로 만들고 있어 Natta와 중복이에요. 분배안은 Natta로 예측을 일원화하고, Kaweena는 결과를 받아 PO에 쓰는 것이에요.
  - Chanon(1월 퇴사): 분배안에서 **STO DSC·CLB 백업이 Natta**예요. 출고요청 검토(2번)와 STO 입력이 같은 흐름이라서예요. 실제로 할 수 있는지 확인해야 해요.
  - Chanon·Bancha: CJ KPI와 정기 점검이 없고, E-Trust와 CJ WMS 재고를 수작업으로 맞추고 있어요. **데이터 담당으로서 CJ KPI 대시보드를 맡을 수 있는지** 물어봐요(아젠다 2).
  - Bancha: B급 교환이 E-Trust에서 수작업이고(A급 출고·B급 입고), B급 폐기는 월 1회(Chanon)예요. Natta의 B급 필터 관리와 처분 기준이 연결돼요.
- **2027 연결**: 에어컨(27.3, 월 600~1,000대)과 마사지 소파 직소싱이 시작되면 예측할 품목이 늘어나요. 예측 정확도가 구매 PO(Kaweena)와 재고 회전에 바로 영향을 줘요.

---

## 1. 시작 (2분)
- 평가가 아니라는 점을 먼저 말해요. 데이터 흐름을 이해하고 싶다고 전해요.
  *This is not an evaluation. We want to understand how data flows in the team.*

## 2. 시간·업무 확인 (3분)
- 실제로 일주일에 몇 시간 일하나요? 야근은 언제 몰리나요? (월초 주문, 분기 보고)
  *Real weekly hours? When does overtime peak?*
- 설문에 없는 업무가 있나요? (임시 보고, 다른 팀 지원, 회의)
  *Any unlisted work: ad-hoc reports, other teams, meetings?*

## 3. 데이터 원천·도구 — 핵심 (10분)
아래 표를 같이 채워요. 실제 화면을 보여 달라고 해요.

| 데이터 | 원천 시스템 (SAP·E-Trust·CJ WMS·엑셀) | 추출 방법 (수작업·리포트·쿼리) | 갱신 주기 | 쓰이는 업무 |
|---|---|---|---|---|
| CDC·RDC 재고 | | | | |
| 주문·판매 | | | | |
| 서비스센터 출고요청 | | | | |
| 입고·수입 예정 | | | | |
| B급 재고 | | | | |

- 매일 재고를 점검할 때 어느 단계에서 시간이 가장 오래 걸리나요? (추출, 정리, 확인)
  *Which step takes the longest in the daily stock check?*
- 사용하는 도구는 무엇인가요? (엑셀, Power BI, SQL, 파이썬) DB에 직접 접근할 권한이 있나요?
  *What tools do you use? Do you have direct DB access?*
- E-Trust 재고와 CJ WMS 재고가 다를 때 어느 쪽을 기준으로 보나요? 차이는 얼마나 자주 나나요?
  *When E-Trust and CJ WMS differ, which do you trust? How often?*

## 4. 수요 예측 (8분)
- 예측은 어떤 방법으로 하나요? (지난 실적 평균, 추세, 영업 계획 반영) 몇 개월 앞까지, 몇 개 모델을 하나요?
  *How do you forecast? Horizon and number of models?*
- 정확도를 재고 있나요? 최근 정확도는 어느 정도인가요?
  *Do you track forecast accuracy? Recent level?*
- 밀리는 이유는 무엇인가요? 영업 판매계획과 프로모션 정보는 언제, 누구에게서 받나요?
  *Why is it delayed? When and from whom do you get sales plans and promotions?*
- Kaweena의 해외 구매 예측과 어떻게 나눠서 하나요? 예측을 Natta 한 곳에서 맡는다면 어떤 형태로 넘겨주면 될까요?
  *How is it split with Kaweena's forecast? If you own all forecasting, what format would you hand over?*
- 2027 에어컨과 마사지 소파처럼 실적이 없는 신제품은 어떻게 예측하나요?
  *How will you forecast new products with no sales history?*

## 5. 출고요청 검토·STO 백업 (5분)
- 서비스센터 출고요청을 실주문과 어떻게 대조하나요? "적정 기준"은 지금 있나요? 과다 요청은 한 달에 몇 건인가요?
  *How do you check requests against orders? Is there a threshold? How many excessive requests a month?*
- Chanon이 1월에 떠나면 STO 입력(DSC·CLB)을 백업할 수 있나요? 해 본 적이 있나요? 교육은 얼마나 필요한가요?
  *Can you back up STO entry after Chanon leaves? Have you done it? How much training?*

## 6. B급·보고·데이터 지원 (5분)
- B급 필터 재고는 지금 얼마나 되나요? 처분 기준이 없어서 생기는 문제는 무엇인가요?
  *How much Grade B filter stock is there now? What problems come from having no clearance rule?*
- 경영진 대시보드는 누가 보고, 무엇을 결정하는 데 쓰나요? 손으로 만드는 부분은 무엇인가요?
  *Who uses the dashboard and for what decisions? Which parts are manual?*
- 급한 데이터 요청은 일주일에 몇 건이고 누가 주로 요청하나요? 표준 요청 양식이 있으면 무엇이 달라지나요?
  *How many urgent data requests a week, and from whom?*
- 분기 실사의 차이는 주로 어디서 나나요?
  *Where do quarterly count variances usually come from?*

## 7. 팀 데이터 허브 역할 (5분)
- CJ KPI(배송 리드타임, 정확도, 비용)를 대시보드로 만들 수 있나요? 필요한 데이터는 무엇인가요? (Chanon이 만든 KPI 양식을 활용해요)
  *Could you build a CJ KPI dashboard? What data would you need?*
- 비용 집계(운송비, 물류비, MOD 보고)를 자동화하는 데 도울 수 있나요?
  *Could you help automate cost summaries?*
- 1인 의존을 줄이려면 무엇을 문서화하거나 누구에게 가르쳐야 할까요?
  *To reduce single-person dependency, what should be documented or taught?*

## 8. AI 대체 가능도 (업무마다 — 공통 기준)
업무마다 6개 질문으로 확인해요: 입력 자료, 규칙성, 결과물이 가는 곳, 시간이 많이 드는 단계, 표준화 가능성, 오류 영향.

본사 사전 판정(v5)이에요. 면담 후 고쳐요.

| 업무 | 수준 | AI가 할 일 | 사람이 계속 할 일 | 절감률 |
|---|---|---|---|---|
| 재고 흐름·주문 현황 | 높음 | 모델별 재고 자동 추출, 월 주문 대비 부족 모델 알림 | 부족 대응 결정 | 60% |
| 출고요청 검토·RDC 배분 | 중간 | 요청과 실주문 자동 대조, 과다 요청 표시 | 배분 결정 | 50% |
| 수요 예측 | 중간 | 판매 실적·프로모션으로 예측 초안 | 예측 보정·확정 | 40% |
| 대시보드·재고 보고 | 높음 | BI 자동 갱신, 보고 코멘트 초안 | 메시지 결정 | 60% |
| RDC 적정 재고·B급 필터 | 중간 | 적정 재고 대비 과부족·B급 재고 자동 표시 | 처분·이동 결정 | 30% |
| LC 데이터 지원 | 중간 | 자연어 데이터 조회 (질문하면 표·그래프로 답) | 해석·검토 | 40% |
| 분기 실사·대사 | 중간 | 실물·시스템 차이 자동 분석 | 원인 확정 | 40% |

- Natta는 AI·자동화를 **직접 만들 수 있는 사람**이에요. 줄어든 시간을 팀 자동화(STO 업로드 검증, 비용 대사, CJ KPI)에 쓰게 하는 것이 핵심 제안이에요.

## 9. 마무리 (2분)
- 하나만 바꿀 수 있다면 무엇을 바꾸겠어요?
  *If you could change one thing, what would it be?*
- 샘플을 받을 수 있나요? (일일 재고 점검 파일, 수요 예측 파일, 경영진 대시보드, 분기 실사 대사 파일)
  *Could you share samples: daily stock check, forecast, dashboard, reconciliation?*

---

## 면담 중 적어 둘 숫자
- 실제 주당 근무시간과 야근이 몰리는 시기
- 데이터 원천별 추출 방법과 소요 시간
- 예측 모델 수, 예측 기간, 정확도
- 과다 출고요청 월 건수, 급한 데이터 요청 주 건수
- B급 필터 재고 수량과 금액
- STO 백업 가능 여부와 필요한 교육 기간
- 사용 도구와 DB 접근 권한 여부
