# Chanon 면담 준비 (2026-12-14)

대상: Chanon Thongseenok · Senior Officer – Logistics Control · 면담: 이한상
기록은 면담 후 `면담_Chanon_1214.md` (양식: 면담양식_AI판정.md)

## 0. 미리 알고 갈 숫자 (12번 설문 응답)

| # | 업무 | 응답 | 빈도 | 대신할 사람 | 밀림 | 개선 요청 |
|---|---|---|---|---|---|---|
| 1 | DSC 일일 출고요청 입력 (STO DSC) | 25h | 매일 | 전원 | N | DSC 템플릿 직접 업로드 → LC 검토·승인 → STO 자동 생성 |
| 2 | 시스템 외 소모품 재고 관리 | 2h | 매주 | 전원 | N | 시스템으로 옮길 품목 찾기 |
| 3 | CLB 월간 출고요청 입력 (STO CLB) | 15h | 매월 | 전원 | N | CLB도 템플릿 업로드·자동 STO |
| 4 | 시스템 내 소모품 사용량 집계 | 1h | 매월 | Natta | N | - |
| 5 | DSC 이슈 조사·해결 조율 | 4h | 수시 | 전원 | N | - |
| 6 | CJ 창고팀 조율 | 6h | 수시 | 전원 | N | - |
| 7 | 운송·배송 차량 비용 검토 | 10h | 매월 | Bancha | N | 표준 템플릿 + AI 검증 |
| 8 | B급 제품 관리 | 2h | 매주 | 전원 | N | B급 입·출고 SN 기록 표준 양식 |
| 9 | LogisALL 팔레트 반납 검증 (RRPP) | 1h | 매월 | 전원 | N | - |
| 10 | 주간 팔레트 실사 | 3h | 매주 | 전원 | N | - |

- **응답 시간 기준에 따라 합계가 달라요**
  - 모두 주당이면 69h(부하율 173%)예요. 매월 업무를 월 시간으로 보면 48h(121%)예요.
  - Kaweena는 주당 기준이었어요. Chanon이 같은 기준이면 비현실적이라 **가장 먼저 확인**해야 해요.
- **본사 분석 기준 비중**: 출고요청 입력(1+3)이 Chanon 시간의 59%, 팀 전체 업무의 14%예요.
- **대신할 사람**: 거의 모든 업무에 "전원"이라고 적었는데, 실제로 대신해 본 적이 있는지 확인이 필요해요.
- **밀림**: 밀리는 업무가 하나도 없다고 응답했어요. 부하율과 맞지 않으니 야근이나 주말 근무로 메우고 있는지 확인해요.
- **분배안(v3)**: 차량비 검토와 팔레트 반납 검증은 후임에게 넘기는 안이에요. 그러면 Chanon은 46h가 되고, STO 자동화 후에는 30h대예요.
- **AI 판정(v3)**: 절감 22h(46%) — 가장 큰 기회는 출고요청을 STO 입력 양식으로 자동 변환하는 것이에요.

---

## 1. 시작 (2분)
- 평가가 아니라 업무 구성과 개선점을 보려는 자리라고 먼저 말해요.
  *This is not an evaluation. We want to understand your work and what could make it easier.*

## 2. 응답 시간 확인 (가장 중요, 5분)
- 적은 시간이 한 주 기준인가요, 한 달 기준인가요? 특히 CLB 15h와 차량비 10h는 어느 쪽인가요?
  *Are your hours per week or per month? Especially CLB STO 15h and vehicle cost 10h.*
- 평소 일주일에 실제로 몇 시간 일하나요? 야근이나 주말 근무가 있나요?
  *How many hours do you actually work in a normal week? Any overtime or weekends?*
- 밀리는 업무가 없다고 했는데, 그렇게 맞추려고 따로 무엇을 하고 있나요?
  *You said nothing is delayed. What do you do to keep it that way?*
- 설문에 안 적은 업무가 있나요? (퇴사자 업무를 넘겨받은 것 포함)
  *Any tasks not listed, including work taken over from the colleague who left?*

## 3. 출고요청 입력(STO) — 핵심 (10분)
- DSC와 CLB가 각각 무엇인지, 하루·한 달에 몇 건, 몇 줄이 오는지 알려 주세요.
  *What are DSC and CLB? How many requests and lines per day/month?*
- 요청은 어떤 형태로 오나요? (엑셀, 메일, LINE, 종이) 양식이 매번 같나요?
  *In what format do requests come? Is the format always the same?*
- 입력할 때 단순 옮겨 적기와 확인·수정하는 시간이 각각 어느 정도인가요? 자주 틀리는 부분은요?
  *How much is copying vs. checking/correcting? Common errors?*
- 실제 건으로 입력하는 과정을 처음부터 끝까지 보여 줄 수 있나요? (화면 사진 요청)
  *Can you show one real request from start to finish?*
- 템플릿을 직접 업로드하는 기능은 IT팀에 요청한 적이 있나요? 막힌 이유는요?
  *Have you asked IT for template upload? What blocked it?*
- 자동화되면 검토·승인 기준(수량 한도, 재고 확인)은 무엇이어야 하나요?
  *If automated, what rules should you check before approving?*

## 4. 차량비 검토 (5분)
- 청구서는 어떤 형태이고 무엇과 대조하나요? (계약 요율, 배송 실적, EV 트럭)
  *What do you check the invoice against?*
- 매달 틀린 청구가 몇 건 정도 나오나요? 주로 어떤 유형인가요?
  *How many errors per month, and what kind?*
- 이 업무를 다른 사람(후임)에게 넘기면 무엇을 교육해야 하나요?
  *If someone else takes this over, what would they need to learn?*

## 5. 창고·CJ·DSC 조율 (5분)
- CJ 창고팀과 주로 어떤 이슈로 연락하나요? 반복되는 이슈가 있나요?
  *What issues do you discuss with CJ? Any recurring ones?*
- DSC 이슈는 주로 어떤 유형인가요? (수량 차이, 누락, 지연)
  *What kinds of DSC issues usually come up?*
- CJ 계약 이후(26.2) 좋아진 점과 나빠진 점은 무엇인가요? (아젠다 2 연결)
  *Since the CJ contract started, what got better or worse?*

## 6. B급·팔레트·소모품 (3분)
- B급 입·출고는 지금 어디에 기록하나요? SN 표준 양식이 있으면 무엇이 달라지나요?
  *Where do you record Grade B in/out now?*
- 팔레트 실사와 반납 검증에서 차이가 자주 나나요?
  *Do pallet counts often differ?*
- 시스템 밖에서 관리하는 소모품은 어떤 것들이고, 왜 시스템에 없나요?
  *Which consumables are off-system and why?*

## 7. 백업·업무 공유 (3분)
- 휴가 때 실제로 누가 STO 입력을 대신했나요? 문제가 없었나요?
  *When you're on leave, who actually does STO entry? Any problems?*
- 다른 사람 업무 중 대신할 수 있는 것은 무엇인가요?
  *Which colleagues' tasks could you cover?*

## 8. AI 대체 가능도 (업무마다 — AI 판정 기준 시트와 같은 기준)
업무마다 아래를 확인해서 표를 채워요.
1. 입력 자료 (엑셀·메일·LINE·종이·시스템 화면)
2. 규칙이 같은지, 판단이 필요한지
3. 결과물이 들어가는 곳
4. 시간이 가장 많이 드는 단계 (입력·대조·작성·기다림)
5. 표준 양식으로 만들 수 있는지
6. 틀렸을 때 생기는 문제

본사 사전 판정(v3) — 면담 후 수정:

| 업무 | 수준 | AI가 할 일 | 사람이 계속 할 일 | 절감률 |
|---|---|---|---|---|
| STO DSC | 높음 | 요청서를 STO 업로드 양식으로 자동 변환, 이상 수량 표시 | 검토·승인 | 60% |
| STO CLB | 높음 | 같은 방식 | 검토·승인 | 60% |
| 차량비 검토 | 높음 | 청구서와 요율·배송 실적 자동 대사, 이상 건만 표시 | 이상 건 판단 | 60% |
| 소모품 사용량 집계 | 높음 | 시스템 추출 → 요약 자동 작성 | 확인 | 70% |
| B급 관리 | 중간 | SN 자동 대사, 누락·중복 표시 | 실물 판정 | 40% |
| 팔레트 반납 검증 | 중간 | 반납 수량과 판매 금액 자동 대조 | 확인 | 50% |
| 소모품(시스템 외) | 중간 | 입·출고 기록 자동 집계 | 실물 확인 | 30% |
| DSC 이슈 조율 | 낮음 | 이력 요약, 회신 초안 | 조율 | 20% |
| CJ 창고 조율 | 낮음 | 메일·회의록 초안 | 협의 | 15% |
| 팔레트 실사 | 낮음 | 차이 계산만 | 실사 | 10% |

## 9. 마무리 (2분)
- 하나만 바꿀 수 있다면 무엇을 바꾸고 싶나요?
  *If you could change one thing, what would it be?*
- 이 업무의 화면 사진이나 샘플 파일(STO 요청서, 차량비 청구서)을 받을 수 있나요?
  *Could you share sample files: STO requests, vehicle invoices?*

---

## 면담 중 적어 둘 숫자
- 시간 기준(주/월)과 실제 주당 근무시간, 야근 여부
- DSC·CLB 요청 건수와 줄 수 (일·월), 입력 중 확인·수정 비중
- 차량비 청구 오류 건수/월
- 휴가 때 실제 대행자
- 받을 샘플 파일: STO 요청서, 차량비 청구서, B급 기록
