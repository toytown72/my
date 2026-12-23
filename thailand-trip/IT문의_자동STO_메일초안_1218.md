# 법인 IT 문의 메일 초안 — E-Trust 자동 STO 기능 (12/18)

- 받는 사람: 법인 IT 매니저
- 참조: LC팀 매니저, 김인수 (필요 시 Chanon)
- 보내는 사람: 이한상 (본인이 확인 후 발송)

---

**Subject:** [LC Team] Question on E-Trust "BatchJob - Stock Transfer Order (Auto)"

Dear [IT Manager name],

Thank you again for your time at our meeting on 12/17. It helped us a lot.

We have one follow-up question about STO in E-Trust.

Today the LC team enters every STO by hand, one line at a time. In the E-Trust menu we found **Logistics > Stock Transfer > STO List > "BatchJob - Stock Transfer Order (Auto)"**. If this function can create STOs automatically, we may be able to reduce the manual work without new development.

Could you please check the points below?

1. **Status** – Is this batch job active for Thailand now? If not, can it be turned on?
2. **Logic** – How does it create an STO? For example, is it based on min / max stock by location and item?
3. **Settings** – Where are the min / max (or other) values kept, and who can update them? Can the LC team maintain them?
4. **Schedule** – When does it run (daily / weekly, time), and from which location (e.g. 2000 – CJ CDC) to which locations (DSC / CLB)?
5. **Control** – Can the LC team review or change the auto-created STOs before GI?
6. **Test** – Can we test it with 1 DSC and a few items first?

If this function is not usable in Thailand, we would like to keep the **STO Excel upload** request on the Q1 development list, as discussed on 12/17.

A short reply on items 1–3 is enough for now. We can arrange a short call if that is easier for you.

Thank you for your support.

Best regards,
Hansang Lee
Global SCM Team, Coway HQ

---

## 참고 (한국어 요약)

- 요지: E-Trust에 "자동 STO 생성" 배치 메뉴가 있음 → 태국에서 켜져 있는지, 어떤 기준(거점·품목별 Min/Max 등)으로 만드는지, 기준값은 어디서 누가 넣는지 확인 요청
- 질문 6개: ① 사용 여부 ② 생성 기준 ③ 기준값 위치·관리 권한 ④ 실행 주기·출발/도착 거점 ⑤ 출고 전 검토·수정 가능 여부 ⑥ DSC 1곳 시범 가능 여부
- 안 되면: 12/17 논의대로 엑셀 업로드 개발을 1분기 순번에 유지
- 1~3번만 먼저 답 받아도 충분하다고 부담 낮춤
- 확인 필요: IT 매니저 이름, 참조 범위, 영문 이름 표기(Hansang Lee)
