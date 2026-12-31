# planner/ 원본 → planner/share/ 동료용 사본 만들기 (시트 ID · 실제 업무명 제거)
# 실행: python planner/make_share.py   (원본 Code.gs · Index.html · appsscript.json 을 고친 뒤 매번)
import os, shutil
P = os.path.dirname(os.path.abspath(__file__)) + '/'
ID = '1FHN7CjlIKe34u3hgHvek-nBK2_AJOUdCVy_40Q1Tq70'

def rep(s, pairs, name):
    for a, b in pairs:
        assert s.count(a) >= 1, (name, a[:70]); s = s.replace(a, b)
    return s

g = open(P + 'Code.gs', encoding='utf-8').read()
g = rep(g, [("const SCH_ID = '%s';" % ID,
             "const SCH_ID = '여기에_내_시트_ID';   // 그대로 두면 처음 여는 사람마다 자기 Drive에 업무일정표가 자동으로 만들어짐. 이미 쓰던 시트가 있으면 시트 주소의 /d/ 와 /edit 사이 글자")], 'Code.gs')
assert ID not in g
open(P + 'share/Code.gs', 'w', encoding='utf-8', newline='').write(g)

h = open(P + 'Index.html', encoding='utf-8').read()
h = rep(h, [
    ('https://docs.google.com/spreadsheets/d/%s/edit' % ID, '#'),
    ('placeholder="예) 포워더 운임 회신 확인"', 'placeholder="예) 협력사 견적 회신 확인"'),
    ("""  var R={month:{1:['물류비 결재 기안','결재기안 후 전표상신','해상운임리뷰 유관부서 공유','분기운임기안작성','2003플렌트 납기 준수율 데이터 확인 및 전송'],2:['포워더 미팅 진행','S&OP자료 작성'],3:['해외법인 S&OP','동림 와플콘 취합'],4:['포워더 운임 확인 요청','KPI마감 및 회의 일정 메일발송','FedEx 미납메일 발송']},
    week:{1:['수출계획 수립','이지은님 전달','팀주간보고작성'],2:['SCFI지수 유관부서공유','팀 주간 보고'],3:['수출 상품 수요점검회의'],4:['EMS_RTP 진행','SAP data 전송 1032'],5:['AI관련 내부 미팅 진행']},
    always:[{cat:'사업계획',text:'사업 계획 예상 진행'},{cat:'AI',text:'기존 업무 효율화 진행'},{cat:'AI',text:'S&OP 수정 작업'}]};""",
     """  var R={month:{1:['월간 비용 결재 기안','유관부서 자료 공유','분기 기안 작성'],2:['협력사 미팅 진행','월간 보고 자료 작성'],3:['법인 회의','자료 취합'],4:['월 마감 확인 요청','다음 달 회의 일정 메일 발송']},
    week:{1:['주간 계획 수립','팀 주간보고 작성'],2:['지표 유관부서 공유'],3:['수요 점검 회의'],4:['데이터 전송'],5:['내부 미팅 진행']},
    always:[{cat:'사업계획',text:'사업 계획 진행'},{cat:'AI',text:'업무 효율화 진행'}]};"""),
    ("title:'포워더 운임 회신 확인',memo:'한솔·글로비스 11월 운임'", "title:'협력사 견적 회신 확인',memo:'11월 견적 비교'"),
    ("title:'S&OP 자료 초안 공유'", "title:'월간 보고 초안 공유'"),
    ("title:'수출 상품 수요점검 회의'", "title:'주간 수요 점검 회의'"),
    ("title:'포워더 KPI 리뷰 미팅'", "title:'협력사 리뷰 미팅'"),
    ("subject:'[요청] 11월 해상운임 견적 회신 부탁드립니다',from:'한솔로지스틱스 김OO'", "subject:'[요청] 11월 견적 회신 부탁드립니다',from:'협력사 담당자'"),
    ("snippet:'안녕하세요. 11월 선적분 운임 견적 첨부드리오니 '", "snippet:'안녕하세요. 11월 견적 첨부드리오니 '"),
    ("subject:'RE: 말련법인 11월 공급계획 변경 건',from:'말련법인 Lee'", "subject:'RE: 11월 계획 변경 건',from:'법인 담당자'"),
    ("snippet:'변경된 수량 확인 부탁드립니다. 오더 생성 일정도 함께 공유 부탁드려요.'", "snippet:'변경된 수량 확인 부탁드립니다. 일정도 함께 공유 부탁드려요.'"),
    ("subject:'FedEx 10월 미납 인보이스 안내',from:'FedEx Billing'", "subject:'10월 청구서 안내',from:'청구 담당'"),
    ("snippet:'10월 미납 청구서 3건 안내드립니다.'", "snippet:'10월 청구서 3건 안내드립니다.'"),
    ("name:'수출상품 수요점검_'+I.m+'월.xlsx'", "name:'수요 점검_'+I.m+'월.xlsx'"),
], 'Index.html')
for w in ['포워더', 'EMS', '동림', '한솔', '글로비스', '말련', 'FedEx', 'SAP', 'SCFI', 'S&OP', '와플콘', '이지은', '2003', '해상운임', ID]:
    assert w not in h, w
open(P + 'share/Index.html', 'w', encoding='utf-8', newline='').write(h)
shutil.copy(P + 'appsscript.json', P + 'share/appsscript.json')
print('share 사본 갱신 완료')
