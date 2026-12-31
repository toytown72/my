/**
 * PMS(제품개발시스템) 대시보드 → 신제품 관제판 자동 수입 연동
 *   pms.coway.do 의 신제품 대시보드(프로젝트 현황, dashBoardPjtListGrid)를
 *   북마클릿이 읽어 이 웹앱(/exec)으로 POST 하면, 프로젝트를 매칭해
 *   과제번호·등급·제품군·단계를 채운다. (팀시트 가져오기와 같은 '이벤트' 방식)
 *
 *   매칭 키:  PMS pjtCd(P26xxx) == 관제판 과제번호(pjt)  → 없으면 프로젝트명으로
 *   덮어쓰지 않음: 빈 칸만 자동 채우고, 다르면 '확인 대기'로 올림. 단계는 올라가기만.
 *   사람 손으로 고정(locked)한 칸은 건드리지 않음.
 *
 *   설치: 이 파일 추가 → 웹앱을 '새 버전'으로 재배포(실행=나, 액세스=Coway 도메인 또는 모든 사용자)
 *         → pms_북마클릿.txt 의 URL 을 이 웹앱 /exec 로 바꿔 북마크로 사용.
 */

var PMS_SECRET = 'npi-pms-Rw9kLm3Qvx-2026';   // ← 북마클릿 SECRET 과 동일해야 함

/* ───────── 웹앱 수신 (POST) ───────── */
function doPost(e) {
  try {
    var body = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    if (body.secret !== PMS_SECRET) return pmsJson_({ ok: false, error: 'secret' });
    var res = importPmsDashboard_(body.rows || []);
    res.ok = true;
    return pmsJson_(res);
  } catch (err) {
    return pmsJson_({ ok: false, error: String(err && err.message || err) });
  }
}
function pmsJson_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

/* ───────── PMS 단계그룹 → 관제판 단계(0~8) ─────────
 *  NPI_STAGES = ['발의','킥오프','착수','개발·인증','LPP·사전점검','양산인정','초도생산','선적','출시']
 *  PMS grpPjtSttNm(발의/착수/개발/완료) + subPjtSttNm(대기/진행) 로 현재 '도달 단계'를 보수적으로 추정.
 *  현재목표(curGoalNm)는 '예정'이라 완료로 보지 않고 근거로만 남김.
 */
function pmsStageOf_(grp, sub) {
  var g = String(grp || '').trim(), s = String(sub || '').trim();
  if (/발의/.test(g)) return 0;
  if (/착수/.test(g)) return /대기/.test(s) ? 1 : 2;
  if (/개발/.test(g)) return 3;
  if (/완료/.test(g)) return 5;   // 개발완료(양산 이관) — 큰 점프라 '확인 대기'로 제안됨
  return null;
}

function pmsCountry_(name) {
  var s = String(name || ''), map = NPI_CFG.countries, keys = Object.keys(map);
  for (var i = 0; i < keys.length; i++) { if (map[keys[i]].re.test(s)) return keys[i]; }
  return null;
}

/* ───────── 본체: PMS 행 → 프로젝트 반영 ───────── */
function importPmsDashboard_(rows) {
  var lock = LockService.getScriptLock(); lock.waitLock(30000);
  try {
    var projs = npiProjects_(), evs = npiEvents_(), now = npiNow_();
    var seenKey = {};
    evs.forEach(function (e) { seenKey[e.msgId + '|' + e.projectId + '|' + e.field + '|' + e.newVal] = 1; });
    var nNew = 0, nUpd = 0, nPend = 0, nSkip = 0;

    var evt = function (p, field, oldV, newV, state, evidence) {
      var k = 'pms|' + p.id + '|' + field + '|' + newV;
      if (seenKey[k]) return false;
      seenKey[k] = 1;
      evs.push({ id: npiNewId_('E'), msgId: 'pms', threadId: '', date: now, from: '제품개발시스템',
        subject: 'PMS 대시보드', projectId: p.id, field: field, oldVal: oldV, newVal: newV,
        evidence: evidence || '', src: 'pms', state: state, doneAt: state === '대기' ? '' : now });
      if (state === '대기') nPend++;
      return true;
    };

    rows.forEach(function (r) {
      var code = String(r.pjtCd || '').trim();      // P26xxx = 과제번호
      var name = String(r.pjtNm || '').trim();
      if (!code && !name) return;
      var country = pmsCountry_(name);

      // 1) 매칭: 과제번호 우선 → 프로젝트명
      var p = null;
      if (code) p = projs.find(function (x) { return String(x.pjt || '').trim().toUpperCase() === code.toUpperCase(); });
      if (!p && (country || code)) p = npiFindSame_(projs, country, name, '');

      // 2) 매칭 없음: 법인이 식별되면 새 과제로, 아니면 건너뜀(국내과제 등)
      if (!p) {
        if (!country) { nSkip++; return; }
        p = { id: npiNewId_('P'), country: country, group: String(r.modelCateNm || ''), name: name || code, code: '', mat: '',
              pjt: code, grade: String(r.pjtGradeNm || ''), stage: 0, status: '진행', launch: '', launchFirst: '', pm: '',
              alias: name, updatedAt: now };
        projs.push(p); nNew++;
        evt(p, 'mail', '', '', '반영', 'PMS에서 새 과제 추가 · ' + [r.grpPjtSttNm, r.curGoalNm].filter(Boolean).join(' · '));
      }

      // 3) 메타 채우기(빈 칸만 자동, 다르면 등급만 확인 대기)
      [['pjt', code], ['grade', String(r.pjtGradeNm || '')], ['group', String(r.modelCateNm || '')]].forEach(function (a) {
        var f = a[0], v = a[1];
        if (!v || npiLocked_(p, f)) return;
        if (!String(p[f] || '').trim()) { p[f] = v; p.updatedAt = now; nUpd++; evt(p, f, '', v, '반영', 'PMS'); }
        else if (String(p[f]) !== v && f === 'grade') evt(p, f, p[f], v, '대기', 'PMS 등급 상이: ' + v);
      });

      // 4) 단계 — 올라갈 때만. 큰 점프/완료는 확인 대기
      var st = pmsStageOf_(r.grpPjtSttNm, r.subPjtSttNm);
      if (st != null && !npiLocked_(p, 'stage')) {
        var cur = Number(p.stage || 0);
        if (st > cur) {
          var evid = 'PMS 단계: ' + (r.grpPjtSttNm || '') + (r.subPjtSttNm ? ('/' + r.subPjtSttNm) : '')
            + (r.curGoalNm ? (' · 현재목표 ' + r.curGoalNm + (r.curGoalDt ? ('(' + r.curGoalDt + ')') : '')) : '');
          var big = (st - cur) >= 3 || /완료/.test(String(r.grpPjtSttNm || ''));
          if (big) { evt(p, 'stage', NPI_STAGES[cur], st, '대기', evid); }
          else if (evt(p, 'stage', NPI_STAGES[cur], st, '반영', evid)) { npiApply_(p, 'stage', st); nUpd++; }
        }
      }

      // 5) 보조 정보 — '마지막 소식'에 PMS 요약(단계/상태/현재목표/진척/지연/기획PM)
      var delay = (String(r.delayYn) === 'Y' || String(r.eventDelayYn) === 'Y');
      var note = 'PMS ' + [r.grpPjtSttNm, r.pjtSttCdNm].filter(Boolean).join('/')
        + (r.curGoalNm ? (' → ' + r.curGoalNm + (r.curGoalDt ? (' ' + r.curGoalDt) : '')) : '')
        + (r.runPer !== undefined && r.runPer !== null && r.runPer !== '' ? (' · 진척 ' + r.runPer + '%') : '')
        + (delay ? (' · ⚠지연' + (r.eventDelayDays ? (' ' + r.eventDelayDays + '일') : '')) : '')
        + (r.pmNm ? (' · 기획PM ' + r.pmNm) : '');
      if (String(p.lastNews || '') !== note) { p.lastNews = note; p.updatedAt = now; }
    });

    npiSaveProjects_(projs); npiSaveEvents_(evs);
    return { received: rows.length, newProj: nNew, applied: nUpd, pending: nPend, skipped: nSkip, projects: projs.length };
  } finally { lock.releaseLock(); }
}

/* ── 상태 페이지(브라우저로 /exec 열면 보임) ── */
function pmsStatusHtml_() {
  var projs = npiProjects_(), pms = projs.filter(function (p) { return /^P\d{5,}/.test(String(p.pjt || '')); });
  return '<div style="font:14px system-ui;padding:20px"><h3>신제품 관제판 — PMS 수입 상태</h3>'
    + '<p>전체 과제 ' + projs.length + '건 · 과제번호(P…) 연결됨 ' + pms.length + '건</p>'
    + '<p>북마클릿으로 pms.coway.do 대시보드에서 전송하세요.</p></div>';
}
