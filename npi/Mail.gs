/* ═════════ 메일 → 프로젝트 · 단계 · 날짜 ═════════
 *  읽는 메일: NPI_CFG.mailQueries (2.6 신제품 라벨 · 제품개발시스템 상태 변경 · 킥오프/양산점검회의 등 제목)
 *  1) 프로젝트 찾기 : 과제번호(P26091) · CFT 그룹메일 · 찾는 말(모델코드·별칭) + 제목의 향지(태국향 등)
 *  2) 단계        : 제품개발시스템 메일 = 바로 반영 / 제목 낱말 = 바로 반영 / 본문에만 있으면 확인 대기
 *  3) 날짜        : 출시·초도양산·양산인정 문장 → 칸이 비어 있으면 바로, 값이 다르면 확인 대기
 *  4) FOB        : 자동으로 넣지 않음 — FOB·손익·단가 메일을 '참고'로 남기고 첨부 이름을 보여줌
 *  못 찾았지만 대상 법인 향지가 제목에 있으면 → 확인 대기함 '프로젝트 지정'
 */

// 단계 규칙: 높은 단계부터 검사 (먼저 맞는 것 사용)
const NPI_STAGE_RULES = [
  { s: 8, re: /출시\s*(완료|안내|했)|런칭\s*완료/ },
  { s: 7, re: /선적\s*완료|출항\s*완료/ },
  { s: 6, re: /초도\s*(생산|양산)\s*(완료|진행|시작|투입)/ },
  { s: 5, re: /양산\s*(인정|점검)\s*회의|양산인정회의|양산점검회의/ },
  { s: 4, re: /\bLPP\b|양산\s*사전\s*점검|도입\s*사전\s*점검|시생산/i },
  { s: 3, re: /\bDR\s*[123]\b|개발\s*진행|파트\s*리스트|part\s*list|인증\s*(시료|진행|완료|신청)/i },
  { s: 2, re: /착수서|착수\s*진행|파생\s*개발\s*의뢰서|개발\s*의뢰서|개발\s*요청서|상품화\s*착수/ },
  { s: 1, re: /킥\s*오프|kick-?\s*off/i },
  { s: 0, re: /상품\s*발의|발의\s*(완료|승인)/ }
];
const NPI_DATE_KEYS = [
  { field: 'mpa',       re: /양산\s*(인정|점검)\s*회의|양산인정|양산점검/ },
  { field: 'firstProd', re: /초도\s*(양산|생산)|양산\s*(개시|시작)/ },
  { field: 'launch',    re: /현지\s*출시|출시\s*(목표|예정|일정|일|월)?|런칭/ }
];
const NPI_SKIP_SUBJECT = /^(수락함|거절함|미정|Accepted|Declined|Tentative)\s*:/i;
const NPI_TIME_LIMIT_MS = 270 * 1000;

function scanNpiMails() {
  const t0 = Date.now(), props = PropertiesService.getScriptProperties();
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(30000)) return '다른 갱신이 진행 중';
  try {
    const projs = npiProjects_(), evs = npiEvents_();
    const seenMsg = {}, seenKey = {};
    evs.forEach(e => { seenMsg[e.msgId] = 1; seenKey[e.msgId + '|' + e.projectId + '|' + e.field + '|' + e.newVal] = 1; });
    const last = props.getProperty('NPI_LAST_SCAN');
    const afterDate = last ? new Date(new Date(last.replace(/\//g, '-') + 'T00:00:00+09:00').getTime() - 86400000) : new Date(NPI_CFG.firstScanFrom.replace(/\//g, '-') + 'T00:00:00+09:00');
    const after = Utilities.formatDate(afterDate, 'Asia/Seoul', 'yyyy/MM/dd');

    // 메일 모으기 (스레드 → 메시지), 오래된 것부터 처리
    const msgs = [], have = {};
    NPI_CFG.mailQueries.forEach(q => {
      const query = q.replace('{after}', after);
      for (let start = 0; start < 2000; start += 100) {
        const ths = GmailApp.search(query, start, 100);
        ths.forEach(th => th.getMessages().forEach(m => {
          const id = m.getId();
          if (have[id] || seenMsg[id] || m.getDate() < afterDate) return;
          have[id] = 1; msgs.push(m);
        }));
        if (ths.length < 100) break;
      }
    });
    msgs.sort((a, b) => a.getDate() - b.getDate());

    let done = 0, added = 0, pend = 0, stoppedAt = '';
    for (const m of msgs) {
      if (Date.now() - t0 > NPI_TIME_LIMIT_MS) { stoppedAt = npiYmd_(m.getDate()); break; }
      const out = npiProcessMsg_(m, projs, evs);
      out.forEach(e => {
        const k = e.msgId + '|' + e.projectId + '|' + e.field + '|' + e.newVal;
        if (seenKey[k]) return;
        seenKey[k] = 1; evs.push(e); added++;
        if (e.state === '대기') pend++;
      });
      done++;
    }
    npiSaveEvents_(evs); npiSaveProjects_(projs);
    const scanTo = stoppedAt || npiYmd_(new Date());
    props.setProperty('NPI_LAST_SCAN', scanTo);
    const msg = '메일 ' + done + '/' + msgs.length + '통 읽음 · 기록 ' + added + '건 · 확인 대기 ' + pend + '건' + (stoppedAt ? ' · 시간 초과로 ' + stoppedAt + '부터 다음에 이어서' : '');
    props.setProperty('NPI_LAST_SCAN_MSG', npiNow_() + ' ' + msg);
    return msg;
  } finally { lock.releaseLock(); }
}

/* ── 메일 한 통 → 이벤트 목록 (projs 는 바로 고쳐짐) ── */
function npiProcessMsg_(m, projs, evs) {
  const subject = String(m.getSubject() || '').trim();
  if (NPI_SKIP_SUBJECT.test(subject)) return [];
  const heads = [m.getFrom(), m.getTo(), m.getCc()].join(' ');
  const sys = subject.match(/\[(.+?)\]\s*프로젝트\s*상태\s*변경\s*안내\s*-\s*(P\d{4,6})\s*\((.+?)\s*→\s*(.+?)\)/);

  // 1차: 제목·받는사람만으로 대상인지 (본문은 대상일 때만 읽음 — 느림)
  const subCty = npiCountriesIn_(subject);
  let hits = npiMatchProjects_(projs, subject, heads, subCty);
  if (!sys && !hits.length && !subCty.length) return [];
  const base = {
    msgId: m.getId(), threadId: m.getThread().getId(),
    date: Utilities.formatDate(m.getDate(), 'Asia/Seoul', 'yyyy-MM-dd HH:mm'),
    from: String(m.getFrom()).replace(/<.*>/, '').replace(/"/g, '').trim(), subject: subject
  };

  const body = npiCleanBody_(m.getPlainBody());
  if (!hits.length) {
    const cty = subCty.length ? subCty : npiCountriesIn_(body.slice(0, 600));
    hits = npiMatchProjects_(projs, subject + '\n' + body.slice(0, 1500), heads, cty);
  }
  const atts = m.getAttachments({ includeInlineImages: false }).map(a => a.getName());
  const out = [];
  const ev = o => Object.assign({ id: npiNewId_('E') + out.length }, base, o);

  if (!hits.length) {
    if (!subCty.length) return [];
    const already = evs.some(e => e.threadId === base.threadId && e.field === 'assign' && e.state === '대기');
    if (!already) out.push(ev({ projectId: '', field: 'assign', newVal: npiGuessName_(subject), evidence: npiFirstLine_(body), src: 'mail', state: '대기' }));
    return out;
  }

  hits.forEach(p => {
    out.push(...npiJudge_(p, subject, body, atts, sys, base, ev));
    const d = base.date.slice(0, 10);
    if (!p.lastNews || d > p.lastNews) p.lastNews = d;
  });
  return out;
}

/** 프로젝트 하나 기준 판정 (확인 대기함에서 프로젝트를 지정했을 때도 사용) */
function npiJudge_(p, subject, body, atts, sys, base, ev) {
  const out = [], day = base.date.slice(0, 10);
  out.push(ev({ projectId: p.id, field: 'mail', newVal: '', evidence: npiFirstLine_(body), src: sys ? 'sys' : 'mail', state: '반영', doneAt: npiNow_() }));

  // 단계
  let st = null, how = '';
  if (sys) { st = npiSysStage_(sys[4]); how = 'sys'; }
  if (st === null) { const r = NPI_STAGE_RULES.find(x => x.re.test(subject)); if (r) { st = r.s; how = 'subject'; } }
  if (st === null) { const r = NPI_STAGE_RULES.find(x => x.re.test(body.slice(0, 1500))); if (r) { st = r.s; how = 'body'; } }
  if (st !== null && st > Number(p.stage || 0) && !npiLocked_(p, 'stage')) {
    const auto = how !== 'body';
    const e = ev({ projectId: p.id, field: 'stage', oldVal: NPI_STAGES[Number(p.stage || 0)], newVal: st,
      evidence: sys ? sys[3] + ' → ' + sys[4] : npiEvidence_(subject + '\n' + body, NPI_STAGE_RULES.find(x => x.s === st).re), src: sys ? 'sys' : 'mail', state: auto ? '반영' : '대기' });
    if (auto) { npiApply_(p, 'stage', st, day); e.doneAt = npiNow_(); }
    out.push(e);
  }

  // 날짜
  npiFindDates_(subject + '\n' + body.split('\n').slice(0, 80).join('\n'), base.date).forEach(d => {
    if (npiLocked_(p, d.field) || String(p[d.field]) === d.val) return;
    const empty = !String(p[d.field] || '').trim();
    const e = ev({ projectId: p.id, field: d.field, oldVal: p[d.field] || '', newVal: d.val, evidence: d.line, src: 'mail', state: empty ? '반영' : '대기' });
    if (empty) { npiApply_(p, d.field, d.val); e.doneAt = npiNow_(); }
    out.push(e);
  });

  // FOB · 손익 · 단가 → 참고 기록
  if (/FOB|손익|단가|원가/i.test(subject + ' ' + body.slice(0, 2000))) {
    const files = atts.filter(n => /\.(xlsx?|pptx?|pdf)$/i.test(n));
    out.push(ev({ projectId: p.id, field: 'fob', newVal: files.join(', '), evidence: npiEvidence_(subject + '\n' + body, /FOB|손익|단가|원가/i), src: 'mail', state: '참고' }));
  }
  return out;
}

/** 확인 대기함에서 프로젝트 지정 후 같은 메일 다시 판정 */
function npiJudgeForProject_(e, p) {
  let m;
  try { m = GmailApp.getMessageById(e.msgId); } catch (err) { return []; }
  if (!m) return [];
  const subject = String(m.getSubject() || '');
  const body = npiCleanBody_(m.getPlainBody());
  const sys = subject.match(/\[(.+?)\]\s*프로젝트\s*상태\s*변경\s*안내\s*-\s*(P\d{4,6})\s*\((.+?)\s*→\s*(.+?)\)/);
  const base = { msgId: e.msgId, threadId: e.threadId, date: e.date, from: e.from, subject: e.subject };
  let n = 0;
  const ev = o => Object.assign({ id: npiNewId_('E') + (n++) }, base, o);
  // 이 메일의 찾는 말을 프로젝트에 추가해서 다음부터 자동으로 찾게 함
  const pj = (sys && sys[2]) || (subject.match(/\bP\d{5}\b/) || [])[0];
  if (pj && !p.pjt) p.pjt = pj;
  return npiJudge_(p, subject, body, m.getAttachments({ includeInlineImages: false }).map(a => a.getName()), sys, base, ev).filter(x => x.field !== 'mail');
}

/* ── 보조 ── */
function npiCountriesIn_(text) {
  const t = String(text || '');
  return Object.keys(NPI_CFG.countries).filter(k => {
    const re = NPI_CFG.countries[k].re;
    if (k === 'ID') return /인니|인도네시아|indonesia/i.test(t);   // '인도' 만으로는 인니 아님
    return re.test(t);
  });
}
function npiNorm_(s) { return String(s || '').toLowerCase().replace(/[\s\-_()\[\]·.,/]/g, ''); }
function npiAliases_(p) {
  // 찾는 말(별칭)은 그대로, 모델코드는 숫자가 든 낱말만 ("파생" 같은 말 제외)
  const words = String(p.alias || '').split(/[,;\n]/).map(npiNorm_).filter(w => w.length >= 3 || (w.length === 2 && /[가-힣]/.test(w)));
  String(p.code || '').split(/[\/,\s·]+/).map(npiNorm_).filter(w => w.length >= 4 && /\d/.test(w)).forEach(w => words.push(w));
  return words;
}
/** 프로젝트 찾기: 강한 단서(과제번호·CFT메일)는 나라 없이도, 찾는 말은 나라가 맞아야 */
function npiMatchProjects_(projs, text, heads, ctys) {
  const nt = npiNorm_(text), h = String(heads || '').toLowerCase();
  return projs.filter(p => {
    if (/drop|중단/i.test(p.status)) return false;
    if (p.pjt && new RegExp('\\b' + p.pjt + '\\b').test(text)) return true;
    if (p.cft && String(p.cft).split(/[,\s]+/).some(c => c && h.indexOf(c.toLowerCase().split('@')[0] + '@') !== -1)) return true;
    if (ctys.indexOf(p.country) === -1) return false;
    return npiAliases_(p).some(a => nt.indexOf(a) !== -1);
  });
}
function npiSysStage_(to) {
  // "발의 완료" → 발의, "착수 진행" → 착수, "개발 진행" → 개발 … "승인중/대기" 는 아직 들어가지 않은 것
  if (/승인중|대기|반려/.test(to)) return null;
  if (/출시/.test(to)) return 8;
  if (/양산/.test(to)) return 5;
  if (/LPP|시생산|PP/.test(to)) return 4;
  if (/개발/.test(to)) return 3;
  if (/착수/.test(to)) return 2;
  if (/발의/.test(to)) return 0;
  return null;
}
/** 회신 인용 부분 자르기 (전달 메일 본문은 남김) */
function npiCleanBody_(b) {
  let t = String(b || '').replace(/\r/g, '');
  const cut = t.search(/\n.{0,80}(님이 작성:|wrote:)\s*\n|\n-{3,}\s*Original Message|\nFrom:\s.+\nSent:/i);
  if (cut > 200) t = t.slice(0, cut);
  t = t.split('\n').filter(l => !/^>/.test(l.trim())).join('\n');
  const conf = t.search(/Coway Confidential|이 메일은 지정된 수취인/);
  if (conf > 200) t = t.slice(0, conf);
  return t.slice(0, 6000);
}
function npiFirstLine_(body) {
  const lines = String(body || '').split('\n').map(l => l.replace(/\s+/g, ' ').trim())
    .filter(l => l.length > 6 && !/^(안녕하|수\s*신|발\s*신|참\s*조|감사|수신자|.{0,20}입니다\.?$)/.test(l));
  return (lines[0] || '').slice(0, 160);
}
function npiEvidence_(text, re) {
  const line = String(text || '').split('\n').find(l => re.test(l)) || '';
  return line.replace(/\s+/g, ' ').trim().slice(0, 160);
}
function npiGuessName_(subject) {
  return String(subject).replace(/^((re|fwd?|fw|회신|전달)\s*:\s*)+/gi, '').replace(/\(~?[^)]*\d[^)]*\)\s*$/, '').replace(/(의\s*건|건)$/, '').trim().slice(0, 50);
}

/** 글에서 년·월(·일) 찾기 → [{v:'2027-03' | '2027-03 말' | '2027-01-05', at}]
 *  "27년 3월" "'27.3월 말" "2027. 1. 5." "26.12" O · "27년 3Q" "11/26" X (월이 없거나 분기) */
function npiDatesIn_(text) {
  const out = [], t = String(text || '');
  const re = /'?(20)?(2[5-9])\s*(?:년\s*(1[0-2]|0?[1-9])\s*월|\.\s*(1[0-2]|0?[1-9])(?:\s*월|(?![\dQqWw])))(?:\s*\.?\s*(\d{1,2})\s*(?:일|\.(?!\d)))?\s*(초|중순|중|말|하순)?/g;
  let x;
  while ((x = re.exec(t))) {
    let v = (2000 + Number(x[2])) + '-' + ('0' + (x[3] || x[4])).slice(-2);
    if (x[5] && Number(x[5]) >= 1 && Number(x[5]) <= 31) v += '-' + ('0' + x[5]).slice(-2);
    else if (x[6]) v += ' ' + (x[6] === '중' ? '중순' : x[6]);
    out.push({ v: v, at: x.index });
  }
  return out;
}

/** 문장에서 출시·초도양산·양산인정 날짜 찾기 → [{field, val:'2027-06' | '2027-03 말' | '2026-07-09', line}] */
function npiFindDates_(text, mailDate) {
  const out = [], seen = {}, mailYear = Number(String(mailDate).slice(0, 4));
  String(text || '').split('\n').forEach(raw => {
    const line = raw.replace(/\s+/g, ' ').trim();
    if (!line || line.length > 220) return;
    NPI_DATE_KEYS.forEach(k => {
      const km = line.match(k.re);
      if (!km) return;
      const dates = [];
      npiDatesIn_(line).forEach(d => dates.push(d));
      // 연도 없는 "07/09" — 양산점검회의 공지 제목용
      if (!dates.length && k.field === 'mpa') {
        const md = line.match(/(?:^|[^\d])(1[0-2]|0?[1-9])\/(\d{1,2})(?:\s*\(|[^\d\/]|$)/);
        if (md) dates.push({ v: mailYear + '-' + ('0' + md[1]).slice(-2) + '-' + ('0' + md[2]).slice(-2), at: md.index });
      }
      if (!dates.length) return;
      let pick;
      if (/→|->/.test(line)) pick = dates[dates.length - 1];
      else pick = dates.slice().sort((a, b) => Math.abs(a.at - km.index) - Math.abs(b.at - km.index))[0];
      const key = k.field + '|' + pick.v;
      if (seen[key]) return;
      seen[key] = 1;
      out.push({ field: k.field, val: pick.v, line: line.slice(0, 160) });
    });
  });
  // 같은 항목이 여러 값이면 마지막(가장 최근 문장) 하나만
  const last = {};
  out.forEach(d => { last[d.field] = d; });
  return Object.keys(last).map(f => last[f]);
}

/* ── 확인용: 최근 메일 20통이 어떻게 판정되는지 로그만 (시트에 쓰지 않음) ── */
function debugNpiMails() {
  const projs = npiProjects_();
  const ths = GmailApp.search('label:2.6-신제품 newer_than:30d', 0, 20);
  ths.forEach(th => {
    const m = th.getMessages().pop();
    const out = npiProcessMsg_(m, JSON.parse(JSON.stringify(projs)), []);
    Logger.log('── ' + m.getSubject());
    out.forEach(e => Logger.log('   ' + (projs.find(p => p.id === e.projectId) || {}).name + ' · ' + e.field + ' = ' + e.newVal + ' [' + e.state + '] ' + e.evidence));
    if (!out.length) Logger.log('   (대상 아님)');
  });
}
