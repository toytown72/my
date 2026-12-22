/* ═════════ 팀 점검 시트 가져오기 · 첫 프로젝트 목록 ═════════
 *  팀 시트 "수출향(법인/시판 거래선) 신제품 출시 점검" (NPI_CFG.teamSheetId) 첫 탭
 *   - 법인·제품군은 위 줄 값을 이어 씀 (병합 셀)
 *   - 대상 법인(NPI_CFG.countries) 줄만
 *   - 기존 프로젝트와 같은 과제(같은 법인 + 모델코드/이름)면: 체크 O/X 는 바로 반영, 출시목표·초도생산이 다르면 확인 대기
 *   - 없는 과제면 새로 추가
 */

const NPI_SHEET_STATUS = [
  { s: 8, re: /출시\s*완료|판매\s*중/ }, { s: 7, re: /선적/ }, { s: 6, re: /초도\s*생산/ }, { s: 5, re: /양산\s*(인정|점검)/ },
  { s: 4, re: /LPP|최종\s*샘플|사전\s*점검/i }, { s: 3, re: /개발\s*중|개발\s*진행/ }, { s: 2, re: /착수\s*(기안|서|결재|진행)|의뢰서/ },
  { s: 1, re: /킥오프\s*완료|착수\s*(준비|예정)/ }, { s: 0, re: /킥오프\s*(예정|준비)|발의/ }
];

function importTeamSheet() {
  let v;
  try { v = SpreadsheetApp.openById(NPI_CFG.teamSheetId).getSheets()[0].getDataRange().getDisplayValues(); }
  catch (e) { return '팀 시트 열기 실패: ' + e.message; }
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(30000)) return '다른 갱신이 진행 중';
  try {
    // 머리글 줄: 앞 10줄 중 '프로젝트명' 이 있는 줄, 그 다음 줄은 보조 머리글(일정·수량 등)
    let h = v.slice(0, 10).findIndex(r => r.some(c => /프로젝트\s*명/.test(c)));
    if (h === -1) return '팀 시트 머리글(프로젝트명)을 찾지 못함';
    const top = v[h].map(c => c.replace(/\s+/g, ' ').trim()), sub = (v[h + 1] || []).map(c => c.replace(/\s+/g, ' ').trim());
    // 머리글이 두 줄(병합)이라 위 줄 → 아래 줄 순서로 찾음
    const col = re => { const i = top.findIndex(c => re.test(c)); return i !== -1 ? i : sub.findIndex(c => re.test(c)); };
    const C = {
      country: col(/^법인$/), group: col(/제품군/), mat: col(/제품\s*코드/), name: col(/프로젝트\s*명/), code: col(/^품명/),
      launch: col(/출시\s*목표/), fob: col(/FOB/i), sys: col(/SYS|판매계획\s*입력/), ltm: col(/장납기/), mpa: col(/양산인정/),
      first: col(/초도/), date: col(/^일정/), qty: col(/^수량/), pm: col(/담당/), status: col(/진행\s*상황/), note: col(/비고/)
    };
    if (C.country === -1) C.country = col(/법인/);
    if (C.name === -1 || C.country === -1) return '팀 시트 열을 찾지 못함: ' + JSON.stringify(C);
    const isHeadRow = r => r.some(c => /^(일정|수량|FOB|SYS)/.test(String(c).trim())) && !String(r[C.name] || '').trim();

    const projs = npiProjects_(), evs = npiEvents_();
    const seenKey = {};
    evs.forEach(e => { seenKey[e.msgId + '|' + e.projectId + '|' + e.field + '|' + e.newVal] = 1; });
    const now = npiNow_();
    let curC = null, curCRaw = '', curG = '', last = null, nNew = 0, nUpd = 0, nPend = 0;
    const evt = (p, field, oldV, newV, state, evidence) => {
      const k = 'sheet|' + p.id + '|' + field + '|' + newV;
      if (seenKey[k]) return false;
      seenKey[k] = 1;
      evs.push({ id: npiNewId_('E'), msgId: 'sheet', threadId: '', date: now, from: '팀 점검 시트', subject: '수출향 신제품 출시 점검',
        projectId: p.id, field: field, oldVal: oldV, newVal: newV, evidence: evidence || '', src: 'sheet', state: state, doneAt: state === '대기' ? '' : now });
      if (state === '대기') nPend++;
      return true;
    };

    for (let r = h + 1; r < v.length; r++) {
      const row = v[r];
      if (isHeadRow(row)) continue;
      const cRaw = String(row[C.country] || '').trim();
      if (cRaw) { curC = Object.keys(NPI_CFG.countries).find(k => k === 'ID' ? /인니|인도네시아/.test(cRaw) : NPI_CFG.countries[k].re.test(cRaw)) || null; curCRaw = cRaw; curG = ''; }
      const g = String(row[C.group] || '').trim(); if (g) curG = g;
      const name = String(row[C.name] || '').trim(), code = String(row[C.code] || '').replace(/\r/g, '').trim();
      if (!curC) { last = null; continue; }
      if (!name && !code) continue;
      if (!name && code && last) { if (last.code.indexOf(code) === -1) { last.code += ' / ' + code; } continue; }   // 같은 과제의 두 번째 모델 줄

      const cell = k => C[k] === -1 ? '' : String(row[C[k]] || '').replace(/\s*\n\s*/g, ' ').trim();
      const launch = npiParseLaunch_(cell('launch'));
      const statusTxt = cell('status'), note = cell('note');
      // 미국 채널: 법인 칸(네코아·시판·방판) 우선, 생략('미국')이면 제품명으로 시판/방판 구분
      const rowC = /^US/.test(String(curC)) ? npiUsChannel_(curCRaw, name + ' ' + note) : curC;
      let p = npiFindSame_(projs, rowC, name, code);
      if (!p) {
        p = { id: npiNewId_('P'), country: rowC, group: curG, name: name || code, code: code.replace(/\n/g, ' / '), mat: cell('mat').replace(/ /g, ', '),
          stage: 0, status: '진행', launch: launch, launchFirst: launch, pm: cell('pm'), alias: [name, code.split(/\n/)[0]].filter(Boolean).join(','), updatedAt: now };
        projs.push(p); nNew++;
        evt(p, 'mail', '', '', '반영', '팀 시트에서 새 과제 추가 · ' + [statusTxt, note].filter(Boolean).join(' · '));
      } else if (/^US/.test(String(p.country)) && /^US/.test(rowC) && p.country !== rowC && !npiLocked_(p, 'country')) {
        const oldC = p.country; p.country = rowC; p.updatedAt = now; nUpd++;   // 기존 미국 과제 채널 보정
        evt(p, 'country', oldC, rowC, '반영', '미국 채널 보정(제품명 기준)');
      }
      last = p;
      // 체크 O/X — 시트 값 그대로 (비어 있으면 건드리지 않음)
      [['ck_fob', 'fob'], ['ck_sys', 'sys'], ['ck_ltm', 'ltm'], ['ck_mpa', 'mpa'], ['ck_first', 'first']].forEach(([f, k]) => {
        const raw = cell(k); if (!raw) return;
        const val = /^o$/i.test(raw) ? 'O' : /^x$/i.test(raw) ? 'X' : raw;
        if (String(p[f]) === val || npiLocked_(p, f)) return;
        const old = p[f] || ''; p[f] = val; p.updatedAt = now; nUpd++;
        evt(p, f, old, val, '반영', '팀 시트 체크');
      });
      // 값 칸: 비어 있으면 채우고, 다르면 확인 대기
      [['launch', launch], ['firstProd', npiParseLaunch_(cell('date'))], ['qty', cell('qty')], ['pm', cell('pm')], ['mat', cell('mat').replace(/ /g, ', ')]].forEach(([f, val]) => {
        if (!val || String(p[f]) === val || npiLocked_(p, f)) return;
        if (!String(p[f] || '').trim()) { npiApply_(p, f, val); nUpd++; evt(p, f, '', val, '반영', '팀 시트'); }
        else if (f === 'launch' || f === 'firstProd' || f === 'qty') evt(p, f, p[f], val, '대기', '팀 시트: ' + cell(f === 'launch' ? 'launch' : f === 'firstProd' ? 'date' : 'qty'));
      });
      // 진행상황 → 단계 (올라가기만) · DROP/보류
      if (/drop/i.test(statusTxt + note)) { if (p.status !== 'DROP') { p.status = 'DROP'; evt(p, 'status', '', 'DROP', '반영', statusTxt || note); } }
      else if (/보류/.test(statusTxt + note) && p.status !== '보류') { p.status = '보류'; evt(p, 'status', '', '보류', '반영', statusTxt || note); }
      const rule = NPI_SHEET_STATUS.find(x => x.re.test(statusTxt));
      if (rule && rule.s > Number(p.stage || 0) && !npiLocked_(p, 'stage')) {
        if (evt(p, 'stage', NPI_STAGES[Number(p.stage || 0)], rule.s, '반영', '팀 시트 진행상황: ' + statusTxt)) { npiApply_(p, 'stage', rule.s); nUpd++; }
      }
      if (note && note !== p.memo && !p.memo) p.memo = note;
    }
    npiSaveProjects_(projs); npiSaveEvents_(evs);
    return '팀 시트: 새 과제 ' + nNew + ' · 반영 ' + nUpd + ' · 확인 대기 ' + nPend;
  } finally { lock.releaseLock(); }
}

/** "26년 12월 → 27년 1월" → 2027-01 · "2027년 1월 5일" → 2027-01-05 · "27년 3Q" 등은 그대로 */
function npiParseLaunch_(txt) {
  const t = String(txt || '').trim();
  if (!t) return '';
  // 팀 시트 일정 칸 "26년 11월 27, 30일" 처럼 일 뒤에 쉼표가 붙는 경우 → 첫 날짜
  const t2 = t.replace(/(\d{1,2})\s*,\s*\d{1,2}\s*일/, '$1일');
  const found = npiDatesIn_(t2);
  if (!found.length) return t.replace(/년\s*/g, ' ').replace(/\s+/g, ' ').trim().slice(0, 30);
  const lastD = found[found.length - 1];
  let v = lastD.v.replace(/ .*$/, '');
  // "26년 6월 → 8월 → 10월 → 11월" : 마지막 날짜 뒤에 월만 있는 변경이 이어지면 그 마지막 월
  const tail = t2.slice(lastD.at + 4), mm = tail.match(/→\s*(1[0-2]|0?[1-9])\s*월/g);
  if (mm) {
    const m = Number(mm[mm.length - 1].replace(/\D/g, '')), y0 = Number(v.slice(0, 4)), m0 = Number(v.slice(5, 7));
    v = (m < m0 ? y0 + 1 : y0) + '-' + ('0' + m).slice(-2);
  }
  return v;
}
function npiStripCountry_(s) { return npiNorm_(String(s || '').replace(/\[[^\]]*\]|\d{2}년|태국향|인니향|인도네시아향|베트남향|몽골향|대만향|향/g, '')); }
/** 미국 채널: 법인 칸(label) 우선 → 네코아/시판/방판, 생략 시 제품명(name)으로 시판 제품군 추정
 *   네코아(라벨·이름) → USN · 뉴마이티·Airmega·Magnum 제품군 → USC · 라벨 '시판' → USC · 기본 방판 USB */
function npiUsChannel_(label, name) {
  const lab = String(label || ''), nm = String(name || '');
  if (/네코아|necoa/i.test(lab + ' ' + nm)) return 'USN';
  if (/뉴마이티|airmega|에어메가|magnum/i.test(nm)) return 'USC';
  if (/시판/.test(lab)) return 'USC';
  return 'USB';
}
function npiFindSame_(projs, c, name, code) {
  const toks = String(code || '').split(/[\n\/,]+/).map(npiNorm_).filter(t => t.length >= 5);
  const nm = npiStripCountry_(name);
  return projs.find(p => {
    if (p.country !== c && !(/^US/.test(p.country) && /^US/.test(c))) return false;   // 미국은 채널(방판·시판·네코아) 넘어 같은 제품으로 묶음
    const ptoks = String(p.code || '').split(/[\/,·]+/).map(npiNorm_).filter(t => t.length >= 5);
    if (toks.some(a => ptoks.some(b => a.indexOf(b) === 0 || b.indexOf(a) === 0))) return true;
    const pn = npiStripCountry_(p.name);
    return nm.length >= 3 && pn.length >= 3 && (pn.indexOf(nm) !== -1 || nm.indexOf(pn) !== -1);
  });
}

/** 첫 프로젝트 목록 — 2026-11-26 메일·팀 시트에서 읽은 값 */
function npiSeedProjects_() {
  // [법인, 제품군, 프로젝트명, 모델코드, 자재코드, 과제번호, 등급, 단계, 출시목표, 초도생산, 수량, 생산처, 스펙, 담당, 찾는 말, CFT메일, 다음 할 일, 체크(plan,supply,fob,sys,ltm,mpa,first)]
  const S = [
    ['TH', '청정기', '위너2 태국향', 'AP-3525I_WT', '114413', '', 'D', 6, '2027-01-05', '2026-11-27', '제품 304 + 더미 102', '유구', '35평 1등급 청정기, 자이언트 대체', '하연실', '위너2,AP-3525I', '', '12/2 출하 → ETD 12/4 · ETA 12/13 확인', 'O,O,O,O,O,O,'],
    ['TH', '정수기', '얼음 스탠다드 1.1kg 태국향', 'CHPI-7410N', '', '', 'D', 1, '2027-05', '', '', '유구', '기존 AIS 0.75kg + 1.1kg 추가', '김선인', '얼음 스탠다드,얼음스탠다드,CHPI-7410N', '', '초도 판매계획 법인 요청 (장납기 M-2 = 27.3)', ',,,,,,'],
    ['TH', '제습기', '인버터 제습기 23L 태국향', 'AD-2325C', '4101465', '', 'D', 8, '2026-09', '', '', '', '23L 제습량, 베이지', '박상윤', '제습기 23L,AD-2325C', '', '', 'O,O,O,O,O,O,O'],
    ['TH', '정수기', '네오4 태국향 (비렉스 이원화)', 'CHP-264L', '', '', '', 3, '', '2027-09', '', 'Berex MY', '말련 비렉스 생산 이원화: PP 27.2 · 인증 27.8 · 양산 27.9', '김상인(구매)', '네오4,네오플러스,CHP-264L,비렉스,Berex', '', '글로벌구매팀에 27년 태국향 계획 수량 회신', ',,,,,,'],
    ['ID', '청정기', '위너2 인니향', 'AP-3525I', '', '', '', 1, '27 3Q', '', '', '유구', '', '하연실', '위너2,AP-3525I', 'id-winner2-g@coway.com', '킥오프(11/26)에서 개발 등급·출시월 확정값 받기', ',,,,,,'],
    ['ID', '청정기', '챔프 · 매그넘 인니향', 'AP-1924A / AP-2524B', '', '', '', 1, '27 3Q', '', '', '유구', '미주향 챔프/매그넘 파생', '하연실', '챔프,매그넘,AP-1924A,AP-2524B', '', '킥오프 회의록 확인', ',,,,,,'],
    ['VN', '청정기', '넥스트 스톰 베트남향', 'AP-2025A', '', '', 'D', 2, '', '', '', '유구', 'D등급 파생, 스톰 대체', '박주현', '넥스트 스톰,넥스트스톰,NEXT STORM,AP-2025A,AP-1523D', '', '의뢰서 엑셀에서 출시월·FOB 확인', ',,,,,,'],
    ['VN', '청정기', '스퀘어핏 11·24평 베트남향', 'AP-1125G / AP-2425H', '4102399, 4102400, 4102402, 4102403', '', 'D', 3, '2027-05', '', '', '유구', '11평·24평 2종', '이경미', '스퀘어핏,AP-1125G,AP-2425H', '', '초도 판매계획 법인 요청', ',,,,,,'],
    ['VN', '정수기', '워터스탠드 플러스 베트남향', '', '', '', '', 1, '', '', '', '유구', '', '유정희', '워터스탠드 플러스,워터스탠드플러스', '', '킥오프에서 출시 목표월 확인', ',,,,,,'],
    ['MN', '비데', '몽골향 비데 2종', 'BAS45 / BAS46 파생', '', '', '', 1, '2027-06', '2027-03 말', '', '인천', '말련 사양 워터펌프 유지 + 국내 유량, 워터쉴드 적용(필드테스트 후 판단), 말련향 MF필터', '안정수', '비데,BAS45,BAS46', '', 'Living개발1팀 초도양산 일정 회신 대기', ',,,,,,'],
    ['MN', '청정기', '위너2 몽골향', 'AP-3525I', '', '', '', 1, '', '', '', '유구', '운송 해상/철송 점검', '하연실', '위너2,AP-3525I', '', '철송 리드타임 기준값 준비', ',,,,,,'],
    ['TW', '정수기', '얼음 미니 대만향', 'CHPI-7430N', '', 'P26091', '', 3, '2027-05', '', '', '유구', '일본향 동시 개발', '김선인', '얼음 미니,얼음미니,아이스미니,CHPI-7430N', '', '초도 판매계획 요청 (M-2 = 27.3)', ',,,,,,'],
    ['TW', '정수기', '아이콘3 대만향', 'CHP-7220N', '', '', '', 3, '2027-05', '', '', '유구', '일본향 동시 개발', '김선인', '아이콘3,CHP-7220N', '', '정기회의에서 LPP 일정 확인', ',,,,,,'],
    ['TW', '정수기', '스위치 대만향', 'P-2200N', '', '', '', 3, '2027-05', '', '', '파워넷VT', '', '김동규', '스위치,P-2200N', '', '협업 문서에서 일정 확인', ',,,,,,'],
    ['TW', '청정기', '스퀘어핏 11·24평 대만향', 'AP-1125G / AP-2425H', '', '', 'D', 0, '2027-04', '', '', '유구', '에너지 1등급', '이경미', '스퀘어핏,AP-1125G,AP-2425H', '', '출시월 유지 여부 상품기획팀 확인 (M-2 = 27.2)', ',,,,,,'],
    ['TW', '제습청정기', '매스제습청정기 대만향', '', '', '', 'C', 0, '2027-07', '', '', '', '친환경냉매, 에너지 1등급', 'Air상품기획', '매스제습,매스 제습', '', '', ',,,,,,'],
    ['TW', '청정기', '노블2 청정기 대만향', 'AP-2023K', '', '', 'D', 0, '2027-09', '', '', '유구', '에너지 1등급', 'Air상품기획', '노블2,AP-2023K', '', '', ',,,,,,'],
    ['TW', '제습기', '대용량 제습기 23L 대만향', 'AD-2325C', '', '', 'C', 0, '2027-09', '', '', '', '친환경 냉매', 'Air상품기획', '제습기 23L,AD-2325C', '', '', ',,,,,,'],
    ['TW', '비데', '대만향 비데 3종', 'BAS51-A / BAS37-D / BAS40-B 파생', '', '', '', 0, '2027-11', '', '', '인천', '', '한임경 · 강수진', '비데,BAS51,BAS37,BAS40', '', '', ',,,,,,'],
    ['TW', '정수기', '아이콘 프로 대만향', 'CHP-7212N', '', '', '', 0, '2027-11', '', '', '유구', '', '김선인', '아이콘 프로,아이콘프로,CHP-7212N', '', '', ',,,,,,'],
    ['TW', '제습청정기', '노블 제습청정기 대만향', 'APD-1025E', '', '', 'C', 0, '2027-11', '', '', '', '친환경 냉매, 에너지 1등급', 'Air상품기획', '노블제습,노블 제습,APD-1025E', '', '', ',,,,,,'],
    ['TW', '정수기', '인스톨프리 냉온정 대만향', 'CHP-4400N', '', '', '', 0, '2027-12', '', '', '유구', '', '최혜수', '인스톨프리,CHP-4400N', '', '', ',,,,,,']
  ];
  const now = npiNow_();
  return S.map((r, i) => {
    const ck = r[17].split(',');
    return {
      id: 'P' + ('00' + (i + 1)).slice(-3), country: r[0], group: r[1], name: r[2], code: r[3], mat: r[4], pjt: r[5], grade: r[6],
      stage: r[7], stageAt: '', status: r[7] === 8 ? '완료' : '진행', launch: r[8], launchFirst: r[8], launchHist: '', mpa: '', firstProd: r[9], qty: r[10],
      fob: '', factory: r[11], spec: r[12], pm: r[13], alias: r[14], cft: r[15], next: r[16],
      ck_plan: ck[0], ck_supply: ck[1], ck_fob: ck[2], ck_sys: ck[3], ck_ltm: ck[4], ck_mpa: ck[5], ck_first: ck[6],
      memo: '', locked: '', lastNews: '', updatedAt: now
    };
  });
}
