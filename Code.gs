/**
 * ─────────────────────────────────────────────────────────────
 *  2026학년도 2학기 부산대학교 「인공지능과 디지털 사고」 (Prof. 박현숙)
 *  프로젝트 상호평가 시스템 — Google Apps Script 백엔드
 * ─────────────────────────────────────────────────────────────
 *  [설치 순서]
 *  1) 새 구글 스프레드시트 → 확장 프로그램 → Apps Script
 *  2) 이 코드를 Code.gs 에 붙여 넣고 저장
 *  3) 함수 선택 메뉴에서 setupSheets 실행(최초 1회, 권한 승인)
 *     → 설정 / 학생명단 / 학생평가 / 완료현황 / 교수평가 시트가 만들어집니다.
 *  4) 배포 → 새 배포 → 유형: 웹 앱
 *       - 실행 사용자: 나
 *       - 액세스 권한: 모든 사용자
 *     → 발급된 웹 앱 URL 을 index.html 의 API_URL 에 붙여 넣기
 *  5) [설정] 시트에서 분반별 입장 비밀번호를 입력하면 해당 분반 입장이 열립니다.
 *     (비워 두면 입장 불가) 교수자 비밀번호도 같은 시트에서 수정합니다.
 *
 *  ※ 이 파일에는 학생 명단(학번)이 들어 있으므로 GitHub 등 공개 저장소에
 *    올리지 마세요. GitHub Pages 에는 index.html 만 올리면 됩니다.
 *  ※ 코드를 수정한 뒤에는 [배포 관리 → 편집 → 새 버전]으로 다시 배포해야 반영됩니다.
 */

const SH = { SET: '설정', ROSTER: '학생명단', EVAL: '학생평가', DONE: '완료현황', PROF: '교수평가' };
const HEAD = {
  SET:    ['항목', '값', '안내'],
  ROSTER: ['분반', '팀', '학과(전공)', '학번', '성명'],
  EVAL:   ['키', '분반', '평가자학번', '평가자성명', '평가자팀', '유형', '대상', '대상학번', '점수', '잘한 점', '아쉬운 점', '근거', '저장시각'],
  DONE:   ['분반', '학번', '성명', '팀', '완료시각'],
  PROF:   ['키', '분반', '팀', '점수', '피드백', '저장시각']
};
const SECTION_ORDER = ['019분반', '048분반', '049분반', '059분반', 'TEST'];
const PROF_PW_LABEL = '교수자 비밀번호';
const TZ = 'Asia/Seoul';

/* ───────────── 시트 준비 ───────────── */

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('상호평가 시스템')
    .addItem('시트 초기 설정', 'setupSheets')
    .addToUi();
}

function setupSheets() {
  const ss = SpreadsheetApp.getActive();
  Object.keys(HEAD).forEach(function (k) {
    let sh = ss.getSheetByName(SH[k]);
    if (!sh) sh = ss.insertSheet(SH[k]);
    // 머리글은 항상 최신 형식으로 다시 씀(기존 데이터는 유지, 새 열만 추가됨)
    sh.getRange(1, 1, 1, HEAD[k].length).setValues([HEAD[k]])
      .setFontWeight('bold').setBackground('#e6f3ec').setFontColor('#164a39');
    sh.setFrozenRows(1);
    sh.getRange(1, 1, sh.getMaxRows(), HEAD[k].length).setNumberFormat('@');
  });

  const set = ss.getSheetByName(SH.SET);
  if (set.getLastRow() < 2) {
    const rows = [[PROF_PW_LABEL, 'pusan!@#', '교수자 메뉴 로그인 비밀번호 (수정 가능)']];
    SECTION_ORDER.forEach(function (s) {
      rows.push([s + ' 입장 비밀번호', '', '비워 두면 해당 분반 학생은 입장할 수 없습니다']);
    });
    set.getRange(2, 1, rows.length, 3).setValues(rows);
    set.setColumnWidth(1, 190); set.setColumnWidth(2, 160); set.setColumnWidth(3, 340);
    set.getRange(2, 2, rows.length, 1).setBackground('#fff8e6');
  }

  const ro = ss.getSheetByName(SH.ROSTER);
  if (ro.getLastRow() < 2) {
    ro.getRange(2, 1, ROSTER_SEED.length, 5).setValues(ROSTER_SEED);
    ro.setColumnWidth(3, 170);
  }

  ['Sheet1', '시트1'].forEach(function (n) {
    const s = ss.getSheetByName(n);
    if (s && s.getLastRow() === 0 && ss.getSheets().length > 1) ss.deleteSheet(s);
  });
  ss.setActiveSheet(set);
  try { SpreadsheetApp.getUi().alert('초기 설정이 끝났습니다. [설정] 시트에서 분반별 입장 비밀번호를 입력하세요.'); } catch (e) {}
}

/* ───────────── 웹 앱 진입점 ───────────── */

function doGet() {
  return json({ ok: true, data: '상호평가 시스템 서버가 동작 중입니다.' });
}

function doPost(e) {
  try {
    const q = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    const fn = ROUTES[q.action];
    if (!fn) throw new Error('알 수 없는 요청입니다.');
    return json({ ok: true, data: fn(q) });
  } catch (err) {
    return json({ ok: false, error: (err && err.message) || String(err) });
  }
}

const ROUTES = {
  sections:     function () { return { sections: sectionList() }; },
  studentState: studentState,
  saveEval:     saveEval,
  complete:     complete,
  profLogin:    function (q) { authProf(q); return true; },
  profData:     profData,
  saveProf:     saveProf
};

function json(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

/* ───────────── 공통 유틸 ───────────── */

function sheet(name) {
  const sh = SpreadsheetApp.getActive().getSheetByName(name);
  if (!sh) throw new Error('"' + name + '" 시트가 없습니다. 스프레드시트 메뉴에서 [시트 초기 설정]을 실행해 주세요.');
  return sh;
}

function readRows(key) {
  const sh = sheet(SH[key]);
  const n = sh.getLastRow();
  if (n < 2) return [];
  return sh.getRange(2, 1, n - 1, HEAD[key].length).getDisplayValues();
}

function now() { return Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd HH:mm:ss'); }
function clean(s) { return String(s == null ? '' : s).replace(/\s+/g, ''); }
function chars(s) { return clean(s).length; }
function safe(s) { s = String(s == null ? '' : s).trim(); return /^[=+\-@]/.test(s) ? "'" + s : s; }

function normTeam(t) {
  const s = String(t == null ? '' : t).trim();
  const m = s.match(/^(\d+)\s*팀$/);
  return m ? ('0' + parseInt(m[1], 10)).slice(-2) + '팀' : s;
}

function settings() {
  const out = {};
  readRows('SET').forEach(function (r) { if (r[0]) out[r[0].trim()] = String(r[1]).trim(); });
  return out;
}

function roster() {
  let sec = '', team = '';
  const out = [];
  readRows('ROSTER').forEach(function (r) {
    if (r[0].trim()) { if (r[0].trim() !== sec) team = ''; sec = r[0].trim(); }
    if (r[1].trim()) team = normTeam(r[1]);
    const sid = r[3].trim(), name = r[4].trim();
    if (sec && team && sid && name) out.push({ section: sec, team: team, dept: r[2].trim(), sid: sid, name: name });
  });
  return out;
}

function sectionList() {
  const seen = [];
  roster().forEach(function (r) { if (seen.indexOf(r.section) < 0) seen.push(r.section); });
  return seen;
}

function teamSort(a, b) {
  const x = parseInt(a, 10), y = parseInt(b, 10);
  if (!isNaN(x) && !isNaN(y) && x !== y) return x - y;
  return a.localeCompare(b, 'ko');
}

function withLock(fn) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try { return fn(); } finally { lock.releaseLock(); }
}

function writeRow(key, rowIndex, row) {
  const sh = sheet(SH[key]);
  if (rowIndex > sh.getMaxRows()) sh.insertRowsAfter(sh.getMaxRows(), 50);
  const rg = sh.getRange(rowIndex, 1, 1, row.length);
  rg.setNumberFormat('@');
  rg.setValues([row.map(function (v) { return safe(v); })]);
}

/** 첫 열(키) 기준으로 갱신, 없으면 추가 */
function upsert(key, row) {
  return withLock(function () {
    const sh = sheet(SH[key]);
    const n = sh.getLastRow();
    let idx = -1;
    if (n >= 2) {
      const keys = sh.getRange(2, 1, n - 1, 1).getDisplayValues();
      for (let i = 0; i < keys.length; i++) if (keys[i][0] === row[0]) { idx = i + 2; break; }
    }
    writeRow(key, idx > 0 ? idx : n + 1, row);
  });
}

/* ───────────── 인증 ───────────── */

function authStudent(q) {
  const sec = String(q.section || '').trim();
  const st = settings();
  const label = sec + ' 입장 비밀번호';
  if (!(label in st)) throw new Error('분반 정보를 찾을 수 없습니다.');
  const pw = st[label];
  if (!pw) throw new Error(sec + ' 평가가 아직 열리지 않았습니다. 교수자의 안내를 기다려 주세요.');
  if (String(q.sectionPw || '').trim() !== pw) throw new Error('분반 입장 비밀번호가 올바르지 않습니다.');
  const name = clean(q.name), sid = String(q.sid || '').trim();
  const ro = roster().filter(function (r) { return r.section === sec; });
  const me = ro.filter(function (r) { return r.sid === sid && clean(r.name) === name; })[0];
  if (!me) throw new Error('이름 또는 학번(비밀번호)이 명단과 일치하지 않습니다.');
  return { me: me, ro: ro };
}

function authProf(q) {
  const pw = settings()[PROF_PW_LABEL];
  if (!pw) throw new Error('[설정] 시트에 교수자 비밀번호가 없습니다.');
  if (String(q.profPw || '').trim() !== pw) throw new Error('교수자 비밀번호가 올바르지 않습니다.');
}

function doneRecord(me) {
  return readRows('DONE').filter(function (r) { return r[0] === me.section && r[1] === me.sid; })[0] || null;
}

function teamList(ro) {
  const map = {};
  ro.forEach(function (r) { (map[r.team] = map[r.team] || []).push(r.name); });
  return Object.keys(map).sort(teamSort).map(function (t) { return { team: t, members: map[t] }; });
}

/* ───────────── 학생 API ───────────── */

function studentState(q) {
  const a = authStudent(q), me = a.me, ro = a.ro;
  const peer = {}, mate = {};
  readRows('EVAL').forEach(function (r) {
    if (r[1] !== me.section || r[2] !== me.sid) return;
    if (r[5] === '상호') peer[r[6]] = { score: Number(r[8]), good: r[9], bad: r[10], at: r[12] };
    if (r[5] === '팀원') {
      const t = ro.filter(function (x) { return x.sid === r[7]; })[0];
      if (t) mate[t.name] = { score: Number(r[8]), reason: r[11], at: r[12] };
    }
  });
  const d = doneRecord(me);
  return {
    me: { section: me.section, team: me.team, name: me.name, dept: me.dept },
    teams: teamList(ro).filter(function (t) { return t.team !== me.team; }),
    mates: ro.filter(function (r) { return r.team === me.team && r.sid !== me.sid; }).map(function (r) { return r.name; }),
    peer: peer, mate: mate,
    done: d ? { at: d[4] } : null
  };
}

function checkScore(v) {
  const n = Number(v);
  if (!(n >= 1 && n <= 5 && Math.floor(n) === n)) throw new Error('점수는 1~5점 중에서 선택해 주세요.');
  return n;
}

function saveEval(q) {
  const a = authStudent(q), me = a.me, ro = a.ro;
  if (doneRecord(me)) throw new Error('이미 최종 제출을 완료하여 수정할 수 없습니다.');
  const score = checkScore(q.score);
  const at = now();
  let row;
  if (q.kind === 'peer') {
    const team = String(q.target || '').trim();
    if (team === me.team) throw new Error('본인 팀은 평가할 수 없습니다.');
    if (!ro.some(function (r) { return r.team === team; })) throw new Error('존재하지 않는 팀입니다.');
    const good = String(q.good || '').trim(), bad = String(q.bad || '').trim();
    if (chars(good) < 10 || chars(bad) < 10) throw new Error('잘한 점과 아쉬운 점은 각각 공백 제외 10자 이상 입력해 주세요.');
    row = [me.section + '|' + me.sid + '|상호|' + team, me.section, me.sid, me.name, me.team, '상호', team, '', score, good, bad, '', at];
  } else if (q.kind === 'mate') {
    const t = ro.filter(function (r) { return r.team === me.team && r.sid !== me.sid && r.name === String(q.target || ''); })[0];
    if (!t) throw new Error('평가할 수 없는 팀원입니다.');
    const reason = String(q.reason || '').trim();
    if (!reason) throw new Error('점수를 부여한 이유(근거)를 입력해 주세요.');
    row = [me.section + '|' + me.sid + '|팀원|' + t.sid, me.section, me.sid, me.name, me.team, '팀원', t.name, t.sid, score, '', '', reason, at];
  } else {
    throw new Error('평가 유형이 올바르지 않습니다.');
  }
  upsert('EVAL', row);
  return { at: at };
}

function complete(q) {
  const a = authStudent(q), me = a.me, ro = a.ro;
  return withLock(function () {
    if (doneRecord(me)) throw new Error('이미 최종 제출을 완료했습니다.');
    const peers = {}, mates = {};
    readRows('EVAL').forEach(function (r) {
      if (r[1] !== me.section || r[2] !== me.sid) return;
      if (r[5] === '상호') peers[r[6]] = 1;
      if (r[5] === '팀원') mates[r[7]] = 1;
    });
    const remTeams = teamList(ro).map(function (t) { return t.team; })
      .filter(function (t) { return t !== me.team && !peers[t]; });
    const remMates = ro.filter(function (r) { return r.team === me.team && r.sid !== me.sid && !mates[r.sid]; })
      .map(function (r) { return r.name; });
    if (remTeams.length || remMates.length) {
      throw new Error('아직 평가하지 않은 항목이 있습니다. ' +
        (remTeams.length ? '팀: ' + remTeams.join(', ') + ' ' : '') +
        (remMates.length ? '팀원: ' + remMates.join(', ') : ''));
    }
    const at = now();
    writeRow('DONE', sheet(SH.DONE).getLastRow() + 1, [me.section, me.sid, me.name, me.team, at]);
    return { at: at };
  });
}

/* ───────────── 교수자 API ───────────── */

function profData(q) {
  authProf(q);
  const st = settings();
  const secs = sectionList();
  return {
    sections: secs.map(function (s) { return { name: s, open: !!st[s + ' 입장 비밀번호'] }; }),
    roster: roster(),
    evals: readRows('EVAL').map(function (r) {
      return { section: r[1], sid: r[2], name: r[3], team: r[4], type: r[5], target: r[6], targetSid: r[7],
               score: Number(r[8]), good: r[9], bad: r[10], reason: r[11], at: r[12] };
    }),
    done: readRows('DONE').map(function (r) {
      return { section: r[0], sid: r[1], name: r[2], team: r[3], at: r[4] };
    }),
    prof: readRows('PROF').map(function (r) {
      return { section: r[1], team: r[2], score: Number(r[3]), feedback: r[4], at: r[5] };
    })
  };
}

function saveProf(q) {
  authProf(q);
  const sec = String(q.section || '').trim(), team = String(q.team || '').trim();
  if (!roster().some(function (r) { return r.section === sec && r.team === team; })) throw new Error('존재하지 않는 팀입니다.');
  const score = checkScore(q.score);
  const at = now();
  upsert('PROF', [sec + '|' + team, sec, team, score, String(q.feedback || '').trim(), at]);
  return { at: at };
}

/* ───────────── 학생 명단 (최초 설정 시 [학생명단] 시트에 입력됨) ─────────────
 *  설정 이후에는 [학생명단] 시트를 직접 수정하면 바로 반영됩니다. */
const ROSTER_SEED = [
  ["019분반", "01팀", "철학과", "202604144", "석예림"],
  ["019분반", "01팀", "철학과", "202604155", "임효린"],
  ["019분반", "01팀", "철학과", "202604157", "정채현"],
  ["019분반", "01팀", "철학과", "202604160", "천나영"],
  ["019분반", "02팀", "한문학과", "202603149", "이유림"],
  ["019분반", "02팀", "일어일문학과", "202601190", "이정은"],
  ["019분반", "02팀", "한문학과", "202603155", "천세호"],
  ["019분반", "03팀", "영어영문학과", "202602123", "백가윤"],
  ["019분반", "03팀", "중어중문학과", "202601150", "손연우"],
  ["019분반", "03팀", "불어불문학과", "202602168", "서가현"],
  ["019분반", "03팀", "행정학과", "202605131", "임미주"],
  ["019분반", "04팀", "독어독문학과", "202502195", "김유민"],
  ["019분반", "04팀", "독어독문학과", "202602188", "김지우"],
  ["019분반", "04팀", "독어독문학과", "202602192", "박예림"],
  ["019분반", "04팀", "독어독문학과", "202602203", "이윤호"],
  ["019분반", "05팀", "심리학과", "202606145", "김려원"],
  ["019분반", "05팀", "미디어커뮤니케이션학과", "202606251", "조성민"],
  ["019분반", "05팀", "미디어커뮤니케이션학과", "202606254", "최유승"],
  ["019분반", "06팀", "영어영문학과", "202602103", "구범진"],
  ["019분반", "06팀", "철학과", "202604137", "김준범"],
  ["019분반", "06팀", "일어일문학과", "202601177", "김현윤"],
  ["019분반", "07팀", "심리학과", "202606152", "김채희"],
  ["019분반", "07팀", "철학과", "202604142", "박태환"],
  ["019분반", "07팀", "행정학과", "202605119", "안선종"],
  ["019분반", "07팀", "영어영문학과", "202602214", "코체토바나타리아"],
  ["019분반", "08팀", "일반사회교육과", "202635103", "김찬민"],
  ["019분반", "08팀", "중어중문학과", "202601152", "육이진"],
  ["019분반", "08팀", "일반사회교육과", "202635115", "정연우"],
  ["019분반", "09팀", "미디어커뮤니케이션학과", "202606227", "김소영"],
  ["019분반", "09팀", "사학과", "202004117", "류승아"],
  ["019분반", "09팀", "특수교육과", "202634141", "문지영"],
  ["019분반", "10팀", "미디어커뮤니케이션학과", "202606233", "문지후"],
  ["019분반", "10팀", "사회학과", "202606130", "이윤하"],
  ["019분반", "10팀", "미디어커뮤니케이션학과", "202606245", "이주현"],
  ["019분반", "11팀", "사회학과", "202606109", "김예솔"],
  ["019분반", "11팀", "교육학과", "202634114", "조재희"],
  ["019분반", "11팀", "심리학과", "202606182", "최수연"],
  ["019분반", "11팀", "미디어커뮤니케이션학과", "202606256", "하민송"],
  ["048분반", "01팀", "미생물학과", "202613308", "김보민"],
  ["048분반", "01팀", "스마트시티전공", "202628313", "김지민"],
  ["048분반", "01팀", "스마트시티전공", "202628318", "박승욱"],
  ["048분반", "01팀", "화학과", "202612547", "이용은"],
  ["048분반", "02팀", "화학과", "202612532", "양지영"],
  ["048분반", "02팀", "화학과", "202612529", "서현택"],
  ["048분반", "02팀", "미생물학과", "202613323", "이도경"],
  ["048분반", "02팀", "분자생물학과", "202113544", "하종민"],
  ["048분반", "03팀", "화학교육과", "202638317", "최정훈"],
  ["048분반", "03팀", "화학교육과", "202638308", "안필영"],
  ["048분반", "03팀", "대기환경과학과", "202614309", "김연재"],
  ["048분반", "03팀", "대기환경과학과", "202614336", "정재은"],
  ["048분반", "04팀", "화학과", "202612535", "윤금비"],
  ["048분반", "04팀", "건축학과", "202626106", "김민서"],
  ["048분반", "04팀", "조선·해양공학과", "202329522", "임영재"],
  ["048분반", "04팀", "사회기반시스템공학과", "202625138", "유성원"],
  ["048분반", "05팀", "건축학과", "202626107", "김민서"],
  ["048분반", "05팀", "스마트시티전공", "202628323", "양정빈"],
  ["048분반", "05팀", "정보컴퓨터공학부", "202655315", "김정엽"],
  ["049분반", "01팀", "화공생명공학과", "202622704", "김민지"],
  ["049분반", "01팀", "약학부", "202651115", "남나연"],
  ["049분반", "01팀", "화공생명공학과", "202622738", "장채린"],
  ["049분반", "01팀", "기계공학부", "202621335", "정지윤"],
  ["049분반", "02팀", "기계공학부", "202621238", "안보현"],
  ["049분반", "02팀", "기계공학부", "202621240", "안태영"],
  ["049분반", "02팀", "기계공학부", "202621247", "유현준"],
  ["049분반", "02팀", "기계공학부", "202621359", "최영재"],
  ["049분반", "03팀", "생명과학과", "202613101", "고민주"],
  ["049분반", "03팀", "화학과", "202612513", "김유진"],
  ["049분반", "03팀", "화학과", "202612523", "박경훈"],
  ["049분반", "03팀", "화학과", "202612540", "이상훈"],
  ["049분반", "04팀", "해양학과", "202614510", "김태희"],
  ["049분반", "04팀", "약학부", "202651140", "이현서"],
  ["049분반", "04팀", "약학부", "202651147", "정예은"],
  ["049분반", "04팀", "생명과학과", "202613145", "최수혁"],
  ["049분반", "05팀", "약학부", "202651131", "옥세진"],
  ["049분반", "05팀", "약학부", "202651150", "정현재"],
  ["049분반", "05팀", "약학부", "202651159", "최연우"],
  ["049분반", "06팀", "기계공학부", "202621242", "옥유준"],
  ["049분반", "06팀", "기계공학부", "202621256", "이동성"],
  ["049분반", "06팀", "기계공학부", "202621282", "이주현"],
  ["049분반", "06팀", "기계공학부", "202621356", "최민준"],
  ["049분반", "07팀", "화학과", "202612509", "김민성"],
  ["049분반", "07팀", "화공생명공학과", "202622713", "김혜연"],
  ["049분반", "07팀", "기계공학부", "202621188", "노동민"],
  ["049분반", "07팀", "기계공학부", "202621224", "서다현"],
  ["049분반", "08팀", "통계학과", "202611521", "서수빈"],
  ["049분반", "08팀", "물리학과", "202612136", "송나율"],
  ["049분반", "08팀", "기계공학부", "202621329", "정우진"],
  ["049분반", "08팀", "물리학과", "202612139", "신재현"],
  ["049분반", "09팀", "해양학과", "202614522", "이재준"],
  ["049분반", "09팀", "첨단모빌리티자율전공", "202628292", "이한희"],
  ["049분반", "09팀", "해양학과", "202614530", "제인규"],
  ["049분반", "09팀", "미생물학과", "202613344", "황혜림"],
  ["059분반", "01팀", "기계공학부", "202621167", "김지수"],
  ["059분반", "01팀", "기계공학부", "202621175", "김태완"],
  ["059분반", "01팀", "기계공학부", "202621227", "서찬민"],
  ["059분반", "01팀", "첨단모빌리티자율전공", "202628301", "정창현"],
  ["059분반", "02팀", "조선·해양공학과", "202629108", "김나현"],
  ["059분반", "02팀", "조선·해양공학과", "202629146", "이건우"],
  ["059분반", "02팀", "조선·해양공학과", "202629150", "이병헌"],
  ["059분반", "03팀", "환경공학과", "202622516", "박승현"],
  ["059분반", "03팀", "환경공학과", "202622526", "이동욱"],
  ["059분반", "03팀", "환경공학과", "202622539", "한금비"],
  ["059분반", "04팀", "기계공학부", "202621108", "강순후"],
  ["059분반", "04팀", "지질환경과학과", "202614103", "김나영"],
  ["059분반", "04팀", "정보컴퓨터공학부", "202355550", "신효빈"],
  ["059분반", "04팀", "지질환경과학과", "202614126", "이지오"],
  ["059분반", "05팀", "생물교육과", "202638503", "김세은"],
  ["059분반", "05팀", "지질환경과학과", "202614143", "나와라트네 무디얀세 구와니"],
  ["059분반", "05팀", "생물교육과", "202638519", "황인경"],
  ["059분반", "06팀", "화학과", "202612545", "이승철"],
  ["059분반", "06팀", "화학과", "202612565", "최예준"],
  ["059분반", "06팀", "화학과", "202612517", "김채현"],
  ["059분반", "06팀", "IT응용공학과", "202645830", "산 쉬안하오"],
  ["059분반", "07팀", "전기전자공학부", "202424383", "공민귀"],
  ["059분반", "07팀", "환경공학과", "202622508", "김예담"],
  ["059분반", "07팀", "고분자공학과", "202522149", "채성모"],
  ["059분반", "08팀", "환경공학과", "202622543", "바이 춘위"],
  ["059분반", "08팀", "물리학과", "202612160", "한가호"],
  ["059분반", "08팀", "기계공학부", "202521279", "이기백"],
  ["059분반", "08팀", "나노에너지공학과", "201710144", "황상욱"],
  ["059분반", "09팀", "정보컴퓨터공학부", "202655309", "김민서"],
  ["059분반", "09팀", "물리학과", "202612112", "김정진"],
  ["059분반", "09팀", "기계공학부", "202621216", "박태영"],
  ["059분반", "09팀", "자유전공학부", "202670222", "이재우"],
  ["059분반", "10팀", "기계공학부", "202621279", "이재희"],
  ["059분반", "10팀", "기계공학부", "202621347", "조준혁"],
  ["059분반", "10팀", "수학과", "202611143", "하태민"],
  ["TEST", "01팀", "기계공학부", "202600001", "김길동"],
  ["TEST", "01팀", "기계공학부", "202600002", "홍길동"],
  ["TEST", "01팀", "기계공학부", "202600003", "박길동"],
  ["TEST", "02팀", "조선·해양공학과", "202600004", "최순이"],
  ["TEST", "02팀", "조선·해양공학과", "202600005", "박순이"],
  ["TEST", "02팀", "조선·해양공학과", "202600006", "이순이"]
];
