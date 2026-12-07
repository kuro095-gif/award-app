/**
 * 수상 관리 서버 (Google Apps Script)
 *
 * 처음 한 번: 편집기 위쪽에서 setup 함수를 골라 [실행] → 권한 허용.
 * 스크립트 속성(프로젝트 설정 → 스크립트 속성)
 *   ADMIN_PIN          관리자 PIN (직접 넣기)
 *   ANTHROPIC_API_KEY  2단계에서 추천서 초안용 (직접 넣기)
 *   나머지(SPREADSHEET_ID, TEMPLATE_FOLDER_ID, TOKEN_SECRET)는 setup이 만든다.
 */

const TOKEN_HOURS = 12;
const MAX_FAILS = 5;
const LOCK_SECONDS = 600;

const SHEETS = {
  교사: ['ID', '이름', '확인값', '메모', '등록일'],
  상: ['ID', '상이름', '유형', '취지', '상장양식ID', '상장양식이름', '추천서양식ID', '추천서양식이름', '사용', '순서', '수정일', '신청중', '수상일자'],
  신청: ['ID', '상ID', '상이름', '유형', '학번', '학년', '반', '번호', '성명', '교사메모', '추천내용', '신청교사', '상태', '신청일', '수정일', '반려사유', '서명본'],
  회차: ['ID', '이름', '올린날', '건수', '올린사람'],
  학생: ['학번', '학년', '반', '번호', '성명', '학과', '생년월일', '올린날'],
  수상대장: ['회차ID', '학년', '반', '번호', '성명', '학과', '수상명', '등급', '상장번호', '수상일자', '수여기관', '결재상태', '비고'],
};

const AWARD_TYPES = ['추천형', '실적형', '대장형'];

const CLAUDE_MODEL = 'claude-opus-5-5';
const CLAUDE_EFFORT = 'low'; // 문장이 아쉬우면 'medium'으로
const DRAFTS_PER_HOUR = 40; // 선생님 한 분이 한 시간에 쓸 수 있는 초안 수

/* ───────────── 처음 설정 ───────────── */

function setup() {
  const props = PropertiesService.getScriptProperties();
  if (!props.getProperty('ADMIN_PIN')) {
    throw new Error('먼저 프로젝트 설정 → 스크립트 속성에 ADMIN_PIN(관리자 PIN)을 넣어 주세요.');
  }
  if (!props.getProperty('TOKEN_SECRET')) {
    props.setProperty('TOKEN_SECRET', Utilities.getUuid() + Utilities.getUuid());
  }
  let ssId = props.getProperty('SPREADSHEET_ID');
  if (!ssId) {
    ssId = SpreadsheetApp.create('수상관리 데이터').getId();
    props.setProperty('SPREADSHEET_ID', ssId);
  }
  const ss = SpreadsheetApp.openById(ssId);
  Object.keys(SHEETS).forEach(function (name) {
    let sh = ss.getSheetByName(name);
    if (!sh) sh = ss.insertSheet(name);
    // 모든 칸을 글자로 둔다 (ID·상장번호·날짜가 숫자나 날짜로 바뀌지 않게)
    sh.getRange(1, 1, sh.getMaxRows(), SHEETS[name].length).setNumberFormat('@');
    sh.getRange(1, 1, 1, SHEETS[name].length).setValues([SHEETS[name]]).setFontWeight('bold');
    sh.setFrozenRows(1);
  });
  const blank = ss.getSheetByName('Sheet1') || ss.getSheetByName('시트1');
  if (blank && ss.getSheets().length > 1) ss.deleteSheet(blank);

  if (!props.getProperty('TEMPLATE_FOLDER_ID')) {
    props.setProperty('TEMPLATE_FOLDER_ID', DriveApp.createFolder('수상관리 양식').getId());
  }
  Logger.log('준비 완료. 데이터: ' + ss.getUrl());
}

/**
 * 편집기에서 한 번 실행: 외부 접속 권한을 허용하고 Claude API 키가 동작하는지 확인한다.
 * 실행 로그에 초안이 나오면 성공.
 */
function testClaude() {
  const awards = readTable_('상');
  const award = awards.filter(function (a) { return a.유형 === '추천형'; })[0] || awards[0];
  if (!award) throw new Error('상 관리에서 상을 하나 이상 추가한 뒤 실행해 주세요.');
  const res = draftRecommendation_({ awardId: award.ID, memo: '1학기 개근, 학급 환경부장으로 매일 분리수거 정리' }, { role: 'admin', name: '시험' });
  CacheService.getScriptCache().remove('draft:시험');
  Logger.log('성공! Claude 초안:\n' + res.text);
}

/* ───────────── 요청 처리 ───────────── */

function doGet() {
  return json_({ ok: true, data: '수상 관리 서버가 동작 중입니다.' });
}

function doPost(e) {
  try {
    const req = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    const action = ACTIONS[req.action];
    if (!action) throw new Error('알 수 없는 요청입니다.');
    const me = action.role === 'public' ? null : checkToken_(req.token, action.role);
    return json_({ ok: true, data: action.run(req, me) });
  } catch (err) {
    return json_({ ok: false, error: String((err && err.message) || err) });
  }
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

const ACTIONS = {
  login: { role: 'public', run: login_ },
  bootstrap: { role: 'any', run: bootstrap_ },
  getTemplate: { role: 'any', run: getTemplate_ },
  getLedger: { role: 'any', run: getLedger_ },

  listTeachers: { role: 'admin', run: listTeachers_ },
  saveTeachers: { role: 'admin', run: saveTeachers_ },
  deleteTeacher: { role: 'admin', run: deleteTeacher_ },

  saveAward: { role: 'admin', run: saveAward_ },
  deleteAward: { role: 'admin', run: deleteAward_ },
  uploadTemplate: { role: 'admin', run: uploadTemplate_ },
  removeTemplate: { role: 'admin', run: removeTemplate_ },

  listStudents: { role: 'any', run: listStudents_ },
  rosterSummary: { role: 'admin', run: rosterSummary_ },
  uploadRoster: { role: 'admin', run: uploadRoster_ },

  listApplications: { role: 'any', run: listApplications_ },
  saveApplication: { role: 'any', run: saveApplication_ },
  deleteApplication: { role: 'any', run: deleteApplication_ },
  draftRecommendation: { role: 'any', run: draftRecommendation_ },
  printApplications: { role: 'any', run: printApplications_ },
  setApplicationStatus: { role: 'admin', run: setApplicationStatus_ },
  setSigned: { role: 'admin', run: setSigned_ },

  uploadLedger: { role: 'admin', run: uploadLedger_ },
  deleteBatch: { role: 'admin', run: deleteBatch_ },
};

/* ───────────── 로그인 ───────────── */

function login_(req) {
  const props = PropertiesService.getScriptProperties();
  if (req.mode === 'admin') {
    guardFails_('admin');
    const pin = props.getProperty('ADMIN_PIN');
    if (!pin || String(req.pin || '') !== pin) {
      addFail_('admin');
      throw new Error('PIN이 맞지 않습니다.');
    }
    clearFails_('admin');
    return { token: makeToken_('admin', '관리자'), role: 'admin', name: '관리자' };
  }
  const name = cleanName_(req.name);
  const last4 = String(req.last4 || '').replace(/\D/g, '');
  if (!name || last4.length !== 4) throw new Error('이름과 휴대폰 뒤 4자리를 넣어 주세요.');
  const key = 't:' + name;
  guardFails_(key);
  const hash = teacherHash_(name, last4);
  const found = readTable_('교사').some(function (t) { return t.이름 === name && t.확인값 === hash; });
  if (!found) {
    addFail_(key);
    throw new Error('등록된 선생님이 아니거나 번호가 맞지 않습니다. 수상 담당자에게 문의해 주세요.');
  }
  clearFails_(key);
  return { token: makeToken_('teacher', name), role: 'teacher', name: name };
}

function guardFails_(key) {
  const n = Number(CacheService.getScriptCache().get('fail:' + key) || 0);
  if (n >= MAX_FAILS) throw new Error('여러 번 틀려서 잠시 잠겼습니다. 10분 뒤 다시 시도해 주세요.');
}
function addFail_(key) {
  const cache = CacheService.getScriptCache();
  const n = Number(cache.get('fail:' + key) || 0) + 1;
  cache.put('fail:' + key, String(n), LOCK_SECONDS);
}
function clearFails_(key) {
  CacheService.getScriptCache().remove('fail:' + key);
}

function teacherHash_(name, last4) {
  const secret = PropertiesService.getScriptProperties().getProperty('TOKEN_SECRET');
  const bytes = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, secret + '|' + name + '|' + last4, Utilities.Charset.UTF_8);
  return bytes.map(function (b) { return ('0' + (b & 0xff).toString(16)).slice(-2); }).join('');
}

function cleanName_(s) {
  return String(s || '').replace(/\s+/g, '');
}

function makeToken_(role, name) {
  const body = Utilities.base64EncodeWebSafe(JSON.stringify({ r: role, n: name, e: Date.now() + TOKEN_HOURS * 3600e3 }), Utilities.Charset.UTF_8);
  return body + '.' + sign_(body);
}

function sign_(body) {
  const secret = PropertiesService.getScriptProperties().getProperty('TOKEN_SECRET');
  return Utilities.base64EncodeWebSafe(Utilities.computeHmacSha256Signature(body, secret));
}

function checkToken_(token, need) {
  const parts = String(token || '').split('.');
  if (parts.length !== 2 || sign_(parts[0]) !== parts[1]) throw new Error('다시 로그인해 주세요.');
  const p = JSON.parse(Utilities.newBlob(Utilities.base64DecodeWebSafe(parts[0])).getDataAsString('UTF-8'));
  if (Date.now() > p.e) throw new Error('로그인 시간이 지났습니다. 다시 로그인해 주세요.');
  if (need === 'admin' && p.r !== 'admin') throw new Error('관리자만 할 수 있습니다.');
  if (p.r === 'teacher' && !readTable_('교사').some(function (t) { return t.이름 === p.n; })) {
    throw new Error('명단에서 빠진 계정입니다. 수상 담당자에게 문의해 주세요.');
  }
  return { role: p.r, name: p.n };
}

/* ───────────── 시트 도우미 ───────────── */

function sheet_(name) {
  const id = PropertiesService.getScriptProperties().getProperty('SPREADSHEET_ID');
  if (!id) throw new Error('서버 설정이 끝나지 않았습니다. (setup 실행 필요)');
  const ss = SpreadsheetApp.openById(id);
  let sh = ss.getSheetByName(name);
  if (!sh) {
    // 새 기능으로 생긴 시트는 처음 쓸 때 만든다 (setup을 다시 돌리지 않아도 됨)
    if (!SHEETS[name]) throw new Error(name + ' 시트가 없습니다.');
    sh = ss.insertSheet(name);
    sh.getRange(1, 1, sh.getMaxRows(), SHEETS[name].length).setNumberFormat('@');
    sh.getRange(1, 1, 1, SHEETS[name].length).setValues([SHEETS[name]]).setFontWeight('bold');
    sh.setFrozenRows(1);
  } else if (SHEETS[name]) {
    // 새 칸이 생겼으면 머리글을 맞춘다
    const head = SHEETS[name];
    const cur = sh.getRange(1, 1, 1, head.length).getValues()[0];
    if (cur.join('|') !== head.join('|')) {
      sh.getRange(1, 1, sh.getMaxRows(), head.length).setNumberFormat('@');
      sh.getRange(1, 1, 1, head.length).setValues([head]).setFontWeight('bold');
    }
  }
  return sh;
}

function readTable_(name) {
  const sh = sheet_(name);
  const head = SHEETS[name];
  const n = sh.getLastRow() - 1;
  if (n < 1) return [];
  return sh.getRange(2, 1, n, head.length).getValues().map(function (r) {
    const o = {};
    head.forEach(function (h, i) { o[h] = r[i] instanceof Date ? fmtDate_(r[i]) : r[i]; });
    return o;
  });
}

function writeTable_(name, rows) {
  const sh = sheet_(name);
  const head = SHEETS[name];
  const old = sh.getLastRow() - 1;
  // 나중에 늘어난 칸이 있으면 1행 제목도 맞춘다
  const title = sh.getRange(1, 1, 1, head.length);
  if (title.getValues()[0].join('|') !== head.join('|')) title.setValues([head]).setFontWeight('bold');
  if (old > 0) sh.getRange(2, 1, old, head.length).clearContent();
  if (rows.length) sh.getRange(2, 1, rows.length, head.length).setNumberFormat('@').setValues(rows.map(function (o) {
    return head.map(function (h) { return o[h] === undefined ? '' : o[h]; });
  }));
}

function appendRows_(name, rows) {
  if (!rows.length) return;
  const sh = sheet_(name);
  const head = SHEETS[name];
  const range = sh.getRange(sh.getLastRow() + 1, 1, rows.length, head.length);
  range.setNumberFormat('@');
  range.setValues(rows.map(function (o) {
    return head.map(function (h) { return o[h] === undefined ? '' : o[h]; });
  }));
}

function withLock_(fn) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try { return fn(); } finally { lock.releaseLock(); }
}

function fmtDate_(d) {
  return Utilities.formatDate(d, Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm');
}
function now_() { return fmtDate_(new Date()); }
function newId_() { return Utilities.getUuid().slice(0, 8); }

/* ───────────── 공통 ───────────── */

function bootstrap_(req, me) {
  return { me: me, awards: listAwards_(), batches: listBatches_() };
}

function listAwards_() {
  return readTable_('상').map(function (a) {
    return {
      id: a.ID, name: a.상이름, type: a.유형, purpose: a.취지,
      certFile: a.상장양식ID ? a.상장양식이름 : '', recFile: a.추천서양식ID ? a.추천서양식이름 : '',
      active: a.사용 !== 'N', order: Number(a.순서) || 0, updated: a.수정일,
      open: a.신청중 === 'Y' && a.유형 !== '대장형',
      awardDate: a.수상일자 || '',
    };
  }).sort(function (x, y) { return x.order - y.order || String(x.name).localeCompare(String(y.name)); });
}

function listBatches_() {
  return readTable_('회차').map(function (b) {
    return { id: b.ID, name: b.이름, uploaded: b.올린날, count: Number(b.건수) || 0 };
  }).reverse();
}

/* ───────────── 학생 명렬표 ───────────── */

/** 학생 찾기용 목록 (생년월일은 보내지 않는다) */
function listStudents_() {
  return readTable_('학생').map(function (r) {
    return { no: r.학번, grade: Number(r.학년), cls: Number(r.반), num: Number(r.번호), name: r.성명, dept: r.학과 };
  });
}

function rosterSummary_() {
  const map = {};
  readTable_('학생').forEach(function (r) {
    const k = r.학년 + '-' + r.반;
    if (!map[k]) map[k] = { grade: Number(r.학년), cls: Number(r.반), dept: r.학과, count: 0, uploaded: r.올린날 };
    map[k].count++;
  });
  return Object.keys(map).map(function (k) { return map[k]; })
    .sort(function (a, b) { return a.grade - b.grade || a.cls - b.cls; });
}

/**
 * req.classes: [{grade, cls, dept, students: [{num, name, birth}]}]
 * 올린 반은 통째로 바꾸고, 다른 반은 그대로 둔다. req.replaceAll이면 모두 지우고 새로 넣는다.
 */
function uploadRoster_(req) {
  const classes = req.classes || [];
  if (!classes.length) throw new Error('올릴 반이 없습니다.');
  return withLock_(function () {
    const keyOf = function (g, c) { return g + '-' + c; };
    const incoming = {};
    classes.forEach(function (c) { incoming[keyOf(Number(c.grade), Number(c.cls))] = true; });
    const keep = req.replaceAll ? [] : readTable_('학생').filter(function (r) {
      return !incoming[keyOf(Number(r.학년), Number(r.반))];
    });
    const now = now_();
    classes.forEach(function (c) {
      const g = Number(c.grade), cl = Number(c.cls);
      if (!(g >= 1 && g <= 3) || !(cl >= 1 && cl <= 20)) throw new Error('학년·반을 알 수 없는 파일이 있습니다.');
      (c.students || []).forEach(function (st) {
        const num = Number(st.num);
        if (!num || !st.name) return;
        keep.push({
          학번: String(g) + String(cl) + ('0' + num).slice(-2), 학년: g, 반: cl, 번호: num,
          성명: String(st.name).trim(), 학과: String(c.dept || ''), 생년월일: String(st.birth || ''), 올린날: now,
        });
      });
    });
    keep.sort(function (a, b) { return a.학년 - b.학년 || a.반 - b.반 || a.번호 - b.번호; });
    writeTable_('학생', keep);
    return rosterSummary_();
  });
}

/* ───────────── 추천 신청 ───────────── */

function appOut_(r) {
  return {
    id: r.ID, awardId: r.상ID, award: r.상이름, type: r.유형,
    no: r.학번, grade: Number(r.학년), cls: Number(r.반), num: Number(r.번호), name: r.성명,
    memo: r.교사메모, content: r.추천내용, teacher: r.신청교사, status: r.상태 || '신청',
    created: r.신청일, updated: r.수정일, reason: r.반려사유 || '', signed: r.서명본 === 'Y',
  };
}

/** 선생님은 자기 신청만, 관리자는 전부 */
function listApplications_(req, me) {
  return readTable_('신청')
    .filter(function (r) { return me.role === 'admin' || r.신청교사 === me.name; })
    .map(appOut_);
}

function canTouch_(row, me) {
  if (me.role === 'admin') return;
  if (row.신청교사 !== me.name) throw new Error('다른 선생님의 신청입니다.');
  if ((row.상태 || '신청') !== '신청') throw new Error('이미 처리된 신청은 고치거나 지울 수 없습니다. 수상 담당자에게 문의해 주세요.');
}

function saveApplication_(req, me) {
  const a = req.app || {};
  return withLock_(function () {
    const award = readTable_('상').filter(function (x) { return x.ID === a.awardId; })[0];
    if (!award) throw new Error('없는 상입니다.');
    if (award.유형 === '대장형') throw new Error('이 상은 신청을 받지 않습니다.');
    if (me.role !== 'admin' && award.신청중 !== 'Y') throw new Error('지금은 이 상의 신청 기간이 아닙니다.');
    const st = readTable_('학생').filter(function (x) { return x.학번 === String(a.studentNo); })[0];
    if (!st) throw new Error('명렬표에 없는 학생입니다.');
    const memo = String(a.memo || '').trim().slice(0, 3000);
    const content = String(a.content || '').trim().slice(0, 3000);
    if (award.유형 === '추천형' && !content) throw new Error('추천 내용을 써 주세요.');
    if (award.유형 === '실적형' && !memo) throw new Error('실적 내용을 써 주세요.');

    const rows = readTable_('신청');
    let row = null;
    if (a.id) {
      row = rows.filter(function (r) { return r.ID === a.id; })[0];
      if (!row) throw new Error('없는 신청입니다. 새로고침해 주세요.');
      canTouch_(row, me);
    }
    const dup = rows.filter(function (r) { return r.상ID === award.ID && r.학번 === st.학번 && r !== row; })[0];
    if (dup) throw new Error(st.성명 + ' 학생은 이미 ' + dup.신청교사 + ' 선생님이 ' + award.상이름 + '에 신청했습니다.');
    if (!row) {
      row = { ID: newId_(), 신청교사: me.name, 상태: '신청', 신청일: now_() };
      rows.push(row);
    }
    row.상ID = award.ID; row.상이름 = award.상이름; row.유형 = award.유형;
    row.학번 = st.학번; row.학년 = st.학년; row.반 = st.반; row.번호 = st.번호; row.성명 = st.성명;
    row.교사메모 = memo; row.추천내용 = content; row.수정일 = now_();
    // 관리자는 다른 선생님 이름으로 신청을 넣을 수 있다
    if (me.role === 'admin' && a.teacher !== undefined) row.신청교사 = cleanName_(a.teacher) || '관리자';
    writeTable_('신청', rows);
    return appOut_(row);
  });
}

function deleteApplication_(req, me) {
  return withLock_(function () {
    const rows = readTable_('신청');
    const row = rows.filter(function (r) { return r.ID === req.id; })[0];
    if (!row) throw new Error('없는 신청입니다.');
    canTouch_(row, me);
    writeTable_('신청', rows.filter(function (r) { return r !== row; }));
    return { ok: true };
  });
}

/** 관리자: 여러 신청을 한꺼번에 신청/확정/반려로 바꾼다 */
function setApplicationStatus_(req) {
  const status = req.status;
  if (['신청', '확정', '반려'].indexOf(status) < 0) throw new Error('상태가 잘못되었습니다.');
  return updateApps_(req.ids, function (r) {
    r.상태 = status;
    r.반려사유 = status === '반려' ? String(req.reason || '').slice(0, 200) : '';
  });
}

/** 관리자: 서명본을 받았는지 표시 */
function setSigned_(req) {
  return updateApps_(req.ids, function (r) { r.서명본 = req.signed ? 'Y' : ''; });
}

function updateApps_(ids, fn) {
  const want = {};
  (ids || []).forEach(function (id) { want[id] = true; });
  return withLock_(function () {
    const rows = readTable_('신청');
    const changed = rows.filter(function (r) { return want[r.ID]; });
    if (!changed.length) throw new Error('고를 신청이 없습니다.');
    changed.forEach(function (r) { fn(r); r.수정일 = now_(); });
    writeTable_('신청', rows);
    return changed.map(appOut_);
  });
}

/** 추천서 출력용: 생년월일을 붙여서 돌려준다 (자기 신청 또는 관리자만) */
function printApplications_(req, me) {
  const ids = {};
  (req.ids || []).forEach(function (id) { ids[id] = true; });
  const birth = {};
  readTable_('학생').forEach(function (s) { birth[s.학번] = s.생년월일; });
  return readTable_('신청').filter(function (r) {
    return ids[r.ID] && (me.role === 'admin' || r.신청교사 === me.name);
  }).map(function (r) {
    const o = appOut_(r);
    o.birth = birth[r.학번] || '';
    return o;
  });
}

/**
 * Claude로 추천 내용 초안 쓰기.
 * 학생 이름·학번·생년월일은 보내지 않는다. 상 이름, 상 취지, 선생님 메모만 보낸다.
 */
function draftRecommendation_(req, me) {
  const award = readTable_('상').filter(function (x) { return x.ID === req.awardId; })[0];
  if (!award) throw new Error('없는 상입니다.');
  const memo = String(req.memo || '').trim();
  if (memo.length < 5) throw new Error('학생에 대해 아는 사실을 메모에 조금 더 적어 주세요.');
  if (memo.length > 2000) throw new Error('메모가 너무 깁니다. 2000자 안으로 줄여 주세요.');
  const key = PropertiesService.getScriptProperties().getProperty('ANTHROPIC_API_KEY');
  if (!key) throw new Error('관리자가 아직 Claude API 키를 넣지 않았습니다. (스크립트 속성 ANTHROPIC_API_KEY)');

  const cache = CacheService.getScriptCache();
  const countKey = 'draft:' + me.name;
  const used = Number(cache.get(countKey) || 0);
  if (used >= DRAFTS_PER_HOUR) throw new Error('초안을 너무 많이 만들었습니다. 잠시 뒤 다시 해 주세요.');
  cache.put(countKey, String(used + 1), 3600);

  const rich = req.style !== 'strict';
  const system = [
    '너는 한국 고등학교 교사를 돕는다. 교내 상 추천서의 "추천 내용" 칸에 들어갈 문장을 쓴다.',
    '규칙:',
    '- 메모에 없는 구체적 사실(활동 이름, 횟수, 기간, 성적, 수상, 직책, 일화, 수치)은 절대 지어내지 않는다.',
  ].concat(rich ? [
    '- 메모가 짧아도 4~5개 항목으로 충실하게 쓴다. 한 항목은 40~80자 정도의 한 문장이다.',
    '- 메모의 사실 하나하나를 그 행동이 보여 주는 태도(책임감, 성실성, 배려, 꾸준함 등), 그 의미, 친구들과 학급에 준 영향으로 풀어 쓴다.',
    '- 상의 취지와 메모의 사실을 자연스럽게 연결해 이 상에 알맞은 학생임을 드러낸다.',
    '- 마지막 항목은 위 내용을 묶어 이 상에 추천하는 문장으로 쓴다.',
  ] : [
    '- 메모에 있는 사실만 다듬어 쓴다. 해석이나 평가를 덧붙이지 않는다.',
    '- 3~5개 항목으로 쓰고, 메모가 짧으면 항목 수를 줄인다.',
  ]).concat([
    '- 항목마다 "1. " "2. "처럼 번호를 붙이고, 한 항목은 한 줄이다.',
    '- 문장은 "~함.", "~임."처럼 명사형으로 끝낸다. 학교생활기록부 문체로 쓰고 과장된 수식어는 피한다.',
    '- 첫 항목은 "위 학생은"으로 시작할 수 있다. 학생 이름은 쓰지 않는다.',
    '- 번호 붙인 항목만 출력한다. 인사말, 설명, 제목, 따옴표는 쓰지 않는다.',
  ]).join('\n');
  const user = '상 이름: ' + award.상이름 + '\n상의 취지: ' + (award.취지 || '(없음)') + '\n\n교사 메모:\n' + memo;

  const res = UrlFetchApp.fetch('https://api.anthropic.com/v1/messages', {
    method: 'post',
    contentType: 'application/json',
    headers: {
      'x-api-key': key,
      'anthropic-version': '2026-10-21',
      'anthropic-beta': 'server-side-fallback-2026-07-01',
    },
    payload: JSON.stringify({
      model: CLAUDE_MODEL,
      max_tokens: 16000,
      output_config: { effort: CLAUDE_EFFORT },
      fallbacks: 'default',
      system: system,
      messages: [{ role: 'user', content: user }],
    }),
    muteHttpExceptions: true,
  });
  let data;
  try { data = JSON.parse(res.getContentText()); } catch (e) { throw new Error('Claude 응답을 읽지 못했습니다. 잠시 뒤 다시 해 주세요.'); }
  const code = res.getResponseCode();
  if (code !== 200) {
    const msg = (data && data.error && data.error.message) || ('HTTP ' + code);
    if (code === 401) throw new Error('Claude API 키가 맞지 않습니다. 관리자에게 알려 주세요.');
    if (code === 429 || code === 529) throw new Error('Claude가 지금 바쁩니다. 잠시 뒤 다시 해 주세요.');
    throw new Error('Claude 오류: ' + msg);
  }
  if (data.stop_reason === 'refusal') throw new Error('Claude가 이 메모로는 초안을 쓰지 않았습니다. 메모를 고쳐 다시 해 주세요.');
  const text = (data.content || []).filter(function (b) { return b.type === 'text'; })
    .map(function (b) { return b.text; }).join('').trim();
  if (!text) throw new Error('초안이 비어 있습니다. 다시 해 주세요.');
  return { text: text };
}

/* ───────────── 교사 명단 ───────────── */

function listTeachers_() {
  return readTable_('교사').map(function (t) { return { id: t.ID, name: t.이름, memo: t.메모, created: t.등록일 }; });
}

/** req.teachers: [{name, last4, memo}] — 같은 이름+번호가 있으면 메모만 고친다 */
function saveTeachers_(req) {
  return withLock_(function () {
    const rows = readTable_('교사');
    let added = 0;
    (req.teachers || []).forEach(function (t) {
      const name = cleanName_(t.name);
      const last4 = String(t.last4 || '').replace(/\D/g, '');
      if (!name || last4.length !== 4) throw new Error('잘못된 줄: ' + (t.name || '') + ' ' + (t.last4 || ''));
      const hash = teacherHash_(name, last4);
      const same = rows.filter(function (r) { return r.이름 === name && r.확인값 === hash; })[0];
      if (same) { if (t.memo !== undefined) same.메모 = t.memo; return; }
      rows.push({ ID: newId_(), 이름: name, 확인값: hash, 메모: t.memo || '', 등록일: now_() });
      added++;
    });
    writeTable_('교사', rows);
    return { added: added, teachers: listTeachers_() };
  });
}

function deleteTeacher_(req) {
  return withLock_(function () {
    writeTable_('교사', readTable_('교사').filter(function (r) { return r.ID !== req.id; }));
    return listTeachers_();
  });
}

/* ───────────── 상과 양식 ───────────── */

function saveAward_(req) {
  const a = req.award || {};
  const name = String(a.name || '').trim();
  if (!name) throw new Error('상 이름을 넣어 주세요.');
  if (name.indexOf('(') >= 0) throw new Error('상 이름에는 괄호를 넣지 않습니다. (교과우수상(수학) → 교과우수상)');
  if (AWARD_TYPES.indexOf(a.type) < 0) throw new Error('유형을 골라 주세요.');
  return withLock_(function () {
    const rows = readTable_('상');
    if (rows.some(function (r) { return r.상이름 === name && r.ID !== a.id; })) throw new Error('같은 이름의 상이 이미 있습니다.');
    let row = rows.filter(function (r) { return r.ID === a.id; })[0];
    if (!row) { row = { ID: newId_() }; rows.push(row); }
    row.상이름 = name;
    row.유형 = a.type;
    row.취지 = String(a.purpose || '');
    row.사용 = a.active === false ? 'N' : 'Y';
    row.순서 = Number(a.order) || 0;
    if (a.open !== undefined) row.신청중 = a.open && a.type !== '대장형' ? 'Y' : 'N';
    if (a.awardDate !== undefined) row.수상일자 = cleanDate_(a.awardDate);
    row.수정일 = now_();
    writeTable_('상', rows);
    return listAwards_();
  });
}

/** "2026-12-24" → "2026.12.24." (비우면 빈 값) */
function cleanDate_(s) {
  s = String(s || '').trim();
  if (!s) return '';
  const m = s.match(/^(\d{4})\D+(\d{1,2})\D+(\d{1,2})/);
  if (!m) throw new Error('수상일자를 2026-12-24처럼 넣어 주세요.');
  return m[1] + '.' + ('0' + m[2]).slice(-2) + '.' + ('0' + m[3]).slice(-2) + '.';
}

function deleteAward_(req) {
  return withLock_(function () {
    const rows = readTable_('상');
    const row = rows.filter(function (r) { return r.ID === req.id; })[0];
    if (!row) throw new Error('없는 상입니다.');
    [row.상장양식ID, row.추천서양식ID].forEach(trashFile_);
    writeTable_('상', rows.filter(function (r) { return r.ID !== req.id; }));
    return listAwards_();
  });
}

function templateCols_(kind) {
  if (kind === 'cert') return ['상장양식ID', '상장양식이름'];
  if (kind === 'rec') return ['추천서양식ID', '추천서양식이름'];
  throw new Error('양식 종류가 잘못되었습니다.');
}

function uploadTemplate_(req) {
  const cols = templateCols_(req.kind);
  const fileName = String(req.fileName || 'template.hwpx');
  if (!/\.hwpx$/i.test(fileName)) throw new Error('hwpx 파일만 올릴 수 있습니다.');
  return withLock_(function () {
    const rows = readTable_('상');
    const row = rows.filter(function (r) { return r.ID === req.awardId; })[0];
    if (!row) throw new Error('없는 상입니다.');
    const folder = DriveApp.getFolderById(PropertiesService.getScriptProperties().getProperty('TEMPLATE_FOLDER_ID'));
    const blob = Utilities.newBlob(Utilities.base64Decode(req.base64), 'application/hwp+zip', row.상이름 + '_' + (req.kind === 'cert' ? '상장' : '추천서') + '.hwpx');
    const file = folder.createFile(blob);
    trashFile_(row[cols[0]]);
    row[cols[0]] = file.getId();
    row[cols[1]] = fileName;
    row.수정일 = now_();
    writeTable_('상', rows);
    return listAwards_();
  });
}

function removeTemplate_(req) {
  const cols = templateCols_(req.kind);
  return withLock_(function () {
    const rows = readTable_('상');
    const row = rows.filter(function (r) { return r.ID === req.awardId; })[0];
    if (!row) throw new Error('없는 상입니다.');
    trashFile_(row[cols[0]]);
    row[cols[0]] = '';
    row[cols[1]] = '';
    row.수정일 = now_();
    writeTable_('상', rows);
    return listAwards_();
  });
}

function getTemplate_(req) {
  const cols = templateCols_(req.kind);
  const row = readTable_('상').filter(function (r) { return r.ID === req.awardId; })[0];
  if (!row || !row[cols[0]]) throw new Error('이 상에 등록된 양식이 없습니다.');
  const bytes = DriveApp.getFileById(row[cols[0]]).getBlob().getBytes();
  return { base64: Utilities.base64Encode(bytes), updated: row.수정일 };
}

function trashFile_(id) {
  if (!id) return;
  try { DriveApp.getFileById(id).setTrashed(true); } catch (e) { /* 이미 지워진 파일 */ }
}

/* ───────────── 수상대장 ───────────── */

const LEDGER_FIELDS = ['학년', '반', '번호', '성명', '학과', '수상명', '등급', '상장번호', '수상일자', '수여기관', '결재상태', '비고'];

function uploadLedger_(req, me) {
  const name = String(req.name || '').trim() || now_();
  const incoming = req.rows || [];
  if (!incoming.length) throw new Error('올릴 수상 내역이 없습니다.');
  return withLock_(function () {
    const seen = {};
    readTable_('수상대장').forEach(function (r) { seen[r.상장번호] = true; });
    const id = newId_();
    const rows = [];
    let skipped = 0;
    incoming.forEach(function (r) {
      const no = String(r.상장번호 || '').trim();
      if (!no || seen[no]) { skipped++; return; }
      seen[no] = true;
      const o = { 회차ID: id };
      LEDGER_FIELDS.forEach(function (f) { o[f] = r[f] === undefined ? '' : r[f]; });
      rows.push(o);
    });
    if (rows.length) {
      appendRows_('수상대장', rows);
      appendRows_('회차', [{ ID: id, 이름: name, 올린날: now_(), 건수: rows.length, 올린사람: me.name }]);
    }
    return { added: rows.length, skipped: skipped, batchId: rows.length ? id : '', batches: listBatches_() };
  });
}

function getLedger_(req) {
  return readTable_('수상대장').filter(function (r) { return r.회차ID === req.batchId; }).map(function (r) {
    const o = {};
    LEDGER_FIELDS.forEach(function (f) { o[f] = r[f]; });
    return o;
  });
}

function deleteBatch_(req) {
  return withLock_(function () {
    writeTable_('수상대장', readTable_('수상대장').filter(function (r) { return r.회차ID !== req.id; }));
    writeTable_('회차', readTable_('회차').filter(function (r) { return r.ID !== req.id; }));
    return listBatches_();
  });
}
