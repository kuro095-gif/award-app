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
  상: ['ID', '상이름', '유형', '취지', '상장양식ID', '상장양식이름', '추천서양식ID', '추천서양식이름', '사용', '순서', '수정일'],
  회차: ['ID', '이름', '올린날', '건수', '올린사람'],
  수상대장: ['회차ID', '학년', '반', '번호', '성명', '학과', '수상명', '등급', '상장번호', '수상일자', '수여기관', '결재상태', '비고'],
};

const AWARD_TYPES = ['추천형', '실적형', '대장형'];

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
  const sh = SpreadsheetApp.openById(id).getSheetByName(name);
  if (!sh) throw new Error(name + ' 시트가 없습니다. setup을 다시 실행해 주세요.');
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
    };
  }).sort(function (x, y) { return x.order - y.order || String(x.name).localeCompare(String(y.name)); });
}

function listBatches_() {
  return readTable_('회차').map(function (b) {
    return { id: b.ID, name: b.이름, uploaded: b.올린날, count: Number(b.건수) || 0 };
  }).reverse();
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
    row.수정일 = now_();
    writeTable_('상', rows);
    return listAwards_();
  });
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
