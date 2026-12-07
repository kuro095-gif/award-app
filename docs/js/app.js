/* app.js — 수상 관리 화면 */
(function () {
  'use strict';

  const CFG = window.APP_CONFIG || {};
  CFG.API_URL = String(CFG.API_URL || '').trim();
  const API_OK = /^https:\/\/script\.google\.com\/(a\/macros\/[^/]+|macros)\/s\/[\w-]+\/exec$/.test(CFG.API_URL);
  const $ = (s, r = document) => r.querySelector(s);
  const $$ = (s, r = document) => Array.from(r.querySelectorAll(s));
  const esc = (s) => String(s ?? '').replace(/[&<>"']/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));

  const store = {
    get(k) { try { return JSON.parse(localStorage.getItem(k)); } catch (e) { return null; } },
    set(k, v) { try { localStorage.setItem(k, JSON.stringify(v)); } catch (e) { /* 저장 못 해도 동작 */ } },
    del(k) { try { localStorage.removeItem(k); } catch (e) { /* 무시 */ } },
  };

  const state = {
    session: store.get('award.session'), // {token, role, name}
    awards: [],
    batches: [],
    ledgers: {}, // batchId → rows
    templates: {}, // awardId:kind:updated → ArrayBuffer
    print: { batchId: '', award: '', grade: '', cls: '', q: '', selected: new Set() },
    teachers: [],
    roster: [], // 반별 요약 [{grade, cls, dept, count, uploaded}]
  };

  /* ───────────── 서버 ───────────── */

  async function api(action, payload = {}) {
    let res;
    try {
      // 본문을 글자로만 보내면 브라우저가 사전 확인(CORS preflight)을 하지 않는다
      res = await fetch(CFG.API_URL, {
        method: 'POST',
        body: JSON.stringify({ action, token: state.session && state.session.token, ...payload }),
      });
    } catch (e) {
      throw new Error('서버에 연결하지 못했습니다. 인터넷 연결을 확인해 주세요.');
    }
    let data;
    try { data = await res.json(); } catch (e) { throw new Error('서버 응답을 읽지 못했습니다. Apps Script 배포의 액세스 권한이 \'모든 사용자\'인지, 코드를 붙여 넣은 뒤 새 버전으로 배포했는지 확인해 주세요.'); }
    if (!data.ok) {
      if (/로그인/.test(data.error || '') && action !== 'login') logout();
      throw new Error(data.error || '알 수 없는 오류');
    }
    return data.data;
  }

  async function busy(text, fn) {
    $('#busyText').textContent = text;
    $('#busy').hidden = false;
    try { return await fn(); } finally { $('#busy').hidden = true; }
  }

  let toastTimer;
  function toast(msg, bad) {
    const t = $('#toast');
    t.textContent = msg;
    t.classList.toggle('bad', !!bad);
    t.classList.add('show');
    clearTimeout(toastTimer);
    toastTimer = setTimeout(() => t.classList.remove('show'), bad ? 5000 : 2800);
  }

  async function run(text, fn) {
    try { return await busy(text, fn); } catch (e) { toast(e.message, true); return undefined; }
  }

  /* ───────────── 로그인 ───────────── */

  function showView(id) {
    ['loginView', 'setupView', 'mainView'].forEach((v) => { $('#' + v).hidden = v !== id; });
  }

  let loginMode = 'teacher';
  function initLogin() {
    $$('.seg button').forEach((b) => b.addEventListener('click', () => {
      loginMode = b.dataset.mode;
      $$('.seg button').forEach((x) => x.classList.toggle('on', x === b));
      $$('#loginForm [data-for]').forEach((d) => { d.hidden = d.dataset.for !== loginMode; });
      $('#loginError').textContent = '';
    }));
    $('#loginForm').addEventListener('submit', async (e) => {
      e.preventDefault();
      const f = e.target;
      const payload = loginMode === 'admin'
        ? { mode: 'admin', pin: f.elements.pin.value.trim() }
        : { mode: 'teacher', name: f.elements.name.value.trim(), last4: f.elements.last4.value.trim() };
      $('#loginError').textContent = '';
      try {
        const s = await busy('확인하는 중…', () => api('login', payload));
        state.session = s;
        store.set('award.session', s);
        f.reset();
        await enter();
      } catch (err) {
        $('#loginError').textContent = err.message;
      }
    });
    $('#logoutBtn').addEventListener('click', logout);
  }

  function logout() {
    state.session = null;
    store.del('award.session');
    state.ledgers = {};
    state.templates = {};
    resetApplyForm();
    apply.apps = [];
    apply.checked.clear();
    $('#who').hidden = true;
    showView('loginView');
  }

  async function enter() {
    const data = await busy('불러오는 중…', () => api('bootstrap'));
    state.awards = data.awards;
    state.batches = data.batches;
    const isAdmin = state.session.role === 'admin';
    $('#whoName').textContent = isAdmin ? '관리자' : state.session.name + ' 선생님';
    $('#who').hidden = false;
    $$('[data-admin]').forEach((el) => { el.hidden = !isAdmin; });
    showView('mainView');
    selectTab('print');
  }

  /* ───────────── 탭 ───────────── */

  function initTabs() {
    $$('#tabs button').forEach((b) => b.addEventListener('click', () => !b.disabled && selectTab(b.dataset.tab)));
  }

  function selectTab(tab) {
    $$('#tabs button').forEach((b) => b.classList.toggle('on', b.dataset.tab === tab));
    $$('[data-panel]').forEach((p) => { p.hidden = p.dataset.panel !== tab; });
    if (tab === 'print') renderPrint();
    if (tab === 'ledger') renderBatches();
    if (tab === 'awards') renderAwards();
    if (tab === 'teachers') loadTeachers();
    if (tab === 'roster') loadRoster();
    if (tab === 'apply') enterApply();
  }

  /* ───────────── 상장 출력 ───────────── */

  const awardByName = (name) => state.awards.find((a) => a.name === name);

  function initPrint() {
    $('#batchSelect').addEventListener('change', (e) => {
      state.print.batchId = e.target.value;
      state.print.award = '';
      state.print.selected.clear();
      renderPrint();
    });
    $('#gradeFilter').addEventListener('change', (e) => { state.print.grade = e.target.value; state.print.cls = ''; drawPrintRows(); });
    $('#classFilter').addEventListener('change', (e) => { state.print.cls = e.target.value; drawPrintRows(); });
    $('#nameFilter').addEventListener('input', (e) => { state.print.q = e.target.value.trim(); drawPrintRows(); });
    $('#checkAll').addEventListener('change', (e) => {
      const rows = visibleRows();
      rows.forEach((r) => (e.target.checked ? state.print.selected.add(r.상장번호) : state.print.selected.delete(r.상장번호)));
      drawPrintRows();
    });
    $('#printRows').addEventListener('change', (e) => {
      if (!e.target.matches('input[type=checkbox]')) return;
      const no = e.target.dataset.no;
      if (e.target.checked) state.print.selected.add(no); else state.print.selected.delete(no);
      updatePrintBar();
    });
    $('#printBtn').addEventListener('click', printCertificates);
  }

  async function renderPrint() {
    const sel = $('#batchSelect');
    if (!state.batches.length) {
      sel.innerHTML = '<option value="">(없음)</option>';
      $('#awardChips').innerHTML = '';
      showPrintEmpty(state.session.role === 'admin'
        ? '아직 올린 수상대장이 없습니다. [수상대장 올리기]에서 나이스 엑셀을 올려 주세요.'
        : '아직 출력할 수상대장이 없습니다. 수상 담당자가 올리면 여기에 나타납니다.');
      return;
    }
    if (!state.batches.some((b) => b.id === state.print.batchId)) state.print.batchId = state.batches[0].id;
    sel.innerHTML = state.batches.map((b) => `<option value="${esc(b.id)}">${esc(b.name)} (${b.count}명)</option>`).join('');
    sel.value = state.print.batchId;

    const id = state.print.batchId;
    if (!state.ledgers[id]) {
      const rows = await run('수상대장을 불러오는 중…', () => api('getLedger', { batchId: id }));
      if (!rows) return;
      rows.forEach((r) => { r.학년 = Number(r.학년) || r.학년; r.반 = Number(r.반) || r.반; r.번호 = Number(r.번호) || r.번호; });
      rows.sort((a, b) => a.학년 - b.학년 || a.반 - b.반 || a.번호 - b.번호);
      state.ledgers[id] = rows;
    }
    const rows = state.ledgers[id];

    // 상별 개수
    const counts = new Map();
    rows.forEach((r) => { const n = NEIS.baseAwardName(r.수상명); counts.set(n, (counts.get(n) || 0) + 1); });
    if (!counts.has(state.print.award)) state.print.award = counts.keys().next().value || '';
    $('#awardChips').innerHTML = Array.from(counts).map(([name, n]) => {
      const a = awardByName(name);
      const missing = !a || !a.certFile;
      return `<button type="button" class="chip${name === state.print.award ? ' on' : ''}" data-award="${esc(name)}">
        ${esc(name)} <b>${n}</b>${missing ? '<span class="nofile">양식 없음</span>' : ''}</button>`;
    }).join('');
    $$('#awardChips .chip').forEach((c) => c.addEventListener('click', () => {
      state.print.award = c.dataset.award;
      state.print.selected.clear();
      $$('#awardChips .chip').forEach((x) => x.classList.toggle('on', x === c));
      fillGradeClass();
      drawPrintRows();
    }));
    fillGradeClass();
    drawPrintRows();
  }

  function rowsOfAward() {
    const rows = state.ledgers[state.print.batchId] || [];
    return rows.filter((r) => NEIS.baseAwardName(r.수상명) === state.print.award);
  }

  function fillGradeClass() {
    const rows = rowsOfAward();
    const grades = [...new Set(rows.map((r) => r.학년))].sort((a, b) => a - b);
    if (!grades.map(String).includes(state.print.grade)) state.print.grade = '';
    $('#gradeFilter').innerHTML = '<option value="">전체</option>' + grades.map((g) => `<option value="${g}">${g}학년</option>`).join('');
    $('#gradeFilter').value = state.print.grade;
    fillClasses();
  }

  function fillClasses() {
    const rows = rowsOfAward().filter((r) => !state.print.grade || String(r.학년) === state.print.grade);
    const classes = [...new Set(rows.map((r) => r.반))].sort((a, b) => a - b);
    if (!classes.map(String).includes(state.print.cls)) state.print.cls = '';
    $('#classFilter').innerHTML = '<option value="">전체</option>' + classes.map((c) => `<option value="${c}">${c}반</option>`).join('');
    $('#classFilter').value = state.print.cls;
  }

  function visibleRows() {
    const p = state.print;
    return rowsOfAward().filter((r) => (!p.grade || String(r.학년) === p.grade)
      && (!p.cls || String(r.반) === p.cls)
      && (!p.q || String(r.성명).includes(p.q)));
  }

  function showPrintEmpty(msg) {
    $('#printEmpty').textContent = msg;
    $('#printEmpty').hidden = false;
    $('#printTableWrap').hidden = true;
    $('#printBar').hidden = true;
  }

  function drawPrintRows() {
    fillClasses();
    const rows = visibleRows();
    if (!rows.length) { showPrintEmpty('조건에 맞는 학생이 없습니다.'); return; }
    $('#printEmpty').hidden = true;
    $('#printTableWrap').hidden = false;
    $('#printBar').hidden = false;
    const sel = state.print.selected;
    $('#printRows').innerHTML = rows.map((r) => `<tr>
      <td class="check"><input type="checkbox" data-no="${esc(r.상장번호)}" ${sel.has(r.상장번호) ? 'checked' : ''} aria-label="${esc(r.성명)} 고르기"></td>
      <td class="num">${esc(NEIS.studentNo(r))}</td><td>${esc(r.성명)}</td><td>${esc(r.수상명)}</td>
      <td class="num hide-sm">${esc(r.상장번호)}</td><td class="num hide-sm">${esc(r.수상일자)}</td></tr>`).join('');
    $('#checkAll').checked = rows.every((r) => sel.has(r.상장번호));
    updatePrintBar();
  }

  function selectedRows() {
    return rowsOfAward().filter((r) => state.print.selected.has(r.상장번호));
  }

  function updatePrintBar() {
    const n = selectedRows().length;
    $('#printCount').textContent = n ? `${state.print.award} ${n}명 골랐습니다` : '출력할 학생을 고르세요';
    $('#printBtn').disabled = !n;
    const rows = visibleRows();
    $('#checkAll').checked = rows.length > 0 && rows.every((r) => state.print.selected.has(r.상장번호));
  }

  /** 양식에 {{칸}}이 없으면 출력하지 않고 알려 준다 */
  async function checkFields(tpl, award, kind) {
    const fields = await HWPX.listFields(tpl);
    if (!fields.length) {
      const what = kind === 'cert' ? '상장' : '추천서';
      throw new Error(`'${award.name}' ${what} 양식에 {{칸}} 표시가 없어 내용을 채울 수 없습니다. `
        + (isAdmin() ? `[상 관리]에서 ${what} 양식을 {{칸}}을 넣은 파일로 바꿔 주세요.` : '수상 담당자에게 알려 주세요.'));
    }
  }

  async function loadTemplate(award, kind) {
    const key = `${award.id}:${kind}:${award.updated}`;
    if (!state.templates[key]) {
      const t = await api('getTemplate', { awardId: award.id, kind });
      state.templates[key] = base64ToBytes(t.base64);
    }
    return state.templates[key];
  }

  /** "2026.12.24." → "2026-12-24" (날짜 칸용) */
  function isoDate(s) {
    const m = String(s || '').match(/(\d{4})\D+(\d{1,2})\D+(\d{1,2})/);
    return m ? `${m[1]}-${m[2].padStart(2, '0')}-${m[3].padStart(2, '0')}` : '';
  }

  /** 상에 수상일자를 정해 두었으면 대장 날짜 대신 그 날짜 */
  function withAwardDate(award) {
    return (row) => (award.awardDate ? { ...row, 수상일자: award.awardDate } : row);
  }

  async function printCertificates() {
    const rows = selectedRows();
    const award = awardByName(state.print.award);
    if (!award || !award.certFile) {
      toast(`'${state.print.award}' 상장 양식이 등록되지 않았습니다. 관리자에게 문의해 주세요.`, true);
      return;
    }
    await run(`상장 ${rows.length}장을 만드는 중…`, async () => {
      const tpl = await loadTemplate(award, 'cert');
      await checkFields(tpl, award, 'cert');
      const blob = await HWPX.build(tpl, rows.map(withAwardDate(award)).map(NEIS.certificateValues));
      const p = state.print;
      const scope = p.cls ? `${p.grade}-${p.cls}` : p.grade ? `${p.grade}학년` : '';
      download(blob, `상장_${award.name}${scope ? '_' + scope : ''}_${rows.length}명.hwpx`);
      toast('내려받았습니다. 한글에서 열어 인쇄하세요.');
    });
  }

  function download(blob, name) {
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = name;
    document.body.appendChild(a);
    a.click();
    a.remove();
    setTimeout(() => URL.revokeObjectURL(url), 5000);
  }

  function base64ToBytes(b64) {
    const bin = atob(b64);
    const out = new Uint8Array(bin.length);
    for (let i = 0; i < bin.length; i++) out[i] = bin.charCodeAt(i);
    return out;
  }

  function bytesToBase64(bytes) {
    let bin = '';
    const chunk = 0x8000;
    for (let i = 0; i < bytes.length; i += chunk) bin += String.fromCharCode.apply(null, bytes.subarray(i, i + chunk));
    return btoa(bin);
  }

  /* ───────────── 수상대장 올리기 ───────────── */

  let pendingLedger = null;

  function initLedger() {
    const drop = $('#ledgerDrop');
    $('#ledgerFile').addEventListener('change', (e) => e.target.files[0] && readLedger(e.target.files[0]));
    ['dragenter', 'dragover'].forEach((t) => drop.addEventListener(t, (e) => { e.preventDefault(); drop.classList.add('over'); }));
    ['dragleave', 'drop'].forEach((t) => drop.addEventListener(t, (e) => { e.preventDefault(); drop.classList.remove('over'); }));
    drop.addEventListener('drop', (e) => e.dataTransfer.files[0] && readLedger(e.dataTransfer.files[0]));
    $('#ledgerUploadBtn').addEventListener('click', uploadLedger);
    $('#compareClose').addEventListener('click', () => { $('#compareCard').hidden = true; });
    $('#batchRows').addEventListener('click', async (e) => {
      const cb = e.target.closest('[data-compare-batch]');
      if (cb) { compareBatch(cb.dataset.compareBatch); return; }
      const b = e.target.closest('[data-del-batch]');
      if (!b) return;
      const batch = state.batches.find((x) => x.id === b.dataset.delBatch);
      if (!confirm(`'${batch.name}' 회차(${batch.count}명)를 지울까요? 이 회차의 상장은 더 이상 출력할 수 없습니다.`)) return;
      const batches = await run('지우는 중…', () => api('deleteBatch', { id: batch.id }));
      if (batches) { state.batches = batches; delete state.ledgers[batch.id]; renderBatches(); toast('지웠습니다.'); }
    });
  }

  async function readLedger(file) {
    try {
      const rows = NEIS.parseLedger(await file.arrayBuffer());
      pendingLedger = rows;
      const groups = new Map();
      rows.forEach((r) => {
        const k = NEIS.baseAwardName(r.수상명);
        const g = groups.get(k) || { n: 0, dates: new Set() };
        g.n++; g.dates.add(r.수상일자);
        groups.set(k, g);
      });
      $('#ledgerSummary').innerHTML = '<thead><tr><th>상</th><th>인원</th><th>수상일자</th><th>양식</th></tr></thead><tbody>'
        + Array.from(groups).map(([name, g]) => {
          const a = awardByName(name);
          const status = !a ? '<span class="error">상 목록에 없음</span>' : a.certFile ? '있음' : '<span class="error">없음</span>';
          return `<tr><td>${esc(name)}</td><td class="num">${g.n}</td><td>${esc([...g.dates].join(', '))}</td><td>${status}</td></tr>`;
        }).join('') + '</tbody>';
      const notDone = rows.filter((r) => r.결재상태 && !/완료|승인/.test(r.결재상태)).length;
      const missing = Array.from(groups.keys()).filter((n) => !awardByName(n));
      const warns = [];
      if (missing.length) warns.push(`상 목록에 없는 상: ${missing.join(', ')} — [상 관리]에서 같은 이름으로 추가하면 출력할 수 있습니다.`);
      if (notDone) warns.push(`결재가 끝나지 않은 줄이 ${notDone}개 있습니다.`);
      $('#ledgerWarn').textContent = warns.join(' ');
      const firstDate = rows[0].수상일자 || '';
      const names = Array.from(groups.keys());
      $('#batchName').value = `${firstDate} ${names[0]}${names.length > 1 ? ' 외 ' + (names.length - 1) : ''}`.trim();
      $('#ledgerPreview').hidden = false;
    } catch (e) {
      pendingLedger = null;
      $('#ledgerPreview').hidden = true;
      toast(e.message, true);
    } finally {
      $('#ledgerFile').value = '';
    }
  }

  async function uploadLedger() {
    if (!pendingLedger) return;
    const res = await run(`${pendingLedger.length}명을 올리는 중…`, () => api('uploadLedger', { name: $('#batchName').value, rows: pendingLedger }));
    if (!res) return;
    state.batches = res.batches;
    pendingLedger = null;
    $('#ledgerPreview').hidden = true;
    renderBatches();
    toast(res.skipped ? `${res.added}명 올림, 이미 있던 ${res.skipped}명은 건너뜀` : `${res.added}명을 올렸습니다.`);
    if (res.batchId) state.print.batchId = res.batchId;
  }

  async function getLedgerRows(id) {
    if (!state.ledgers[id]) {
      const rows = await api('getLedger', { batchId: id });
      rows.forEach((r) => { r.학년 = Number(r.학년) || r.학년; r.반 = Number(r.반) || r.반; r.번호 = Number(r.번호) || r.번호; });
      rows.sort((a, b) => a.학년 - b.학년 || a.반 - b.반 || a.번호 - b.번호);
      state.ledgers[id] = rows;
    }
    return state.ledgers[id];
  }

  /** 수상대장(나이스)과 확정한 신청을 상별로 맞춰 본다 */
  async function compareBatch(id) {
    const batch = state.batches.find((b) => b.id === id);
    const data = await run('대조하는 중…', async () => ({ ledger: await getLedgerRows(id), apps: await api('listApplications') }));
    if (!data) return;
    const key = (g, c, n, name) => `${Number(g)}-${Number(c)}-${Number(n)}-${String(name).trim()}`;
    const label = (g, c, n, name) => `${g}${c}${String(n).padStart(2, '0')} ${name}`;
    const names = [...new Set(data.ledger.map((r) => NEIS.baseAwardName(r.수상명)))];
    const parts = names.map((name) => {
      const ledger = data.ledger.filter((r) => NEIS.baseAwardName(r.수상명) === name);
      const award = state.awards.find((a) => a.name === name);
      if (!award || award.type === '대장형') {
        return `<div class="compare-award"><h3>${esc(name)} <span class="badge gray">${award ? '대장형' : '상 목록에 없음'}</span></h3>
          <span class="muted">신청을 받지 않는 상이라 대조하지 않습니다. 대장 ${ledger.length}명.</span></div>`;
      }
      const confirmed = data.apps.filter((a) => a.awardId === award.id && a.status === '확정');
      const pending = data.apps.filter((a) => a.awardId === award.id && a.status === '신청');
      const inLedger = new Set(ledger.map((r) => key(r.학년, r.반, r.번호, r.성명)));
      const inApps = new Set(confirmed.map((a) => key(a.grade, a.cls, a.num, a.name)));
      const missing = confirmed.filter((a) => !inLedger.has(key(a.grade, a.cls, a.num, a.name)));
      const extra = ledger.filter((r) => !inApps.has(key(r.학년, r.반, r.번호, r.성명)));
      const same = confirmed.length - missing.length;
      const list = (items, cls, title) => (items.length
        ? `<div class="${cls}"><b>${title} ${items.length}명</b><ul>${items.map((x) => `<li>${esc(x)}</li>`).join('')}</ul></div>` : '');
      return `<div class="compare-award"><h3>${esc(name)}</h3>
        <div>확정 ${confirmed.length}명 · 대장 ${ledger.length}명 · 일치 ${same}명
          ${!missing.length && !extra.length ? '<span class="ok"> — 모두 맞습니다 ✓</span>' : ''}</div>
        ${list(missing.map((a) => label(a.grade, a.cls, a.num, a.name) + ` (${a.teacher})`), 'miss', '확정했는데 대장에 없음 — 나이스 입력이 빠졌는지 확인')}
        ${list(extra.map((r) => label(r.학년, r.반, r.번호, r.성명) + ` ${r.상장번호}`), 'extra', '대장에 있는데 확정 명단에 없음 — 잘못 입력됐거나 확정을 안 눌렀는지 확인')}
        ${pending.length ? `<div class="muted small">아직 '신청' 상태로 남은 학생 ${pending.length}명은 대조에서 뺐습니다.</div>` : ''}
      </div>`;
    });
    $('#compareTitle').textContent = `신청과 대조 — ${batch.name}`;
    $('#compareResult').innerHTML = parts.join('') || '<div class="empty">대조할 상이 없습니다.</div>';
    $('#compareCard').hidden = false;
    $('#compareCard').scrollIntoView({ behavior: 'smooth', block: 'start' });
  }

  function renderBatches() {
    $('#batchRows').innerHTML = state.batches.length
      ? state.batches.map((b) => `<tr><td>${esc(b.name)}</td><td class="num">${b.count}</td><td class="muted">${esc(b.uploaded)}</td>
        <td class="nowrap"><button class="btn small" type="button" data-compare-batch="${esc(b.id)}">신청과 대조</button>
        <button class="btn small danger" type="button" data-del-batch="${esc(b.id)}">지우기</button></td></tr>`).join('')
      : '<tr><td colspan="4" class="muted">아직 없습니다.</td></tr>';
  }

  /* ───────────── 상 관리 ───────────── */

  let editingAward = null;
  let templateTarget = null; // {awardId, kind}

  function initAwards() {
    $('#newAwardBtn').addEventListener('click', () => openAward(null));
    $('#awardCancel').addEventListener('click', () => $('#awardDialog').close());
    $('#awardForm').addEventListener('submit', async (e) => {
      e.preventDefault();
      const f = e.target;
      const award = {
        id: editingAward && editingAward.id,
        name: f.elements.name.value.trim(), type: f.type.value, purpose: f.purpose.value.trim(),
        order: Number(f.order.value) || 0, active: f.active.checked, open: f.elements.open.checked,
        awardDate: f.awardDate.value,
      };
      try {
        state.awards = await busy('저장하는 중…', () => api('saveAward', { award }));
        $('#awardDialog').close();
        renderAwards();
        toast('저장했습니다.');
      } catch (err) {
        $('#awardError').textContent = err.message;
      }
    });

    $('#awardList').addEventListener('click', async (e) => {
      const b = e.target.closest('button[data-act]');
      if (!b) return;
      const award = state.awards.find((a) => a.id === b.dataset.id);
      const kind = b.dataset.kind;
      switch (b.dataset.act) {
        case 'edit': openAward(award); break;
        case 'delete':
          if (!confirm(`'${award.name}'을(를) 지울까요? 등록한 양식도 함께 지워집니다.`)) return;
          await saveAwards('지우는 중…', () => api('deleteAward', { id: award.id }), '지웠습니다.');
          break;
        case 'upload':
          templateTarget = { awardId: award.id, kind };
          $('#templateFile').click();
          break;
        case 'download': {
          const bytes = await run('내려받는 중…', () => loadTemplate(award, kind));
          if (bytes) download(new Blob([bytes], { type: 'application/hwp+zip' }), `${award.name}_${kind === 'cert' ? '상장' : '추천서'}양식.hwpx`);
          break;
        }
        case 'test': testCertificate(award); break;
        case 'remove':
          if (!confirm('이 양식을 뺄까요?')) return;
          await saveAwards('빼는 중…', () => api('removeTemplate', { awardId: award.id, kind }), '양식을 뺐습니다.');
          break;
        default:
      }
    });

    $('#templateFile').addEventListener('change', async (e) => {
      const file = e.target.files[0];
      e.target.value = '';
      if (!file || !templateTarget) return;
      try {
        const bytes = new Uint8Array(await file.arrayBuffer());
        const fields = await HWPX.listFields(bytes);
        const known = templateTarget.kind === 'cert' ? NEIS.CERT_FIELDS : ['학번', '성명', '생년월일', '추천내용', '작성일', '추천교사', '학년', '반', '번호', '수상명', '수상일자'];
        const unknown = fields.filter((f) => !known.includes(f));
        if (!fields.length) {
          alert(`'${file.name}'에서 {{칸}}을 하나도 찾지 못해 올리지 않았습니다.\n\n`
            + '이름·상장번호 자리를 {{성명}}, {{상장번호}}처럼 바꾼 양식을 올려 주세요. '
            + '(원래 상장 파일이 아니라, {{칸}} 표시를 넣은 양식이어야 합니다.)');
          return;
        }
        let msg = `찾은 칸: ${fields.join(', ')}`;
        if (unknown.length) msg += `\n\n알 수 없는 칸: ${unknown.join(', ')} (그대로 인쇄됩니다)`;
        if (!confirm(msg + '\n\n이 양식을 올릴까요?')) return;
        await saveAwards('양식을 올리는 중…', () => api('uploadTemplate', {
          awardId: templateTarget.awardId, kind: templateTarget.kind, fileName: file.name, base64: bytesToBase64(bytes),
        }), '양식을 올렸습니다.');
      } catch (err) {
        toast(err.message, true);
      }
    });
  }

  async function saveAwards(text, fn, done) {
    const awards = await run(text, fn);
    if (awards) { state.awards = awards; renderAwards(); toast(done); }
  }

  function openAward(award) {
    editingAward = award;
    const f = $('#awardForm');
    f.reset();
    $('#awardError').textContent = '';
    $('#awardDialogTitle').textContent = award ? '상 고치기' : '상 추가';
    if (award) {
      f.elements.name.value = award.name;
      f.type.value = award.type;
      f.purpose.value = award.purpose || '';
      f.order.value = award.order || 0;
      f.active.checked = award.active;
      f.elements.open.checked = !!award.open;
      f.awardDate.value = isoDate(award.awardDate);
    } else {
      f.order.value = (state.awards.reduce((m, a) => Math.max(m, a.order || 0), 0) + 1);
    }
    $('#awardDialog').showModal();
  }

  function templateRow(award, kind, label) {
    const file = kind === 'cert' ? award.certFile : award.recFile;
    return `<div class="tpl-row"><span class="label">${label}</span>
      ${file ? `<span class="file">${esc(file)}</span>` : '<span class="file none">없음</span>'}
      <button class="btn small" type="button" data-act="upload" data-kind="${kind}" data-id="${esc(award.id)}">${file ? '바꾸기' : '올리기'}</button>
      ${file ? `<button class="btn small ghost" type="button" data-act="download" data-kind="${kind}" data-id="${esc(award.id)}">내려받기</button>
        ${kind === 'cert' ? `<button class="btn small ghost" type="button" data-act="test" data-id="${esc(award.id)}">견본 출력</button>` : ''}
        <button class="btn small ghost danger" type="button" data-act="remove" data-kind="${kind}" data-id="${esc(award.id)}">빼기</button>` : ''}
    </div>`;
  }

  function renderAwards() {
    if (!state.awards.length) {
      $('#awardList').innerHTML = '<div class="empty">아직 등록한 상이 없습니다. [상 추가]를 눌러 시작하세요.</div>';
      return;
    }
    $('#awardList').innerHTML = state.awards.map((a) => `<div class="award${a.active ? '' : ' off'}">
      <div><span class="award-name">${esc(a.name)}</span><span class="badge">${esc(a.type)}</span>${a.open ? '<span class="badge open">신청 받는 중</span>' : a.type !== '대장형' ? '<span class="badge gray">신청 꺼짐</span>' : ''}${a.active ? '' : '<span class="badge gray">사용 안 함</span>'}
        ${a.awardDate ? `<div class="muted small">수상일자 ${esc(a.awardDate)}</div>` : ''}
        ${a.purpose ? `<div class="muted small">${esc(a.purpose)}</div>` : ''}</div>
      <div class="award-actions">
        <button class="btn small" type="button" data-act="edit" data-id="${esc(a.id)}">고치기</button>
        <button class="btn small danger" type="button" data-act="delete" data-id="${esc(a.id)}">지우기</button>
      </div>
      ${templateRow(a, 'cert', '상장')}
      ${a.type === '추천형' ? templateRow(a, 'rec', '추천서') : ''}
    </div>`).join('');
  }

  /** 가짜 학생 두 명으로 견본을 만들어 양식이 제대로 채워지는지 확인 */
  async function testCertificate(award) {
    await run('견본을 만드는 중…', async () => {
      const tpl = await loadTemplate(award, 'cert');
      const sample = [
        { 학년: 1, 반: 2, 번호: 3, 성명: '홍길동', 수상명: award.name, 상장번호: '제0000-0001호', 수상일자: '2026.07.16.' },
        { 학년: 3, 반: 9, 번호: 17, 성명: '김견본', 수상명: award.name + '(긴 과목 이름 예시, 둘째 과목, 셋째 과목)', 상장번호: '제0000-0002호', 수상일자: '2026.12.24.' },
      ];
      download(await HWPX.build(tpl, sample.map(withAwardDate(award)).map(NEIS.certificateValues)), `견본_${award.name}.hwpx`);
    });
  }

  /* ───────────── 추천 신청 ───────────── */

  const apply = { editing: null, student: null, apps: [], filter: '', status: '', unsigned: false, checked: new Set() };
  const isAdmin = () => state.session && state.session.role === 'admin';

  /** 신청을 받을 수 있는 상 (관리자는 신청 기간과 상관없이 추천형·실적형 모두) */
  function applyAwards() {
    return state.awards.filter((a) => a.active && a.type !== '대장형' && (a.open || isAdmin()));
  }

  function initApply() {
    $('#applyAward').addEventListener('change', updateApplyKind);
    $('#applyResetBtn').addEventListener('click', () => resetApplyForm());
    const search = $('#studentSearch');
    search.addEventListener('input', showStudentResults);
    search.addEventListener('focus', showStudentResults);
    search.addEventListener('keydown', (e) => {
      if (e.key === 'Enter') { e.preventDefault(); const b = $('#studentResults button'); if (b) b.click(); }
      if (e.key === 'ArrowDown') { e.preventDefault(); const b = $('#studentResults button'); if (b) b.focus(); }
    });
    $('#studentResults').addEventListener('keydown', (e) => {
      const b = e.target.closest('button');
      if (!b) return;
      if (e.key === 'ArrowDown' && b.nextElementSibling) { e.preventDefault(); b.nextElementSibling.focus(); }
      if (e.key === 'ArrowUp') { e.preventDefault(); (b.previousElementSibling || search).focus(); }
    });
    $('#studentResults').addEventListener('click', (e) => {
      const b = e.target.closest('button[data-no]');
      if (!b) return;
      chooseStudent(state.students.find((x) => x.no === b.dataset.no));
    });
    document.addEventListener('click', (e) => {
      if (!e.target.closest('.student-pick')) $('#studentResults').hidden = true;
    });
    $('#studentChosen').addEventListener('click', (e) => {
      if (e.target.closest('button')) { chooseStudent(null); $('#studentSearch').focus(); }
    });
    $('#draftBtn').addEventListener('click', draftWithClaude);
    $('#applyForm').addEventListener('submit', saveApplication);

    $('#appAwardFilter').addEventListener('change', (e) => { apply.filter = e.target.value; apply.checked.clear(); drawApps(); });
    $('#appCheckAll').addEventListener('change', (e) => {
      appsShown().forEach((a) => (e.target.checked ? apply.checked.add(a.id) : apply.checked.delete(a.id)));
      drawApps();
    });
    $('#appRows').addEventListener('change', (e) => {
      if (!e.target.matches('input[type=checkbox]')) return;
      if (e.target.checked) apply.checked.add(e.target.dataset.id); else apply.checked.delete(e.target.dataset.id);
      updateAppBar();
    });
    $('#appRows').addEventListener('click', async (e) => {
      const b = e.target.closest('button[data-act]');
      if (!b) return;
      const app = apply.apps.find((a) => a.id === b.dataset.id);
      if (b.dataset.act === 'edit') editApplication(app);
      if (b.dataset.act === 'delete') {
        if (!confirm(`${app.name} 학생의 ${app.award} 신청을 지울까요?`)) return;
        const ok = await run('지우는 중…', () => api('deleteApplication', { id: app.id }));
        if (ok) {
          apply.apps = apply.apps.filter((a) => a.id !== app.id);
          apply.checked.delete(app.id);
          if (apply.editing && apply.editing.id === app.id) resetApplyForm();
          drawApps();
          toast('지웠습니다.');
        }
      }
    });
    $('#recPrintBtn').addEventListener('click', printRecommendations);
    $('#appStatusFilter').addEventListener('change', (e) => { apply.status = e.target.value; apply.checked.clear(); drawApps(); });
    $('#appUnsigned').addEventListener('change', (e) => { apply.unsigned = e.target.checked; apply.checked.clear(); drawApps(); });
    $('#confirmBtn').addEventListener('click', () => changeStatus('확정'));
    $('#rejectBtn').addEventListener('click', () => changeStatus('반려'));
    $('#resetStatusBtn').addEventListener('click', () => changeStatus('신청'));
    $('#signedBtn').addEventListener('click', () => changeSigned(true));
    $('#unsignedBtn').addEventListener('click', () => changeSigned(false));
    $('#excelBtn').addEventListener('click', exportExcel);
  }

  async function enterApply() {
    const data = await run('불러오는 중…', async () => {
      const [students, apps, teachers] = await Promise.all([
        state.students ? Promise.resolve(state.students) : api('listStudents'),
        api('listApplications'),
        isAdmin() ? api('listTeachers') : Promise.resolve(null),
      ]);
      return { students, apps, teachers };
    });
    if (!data) return;
    state.students = data.students;
    apply.apps = data.apps;
    if (data.teachers) {
      state.teachers = data.teachers;
      const names = [...new Set(data.teachers.map((t) => t.name))].sort((a, b) => a.localeCompare(b, 'ko'));
      $('#applyTeacher').innerHTML = '<option value="관리자">관리자 (추천 교사 칸 비움)</option>'
        + names.map((n) => `<option value="${esc(n)}">${esc(n)}</option>`).join('');
    }
    $('#applyTeacherWrap').hidden = !isAdmin();
    $$('#applyCard ~ .card .admin-only, [data-panel=apply] .admin-only').forEach((el) => { el.hidden = !isAdmin(); });
    const awards = applyAwards();
    $('#applyClosed').hidden = awards.length > 0;
    $('#applyForm').hidden = awards.length === 0;
    $('#applyClosed').textContent = isAdmin()
      ? '신청을 받을 상(추천형·실적형)이 없습니다. [상 관리]에서 상을 추가해 주세요.'
      : '지금 신청을 받는 상이 없습니다. 신청 기간에 다시 들어와 주세요.';
    const cur = $('#applyAward').value;
    $('#applyAward').innerHTML = awards.map((a) => `<option value="${esc(a.id)}">${esc(a.name)} (${esc(a.type)})${a.open ? '' : ' — 신청 받기 꺼짐 (관리자만 입력)'}</option>`).join('');
    if (awards.some((a) => a.id === cur)) $('#applyAward').value = cur;
    if (!state.students.length) {
      $('#applyError').textContent = '명렬표가 아직 없습니다. 관리자가 [학생 명렬표]를 올려야 학생을 찾을 수 있습니다.';
    }
    $('#appListTitle').textContent = isAdmin() ? '전체 신청 목록' : '내 신청 목록';
    $('#appTableWrap table').classList.toggle('show-admin', isAdmin());
    updateApplyKind();
    drawApps();
  }

  function currentApplyAward() {
    return state.awards.find((a) => a.id === $('#applyAward').value);
  }

  function updateApplyKind() {
    const a = currentApplyAward();
    const kind = a ? a.type : '추천형';
    $$('#applyForm [data-kind]').forEach((el) => { el.hidden = el.dataset.kind !== kind; });
    $('#awardPurpose').textContent = a && a.purpose ? `상의 취지: ${a.purpose}` : '';
  }

  function showStudentResults() {
    const q = $('#studentSearch').value.trim();
    const box = $('#studentResults');
    if (!q || !state.students) { box.hidden = true; return; }
    const digits = q.replace(/\D/g, '');
    const list = state.students.filter((s) => (digits && s.no.startsWith(digits)) || (!digits && s.name.includes(q))).slice(0, 12);
    box.innerHTML = list.length
      ? list.map((s) => `<button type="button" data-no="${esc(s.no)}"><b>${esc(s.no)}</b> ${esc(s.name)} <span class="muted">${esc(s.dept)}</span></button>`).join('')
      : '<div class="muted" style="padding:8px 12px">찾는 학생이 없습니다.</div>';
    box.hidden = false;
  }

  function chooseStudent(s) {
    apply.student = s || null;
    $('#studentResults').hidden = true;
    $('#studentSearch').value = '';
    $('#studentSearch').closest('label').hidden = !!s;
    const chosen = $('#studentChosen');
    chosen.hidden = !s;
    chosen.innerHTML = s ? `${esc(s.no)} ${esc(s.name)} <span class="muted">${esc(s.dept)}</span><button class="btn small ghost" type="button">바꾸기</button>` : '';
  }

  function resetApplyForm() {
    apply.editing = null;
    chooseStudent(null);
    $('#applyMemo').value = '';
    $('#applyContent').value = '';
    $('#applyRecord').value = '';
    $('#applyError').textContent = '';
    $('#applyTitle').textContent = '신청하기';
    $('#applySaveBtn').textContent = '신청하기';
    $('#applyAward').disabled = false;
    if (isAdmin()) $('#applyTeacher').value = '관리자';
  }

  function editApplication(app) {
    resetApplyForm();
    apply.editing = app;
    if (![...$('#applyAward').options].some((o) => o.value === app.awardId)) {
      $('#applyAward').insertAdjacentHTML('beforeend', `<option value="${esc(app.awardId)}">${esc(app.award)} — 신청 받기 꺼짐</option>`);
    }
    $('#applyAward').value = app.awardId;
    $('#applyAward').disabled = true;
    updateApplyKind();
    const s = (state.students || []).find((x) => x.no === app.no) || { no: app.no, name: app.name, dept: '' };
    chooseStudent(s);
    if (isAdmin()) {
      if (![...$('#applyTeacher').options].some((o) => o.value === app.teacher)) {
        $('#applyTeacher').insertAdjacentHTML('beforeend', `<option value="${esc(app.teacher)}">${esc(app.teacher)}</option>`);
      }
      $('#applyTeacher').value = app.teacher;
    }
    if (app.type === '실적형') $('#applyRecord').value = app.memo || '';
    else { $('#applyMemo').value = app.memo || ''; $('#applyContent').value = app.content || ''; }
    $('#applyTitle').textContent = `${app.name} 학생 신청 고치기`;
    $('#applySaveBtn').textContent = '고친 내용 저장';
    $('#applyCard').scrollIntoView({ behavior: 'smooth', block: 'start' });
  }

  async function draftWithClaude() {
    const a = currentApplyAward();
    const memo = $('#applyMemo').value.trim();
    $('#applyError').textContent = '';
    if (!memo) { $('#applyError').textContent = '먼저 학생에 대해 아는 사실을 메모에 적어 주세요.'; return; }
    if ($('#applyContent').value.trim() && !confirm('지금 추천 내용을 Claude 초안으로 바꿀까요?')) return;
    try {
      const res = await busy('Claude가 초안을 쓰는 중… (10~30초)', () => api('draftRecommendation', { awardId: a.id, memo, style: $('#draftStyle').value }));
      $('#applyContent').value = res.text;
      $('#applyContent').focus();
      toast('초안을 넣었습니다. 사실과 다른 곳이 없는지 꼭 읽고 고쳐 주세요.');
    } catch (e) {
      $('#applyError').textContent = e.message;
    }
  }

  async function saveApplication(e) {
    e.preventDefault();
    $('#applyError').textContent = '';
    const a = currentApplyAward();
    if (!apply.student) { $('#applyError').textContent = '학생을 골라 주세요.'; return; }
    const payload = {
      id: apply.editing && apply.editing.id,
      awardId: a.id,
      studentNo: apply.student.no,
      teacher: isAdmin() ? $('#applyTeacher').value : undefined,
      memo: a.type === '실적형' ? $('#applyRecord').value : $('#applyMemo').value,
      content: a.type === '실적형' ? '' : $('#applyContent').value,
    };
    try {
      const saved = await busy('저장하는 중…', () => api('saveApplication', { app: payload }));
      const i = apply.apps.findIndex((x) => x.id === saved.id);
      if (i >= 0) apply.apps[i] = saved; else apply.apps.push(saved);
      toast(apply.editing ? '고쳤습니다.' : `${saved.name} 학생을 ${saved.award}에 신청했습니다.`);
      apply.filter = saved.awardId;
      resetApplyForm();
      drawApps();
    } catch (err) {
      $('#applyError').textContent = err.message;
    }
  }

  const ALL = '__all';

  function appsShown() {
    return apply.apps.filter((a) => (apply.filter === ALL || a.awardId === apply.filter)
      && (!apply.status || a.status === apply.status)
      && (!apply.unsigned || (!a.signed && a.status !== '반려')))
      .sort((x, y) => String(x.award).localeCompare(String(y.award), 'ko') || x.grade - y.grade || x.cls - y.cls || x.num - y.num);
  }

  function drawApps() {
    const awardIds = [...new Set(apply.apps.map((a) => a.awardId))];
    if (!awardIds.includes(apply.filter) && !(apply.filter === ALL && isAdmin())) apply.filter = awardIds[0] || '';
    $('#appAwardFilter').innerHTML = (isAdmin() && awardIds.length > 1 ? `<option value="${ALL}">전체 상 (${apply.apps.length}명)</option>` : '') + awardIds.map((id) => {
      const n = apply.apps.filter((a) => a.awardId === id).length;
      const name = (apply.apps.find((a) => a.awardId === id) || {}).award;
      return `<option value="${esc(id)}">${esc(name)} (${n}명)</option>`;
    }).join('');
    $('#appAwardFilter').value = apply.filter;
    $('#appAwardFilter').closest('label').hidden = !awardIds.length;
    const rows = appsShown();
    $('#appEmpty').textContent = apply.apps.length ? '조건에 맞는 신청이 없습니다.' : '아직 신청한 학생이 없습니다.';
    $('#appEmpty').hidden = rows.length > 0;
    $('#appTableWrap').hidden = !rows.length;
    $('#appBar').hidden = !rows.length;
    $('#appRows').innerHTML = rows.map((a) => {
      const locked = a.status !== '신청' && !isAdmin();
      return `<tr>
        <td class="check"><input type="checkbox" data-id="${esc(a.id)}" ${apply.checked.has(a.id) ? 'checked' : ''} aria-label="${esc(a.name)} 고르기"></td>
        <td class="num">${esc(a.no)}</td><td>${esc(a.name)}</td><td>${esc(a.award)}</td>
        <td class="admin-col">${esc(a.teacher)}</td>
        <td><span class="status ${esc(a.status)}">${esc(a.status)}</span>${a.reason ? `<span class="reason">${esc(a.reason)}</span>` : ''}</td>
        <td class="admin-col">${a.signed ? '<span class="signed" title="서명본 받음">✓ 받음</span>' : '<span class="muted">—</span>'}</td>
        <td class="muted hide-sm">${esc(a.updated)}</td>
        <td class="nowrap">${locked ? '' : `<button class="btn small" type="button" data-act="edit" data-id="${esc(a.id)}">고치기</button>
          <button class="btn small danger" type="button" data-act="delete" data-id="${esc(a.id)}">지우기</button>`}</td></tr>`;
    }).join('');
    updateAppBar();
  }

  function updateAppBar() {
    const rows = appsShown();
    const n = rows.filter((a) => apply.checked.has(a.id)).length;
    const award = state.awards.find((x) => x.id === apply.filter);
    const isRec = apply.filter !== ALL && (award ? award.type === '추천형' : rows[0] && rows[0].type === '추천형');
    $('#appCheckAll').checked = rows.length > 0 && rows.every((a) => apply.checked.has(a.id));
    $('#recPrintBtn').hidden = !isRec;
    $('#appCount').textContent = n ? `${n}명 골랐습니다`
      : isAdmin() ? '학생을 골라 확정·반려하거나 추천서를 뽑으세요'
        : isRec ? '추천서를 뽑을 학생을 고르세요' : '실적형 상은 추천서가 없습니다.';
    $('#recPrintBtn').disabled = !n;
    ['confirmBtn', 'rejectBtn', 'resetStatusBtn', 'signedBtn', 'unsignedBtn'].forEach((id) => { $('#' + id).disabled = !n; });
  }

  function checkedIds() {
    return appsShown().filter((a) => apply.checked.has(a.id)).map((a) => a.id);
  }

  function mergeApps(changed) {
    changed.forEach((c) => {
      const i = apply.apps.findIndex((a) => a.id === c.id);
      if (i >= 0) apply.apps[i] = c;
    });
    apply.checked.clear();
    drawApps();
  }

  async function changeStatus(status) {
    const ids = checkedIds();
    if (!ids.length) return;
    let reason = '';
    if (status === '반려') {
      reason = prompt(`${ids.length}명을 반려합니다. 선생님께 보일 사유를 적어 주세요. (비워도 됩니다)`, '');
      if (reason === null) return;
    } else if (!confirm(`${ids.length}명을 '${status}'(으)로 바꿀까요?`)) return;
    const changed = await run('바꾸는 중…', () => api('setApplicationStatus', { ids, status, reason }));
    if (changed) { mergeApps(changed); toast(`${changed.length}명을 ${status}(으)로 바꿨습니다.`); }
  }

  async function changeSigned(signed) {
    const ids = checkedIds();
    if (!ids.length) return;
    const changed = await run('저장하는 중…', () => api('setSigned', { ids, signed }));
    if (changed) { mergeApps(changed); toast(signed ? `${changed.length}명 서명본 받음으로 표시했습니다.` : '서명본 표시를 지웠습니다.'); }
  }

  function exportExcel() {
    const rows = appsShown();
    if (!rows.length) { toast('내려받을 신청이 없습니다.', true); return; }
    const data = rows.map((a) => ({
      학년: a.grade, 반: a.cls, 번호: a.num, 성명: a.name, 학번: a.no, 수상명: a.award, 유형: a.type,
      신청교사: a.teacher, 상태: a.status, 반려사유: a.reason, 서명본: a.signed ? '받음' : '',
      '추천 내용 / 실적': a.type === '실적형' ? a.memo : a.content, 신청일: a.created, 고친날: a.updated,
    }));
    const ws = XLSX.utils.json_to_sheet(data);
    ws['!cols'] = [4, 4, 4, 8, 6, 22, 6, 8, 6, 16, 6, 60, 16, 16].map((w) => ({ wch: w }));
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, '신청');
    const awardName = apply.filter === ALL ? '전체' : (rows[0] && rows[0].award) || '';
    const d = new Date();
    const stamp = `${d.getFullYear()}${String(d.getMonth() + 1).padStart(2, '0')}${String(d.getDate()).padStart(2, '0')}`;
    XLSX.writeFile(wb, `수상신청_${awardName}${apply.status ? '_' + apply.status : ''}_${stamp}.xlsx`);
  }

  async function printRecommendations() {
    const ids = appsShown().filter((a) => apply.checked.has(a.id)).map((a) => a.id);
    const award = state.awards.find((x) => x.id === apply.filter);
    if (!award || !award.recFile) {
      toast(`'${award ? award.name : ''}' 추천서 양식이 등록되지 않았습니다. 관리자에게 문의해 주세요.`, true);
      return;
    }
    await run(`추천서 ${ids.length}장을 만드는 중…`, async () => {
      const [tpl, rows] = await Promise.all([loadTemplate(award, 'rec'), api('printApplications', { ids })]);
      await checkFields(tpl, award, 'rec');
      rows.sort((x, y) => x.grade - y.grade || x.cls - y.cls || x.num - y.num);
      const today = NEIS.todayText();
      const records = rows.map((r) => ({
        수상명: r.award, 학번: r.no, 학년: r.grade, 반: r.cls, 번호: r.num, 성명: r.name,
        생년월일: r.birth, 추천내용: r.content, 작성일: today, 추천교사: r.teacher === '관리자' ? '' : r.teacher,
        수상일자: award.awardDate ? NEIS.formatAwardDate(award.awardDate) : '',
      }));
      const blob = await HWPX.build(tpl, records);
      download(blob, `추천서_${award.name}_${records.length === 1 ? records[0].성명 : records.length + '명'}.hwpx`);
      toast('내려받았습니다. 한글에서 열어 인쇄하세요.');
    });
  }

  /* ───────────── 학생 명렬표 ───────────── */

  let pendingRoster = null;

  function initRoster() {
    const drop = $('#rosterDrop');
    $('#rosterFile').addEventListener('change', (e) => e.target.files.length && readRoster(Array.from(e.target.files)));
    ['dragenter', 'dragover'].forEach((t) => drop.addEventListener(t, (e) => { e.preventDefault(); drop.classList.add('over'); }));
    ['dragleave', 'drop'].forEach((t) => drop.addEventListener(t, (e) => { e.preventDefault(); drop.classList.remove('over'); }));
    drop.addEventListener('drop', (e) => e.dataTransfer.files.length && readRoster(Array.from(e.dataTransfer.files)));
    $('#rosterUploadBtn').addEventListener('click', uploadRoster);
  }

  async function loadRoster() {
    const list = await run('명렬표를 불러오는 중…', () => api('rosterSummary'));
    if (list) { state.roster = list; renderRoster(); }
  }

  async function readRoster(files) {
    const byClass = new Map();
    const errors = [];
    const dups = [];
    for (const f of files) {
      try {
        const c = NEIS.parseRoster(await f.arrayBuffer());
        const key = `${c.grade}-${c.cls}`;
        if (byClass.has(key)) dups.push(`${c.grade}학년 ${c.cls}반`);
        byClass.set(key, c);
      } catch (e) {
        errors.push(`${f.name}: ${e.message}`);
      }
    }
    $('#rosterFile').value = '';
    if (!byClass.size) { toast(errors[0] || '읽을 수 있는 파일이 없습니다.', true); return; }
    const classes = Array.from(byClass.values()).sort((a, b) => a.grade - b.grade || a.cls - b.cls);
    pendingRoster = classes;
    const saved = new Map(state.roster.map((r) => [`${r.grade}-${r.cls}`, r.count]));
    $('#rosterPreviewRows').innerHTML = classes.map((c) => {
      const old = saved.get(`${c.grade}-${c.cls}`);
      return `<tr><td>${c.grade}학년 ${c.cls}반</td><td>${esc(c.dept)}</td><td class="num">${c.students.length}명</td>
        <td class="num muted">${old === undefined ? '새로 추가' : old + '명 → 바뀜'}</td></tr>`;
    }).join('') + `<tr><th>합계</th><td></td><th class="num">${classes.reduce((n, c) => n + c.students.length, 0)}명</th><td></td></tr>`;
    const warns = [];
    if (dups.length) warns.push(`같은 반 파일이 두 번 들어왔습니다(${[...new Set(dups)].join(', ')}). 나중 파일 하나만 씁니다.`);
    if (errors.length) warns.push(`읽지 못한 파일: ${errors.join(' / ')}`);
    $('#rosterWarn').textContent = warns.join(' ');
    $('#rosterReplaceAll').checked = false;
    $('#rosterPreview').hidden = false;
  }

  async function uploadRoster() {
    if (!pendingRoster) return;
    const replaceAll = $('#rosterReplaceAll').checked;
    if (replaceAll && !confirm('저장된 명렬표를 모두 지우고 이 파일들로 새로 채울까요? 여기 없는 반은 사라집니다.')) return;
    const total = pendingRoster.reduce((n, c) => n + c.students.length, 0);
    const list = await run(`${pendingRoster.length}개 반, ${total}명을 올리는 중…`, () => api('uploadRoster', {
      replaceAll,
      classes: pendingRoster.map((c) => ({ grade: c.grade, cls: c.cls, dept: c.dept, students: c.students })),
    }));
    if (!list) return;
    state.roster = list;
    state.students = null; // 학생 찾기 목록은 다시 받는다
    pendingRoster = null;
    $('#rosterPreview').hidden = true;
    renderRoster();
    toast(`${total}명을 올렸습니다.`);
  }

  function renderRoster() {
    const list = state.roster;
    const total = list.reduce((n, r) => n + r.count, 0);
    $('#rosterTotal').textContent = list.length ? `${list.length}개 반 · ${total}명` : '';
    if (!list.length) {
      $('#rosterSummary').innerHTML = '<div class="empty">아직 올린 명렬표가 없습니다.</div>';
      return;
    }
    const grades = [...new Set(list.map((r) => r.grade))].sort();
    $('#rosterSummary').innerHTML = grades.map((g) => {
      const rows = list.filter((r) => r.grade === g);
      const maxCls = Math.max(...rows.map((r) => r.cls));
      const cells = [];
      for (let c = 1; c <= maxCls; c++) {
        const r = rows.find((x) => x.cls === c);
        cells.push(r
          ? `<div class="roster-class" title="${esc(r.uploaded)} 올림"><b>${c}반</b> ${r.count}명<small>${esc(r.dept)}</small></div>`
          : `<div class="roster-class missing"><b>${c}반</b> 없음<small>&nbsp;</small></div>`);
      }
      return `<div class="roster-grade"><b>${g}학년</b>${cells.join('')}</div>`;
    }).join('');
  }

  /* ───────────── 교사 명단 ───────────── */

  function initTeachers() {
    $('#teacherSaveBtn').addEventListener('click', async () => {
      $('#teacherError').textContent = '';
      const lines = $('#teacherInput').value.split(/\r?\n/).map((l) => l.trim()).filter(Boolean);
      const teachers = [];
      const bad = [];
      lines.forEach((l) => {
        const m = l.match(/^([^\s,\t]+)[\s,\t]+(?:\d{3}[- ]?\d{3,4}[- ]?)?(\d{4})(?:[\s,\t]+(.*))?$/);
        if (m) teachers.push({ name: m[1], last4: m[2], memo: (m[3] || '').trim() });
        else bad.push(l);
      });
      if (bad.length) { $('#teacherError').textContent = '알아볼 수 없는 줄: ' + bad.join(' / '); return; }
      if (!teachers.length) return;
      const res = await run('등록하는 중…', () => api('saveTeachers', { teachers }));
      if (!res) return;
      state.teachers = res.teachers;
      $('#teacherInput').value = '';
      renderTeachers();
      toast(`${res.added}명을 새로 등록했습니다.`);
    });
    $('#teacherRows').addEventListener('click', async (e) => {
      const b = e.target.closest('[data-del-teacher]');
      if (!b) return;
      const t = state.teachers.find((x) => x.id === b.dataset.delTeacher);
      if (!confirm(`${t.name} 선생님을 명단에서 뺄까요?`)) return;
      const list = await run('빼는 중…', () => api('deleteTeacher', { id: t.id }));
      if (list) { state.teachers = list; renderTeachers(); }
    });
  }

  async function loadTeachers() {
    const list = await run('명단을 불러오는 중…', () => api('listTeachers'));
    if (list) { state.teachers = list; renderTeachers(); }
  }

  function renderTeachers() {
    const list = state.teachers.slice().sort((a, b) => String(a.name).localeCompare(String(b.name), 'ko'));
    $('#teacherCount').textContent = `${list.length}명`;
    $('#teacherRows').innerHTML = list.length
      ? list.map((t) => `<tr><td>${esc(t.name)}</td><td class="muted">${esc(t.memo)}</td><td class="muted hide-sm">${esc(t.created)}</td>
        <td><button class="btn small danger" type="button" data-del-teacher="${esc(t.id)}">빼기</button></td></tr>`).join('')
      : '<tr><td colspan="4" class="muted">아직 없습니다.</td></tr>';
  }

  /* ───────────── 시작 ───────────── */

  function start() {
    if (CFG.SCHOOL_NAME) {
      $('#brandName').textContent = `${CFG.SCHOOL_NAME} 수상 관리`;
      document.title = `${CFG.SCHOOL_NAME} 수상 관리`;
    }
    initLogin();
    initTabs();
    initPrint();
    initLedger();
    initAwards();
    initTeachers();
    initRoster();
    initApply();
    if (!API_OK) {
      if (CFG.API_URL) {
        $('#setupMsg').innerHTML = `지금 들어 있는 주소 <code>${esc(CFG.API_URL)}</code>는 서버 주소가 아닙니다.<br>`
          + 'Apps Script에서 <b>배포 → 배포 관리</b>에 있는 <b>웹 앱 URL</b>(<code>https://script.google.com/macros/s/…/exec</code>)을 <code>docs/config.js</code>의 API_URL에 넣어 주세요.';
      }
      showView('setupView');
      return;
    }
    if (state.session && state.session.token) enter().catch(() => logout());
    else showView('loginView');
  }

  start();
})();
