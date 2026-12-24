// ==UserScript==
// @name         YONSEI 미결함
// @namespace    yonsei-tools
// @version      0.1.1
// @updateURL    https://raw.githubusercontent.com/ggomaceo-art/yonsei-tools/main/pending-doc-alert.user.js
// @downloadURL  https://raw.githubusercontent.com/ggomaceo-art/yonsei-tools/main/pending-doc-alert.user.js
// @description  겸직 부서별 결재대기 · 진행 중 상신문서를 한 화면에서 확인
// @match        https://ysgw.yonsei.ac.kr/gw/userMain.do*
// @noframes
// @grant        none
// ==/UserScript==

(function () {
  'use strict';
  if (document.getElementById('_content')) return; // 메인화면에서만 표시

  const KEY_CACHE = 'ypa_cache2';   // 마지막 조회 결과
  const KEY_ORIGIN = 'ypa_origin'; // 부서를 바꾸기 전 원래 부서
  const KEY_LOCK = 'ypa_lock';     // 다른 탭 동시 실행 방지
  const STALE_DAYS = 3;
  let running = false;

  const load = (k) => { try { return JSON.parse(localStorage.getItem(k)); } catch (e) { return null; } };
  const save = (k, v) => localStorage.setItem(k, JSON.stringify(v));

  // ───────── 서버 조회 ─────────
  async function post(url, params) {
    const res = await fetch(url, {
      method: 'POST',
      credentials: 'same-origin',
      headers: { 'X-Requested-With': 'XMLHttpRequest', 'Content-Type': 'application/x-www-form-urlencoded; charset=UTF-8' },
      body: new URLSearchParams(params || {}),
    });
    if (!res.ok) throw new Error('서버 응답 오류 ' + res.status);
    return res;
  }
  async function postJson(url, params) {
    const res = await post(url, params);
    try { return await res.json(); }
    catch (e) { throw new Error('조회 실패 (로그인이 만료되었을 수 있습니다)'); }
  }

  const getDepts = async () => (await postJson('/gw/getPositionList.do')).positionList;

  async function currentDept() {
    const html = await (await fetch('/gw/userMain.do', { credentials: 'same-origin', cache: 'no-store' })).text();
    const m = html.match(/curTr\s*=\s*["']1204["']\s*\+\s*["'](\d+)["']/);
    if (!m) throw new Error('현재 부서를 확인할 수 없습니다');
    return m[1];
  }

  async function switchDept(dept) {
    await post('/gw/systemx/changeUserPositionProc.do', { seq: dept.seq });
    const now = await currentDept();
    if (now !== String(dept.deptSeq)) throw new Error('부서 변경 실패: ' + dept.deptName);
  }

  // 상단 프로필의 "…-이름(사번)"에서 내 이름을 읽습니다
  function myName() {
    const m = document.body.innerText.match(/-\s*([가-힣]{2,5})\s*\([A-Z]?\d{5,}\)/);
    return m ? m[1] : null;
  }

  const ymd = (d) => d.getFullYear() + '-' + String(d.getMonth() + 1).padStart(2, '0') + '-' + String(d.getDate()).padStart(2, '0');

  async function readDocs(dept) {
    const today = new Date();
    const from = new Date(today.getFullYear() - 1, today.getMonth(), today.getDate());
    const page = { searchKeyword: '', selectSearchType: '', page: 1, skip: 0 };

    const sent = await postJson('/ea/neos/edoc/eapproval/reportstoragebox/getReportDocList.do', {
      ...page, fromDate: ymd(from), toDate: ymd(today), docflag_select: '', selectStatus: '', pageSize: 1000, take: 1000,
    });
    const rows = sent.list || [];

    // 전자결재 쪽이 아직 이전 부서를 보고 있으면 잘못된 결과이므로 버립니다
    if (rows.some((r) => r.C_DIORGCODE && String(r.C_DIORGCODE) !== String(dept.deptSeq))) {
      throw new Error('전자결재에 부서 변경이 반영되지 않았습니다');
    }

    const wait = await postJson('/ea/neos/edoc/eapproval/approvalbox/getApprovalStandingList.do', { ...page, pageSize: 100, take: 100 });

    // 결재완료(008)·회수(005)·삭제(d)·임시저장 문서는 제외
    const open = rows.filter((r) => !['008', '005', 'd'].includes(String(r.C_DISTATUS)) && !/완료|회수|삭제|임시/.test(String(r.DOCSTSNAME)));
    // 결재자가 본인인 문서는 아직 다음 결재자에게 넘어가지 않은 것이므로 목록에서 뺍니다
    const me = myName();
    const isSelf = (r) => me !== null && String(r.DOCSTSNAME).includes('(' + me + ')');

    return {
      verified: rows.length > 0,
      held: open.filter(isSelf).length,
      mine: open
        .filter((r) => !isSelf(r))
        .map((r) => ({ title: r.C_DITITLE, date: r.C_DIWRITEDAY, status: r.DOCSTSNAME })),
      todo: (wait.list || []).map((r) => ({
        title: r.C_DITITLE, date: r.C_DIWRITEDAY, status: r.DOCSTATUS_NM,
        from: [r.DEPTNAME, r.USERNAME].filter(Boolean).join(' '),
      })),
    };
  }

  // ───────── 업데이트 (부서 자동 전환) ─────────
  async function update(testOnly) {
    if (running) return;
    const lock = load(KEY_LOCK);
    if (lock && Date.now() - lock < 120000) return alert('다른 탭에서 조회 중입니다. 잠시 후 다시 눌러주세요.');
    const ok = confirm(
      '겸직 부서를 잠시 바꿔가며 조회합니다.\n\n' +
      '작성 중인 기안문·결재 창이나 다른 그룹웨어 탭이 있으면 닫아주세요.\n' +
      '조회가 끝날 때까지 이 창을 닫지 마세요.\n\n계속할까요?'
    );
    if (!ok) return;

    running = true;
    save(KEY_LOCK, Date.now());
    window.addEventListener('beforeunload', warnLeave);
    let origin = null;
    const results = [];
    try {
      const depts = await getDepts();
      const originId = await currentDept();
      origin = depts.find((d) => String(d.deptSeq) === originId);
      if (!origin) throw new Error('원래 부서를 찾을 수 없어 중단합니다');
      save(KEY_ORIGIN, origin);

      // 시험 모드는 다른 부서 1곳만 다녀옵니다
      const targets = testOnly ? depts.filter((d) => d !== origin).slice(0, 1) : depts;
      for (let i = 0; i < targets.length; i++) {
        const d = targets[i];
        message(`조회 중… ${d.deptName} (${i + 1}/${targets.length})`);
        save(KEY_LOCK, Date.now());
        try {
          await switchDept(d);
          results.push({ name: d.deptName, ...(await readDocs(d)) });
        } catch (e) {
          results.push({ name: d.deptName, error: e.message });
        }
      }
    } catch (e) {
      alert('조회 중단: ' + e.message);
    } finally {
      if (origin) await restore(origin);
      window.removeEventListener('beforeunload', warnLeave);
      localStorage.removeItem(KEY_LOCK);
      running = false;
    }

    if (testOnly && results[0]) {
      const r = results[0];
      message(r.error ? `시험 실패: ${r.error}` : `시험 성공: ${r.name} 조회 후 복귀` + (r.verified ? '' : ' (문서가 없어 반영 여부는 미확인)'));
    } else if (results.length) {
      save(KEY_CACHE, { at: new Date().toLocaleString('ko-KR'), results });
      render();
    }
  }

  function warnLeave(e) { e.preventDefault(); e.returnValue = ''; }

  async function restore(origin) {
    try {
      message('원래 부서로 되돌리는 중…');
      await switchDept(origin);
      localStorage.removeItem(KEY_ORIGIN);
      if (typeof window.mailSessionReset === 'function') window.mailSessionReset();
      warning.style.display = 'none';
      message('');
    } catch (e) {
      showWarning(origin);
    }
  }

  // ───────── 화면 ─────────
  const el = (tag, css, text) => {
    const n = document.createElement(tag);
    if (css) n.style.cssText = css;
    if (text) n.textContent = text;
    return n;
  };

  const btn = el('button', 'position:fixed;right:24px;bottom:24px;z-index:99998;padding:12px 18px;border:0;border-radius:24px;background:#0a4da2;color:#fff;font-weight:bold;cursor:pointer;box-shadow:0 3px 10px rgba(0,0,0,.3)', '📋 미결함');
  const panel = el('div', 'display:none;position:fixed;right:24px;bottom:80px;z-index:99999;width:420px;max-height:70vh;overflow:auto;background:#fff;color:#222;border:1px solid #ccd;border-radius:10px;box-shadow:0 6px 24px rgba(0,0,0,.25);padding:14px;font-size:13px;text-align:left');
  const head = el('div', 'display:flex;gap:8px;align-items:center;margin-bottom:8px');
  const stamp = el('span', 'flex:1;color:#777;font-size:12px');
  const updateBtn = el('button', 'cursor:pointer;padding:4px 10px', '🔄 업데이트');
  const testBtn = el('button', 'cursor:pointer;padding:4px 10px', '전환 시험');
  const status = el('div', 'color:#0a4da2;margin-bottom:6px');
  const warning = el('div', 'display:none;background:#fdecec;color:#b00020;padding:8px;border-radius:6px;margin-bottom:8px');
  const counts = el('div', 'background:#f4f6fb;padding:8px;border-radius:6px;margin-bottom:8px');
  const body = el('div');
  head.append(stamp, testBtn, updateBtn);
  panel.append(warning, head, status, counts, body);
  document.body.append(panel, btn);

  btn.onclick = () => { panel.style.display = panel.style.display === 'none' ? 'block' : 'none'; if (panel.style.display === 'block') refreshCounts(); };
  updateBtn.onclick = () => run(false);
  testBtn.onclick = () => run(true);

  async function run(testOnly) {
    updateBtn.disabled = testBtn.disabled = true;
    await update(testOnly);
    updateBtn.disabled = testBtn.disabled = false;
    refreshCounts();
  }

  function message(t) { status.textContent = t; }

  function showWarning(origin) {
    warning.textContent = `⚠ 원래 부서(${origin.deptName})로 돌아가지 못했을 수 있습니다. `;
    const b = el('button', 'cursor:pointer', '되돌리기');
    b.onclick = () => restore(origin);
    warning.append(b);
    warning.style.display = 'block';
    panel.style.display = 'block';
  }

  // 부서를 바꾸지 않고 읽을 수 있는 결재대기 건수
  async function refreshCounts() {
    try {
      const depts = await getDepts();
      let total = 0;
      counts.replaceChildren(el('div', 'font-weight:bold', '부서별 결재대기 (실시간)'));
      depts.forEach((d) => {
        const n = Number(d.eapproval) || 0;
        total += n;
        counts.append(el('div', n ? 'color:#b00020;font-weight:bold' : '', `${d.deptName}: ${n}건`));
      });
      btn.textContent = total ? `📋 미결함 (${total})` : '📋 미결함';
    } catch (e) {
      counts.textContent = e.message;
    }
  }

  function daysSince(date) {
    const m = String(date || '').match(/(\d{4})\D?(\d{2})\D?(\d{2})/);
    if (!m) return null;
    return Math.floor((new Date().setHours(0, 0, 0, 0) - new Date(m[1], m[2] - 1, m[3])) / 86400000);
  }

  function item(label, doc) {
    const days = daysSince(doc.date);
    const stale = days !== null && days >= STALE_DAYS;
    const box = el('div', 'padding:5px 0;border-top:1px solid #eee');
    box.append(el('div', '', `[${label}] ${doc.title}`));
    const info = [doc.status, doc.from, days === null ? '' : `기안 ${days}일 경과`].filter(Boolean).join(' · ');
    box.append(el('div', 'font-size:12px;color:' + (stale ? '#b00020' : '#777'), info + (stale ? ' ⚠' : '')));
    return box;
  }

  function render() {
    const cache = load(KEY_CACHE);
    body.replaceChildren();
    if (!cache) {
      stamp.textContent = '아직 조회하지 않았습니다';
      return;
    }
    stamp.textContent = cache.at + ' 확인';
    cache.results.forEach((r) => {
      body.append(el('div', 'font-weight:bold;margin-top:10px', '▼ ' + r.name));
      if (r.error) return body.append(el('div', 'color:#b00020', r.error));
      r.todo.forEach((d) => body.append(item('결재할 문서', d)));
      r.mine.forEach((d) => body.append(item('상신 진행', d)));
      if (r.held) body.append(el('div', 'color:#999;font-size:12px', `본인 단계에 머문 문서 ${r.held}건은 목록에서 제외`));
      if (!r.todo.length && !r.mine.length) {
        body.append(el('div', 'color:#777', r.verified ? '미결 문서 없음' : '조회 결과 없음 (부서 반영 여부 미확인)'));
      }
    });
  }

  render();
  refreshCounts();

  // 이전 조회가 중간에 끊겼다면 원래 부서를 확인합니다
  (async () => {
    const origin = load(KEY_ORIGIN);
    const lock = load(KEY_LOCK);
    if (!origin || (lock && Date.now() - lock < 120000)) return;
    try {
      if ((await currentDept()) === String(origin.deptSeq)) localStorage.removeItem(KEY_ORIGIN);
      else showWarning(origin);
    } catch (e) { /* 로그인 전이면 다음에 확인 */ }
  })();
})();
