// ==UserScript==
// @name         YONSEI 미결함
// @namespace    yonsei-tools
// @version      0.5.3
// @updateURL    https://raw.githubusercontent.com/ggomaceo-art/yonsei-tools/main/pending-doc-alert.user.js
// @downloadURL  https://raw.githubusercontent.com/ggomaceo-art/yonsei-tools/main/pending-doc-alert.user.js
// @description  겸직 부서별 미결 문서와 결재선을 한 화면에서 확인하고 바로 열기
// @match        https://ysgw.yonsei.ac.kr/gw/userMain.do*
// @noframes
// @grant        none
// ==/UserScript==

(function () {
  'use strict';
  if (document.getElementById('_content')) return; // 메인화면에서만 표시

  // 한 PC를 여러 사람이 쓰는 경우를 위해 조회 결과는 사번별로 따로 저장합니다
  const EMP = (document.body.innerText.match(/\(([A-Z]?\d{5,})\)/) || [])[1] || 'me';
  const KEY_CACHE = 'ypa_cache3_' + EMP; // 부서별 마지막 조회 결과
  const KEY_NOTE = 'ypa_note';     // 문서를 열려고 부서를 바꾼 뒤 보여줄 안내
  const KEY_ORIGIN = 'ypa_origin_' + EMP; // 부서를 바꾸기 전 원래 부서
  const KEY_LOCK = 'ypa_lock';     // 다른 탭 동시 실행 방지
  const KEY_SMS = 'ypa_sms_' + EMP; // 문서별 마지막 문자 요청 (날짜·받는 분 이름만 저장)
  const STALE_DAYS = 3;
  let running = false;
  let switchCount = 0; // 조회 도중 부서가 바뀌었는지 확인용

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
    const m = html.match(/curTr\s*=\s*["']\d+["']\s*\+\s*["'](\d+)["']/);
    if (!m) throw new Error('현재 부서를 확인할 수 없습니다');
    return m[1];
  }

  async function switchDept(dept) {
    if ((await currentDept()) === String(dept.deptSeq)) return; // 이미 해당 부서
    switchCount++;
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

  // 결재선: in_sign = 결재 완료, 그 뒤 첫 번째 칸 = 지금 차례
  function parseLine(html) {
    const doc = new DOMParser().parseFromString(html, 'text/html');
    return [...doc.querySelectorAll('td.sign_ta_set')]
      .filter((td) => !td.classList.contains('nullbox'))
      .map((td) => {
        const t = td.textContent.replace(/\s+/g, ' ').trim();
        const who = t.match(/\[([^\]]*)\]\s*([가-힣A-Za-z]+)/);
        const time = (t.match(/결재\s*(\d{4}-\d{2}-\d{2}\s*\d{2}:\d{2})/) || [])[1] || '';
        return {
          role: t.split(' ')[0], pos: who ? who[1] : '', name: who ? who[2] : '',
          time, done: td.classList.contains('in_sign') || time !== '',
        };
      })
      .filter((step) => step.name);
  }

  async function readLine(key) {
    try {
      const res = await fetch('/ea/edoc/eapproval/workflow/approvalLineViewPopup.do?' + new URLSearchParams({ diKeyCode: key }), { credentials: 'same-origin' });
      return res.ok ? parseLine(await res.text()) : [];
    } catch (e) {
      return [];
    }
  }

  const toDoc = (r, kind) => ({
    kind,
    key: r.C_DIKEYCODE,
    title: r.C_DITITLE,
    date: r.C_DIWRITEDAY,
    status: kind === 'todo' ? r.DOCSTATUS_NM : r.DOCSTSNAME,
    from: kind === 'todo' ? [r.DEPTNAME, r.USERNAME].filter(Boolean).join(' ') : '',
    // 문서 열기에 필요한 값
    open: { diSeqNum: r.C_DISEQNUM, miSeqNum: r.C_MISEQNUM, tiFormGb: r.C_TIFORMGB, diStatus: r.C_DISTATUS },
  });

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

    const docs = (wait.list || []).map((r) => toDoc(r, 'todo'));
    const seen = new Set(docs.map((d) => String(d.key)));
    open.filter((r) => !seen.has(String(r.C_DIKEYCODE))).forEach((r) => docs.push(toDoc(r, 'sent')));
    for (const d of docs) d.line = await readLine(d.key);

    return { verified: rows.length > 0, docs, at: new Date().toLocaleString('ko-KR') };
  }

  function saveResult(dept, result) {
    const cache = load(KEY_CACHE) || {};
    cache[String(dept.deptSeq)] = result;
    save(KEY_CACHE, cache);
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
          const r = await readDocs(d);
          results.push({ name: d.deptName, ...r });
          if (!testOnly) saveResult(d, r);
        } catch (e) {
          results.push({ name: d.deptName, error: e.message });
          if (!testOnly) saveResult(d, { error: e.message, docs: [], at: new Date().toLocaleString('ko-KR') });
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

  // ───────── 문서 열기 (필요하면 해당 부서로 전환) ─────────
  async function openDoc(deptSeq, doc) {
    if (running) return;
    const lock = load(KEY_LOCK);
    if (lock && Date.now() - lock < 120000) return message('다른 탭에서 조회 중입니다. 잠시 후 다시 눌러주세요.');
    // 팝업 차단을 피하려면 클릭 즉시 창부터 열어야 합니다
    const win = window.open('', 'ypaDoc_' + doc.key, 'width=1000,height=850,scrollbars=yes,resizable=yes');
    if (!win) return message('팝업이 차단되었습니다. 주소창 오른쪽에서 이 사이트의 팝업을 허용해주세요.');
    running = true;
    try {
      win.document.title = '문서 여는 중…';
      const depts = await getDepts();
      const curId = await currentDept();
      const target = depts.find((d) => String(d.deptSeq) === String(deptSeq));
      if (!target) throw new Error('해당 부서를 찾을 수 없습니다');
      const switched = curId !== String(deptSeq);
      if (switched) {
        message(`${target.deptName}(으)로 전환 중…`);
        await switchDept(target);
      }
      const q = new URLSearchParams({ multiViewYN: 'Y', diKeyCode: doc.key, socketList: 'Y' });
      Object.entries(doc.open || {}).forEach(([k, v]) => { if (v !== undefined && v !== null) q.set(k, v); });
      win.location.href = location.origin + '/ea/edoc/eapproval/docCommonDraftView.do?' + q;
      message('');
      if (switched) {
        // 화면에 보이는 부서와 실제 부서가 어긋나지 않도록 메인화면을 새로 고칩니다
        sessionStorage.setItem(KEY_NOTE, JSON.stringify({ from: curId, to: target.deptName }));
        setTimeout(() => {
          if (typeof window.mailSessionReset === 'function') window.mailSessionReset();
          location.reload();
        }, 2500);
      }
    } catch (e) {
      win.close();
      message('문서를 열지 못했습니다: ' + e.message);
    } finally {
      running = false;
    }
  }

  // ───────── 결재 요청 문자 (SMS 위젯으로 전달) ─────────
  const HONORIFIC = { '대학장': '학장' }; // 결재선 직위 → 부를 때 쓰는 직함

  function requestText(deptName, doc, line, cur) {
    const me = myName();
    const mineStep = line.find((s) => s.name === me);
    const to = HONORIFIC[cur.pos] || cur.pos || '선생';
    const from = (mineStep && mineStep.pos) || '담당자';
    return `${to}님,\n안녕하세요.${me ? ` ${me} ${from}입니다.` : ''}\n${deptName} '${doc.title}' 건에 대해 결재 요청드립니다.\n바쁘시겠지만 그룹웨어에서 확인 및 결재 부탁드리겠습니다.\n\n감사합니다.\n\n- ${me ? me + ' ' : ''}${from} 올림`;
  }

  // 같은 문서를 같은 분께 요청한 기록
  function requested(doc, cur) {
    const r = (load(KEY_SMS) || {})[doc.key];
    return r && cur && r.name === cur.name ? r.at : '';
  }

  function requestSms(deptName, doc, line, cur) {
    let answered = false;
    const onAck = () => { answered = true; };
    document.addEventListener('ysw-sms-ack', onAck);
    document.dispatchEvent(new CustomEvent('ysw-sms-request', {
      detail: JSON.stringify({ docKey: String(doc.key), name: cur.name, pos: cur.pos, message: requestText(deptName, doc, line, cur) }),
    }));
    setTimeout(() => {
      document.removeEventListener('ysw-sms-ack', onAck);
      if (answered) panel.classList.remove('on'); // SMS 창이 가려지지 않게
      else message('SMS 위젯이 응답하지 않습니다. SMS 바로가기 위젯 2.0.0 이상을 설치·업데이트한 뒤 새로고침해주세요.');
    }, 300);
  }

  document.addEventListener('ysw-sms-sent', (e) => {
    try {
      const { docKey, name } = JSON.parse(e.detail);
      const all = load(KEY_SMS) || {};
      const d = new Date();
      all[docKey] = { name, at: `${d.getMonth() + 1}/${d.getDate()}` };
      save(KEY_SMS, all);
      render();
    } catch (err) { /* 기록만 건너뜀 */ }
  });

  // ───────── 화면 ─────────
  const CSS = `
    :host{all:initial}
    *{box-sizing:border-box;font-family:Pretendard,'Noto Sans KR','Malgun Gothic',sans-serif}
    button{cursor:pointer}
    button:disabled{opacity:.5;cursor:default}
    .fab{position:fixed;right:24px;bottom:24px;z-index:99998;display:flex;align-items:center;gap:8px;padding:12px 18px;border:2px solid #fff;border-radius:999px;background:#003876;color:#fff;font-size:14px;font-weight:700;box-shadow:0 4px 14px rgba(0,30,70,.35)}
    .badge{min-width:22px;padding:1px 7px;border-radius:999px;background:#fff;color:#003876;font-size:12px;font-weight:800;text-align:center}
    .panel{display:none;position:fixed;right:24px;bottom:84px;z-index:99999;width:480px;max-width:calc(100vw - 32px);max-height:min(760px,calc(100vh - 108px));flex-direction:column;overflow:hidden;background:#f3f5f9;color:#1b2330;border-radius:14px;box-shadow:0 12px 36px rgba(0,30,70,.3);font-size:13px;line-height:1.45;text-align:left}
    .panel.on{display:flex}
    header{background:#003876;color:#fff;padding:14px 16px 12px;border-bottom:3px solid #b8975a}
    header small{display:block;font-size:11px;letter-spacing:.04em;color:#c9d6ea}
    header .row{display:flex;align-items:center;gap:6px;margin-top:2px}
    header h1{flex:1;margin:0;font-size:17px;font-weight:800;color:#fff}
    header button{border:1px solid rgba(255,255,255,.45);border-radius:6px;background:transparent;color:#fff;padding:5px 10px;font-size:12px}
    header button.main{background:#fff;color:#003876;font-weight:800;border-color:#fff}
    .filters{display:flex;gap:6px;padding:9px 12px;background:#fff;border-bottom:1px solid #dde2ec}
    .chip{border:1px solid #c5ccd8;border-radius:999px;background:#fff;padding:3px 11px;font-size:12px;font-weight:700;color:#4a5466}
    .chip.red{color:#c0392b;border-color:#e3b1ab}
    .chip.on{background:#003876;border-color:#003876;color:#fff}
    .scroll{flex:1 1 auto;min-height:0;overflow:auto;padding:0 10px 8px}
    .note,.warn{display:none;padding:9px 11px;border-radius:8px;margin-bottom:8px;background:#e6eefb;color:#003876}
    .warn{background:#fdecec;color:#a3001f}
    .note button,.warn button{margin-left:6px;border:1px solid currentColor;border-radius:6px;background:#fff;color:inherit;padding:2px 8px;font-size:12px}
    .status{color:#0057b8;font-weight:700;margin:0 2px 6px}
    .status:empty{display:none}
    .dept{position:sticky;top:0;z-index:1;display:flex;align-items:center;gap:7px;width:100%;padding:8px 2px 6px;border:0;background:#f3f5f9;text-align:left;font-weight:800;color:#003876;font-size:13.5px}
    .dept .fold{width:11px;color:#8a93a3;font-size:10px}
    .count{padding:0 8px;border-radius:999px;background:#003876;color:#fff;font-size:12px}
    .count.zero{background:#c5ccd8}
    .tag{padding:0 6px;border:1px solid #b8975a;border-radius:4px;color:#7d6330;font-size:11px;font-weight:700}
    .at{margin-left:auto;color:#8a93a3;font-size:11px;font-weight:400}
    .empty{color:#8a93a3;padding:0 2px}
    .err{color:#a3001f;padding:0 2px 6px}
    .card{background:#fff;border:1px solid #dde2ec;border-left:4px solid #003876;border-radius:9px;margin-bottom:5px}
    .card.mine{border-left-color:#c0392b}
    .sum{display:flex;align-items:center;gap:8px;width:100%;padding:6px 9px;border:0;background:none;text-align:left;color:#1b2330}
    .sum:hover{background:#f7f9fd}
    .txt{flex:1;min-width:0}
    .title{display:block;font-size:13px;font-weight:700;overflow:hidden;text-overflow:ellipsis;white-space:nowrap}
    .card.open .title{white-space:normal}
    .sub{display:block;font-size:11.5px;color:#0057b8;font-weight:700}
    .mine .sub{color:#c0392b}
    .days{color:#8a93a3;font-weight:400}
    .days.old{color:#a3001f;font-weight:700}
    .dots{display:flex;gap:3px;flex:none}
    .dot{width:9px;height:9px;border-radius:50%;background:#d5dbe6}
    .dot.done{background:#003876}
    .dot.cur{background:#fff;border:2px solid #b8975a}
    .detail{padding:0 9px 9px}
    .line{display:flex;gap:4px;margin-top:3px}
    .step{flex:1;min-width:0;border-radius:7px;padding:5px 3px;text-align:center;font-size:11px;background:#f3f5f9;color:#8a93a3;border:1px dashed #c5ccd8}
    .step b{display:block;font-size:12px;overflow:hidden;text-overflow:ellipsis;white-space:nowrap}
    .step span{display:block;overflow:hidden;text-overflow:ellipsis;white-space:nowrap}
    .step.done{background:#003876;color:#fff;border:1px solid #003876}
    .step.cur{background:#fff7e3;color:#6d5012;border:2px solid #b8975a}
    .from{margin-top:6px;color:#6b7485;font-size:12px}
    .go{display:block;margin:8px 0 0 auto;border:1px solid #003876;border-radius:6px;background:#fff;color:#003876;padding:4px 12px;font-size:12px;font-weight:700}
    .go:hover{background:#003876;color:#fff}
    .acts{display:flex;justify-content:flex-end;gap:6px;margin-top:8px}
    .acts .go{margin:0}
    footer{padding:5px 14px;background:#fff;border-top:1px solid #eef0f5;display:flex;align-items:center;color:#8a93a3;font-size:11px}
    footer button{margin-left:auto;border:0;background:none;color:#6b7485;font-size:11px;text-decoration:underline}
  `;

  const el = (tag, cls, text) => {
    const n = document.createElement(tag);
    if (cls) n.className = cls;
    if (text) n.textContent = text;
    return n;
  };

  const host = el('div');
  host.id = 'ypa-host';
  const root = host.attachShadow({ mode: 'open' });
  const style = el('style');
  style.textContent = CSS;

  const fab = el('button', 'fab', '미결 문서');
  const badge = el('span', 'badge', '0');
  fab.append(badge);

  const panel = el('div', 'panel');
  const header = el('header');
  const headRow = el('div', 'row');
  const updateBtn = el('button', 'main', '전체 업데이트');
  const closeBtn = el('button', '', '✕');
  headRow.append(el('h1', '', '부서별 미결 문서'), updateBtn, closeBtn);
  header.append(el('small', '', '연세대학교 미래캠퍼스 · 전자결재'), headRow);

  const filters = el('div', 'filters');
  const scroll = el('div', 'scroll');
  const warning = el('div', 'warn');
  const note = el('div', 'note');
  const status = el('div', 'status');
  const body = el('div');
  scroll.append(warning, note, status, body);

  const footer = el('footer');
  const testBtn = el('button', '', '부서 전환 시험');
  footer.append(el('span', '', '문서를 누르면 결재선이 펼쳐집니다'), testBtn);

  panel.append(header, filters, scroll, footer);
  root.append(style, panel, fab);
  document.body.append(host);

  let depts = [];
  let curId = null;
  const folded = new Set(); // 접어 둔 부서
  let openKey = null;   // 결재선을 펼친 문서
  let filter = 'all';   // all | mine | old

  fab.onclick = () => { panel.classList.toggle('on'); if (panel.classList.contains('on')) refresh(); };
  closeBtn.onclick = () => panel.classList.remove('on');
  updateBtn.onclick = () => run(false);
  testBtn.onclick = () => run(true);

  async function run(testOnly) {
    if (running) return;
    updateBtn.disabled = testBtn.disabled = true;
    await update(testOnly);
    updateBtn.disabled = testBtn.disabled = false;
    render();
    refresh();
  }

  function message(t) { status.textContent = t; }

  function showWarning(origin) {
    warning.textContent = `⚠ 원래 부서(${origin.deptName})로 돌아가지 못했을 수 있습니다.`;
    const b = el('button', '', '되돌리기');
    b.onclick = () => restore(origin);
    warning.append(b);
    warning.style.display = 'block';
    panel.classList.add('on');
  }

  // 현재 부서는 전환 없이 바로 다시 읽고, 나머지 부서는 마지막 조회 결과를 보여줍니다
  let refreshing = false;
  async function refresh() {
    if (refreshing || running) return;
    refreshing = true;
    try {
      depts = await getDepts();
      curId = await currentDept();
      render();
      const lock = load(KEY_LOCK);
      const cur = depts.find((d) => String(d.deptSeq) === curId);
      if (cur && !(lock && Date.now() - lock < 120000)) {
        const before = switchCount;
        const result = await readDocs(cur);
        if (!running && before === switchCount) saveResult(cur, result);
        render();
      }
    } catch (e) {
      message(e.message);
    } finally {
      refreshing = false;
    }
  }

  function daysSince(date) {
    const m = String(date || '').match(/(\d{4})\D?(\d{2})\D?(\d{2})/);
    if (!m) return null;
    return Math.floor((new Date().setHours(0, 0, 0, 0) - new Date(m[1], m[2] - 1, m[3])) / 86400000);
  }

  // 문서 하나의 상태: 지금 누구 차례인지, 내 차례인지, 며칠 지났는지
  function info(doc, me) {
    const line = doc.line || [];
    const curIdx = line.findIndex((s) => !s.done);
    const cur = line[curIdx];
    const mine = doc.kind === 'todo' || Boolean(cur && me && cur.name === me);
    let now = doc.status || '';
    if (mine) now = '내 결재 차례';
    else if (cur) now = `${cur.name} ${cur.pos} 결재 대기`;
    else if (line.length) now = '결재 완료 · 문서 처리 중';
    return { doc, line, curIdx, mine, now, days: daysSince(doc.date) };
  }

  const isOld = (x) => x.days !== null && x.days >= STALE_DAYS;
  const MATCH = { all: () => true, mine: (x) => x.mine, old: isOld };

  function card(deptSeq, x) {
    const { doc, line, curIdx } = x;
    const key = deptSeq + ':' + doc.key;
    const opened = openKey === key;
    const box = el('div', 'card' + (x.mine ? ' mine' : '') + (opened ? ' open' : ''));

    const sum = el('button', 'sum');
    sum.setAttribute('aria-expanded', String(opened));
    const txt = el('span', 'txt');
    const title = el('span', 'title', doc.title);
    title.title = doc.title;
    const sub = el('span', 'sub', x.now);
    if (x.days !== null) sub.append(el('span', 'days' + (isOld(x) ? ' old' : ''), ` · 기안 ${x.days}일 경과`));
    const cur = line[curIdx];
    const asked = requested(doc, cur);
    if (asked) sub.append(el('span', 'days', ` · ${asked} 문자 요청`));
    txt.append(title, sub);
    sum.append(txt);
    if (opened) {
      sum.append(el('span', 'days', '▲'));
    } else {
      const dots = el('span', 'dots');
      line.forEach((s, i) => dots.append(el('span', 'dot' + (s.done ? ' done' : i === curIdx ? ' cur' : ''))));
      sum.append(dots);
    }
    sum.onclick = () => { openKey = opened ? null : key; render(); };
    box.append(sum);
    if (!opened) return box;

    const detail = el('div', 'detail');
    if (line.length) {
      const row = el('div', 'line');
      line.forEach((s, i) => {
        const step = el('div', 'step' + (s.done ? ' done' : i === curIdx ? ' cur' : ''));
        const when = s.done ? '✓ ' + s.time.slice(5) : i === curIdx ? '지금 차례' : '대기';
        step.append(el('span', '', s.role), el('b', '', s.name), el('span', '', s.pos), el('span', '', when));
        step.title = `${s.role} ${s.name} ${s.pos} ${s.time}`;
        row.append(step);
      });
      detail.append(row);
    }
    if (doc.from) detail.append(el('div', 'from', '기안: ' + doc.from));
    const go = el('button', 'go', String(deptSeq) === curId ? '문서 열기' : '이 부서로 전환해서 열기');
    go.onclick = () => openDoc(deptSeq, doc);
    const acts = el('div', 'acts');
    if (cur && !x.mine) {
      const sms = el('button', 'go', asked ? '문자 다시 요청' : '결재 요청 문자');
      const deptName = (depts.find((d) => String(d.deptSeq) === String(deptSeq)) || {}).deptName || '';
      sms.onclick = () => requestSms(deptName, doc, line, cur);
      acts.append(sms);
    }
    acts.append(go);
    detail.append(acts);
    box.append(detail);
    return box;
  }

  function render() {
    const cache = load(KEY_CACHE) || {};
    const me = myName();
    const groups = depts.map((d) => {
      const id = String(d.deptSeq);
      const r = cache[id];
      const all = ((r && r.docs) || []).map((doc) => info(doc, me));
      // 내 차례를 맨 위로, 그다음은 오래 기다린 순서
      all.sort((a, b) => (b.mine - a.mine) || ((b.days || 0) - (a.days || 0)));
      const listed = all.filter((x) => x.doc.kind === 'todo').length;
      // 전환 없이 알 수 있는 '내가 결재할 문서' 중 아직 목록에 없는 건수
      const extra = Math.max(0, (Number(d.eapproval) || 0) - listed);
      return { d, id, r, all, extra };
    });
    const countOf = (g, f) => g.all.filter(MATCH[f]).length + (f === 'old' ? 0 : g.extra);
    const sum = (f) => groups.reduce((n, g) => n + countOf(g, f), 0);

    badge.textContent = String(sum('all'));
    filters.replaceChildren(...[['all', '전체', ''], ['mine', '내 차례', ' red'], ['old', STALE_DAYS + '일 이상', '']].map(([f, label, color]) => {
      const chip = el('button', 'chip' + color + (filter === f ? ' on' : ''), `${label} ${sum(f)}`);
      chip.onclick = () => { filter = f; render(); };
      return chip;
    }));

    body.replaceChildren();
    // 모든 부서를 한 목록에 표시: 문서가 있는 부서를 위로, 그중 현재 부서를 먼저
    const ordered = [...groups].sort((a, b) =>
      (Boolean(countOf(b, filter)) - Boolean(countOf(a, filter))) || ((b.id === curId) - (a.id === curId)));
    ordered.forEach((g) => {
      const list = g.all.filter(MATCH[filter]);
      const count = countOf(g, filter);
      const extra = filter !== 'old' ? g.extra : 0;
      const error = g.r && g.r.error;
      const hasContent = Boolean(list.length || extra || error);
      const closed = folded.has(g.id);

      const head = el('button', 'dept');
      head.append(
        el('span', 'fold', hasContent ? (closed ? '▶' : '▼') : ''),
        el('span', '', g.d.deptName),
        el('span', 'count' + (count ? '' : ' zero'), g.r || count ? String(count) : '–'),
      );
      if (g.id === curId) head.append(el('span', 'tag', '현재 부서'));
      let right = '';
      if (!g.r) right = '조회 전';
      else if (!hasContent) right = filter !== 'all' ? '해당 없음' : g.r.verified ? '미결 없음' : '조회 결과 없음';
      else right = g.r.at.replace(/^\d{4}\.\s*/, '') + ' 확인';
      head.append(el('span', 'at', right));
      head.title = g.r ? g.r.at + ' 확인' : "'전체 업데이트'를 누르면 조회합니다";
      head.onclick = () => { if (!folded.delete(g.id)) folded.add(g.id); render(); };
      body.append(head);
      if (closed || !hasContent) return;

      if (extra) body.append(el('div', 'err', `내가 결재할 문서 ${extra}건 — '전체 업데이트'로 목록을 확인하세요`));
      if (error) body.append(el('div', 'err', g.r.error));
      list.forEach((x) => body.append(card(g.id, x)));
    });
  }

  // 문서를 열려고 부서를 바꾼 직후라면 안내와 돌아가기 버튼을 보여줍니다
  async function showNote() {
    const info = JSON.parse(sessionStorage.getItem(KEY_NOTE) || 'null');
    if (!info) return;
    sessionStorage.removeItem(KEY_NOTE);
    const prev = (await getDepts()).find((d) => String(d.deptSeq) === info.from);
    note.textContent = `문서를 열기 위해 ${info.to}(으)로 전환했습니다.`;
    if (prev) {
      const back = el('button', '', `${prev.deptName}(으)로 돌아가기`);
      back.onclick = async () => {
        try { await switchDept(prev); if (typeof window.mailSessionReset === 'function') window.mailSessionReset(); location.reload(); }
        catch (e) { message(e.message); }
      };
      note.append(back);
    }
    note.style.display = 'block';
    panel.classList.add('on');
  }

  refresh();
  showNote().catch(() => {});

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
