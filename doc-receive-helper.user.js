// ==UserScript==
// @name         YONSEI 문서접수 도우미
// @namespace    ysgw-auto-archive
// @version      2.9
// @updateURL    https://raw.githubusercontent.com/ggomaceo-art/yonsei-tools/main/doc-receive-helper.user.js
// @downloadURL  https://raw.githubusercontent.com/ggomaceo-art/yonsei-tools/main/doc-receive-helper.user.js
// @description  과접수대기함 문서를 부서별 설정으로 편철등록(전체) 또는 접수결재(체크한 문서만) 처리
// @match        https://ysgw.yonsei.ac.kr/gw/*
// @noframes
// @grant        none
// ==/UserScript==
(function () {
  'use strict';
  /* ================= 설정(프로필) 저장소 ================= */
  const STORE = 'ysgw_autoArchive_profiles_v2';
  const READER_FIELDS = ['readingView', 'readingItems', 'selectedItems'];
  function cleanReader(r) {
    if (!r) return null;
    const o = {};
    READER_FIELDS.forEach(k => { if (r[k] != null) o[k] = r[k]; });
    return o;
  }
  function saveStore(s) { localStorage.setItem(STORE, JSON.stringify(s)); }
  function loadStore() {
    let s = null;
    try { s = JSON.parse(localStorage.getItem(STORE) || 'null'); } catch (e) {}
    if (!s || !Array.isArray(s.list)) {
      s = { active: null, list: [] };
      try { /* v1 설정 이전 */
        const it = JSON.parse(localStorage.getItem('ysgw_autoArchive_item_v1') || 'null');
        const rd = JSON.parse(localStorage.getItem('ysgw_autoArchive_reader_v1') || 'null');
        if (it || rd) { s.list.push({ name: '기본', item: it, reader: cleanReader(rd) }); s.active = '기본'; }
      } catch (e) {}
      saveStore(s);
    }
    return s;
  }
  const TF_KEY = 'ysgw_autoArchive_tempfile';
  function getFallbackTf() {
    try {
      const v = localStorage.getItem(TF_KEY);
      if (v) return v;
      const old = JSON.parse(localStorage.getItem('ysgw_autoArchive_reader_v1') || 'null');
      return old && old.tempfilepath ? old.tempfilepath : '';
    } catch (e) { return ''; }
  }
  function getActive(s) { return s.list.find(p => p.name === s.active) || null; }

  /* ---------- 접속 부서 ↔ 설정 연결 ---------- */
  // 그룹웨어 상단 프로필 창의 부서 목록(tr id = 회사코드+부서코드)과 현재 부서코드(orgnztId)를 읽는다.
  function getDepts() {
    return [...document.querySelectorAll('.profile_comp_box tr.positionList[id]')].map(t => ({
      seq: t.id.replace(/^1204/, ''),
      name: t.textContent.replace(/\s+/g, ' ').trim().replace(/^연세대학교\(미래캠퍼스\)\s*/, '')
    }));
  }
  function currentDept() {
    let seq = '';
    try { seq = String(window.orgnztId || ''); } catch (e) {}
    if (!seq) { try { seq = String(document.getElementById('_content').contentWindow._g_deptSeq || ''); } catch (e) {} }
    if (!seq) return null;
    const d = getDepts().find(x => x.seq === seq);
    let name = d ? d.name : '';
    if (!name) { try { const p = loadStore().list.find(x => x.deptSeq === seq && x.deptName && x.deptName !== seq); if (p) name = p.deptName; } catch (e) {} }
    return { seq, name: name || '부서 확인 중…', resolved: !!d };
  }
  // 현재 부서에 연결된 설정이 있으면 그 설정을 사용 중으로 바꾼다. 연결된 설정을 돌려줌(없으면 null).
  function syncActiveToDept(s) {
    const cur = currentDept();
    if (!cur) return null;
    const m = s.list.find(p => p.deptSeq === cur.seq);
    if (m && s.active !== m.name) { s.active = m.name; saveStore(s); }
    return m || null;
  }
  function readerNames(r) {
    if (!r) return null;
    return (r.readingView || '').split(',').map(x => x.trim()).filter(Boolean);
  }
  function describe(p) {
    if (!p) return '설정 없음';
    const n = readerNames(p.reader);
    return '철: ' + (p.item ? p.item.name + (p.item.reDate ? ' (' + p.item.reDate + ')' : '') : '미지정') +
      ' · 열람자: ' + (n === null ? '미지정' : n.length ? n.length + '명' : '없음');
  }


  /* ================= 디자인 (연세 블루 테마) ================= */
  const AA_CSS = `
  .aa{--yb:#003876;--yb2:#0b4ea2;--yb-soft:#eaf0f8;--gold:#b8975a;--ink:#1d2939;--muted:#667085;--line:#e4e7ec;
      --ok:#1f7a4d;--ok-soft:#ecf6f0;--warn:#b54708;--warn-soft:#fff6ea;--err:#b42318;--err-soft:#fdeeec;
      font:12.5px/1.55 "Pretendard","Malgun Gothic","맑은 고딕",sans-serif;color:var(--ink);letter-spacing:-.1px}
  .aa *{box-sizing:border-box;font-family:inherit}
  .aa-card{background:#fff;border-radius:14px;box-shadow:0 10px 30px rgba(0,30,80,.18),0 2px 6px rgba(0,30,80,.08);overflow:hidden;border:1px solid rgba(0,56,118,.12)}
  .aa-head{background:linear-gradient(135deg,var(--yb) 0%,var(--yb2) 100%);color:#fff;padding:10px 14px;display:flex;align-items:center;justify-content:space-between;gap:8px;position:relative}
  .aa-head:after{content:"";position:absolute;left:0;right:0;bottom:0;height:2px;background:var(--gold);opacity:.85}
  .aa-brand{display:flex;flex-direction:column;line-height:1.25}
  .aa-brand small{font-size:10px;letter-spacing:1.6px;opacity:.75;font-weight:600}
  .aa-brand b{font-size:14px;font-weight:700}
  .aa-ibtn{background:rgba(255,255,255,.14);border:1px solid rgba(255,255,255,.28);color:#fff;border-radius:8px;padding:3px 9px;cursor:pointer;font-size:11.5px}
  .aa-ibtn:hover{background:rgba(255,255,255,.26)}
  .aa-body{padding:12px 14px}
  .aa-btn{border:0;border-radius:10px;padding:9px 12px;font-size:12.5px;font-weight:700;cursor:pointer;transition:transform .05s,filter .15s,background .15s}
  .aa-btn:active{transform:translateY(1px)}
  .aa-btn-primary{background:var(--yb);color:#fff}.aa-btn-primary:hover{filter:brightness(1.15)}
  .aa-btn-outline{background:#fff;color:var(--yb);border:1.5px solid var(--yb)}.aa-btn-outline:hover{background:var(--yb-soft)}
  .aa-btn-ghost{background:transparent;color:var(--muted);font-weight:600;padding:6px 8px}.aa-btn-ghost:hover{color:var(--yb)}
  .aa-btn-sm{padding:5px 10px;font-size:11.5px;border-radius:8px}
  .aa-btn-ok{background:var(--ok);color:#fff}.aa-btn-gray{background:#eef0f3;color:var(--ink)}
  .aa-chip{display:inline-flex;align-items:center;gap:6px;border-radius:999px;padding:3px 10px;font-size:11.5px;font-weight:600}
  .aa-chip:before{content:"";width:7px;height:7px;border-radius:50%;background:currentColor}
  .aa-chip-ok{background:var(--ok-soft);color:var(--ok)}.aa-chip-warn{background:var(--warn-soft);color:var(--warn)}.aa-chip-err{background:var(--err-soft);color:var(--err)}
  .aa-select{width:100%;height:36px !important;min-height:36px;padding:0 32px 0 12px !important;line-height:34px !important;border:1px solid #cfd6e3;border-radius:9px;
      background:#fff url("data:image/svg+xml,%3Csvg xmlns='http://www.w3.org/2000/svg' width='10' height='6'%3E%3Cpath d='M1 1l4 4 4-4' fill='none' stroke='%23003876' stroke-width='1.6'/%3E%3C/svg%3E") no-repeat right 12px center !important;
      -webkit-appearance:none;appearance:none;font-size:12.5px !important;color:var(--ink) !important;text-indent:0;vertical-align:middle;overflow:hidden;text-overflow:ellipsis;white-space:nowrap}
  .aa-select option{font-size:12.5px;line-height:1.5;color:var(--ink)}
  .aa button,.aa select{line-height:normal;font-size:inherit;margin:0;text-transform:none}
  .aa-btn{line-height:1.3 !important;height:auto !important}
  .aa dl,.aa dd,.aa dt,.aa p{margin:0;padding:0}
  .aa .aa-kv{margin:10px 0 12px}
  .aa .aa-action p{margin:0 0 8px}
  .aa-select:focus{outline:2px solid rgba(0,56,118,.25);border-color:var(--yb)}
  .aa-kv{display:grid;grid-template-columns:56px 1fr;gap:3px 8px;margin:10px 0 12px;font-size:12px}
  .aa-kv dt{color:var(--muted)}.aa-kv dd{margin:0;font-weight:600;overflow:hidden;text-overflow:ellipsis;white-space:nowrap}
  .aa-row{display:flex;gap:8px}.aa-row>.aa-btn{flex:1}
  .aa-log{padding:8px 12px 12px;overflow:auto;flex:1;background:#fbfcfe}
  .aa-line{padding:5px 8px;margin:3px 0;border-radius:7px;border-left:3px solid #d0d5dd;background:#fff;word-break:break-all}
  .aa-line.ok{border-color:var(--ok)}.aa-line.warn{border-color:var(--warn);background:var(--warn-soft)}
  .aa-line.err{border-color:var(--err);background:var(--err-soft);color:var(--err)}.aa-line.info{border-color:var(--yb);color:var(--yb)}
  .aa-line.end{border-color:var(--gold);font-weight:700}
  .aa-stats{display:flex;gap:6px;padding:8px 12px;border-bottom:1px solid var(--line);background:#fff}
  .aa-stat{flex:1;text-align:center;border-radius:8px;padding:4px 0;background:var(--yb-soft);color:var(--yb);font-weight:700}
  .aa-stat small{display:block;font-size:10px;font-weight:600;opacity:.8}
  .aa-stat.ok{background:var(--ok-soft);color:var(--ok)}.aa-stat.warn{background:var(--warn-soft);color:var(--warn)}.aa-stat.err{background:var(--err-soft);color:var(--err)}
  .aa-action{margin:8px 0;padding:10px;border-radius:10px;background:var(--yb-soft);border:1px solid rgba(0,56,118,.15)}
  .aa-action.ok{background:var(--ok-soft);border-color:rgba(31,122,77,.25)}
  .aa-action p{margin:0 0 8px}
  .aa-action .aa-btn{margin-right:6px}
  .aa-spin{width:12px;height:12px;border:2px solid rgba(255,255,255,.35);border-top-color:#fff;border-radius:50%;display:inline-block;animation:aa-spin .8s linear infinite;margin-right:6px;vertical-align:-2px}
  @keyframes aa-spin{to{transform:rotate(360deg)}}
  .aa-table{width:100%;border-collapse:separate;border-spacing:0}
  .aa-table th{position:sticky;top:0;background:#f5f7fb;color:var(--muted);font-weight:600;text-align:left;padding:8px 10px;border-bottom:1px solid var(--line);font-size:11.5px}
  .aa-table td{padding:10px;border-bottom:1px solid var(--line);vertical-align:top;font-size:12.5px}
  .aa table{font-size:12.5px}
  .aa-table tr.active td{background:var(--yb-soft)}
  .aa-table .aa-btn-sm{margin:0 4px 4px 0}
  .aa-muted{color:var(--muted)}.aa-tag{display:inline-block;margin-top:3px;font-size:10.5px;padding:1px 7px;border-radius:999px;background:var(--yb);color:#fff}
  .aa-pill{position:fixed;right:16px;bottom:48px;z-index:2147483646;border:0;border-radius:999px;padding:10px 16px;background:var(--yb);color:#fff;font-weight:700;box-shadow:0 8px 20px rgba(0,30,80,.3);cursor:pointer}
  `;
  function ensureStyle() {
    if (document.getElementById('aa-style')) return;
    const st = document.createElement('style'); st.id = 'aa-style'; st.textContent = AA_CSS;
    (document.head || document.documentElement).appendChild(st);
  }

  /* ================= 자동 편철접수 실행 ================= */
  async function runAA(opts) {
    opts = opts || {};
    if (window.__AA_RUNNING) { alert('이미 실행 중입니다.'); return; }
    window.__AA_RUNNING = true;

    const DRY = opts.dry === true;
    const APPROVAL = opts.mode === 'approval'; // 체크한 문서만 '접수결재'
    const MAX_DOCS = opts.max || 300;
    const sleep = ms => new Promise(r => setTimeout(r, ms));
    const strip = s => String(s || '').replace(/<[^>]+>/g, ' ').trim();
    async function waitFor(fn, timeout, step) {
      timeout = timeout || 20000; step = step || 200;
      const t = Date.now();
      while (Date.now() - t < timeout) {
        try { const v = fn(); if (v) return v; } catch (e) {}
        await sleep(step);
      }
      throw new Error('시간 초과');
    }

    /* ---------- 진행 패널 ---------- */
    ensureStyle();
    let stop = false;
    const panel = document.createElement('div');
    panel.className = 'aa aa-card';
    panel.style.cssText = 'position:fixed;right:392px;bottom:48px;z-index:2147483647;width:420px;max-height:calc(100vh - 120px);display:flex;flex-direction:column';
    panel.innerHTML = '<div class="aa-head"><div class="aa-brand"><small>YONSEI 문서접수 도우미</small>' +
      '<b data-a="title"><span class="aa-spin"></span>' + (APPROVAL ? '체크 문서 접수결재' : '자동 편철접수') + (DRY ? ' (점검)' : '') + ' 진행 중</b></div>' +
      '<span><button class="aa-ibtn" data-a="stop">중지</button> <button class="aa-ibtn" data-a="x">닫기</button></span></div>' +
      '<div class="aa-stats"><div class="aa-stat ok"><small>완료</small><span data-a="cok">0</span></div>' +
      '<div class="aa-stat warn"><small>재시도</small><span data-a="cwarn">0</span></div>' +
      '<div class="aa-stat err"><small>실패</small><span data-a="cerr">0</span></div></div>' +
      '<div class="aa-log" data-a="log"></div>';
    document.body.appendChild(panel);
    const logEl = panel.querySelector('[data-a=log]');
    const cnt = { ok: 0, warn: 0, err: 0 };
    panel.querySelector('[data-a=stop]').onclick = () => { stop = true; log('⏹ 중지 요청 — 현재 문서 처리 후 멈춥니다.', '#b54708'); };
    panel.querySelector('[data-a=x]').onclick = () => panel.remove();
    const KIND = { '#16794a': 'ok', '#b54708': 'warn', '#b42318': 'err', '#1c4fa0': 'info', '#000': 'end' };
    function log(msg, color) {
      const p = document.createElement('div');
      let kind = KIND[color] || '';
      if (/^✅/.test(msg)) { kind = 'ok'; cnt.ok++; }
      else if (/^⚠/.test(msg) && / → 잠시 후 다시 시도$/.test(msg)) { kind = 'warn'; cnt.warn++; }
      else if (/^❌/.test(msg)) { kind = 'err'; cnt.err++; }
      p.className = 'aa-line ' + kind; p.textContent = msg;
      logEl.appendChild(p); logEl.scrollTop = logEl.scrollHeight;
      panel.querySelector('[data-a=cok]').textContent = cnt.ok;
      panel.querySelector('[data-a=cwarn]').textContent = cnt.warn;
      panel.querySelector('[data-a=cerr]').textContent = cnt.err;
    }
    function waitSetupClick(html) {
      return new Promise(res => {
        const box = document.createElement('div');
        box.className = 'aa-action';
        box.innerHTML = '<p>' + html + '</p>';
        const b = document.createElement('button');
        b.className = 'aa-btn aa-btn-primary aa-btn-sm';
        b.textContent = '설정 완료 → 자동 처리 시작';
        b.onclick = () => { box.remove(); res(); };
        box.appendChild(b); logEl.appendChild(box); logEl.scrollTop = logEl.scrollHeight;
      });
    }

    /* ---------- 과접수대기함 iframe ---------- */
    const frameWin = () => { const f = document.getElementById('_content'); return f ? f.contentWindow : window; };
    const isListPage = w => { try { return /ReceiveDeptStandingList/.test(w.location.pathname); } catch (e) { return false; } };
    const waitGrid = () => waitFor(() => {
      const w = frameWin();
      if (!isListPage(w) || w.document.readyState !== 'complete' || !w.Pudd) return null;
      const g = w.Pudd('#grid').getPuddObject();
      return g && typeof g.getGridData === 'function' ? { w, g } : null;
    }, 30000, 300);

    /* ---------- 문서 1건 ---------- */
    let pop = null;
    let stage = '';
    async function openPopupFor(w, g, idx, key, slow) {
      const T = slow ? 2 : 1; // 재시도 때는 대기 시간 2배
      stage = '행 선택';
      const cbs = [...w.document.querySelectorAll('#grid tbody input[type=checkbox]')];
      cbs.filter(c => c.checked).forEach(c => c.click());
      cbs[idx].click();
      const sel = g.getGridCheckedRowObj('gridCheckBox');
      if (sel.length !== 1 || sel[0].rowData.C_DIKEYCODE !== key) throw new Error('행 선택 실패');
      const external = sel[0].rowData.C_RIFLAG === '000'; // 외부(문서유통) 공문
      stage = '팝업 열기';
      const origOpen = w.open; let opened = null;
      w.open = function () { opened = origOpen.apply(this, arguments); return opened; };
      try { w.AddFinishDocArchivePudd('d'); } finally { w.open = origOpen; }
      if (!opened) throw new Error('팝업이 열리지 않음 (팝업 차단 해제 필요 또는 "문서를 한번 열어주세요")');
      pop = opened;
      stage = '팝업 로딩';
      await waitFor(() => pop.document.readyState === 'complete' && pop.RegistArchiveDocDispatch && pop.Pudd &&
        (pop.document.getElementById('c_dikeycode') || {}).value === key, 30000 * T, 100);
      stage = '본문 쪽수 로딩';
      await waitFor(() => { const el = pop.document.getElementById('c_rhafterpage'); return el && String(el.value).trim() !== ''; }, 60000 * T, 100);
      stage = '본문 변환 대기';
      // 본문 임시파일 경로(tempfilepath)가 비어 있으면 서버가 "시스템오류"를 돌려줌.
      // 잠시 기다려도 비어 있으면, 앞서 다른 문서에서 생긴 경로를 넣어 준다(v1.2와 같은 방식).
      const tfEl = () => pop.document.getElementById('tempfilepath') || pop.document.querySelector('[name=tempfilepath]');
      // 대체 경로가 이미 있으면 1초만 기다림(첫 시도). 없거나 재시도면 기존처럼 넉넉히.
      const tfWait = (!slow && getFallbackTf()) ? 1000 : 5000 * T;
      try { await waitFor(() => { const tf = tfEl(); return !tf || String(tf.value).trim() !== ''; }, tfWait, 100); } catch (e) {}
      const tf = tfEl();
      if (tf) {
        if (String(tf.value).trim()) { try { localStorage.setItem(TF_KEY, tf.value); } catch (e) {} }
        else {
          const fb = getFallbackTf();
          if (fb) tf.value = fb;
        }
      }
      stage = '로딩 완료 확인';
      if (slow) {
        await sleep(external ? 5000 : 1600); // 재시도 때는 예전처럼 넉넉히 기다림
      } else {
        // 빠른 진행: 쪽수·첨부쪽수·임시파일 값이 0.3초 동안 바뀌지 않고 로딩 표시가 없으면 바로 진행
        const snap = () => ['c_rhafterpage', 'c_aifilepage', 'tempfilepath']
          .map(id => (pop.document.getElementById(id) || {}).value).join('|');
        const busy = () => [...pop.document.querySelectorAll('.percent_text')].some(e => e.offsetParent !== null);
        let last = null, same = 0;
        try {
          await waitFor(() => {
            const v = snap();
            same = (v === last && !busy()) ? same + 1 : 0; last = v;
            return same >= 3;
          }, external ? 8000 : 4000, 100);
        } catch (e) { /* 계속 바뀌면 최대 시간 후 진행 */ }
      }
      return pop;
    }
    function readArchive(p) {
      const v = id => (p.document.getElementById(id) || {}).value || '';
      if (!v('c_aikeycode')) return null;
      return { seq: v('c_aikeycode'), name: v('C_AITITLE'), reDate: v('PRESERVENAME'), preserve: v('c_aipreserve') };
    }
    function readReader(p) {
      const d = p.document, o = {};
      READER_FIELDS.forEach(k => { const el = d.getElementById(k) || d.querySelector('[name="' + k + '"]'); if (el) o[k] = el.value; });
      return o;
    }
    function applyReader(p, r) {
      const d = p.document;
      READER_FIELDS.forEach(k => {
        if (!(k in r)) return;
        const el = d.getElementById(k) || d.querySelector('[name="' + k + '"]');
        if (!el) throw new Error('열람자 입력칸(' + k + ')을 찾을 수 없음');
        el.value = r[k];
      });
    }
    async function submitDoc(p, item, reader) {
      const d = p.document, R = p.RegistArchiveDocDispatch;
      stage = '설정값 입력';
      applyReader(p, reader);
      const YN = APPROVAL ? 'Y' : 'N'; // Y=접수결재, N=편철등록
      p.Pudd(d.querySelector('input[name=receiveApprovalYN][value=' + YN + ']')).getPuddObject().setChecked(true);
      p.c_isreceiveapproval = YN;
      R.SelectArchiveValueSet(item);
      if (!d.getElementById('c_aikeycode').value) throw new Error('기록물철 세팅 실패');
      if (!d.getElementById('c_rhafterpage').value) throw new Error('본문 쪽수가 비어 있음');
      const chk = d.querySelector('input[name=receiveApprovalYN][checked]');
      if (!chk || chk.value !== YN) throw new Error((APPROVAL ? '접수결재' : '편철등록') + ' 라디오 세팅 실패');
      if (DRY) return '점검 OK';
      stage = '저장 요청';
      return new Promise((resolve, reject) => {
        const timer = setTimeout(() => reject(new Error('저장 응답 없음(90초)')), 90000);
        p.fnPuddDiaLog = function (type, msg, cb, param) {
          if (type === 'question') {
            try { const fn = typeof cb === 'function' ? cb : cb.split('.').reduce((o, k) => o[k], p); fn.call(R, param); }
            catch (e) { clearTimeout(timer); reject(e); }
          } else if (type === 'success') { clearTimeout(timer); resolve('완료'); }
          else if (/이미\s*편철접수/.test(strip(msg))) { clearTimeout(timer); resolve('이미 편철된 문서(앞선 시도에서 저장됨)'); }
          else { clearTimeout(timer); reject(new Error(strip(msg) || '서버가 오류 문구 없이 거부')); }
        };
        try { R.submit(); } catch (e) { clearTimeout(timer); reject(e); }
      });
    }

    /* ---------- 접수결재: 결재 창을 열고 사용자가 결재(비밀번호 입력)할 때까지 대기 ---------- */
    function waitApproval(win) {
      return new Promise(res => {
        const box = document.createElement('div');
        box.className = 'aa-action ok';
        box.innerHTML = '<p>▶ 결재 창에서 <b>결재라인을 확인하고 [결재]를 누른 뒤, 결재 비밀번호를 직접 입력</b>하세요.<br>' +
          '<span class="aa-muted">결재 창이 닫히면 자동으로 다음 문서로 넘어갑니다.</span></p>';
        const mk = (t, cls, v) => { const b = document.createElement('button'); b.textContent = t;
          b.className = 'aa-btn aa-btn-sm ' + cls; b.onclick = () => done(v); return b; };
        box.append(mk('결재 완료 → 다음 문서', 'aa-btn-ok', 'done'), mk('나중에 결재(건너뛰기)', 'aa-btn-gray', 'skip'));
        logEl.appendChild(box); logEl.scrollTop = logEl.scrollHeight;
        let iv = null;
        function done(v) { if (iv) clearInterval(iv); box.remove(); res(v); }
        if (win) iv = setInterval(() => { try { if (win.closed) done('closed'); } catch (e) { done('closed'); } }, 800);
      });
    }
    async function approveStep(p, key) {
      stage = '결재 창 열기';
      let win = null;
      const o = p.open;
      p.open = function () { const x = o.apply(this, arguments); if (!win) win = x; return x; };
      try { p.neosPopup('POP_DOCEDIT', 'diKeyCode=' + key); }
      catch (e) { log('결재 창을 자동으로 열지 못했습니다(' + e.message + '). 결재함에서 직접 결재해 주세요.', '#b54708'); }
      finally { p.open = o; }
      try { if (win) win.focus(); } catch (e) {}
      if (!win) log('결재 창 핸들을 찾지 못했습니다. 결재를 마친 뒤 아래 버튼을 눌러 주세요.', '#b54708');
      stage = '결재 대기';
      return waitApproval(win);
    }

    /* ---------- 메인 ---------- */
    const store = loadStore();
    const linked = syncActiveToDept(store);
    let prof = getActive(store);
    const curDept = currentDept();
    let ok = 0, fail = 0, total = 0;
    const failedKeys = new Set();
    try {
      if (!isListPage(frameWin())) throw new Error('과접수대기함 화면을 열고 실행해 주세요.');
      // 체크 상태를 맨 처음에 기록 (처리 중에는 한 건씩 선택하므로 체크가 바뀜)
      const first = await waitGrid();
      const checkedKeys = new Set(first.g.getGridCheckedRowObj('gridCheckBox').map(x => x.rowData.C_DIKEYCODE));
      if (APPROVAL) {
        if (!checkedKeys.size) throw new Error('접수결재할 문서를 목록에서 먼저 체크해 주세요.');
        log('체크한 문서 ' + checkedKeys.size + '건을 접수결재합니다.');
      } else if (checkedKeys.size) {
        log('체크된 ' + checkedKeys.size + '건은 접수결재용으로 보고 편철에서 제외합니다.', '#b54708');
      }
      if (!prof) {
        const name = (prompt('새 설정 이름을 입력하세요 (예: 방사선안전관리센터)', '기본') || '').trim();
        if (!name) throw new Error('설정 이름이 없어 취소했습니다.');
        prof = { name, item: null, reader: null };
        store.list.push(prof); store.active = name; saveStore(store);
      }
      if (curDept) {
        if (linked) log('접속 부서: ' + curDept.name + ' → 설정 [' + linked.name + '] 자동 선택', '#1c4fa0');
        else log('⚠ 접속 부서(' + curDept.name + ')에 연결된 설정이 없어, 선택된 설정을 그대로 씁니다.', '#b54708');
      }
      log('설정: [' + prof.name + '] ' + describe(prof));

      for (let round = 1; round <= 50 && !stop; round++) {
        const { w, g } = await waitGrid();
        await sleep(300);
        const rows = g.getGridData().map((r, i) => ({ idx: i, key: r.C_DIKEYCODE, title: r.C_DITITLE }))
          .filter(r => !failedKeys.has(r.key))
          .filter(r => APPROVAL ? checkedKeys.has(r.key) : !checkedKeys.has(r.key));
        if (!rows.length) break;
        log('— ' + round + '회차: ' + rows.length + '건');
        let roundOk = 0;
        const retry = [];
        const handle = async (r, attempt) => {
          const t0 = Date.now();
          try {
            const p = await openPopupFor(w, g, r.idx, r.key, attempt > 1);
            if (!prof.item || !prof.reader) {
              p.focus();
              for (;;) {
                await waitSetupClick('▶ 팝업에서 ' + (!prof.item ? '<b>기록물철 [선택]</b>' : '') +
                  (!prof.item && !prof.reader ? '과 ' : '') + (!prof.reader ? '<b>열람자 [선택]</b>(필요 없으면 비워 둠)' : '') +
                  '을 지정한 뒤, <b>팝업의 확인은 누르지 말고</b> 아래 버튼을 누르세요.');
                if (!prof.item) {
                  const a = readArchive(p);
                  if (!a) { log('기록물철이 선택되지 않았습니다. 다시 선택해 주세요.', '#b42318'); continue; }
                  prof.item = a;
                }
                if (!prof.reader) prof.reader = readReader(p);
                break;
              }
              saveStore(store);
              log('✔ [' + prof.name + '] 저장: ' + describe(prof), '#1c4fa0');
            }
            const res = await submitDoc(p, prof.item, prof.reader);
            ok++; roundOk++;
            if (DRY) failedKeys.add(r.key);
            log('✅ ' + r.title + ' — ' + (APPROVAL ? '접수결재 ' : '') + res + (attempt > 1 ? ' (재시도 성공)' : '') + ' · ' + ((Date.now() - t0) / 1000).toFixed(1) + '초', '#16794a');
            if (APPROVAL && !DRY) {
              const a = await approveStep(p, r.key); // 결재 단계 오류는 재시도하지 않음
              log(a === 'skip' ? '   ↳ 결재는 나중에 (결재함에서 진행)' : '   ↳ 결재 창 처리 완료', a === 'skip' ? '#b54708' : '#16794a');
            }
          } catch (e) {
            const why = '[' + (stage || '알 수 없음') + '] ' + (e && e.message ? e.message : '오류 문구 없음');
            try { if (pop && !pop.closed) pop.close(); } catch (x) {}
            pop = null;
            if (attempt === 1) { retry.push(r); log('⚠ ' + r.title + ' — ' + why + ' → 잠시 후 다시 시도', '#b54708'); }
            else { fail++; failedKeys.add(r.key); log('❌ ' + r.title + ' — ' + why, '#b42318'); }
          }
          await sleep(150);
        };
        for (const r of rows) {
          if (stop || total >= MAX_DOCS) break;
          total++;
          await handle(r, 1);
        }
        if (retry.length && !stop) {
          log('↻ 재시도 ' + retry.length + '건 (5초 후, 대기 시간 2배)', '#b54708');
          await sleep(5000);
          for (const r of retry) { if (stop) { fail++; failedKeys.add(r.key); continue; } await handle(r, 2); }
        }
        if (DRY || APPROVAL || !roundOk) break;
        w.location.reload();
        await sleep(700);
      }
    } catch (e) {
      log('중단: ' + e.message, '#b42318');
    } finally {
      try { if (pop && !pop.closed) pop.close(); } catch (e) {}
      if (!DRY) { try { frameWin().location.reload(); } catch (e) {} }
      log('■ 끝 — 성공 ' + ok + '건 / 실패 ' + fail + '건', '#000');
      try { panel.querySelector('[data-a=title]').textContent = (APPROVAL ? '체크 문서 접수결재' : '자동 편철접수') + (stop ? ' 중지됨' : ' 완료'); } catch (e) {}
      window.__AA_RUNNING = false;
      if (window.__AA_REFRESH_UI) window.__AA_REFRESH_UI();
    }
  }

  /* ================= 화면 (연세 블루 테마 도크) · 설정 관리 ================= */
  ensureStyle();
  const esc = s => String(s == null ? '' : s).replace(/[&<>"]/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]));
  const MIN_KEY = 'ysgw_autoArchive_minimized';
  const lsGet = k => { try { return localStorage.getItem(k); } catch (e) { return null; } };
  const lsSet = (k, v) => { try { localStorage.setItem(k, v); } catch (e) {} };

  const bar = document.createElement('div');
  bar.className = 'aa aa-card';
  bar.style.cssText = 'position:fixed;right:16px;bottom:48px;z-index:2147483646;width:360px;display:none';
  bar.innerHTML =
    '<div class="aa-head"><div class="aa-brand"><small>YONSEI</small><b>문서접수 도우미</b></div>' +
    '<button class="aa-ibtn" data-a="min" title="접기">—</button></div>' +
    '<div class="aa-body">' +
    '<div data-a="dept" style="margin-bottom:8px"></div>' +
    '<select class="aa-select" data-a="sel"></select>' +
    '<dl class="aa-kv" data-a="status"></dl>' +
    '<div class="aa-row">' +
    '<button class="aa-btn aa-btn-primary" data-a="run" title="체크하지 않은 문서를 모두 편철등록">📂 자동 편철접수</button>' +
    '<button class="aa-btn aa-btn-outline" data-a="appr" title="목록에서 체크한 문서만 접수결재로 처리">✅ 체크 문서 접수결재</button></div>' +
    '<div style="display:flex;justify-content:space-between;align-items:center;margin-top:8px">' +
    '<span class="aa-muted" style="font-size:11px">체크한 문서는 편철에서 제외됩니다</span>' +
    '<button class="aa-btn aa-btn-ghost" data-a="mng">⚙ 설정 관리</button></div>' +
    '</div>';
  document.body.appendChild(bar);
  const $ = a => bar.querySelector('[data-a=' + a + ']');

  const pill = document.createElement('button');
  pill.className = 'aa aa-pill';
  pill.style.display = 'none';
  pill.textContent = '📂 YONSEI 문서접수 도우미';
  document.body.appendChild(pill);

  function refreshBar() {
    const s = loadStore(), p = getActive(s);
    $('sel').innerHTML = s.list.map(x => '<option' + (x.name === s.active ? ' selected' : '') + '>' + esc(x.name) + '</option>').join('') +
      '<option value="__new">+ 새 설정 추가…</option>';
    const cur = currentDept();
    let chip = '';
    if (cur) {
      if (p && p.deptSeq === cur.seq) chip = '<span class="aa-chip aa-chip-ok">접속 부서 ' + esc(cur.name) + ' · 자동 선택됨</span>';
      else if (p && p.deptSeq) chip = '<span class="aa-chip aa-chip-err">접속 부서(' + esc(cur.name) + ')와 다른 설정</span>';
      else chip = '<span class="aa-chip aa-chip-warn">' + esc(cur.name) + ' · 연결된 설정 없음</span>';
    }
    $('dept').innerHTML = chip;
    const names = p ? readerNames(p.reader) : null;
    $('status').innerHTML = p
      ? '<dt>기록물철</dt><dd title="' + esc(p.item ? p.item.name : '') + '">' + (p.item ? esc(p.item.name) : '<span style="color:#b42318">미지정</span>') + '</dd>' +
        '<dt>보존기간</dt><dd>' + esc(p.item && p.item.reDate ? p.item.reDate : '-') + '</dd>' +
        '<dt>열람자</dt><dd title="' + esc(names && names.length ? names.join(', ') : '') + '">' +
        (names === null ? '<span style="color:#b42318">미지정</span>' : names.length ? names.length + '명 · ' + esc(names.join(', ')) : '없음') + '</dd>'
      : '<dt>안내</dt><dd style="white-space:normal">설정이 없습니다. 실행하면 처음 한 번 철·열람자를 지정합니다.</dd>';
  }
  window.__AA_REFRESH_UI = refreshBar;

  function addProfile() {
    const s = loadStore();
    const name = (prompt('새 설정 이름 (예: 보건과학대학 행정팀)') || '').trim();
    if (!name) return;
    if (s.list.some(x => x.name === name)) { alert('같은 이름이 이미 있습니다.'); return; }
    s.list.push({ name, item: null, reader: null }); s.active = name; saveStore(s);
    alert('[' + name + '] 설정을 만들었습니다.\n자동 편철접수를 실행하면 첫 문서에서 철·열람자를 지정합니다.');
  }

  $('sel').onchange = e => {
    if (e.target.value === '__new') addProfile();
    else { const s = loadStore(); s.active = e.target.value; saveStore(s); }
    refreshBar(); renderModal();
  };
  $('appr').onclick = () => { if (!window.__AA_RUNNING) runAA({ mode: 'approval' }); };
  $('run').onclick = () => { if (!window.__AA_RUNNING) runAA(); };
  $('min').onclick = () => { lsSet(MIN_KEY, '1'); updateVisibility(); };
  pill.onclick = () => { lsSet(MIN_KEY, '0'); updateVisibility(); };

  /* ---------- 설정 관리 창 ---------- */
  const modal = document.createElement('div');
  modal.className = 'aa';
  modal.style.cssText = 'position:fixed;inset:0;z-index:2147483647;background:rgba(0,20,50,.45);display:none;align-items:center;justify-content:center';
  document.body.appendChild(modal);
  function renderModal() {
    if (modal.style.display === 'none') return;
    const s = loadStore();
    const depts = getDepts(), cur = currentDept();
    const rows = s.list.map((p, i) => {
      const n = readerNames(p.reader);
      const act = p.name === s.active;
      const b = (c, t, extra) => '<button class="aa-btn aa-btn-sm ' + (extra || 'aa-btn-gray') + '" data-i="' + i + '" data-c="' + c + '">' + t + '</button>';
      return '<tr class="' + (act ? 'active' : '') + '">' +
        '<td style="white-space:nowrap"><b>' + esc(p.name) + '</b>' + (act ? '<br><span class="aa-tag">사용 중</span>' : '') + '</td>' +
        '<td>' + (p.item ? esc(p.item.name) + '<br><span class="aa-muted">보존 ' + esc(p.item.reDate || '-') + '</span>' : '<i style="color:#b42318">미지정</i>') + '</td>' +
        '<td style="max-width:220px">' + (n === null ? '<i style="color:#b42318">미지정</i>' : n.length ? esc(n.join(', ')) : '<span class="aa-muted">없음</span>') + '</td>' +
        '<td><select class="aa-select" data-i="' + i + '" data-c="dept" style="min-width:150px"><option value="">(연결 안 함)</option>' +
          depts.map(d => '<option value="' + esc(d.seq) + '"' + (p.deptSeq === d.seq ? ' selected' : '') + '>' + esc(d.name) + (cur && cur.seq === d.seq ? ' (현재)' : '') + '</option>').join('') +
          (p.deptSeq && !depts.some(d => d.seq === p.deptSeq) ? '<option value="' + esc(p.deptSeq) + '" selected>' + esc(p.deptName || p.deptSeq) + '</option>' : '') +
          '</select></td>' +
        '<td style="white-space:nowrap">' +
        (act ? '' : b('use', '사용', 'aa-btn-primary')) + b('item', '철 다시지정') + b('reader', '열람자 다시지정') + '<br>' +
        b('ren', '이름변경') + b('dup', '복제') + b('del', '삭제', 'aa-btn-gray" style="color:#b42318') + '</td></tr>';
    }).join('');
    modal.innerHTML = '<div class="aa-card" style="width:min(1000px,96vw);max-height:84vh;display:flex;flex-direction:column">' +
      '<div class="aa-head"><div class="aa-brand"><small>YONSEI 문서접수 도우미</small><b>부서별 접수 설정</b></div>' +
      '<button class="aa-ibtn" data-c="close">닫기</button></div>' +
      '<div style="overflow:auto;padding:4px 14px 0">' +
      (s.list.length ? '<table class="aa-table"><thead><tr><th>설정 이름</th><th>기록물철</th><th>열람자</th><th>연결 부서</th><th>관리</th></tr></thead><tbody>' + rows + '</tbody></table>'
        : '<p style="padding:20px 0">저장된 설정이 없습니다.</p>') +
      '</div><div class="aa-body" style="border-top:1px solid var(--line);display:flex;justify-content:space-between;align-items:center;gap:12px">' +
      '<span class="aa-muted" style="font-size:11.5px">연결 부서로 접속해 있으면 그 설정이 자동 선택됩니다. ‘다시지정’은 다음 실행 때 첫 문서 팝업에서 다시 고릅니다. 설정은 이 PC의 크롬에만 저장됩니다.</span>' +
      '<button class="aa-btn aa-btn-primary" data-c="add" style="white-space:nowrap">+ 새 설정 추가</button></div></div>';
  }
  modal.onclick = e => {
    if (e.target === modal) { modal.style.display = 'none'; return; }
    const c = e.target.getAttribute && e.target.getAttribute('data-c');
    if (!c || c === 'dept') return;
    const s = loadStore(), i = +e.target.getAttribute('data-i'), p = s.list[i];
    if (c === 'close') { modal.style.display = 'none'; return; }
    if (c === 'add') { addProfile(); }
    else if (c === 'use') { s.active = p.name; saveStore(s); }
    else if (c === 'item') { if (confirm('[' + p.name + '] 기록물철을 다시 지정할까요?')) { p.item = null; s.active = p.name; saveStore(s); } }
    else if (c === 'reader') { if (confirm('[' + p.name + '] 열람자를 다시 지정할까요?')) { p.reader = null; s.active = p.name; saveStore(s); } }
    else if (c === 'ren') {
      const n = (prompt('새 이름', p.name) || '').trim();
      if (n && n !== p.name) { if (s.list.some(x => x.name === n)) alert('같은 이름이 이미 있습니다.'); else { if (s.active === p.name) s.active = n; p.name = n; saveStore(s); } }
    }
    else if (c === 'dup') {
      const n = (prompt('복제할 설정 이름', p.name + ' 복사본') || '').trim();
      if (n) { if (s.list.some(x => x.name === n)) alert('같은 이름이 이미 있습니다.'); else { const cp = JSON.parse(JSON.stringify(Object.assign({}, p, { name: n }))); delete cp.deptSeq; delete cp.deptName; s.list.push(cp); saveStore(s); } }
    }
    else if (c === 'del') {
      if (confirm('[' + p.name + '] 설정을 삭제할까요?')) { s.list.splice(i, 1); if (s.active === p.name) s.active = s.list[0] ? s.list[0].name : null; saveStore(s); }
    }
    refreshBar(); renderModal();
  };
  modal.onchange = e => {
    if (!e.target.getAttribute || e.target.getAttribute('data-c') !== 'dept') return;
    const s = loadStore(), p = s.list[+e.target.getAttribute('data-i')], seq = e.target.value;
    if (seq) s.list.forEach(x => { if (x !== p && x.deptSeq === seq) { delete x.deptSeq; delete x.deptName; } }); // 한 부서엔 한 설정만
    if (seq) { p.deptSeq = seq; p.deptName = (getDepts().find(d => d.seq === seq) || {}).name || seq; }
    else { delete p.deptSeq; delete p.deptName; }
    saveStore(s); syncActiveToDept(s);
    refreshBar(); renderModal();
  };
  $('mng').onclick = () => { modal.style.display = 'flex'; renderModal(); };

  function updateVisibility() {
    let on = false;
    try { const f = document.getElementById('_content'); on = !!f && /ReceiveDeptStandingList/.test(f.contentWindow.location.pathname); } catch (e) {}
    const min = lsGet(MIN_KEY) === '1';
    bar.style.display = on && !min ? 'block' : 'none';
    pill.style.display = on && min ? 'block' : 'none';
  }

  syncActiveToDept(loadStore()); // 페이지를 열 때 접속 부서에 맞는 설정을 자동 선택
  refreshBar();
  updateVisibility();
  let deptResolved = false;
  setInterval(() => {
    updateVisibility();
    // 프로필 부서 목록이 늦게 로드되면 부서명이 다시 보이도록 갱신
    if (!deptResolved) { const c = currentDept(); if (c && c.resolved) { deptResolved = true; syncActiveToDept(loadStore()); refreshBar(); } }
  }, 1500);
})();
