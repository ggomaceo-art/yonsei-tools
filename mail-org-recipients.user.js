// ==UserScript==
// @name         YONSEI 메일 즐겨찾는 조직 수신자
// @namespace    yonsei-mail-org-quick
// @version      1.3.0
// @updateURL    https://raw.githubusercontent.com/ggomaceo-art/yonsei-tools/main/mail-org-recipients.user.js
// @downloadURL  https://raw.githubusercontent.com/ggomaceo-art/yonsei-tools/main/mail-org-recipients.user.js
// @description  연세메일 쓰기 화면에서 주소록 조직도의 자주 쓰는 조직을 버튼 한 번으로 받는 사람/참조/숨은 참조에 넣습니다 (하위 조직·겸직자 포함, 내 주소록의 폴더·그룹 지원)
// @match        https://mail.yonsei.ac.kr/*
// @grant        none
// @run-at       document-idle
// ==/UserScript==

(function () {
  'use strict';

  // ───────── 설정 ─────────
  const STORE_KEY = 'yorgq.favorites.v1';
  const OPT_KEY = 'yorgq.options.v1';
  const DOMAIN = 'yonsei.ac.kr';
  const DEFAULT_OPTS = { confirmOver: 30, excludeSelf: true };
  const FIELD = {
    to: { id: 'toRecipients-input', label: '받는 사람' },
    cc: { id: 'ccRecipients-input', label: '참조' },
    bcc: { id: 'bccRecipients-input', label: '숨은 참조' },
  };

  // ───────── 저장소 ─────────
  const load = (k, d) => { try { return JSON.parse(localStorage.getItem(k)) ?? d; } catch { return d; } };
  const save = (k, v) => localStorage.setItem(k, JSON.stringify(v));
  const getFavs = () => load(STORE_KEY, []);            // [{id, name, alias}]
  const setFavs = (f) => { save(STORE_KEY, f); renderBar(); };
  const getOpts = () => ({ ...DEFAULT_OPTS, ...load(OPT_KEY, {}) });

  // ───────── API (주소록 조직 탭과 같은 API) ─────────
  // 로그인 토큰이 만료되면(401) 메일 화면과 같은 방식으로 갱신한 뒤 한 번 더 시도
  let refreshing = null;
  async function apiGet(url, what) {
    let r = await fetch(url, { credentials: 'include' });
    if (r.status === 401) {
      refreshing ??= fetch('/api/v2/member/auth/token/refresh', { method: 'POST', credentials: 'include' }).finally(() => { refreshing = null; });
      await refreshing;
      r = await fetch(url, { credentials: 'include' });
    }
    if (!r.ok) throw new Error(`${what}을(를) 불러오지 못했습니다 (${r.status})` + (r.status === 401 ? ' — 메일을 새로고침해 다시 로그인해 주세요.' : ''));
    return r.json();
  }

  let orgCache = null;
  async function getOrgs() {
    if (orgCache) return orgCache;
    const list = (await apiGet('/api/v2/member/organizations?limit=0&fields=id%2CparentId%2CdisplayName%2CincludeCount%2CisHidden%2Cposition', '조직도')).value || [];
    if (!list.length) throw new Error('조직도가 비어 있습니다. 잠시 후 다시 시도해 주세요.');
    const byId = new Map(list.map((o) => [o.id, o]));
    for (const o of list) {
      const names = [];
      let cur = o;
      while (cur && cur.parentId) { names.unshift(cur.displayName); cur = byId.get(cur.parentId); }
      o.path = names.join(' › ') || o.displayName;
    }
    orgCache = { list, byId };
    return orgCache;
  }

  // 하위 조직 포함(recursive) 구성원 + 즐겨찾기에 직접 붙여둔 추가 인원(겸직자 등)
  // ※ 메일 조직도에는 겸직 정보가 없어서, 겸직자는 '추가 인원'으로 등록해야 함
  async function getMembers(fav) {
    const base = fav.src ? await getBookMembers(fav) : await getMembersRaw(fav.id);
    const seen = new Set();
    return [...base, ...(fav.extra || [])].filter((m) => (seen.has(m.email) ? false : seen.add(m.email)));
  }

  // 전체 구성원 (추가 인원 검색용)
  let peopleCache = null;
  async function getPeople() {
    if (peopleCache) return peopleCache;
    const root = (await getOrgs()).list.find((o) => !o.parentId)?.id ?? 1;
    peopleCache = await getMembersRaw(root);
    return peopleCache;
  }
  async function getMembersRaw(orgId) {
    const all = [];
    const limit = 500;
    for (let offset = 0; ; offset += limit) {
      const qs = new URLSearchParams({ getType: 'recursive', offset, limit, search: '', searchTarget: 'all', importantState: 'off' });
      const j = await apiGet(`/api/v2/member/organizations/${orgId}/members?${qs}`, '구성원');
      const v = j.value || [];
      all.push(...v);
      if (!v.length || all.length >= (j.total ?? 0)) break;
    }
    return all.filter((m) => m.userId).map((m) => ({
      name: m.displayName || m.userId, email: `${m.userId}@${DOMAIN}`.toLowerCase(), org: (m.organizationName || '').replace(/^__NOSOSOK__$/, '소속 없음') }));
  }

  // ───────── 내 주소록 (개인 폴더 · 그룹). 공용 주소록은 조직도와 겹쳐 제외 ─────────
  const BOOK = '/api/v2/mail/address-book';

  async function getAllPages(url, what) {
    const all = [];
    for (let offset = 0; ; offset += 100) {
      const j = await apiGet(`${url}${url.includes('?') ? '&' : '?'}offset=${offset}&limit=100`, what);
      const v = j.value || [];
      all.push(...v);
      if (!v.length || all.length >= (j.total ?? 0)) return all;
    }
  }

  async function getBooks() {
    const [folders, groups] = await Promise.all([
      getAllPages(`${BOOK}/personal/folders`, '내 주소록 폴더'),
      getAllPages(`${BOOK}/groups`, '내 주소록 그룹'),
    ]);
    return [
      ...folders.map((f) => ({ id: `folder:${f.folderId}`, src: 'folder', refId: f.folderId,
        name: f.folderName === '__SELFADDRESS__' ? '내 주소록 전체' : f.folderName })),
      ...groups.filter((g) => g.parentId > 0).map((g) => ({ id: `group:${g.id}`, src: 'group', refId: g.id, name: g.displayName })),
    ].map((b) => ({ ...b, path: `📒 ${b.src === 'group' ? '그룹' : '폴더'} › ${b.name}` }));
  }

  // 버튼을 누를 때마다 새로 읽어, 주소록에서 바꾼 내용이 바로 반영됩니다
  async function getBookMembers(book) {
    const url = book.src === 'group'
      ? `${BOOK}/groups/${book.refId}/members?getType=recursive`
      : `${BOOK}/personal/folders/${book.refId}/contacts`;
    const rows = await getAllPages(url, '주소록 연락처');
    const seen = new Set();
    return rows.map((c) => {
      const email = (String(c.emailAddress || c.email || '').match(/[\w.+-]+@[\w-]+(\.[\w-]+)+/) || [''])[0].toLowerCase();
      return { name: c.name || c.displayName || email.split('@')[0], email, org: c.department || c.companyName || '내 주소록' };
    }).filter((m) => m.email && !seen.has(m.email) && seen.add(m.email));
  }

  // 검색창에서 쓰는 개인 연락처 (1분 동안만 재사용)
  let mine = { at: 0, list: [] };
  async function getMyContacts() {
    if (Date.now() - mine.at < 60000) return mine.list;
    const folders = (await getBooks()).filter((b) => b.src === 'folder');
    const list = (await Promise.all(folders.map(getBookMembers))).flat();
    mine = { at: Date.now(), list };
    return list;
  }

  // ───────── 수신자 입력 ─────────
  const sleep = (ms) => new Promise((r) => setTimeout(r, ms));
  const valueSetter = Object.getOwnPropertyDescriptor(HTMLInputElement.prototype, 'value').set;
  const emailsIn = (text) => new Set((text.match(/[\w.+-]+@[\w-]+(\.[\w-]+)+/g) || []).map((e) => e.toLowerCase()));

  function existingEmails(input) {
    const box = input.parentElement?.parentElement;
    return emailsIn(box ? box.innerText : '');
  }
  function selfEmail() {
    const grid = document.getElementById(FIELD.to.id)?.closest('.grid');
    const first = grid ? grid.innerText.split('받는 사람')[0] : '';
    return [...emailsIn(first)][0] || null;
  }

  async function addOne(input, text) {
    input.focus();
    valueSetter.call(input, text);
    input.dispatchEvent(new Event('input', { bubbles: true }));
    const ev = { key: 'Enter', code: 'Enter', keyCode: 13, which: 13, bubbles: true, cancelable: true };
    input.dispatchEvent(new KeyboardEvent('keydown', ev));
    input.dispatchEvent(new KeyboardEvent('keyup', ev));
    await sleep(40);
    if (input.value) { // 대체 경로: 포커스 이동으로 확정
      input.blur();
      input.dispatchEvent(new FocusEvent('focusout', { bubbles: true }));
      await sleep(40);
    }
    return !input.value;
  }

  async function addOrg(fav, kind) {
    const input = document.getElementById(FIELD[kind].id);
    if (!input) return toast('수신자 입력칸을 찾지 못했습니다.', true);
    const label = fav.alias || fav.name;
    toast(`${label} 구성원을 불러오는 중…`);
    let members;
    try { members = await getMembers(fav); } catch (e) { return toast(e.message, true); }
    return addPeople(members, kind, label);
  }

  // 사람 목록을 수신자 칸에 넣기 (중복·본인 제외, 인원 많으면 확인)
  async function addPeople(members, kind, label) {
    const input = document.getElementById(FIELD[kind].id);
    if (!input) return toast('수신자 입력칸을 찾지 못했습니다.', true);
    const opts = getOpts();
    const have = existingEmails(input);
    const me = opts.excludeSelf ? selfEmail() : null;
    const todo = members.filter((m) => !have.has(m.email) && m.email !== me);
    const skipped = members.length - todo.length;
    if (!todo.length) return toast(`${label}: 추가할 새 주소가 없습니다 (이미 ${skipped}명 포함).`);
    if (todo.length > opts.confirmOver &&
        !confirm(`${label} 구성원 ${todo.length}명을 '${FIELD[kind].label}'에 추가할까요?`)) return toast('취소했습니다.');
    let ok = 0, fail = [];
    for (const m of todo) {
      (await addOne(input, `${m.name} <${m.email}>`)) ? ok++ : fail.push(m.email);
    }
    toast(`${label} → ${FIELD[kind].label}: ${ok}명 추가` + (skipped ? `, ${skipped}명 중복·본인 제외` : '') +
      (fail.length ? `, ${fail.length}명 실패(${fail.slice(0, 3).join(', ')}…)` : ''), !!fail.length);
  }

  // ───────── UI ─────────
  const CSS = `
  #yorgq-bar{display:flex;flex-wrap:wrap;align-items:center;gap:6px;padding:6px 0 8px;font-size:12px}
  #yorgq-bar .yq-t{color:#6b7280;margin-right:2px}
  #yorgq-bar button{border:1px solid #d1d5db;background:#fff;border-radius:999px;padding:2px 10px;font-size:12px;cursor:pointer;line-height:20px}
  #yorgq-bar button:hover{background:#eef4ff;border-color:#2f6fed}
  #yorgq-bar .yq-cfg{border-style:dashed;color:#6b7280}
  #yorgq-favs{display:flex;flex-wrap:wrap;align-items:center;gap:6px}
  #yorgq-search{position:relative;display:flex;gap:4px;align-items:center}
  #yorgq-search input{width:220px;border:1px solid #d1d5db;border-radius:6px;padding:3px 8px;font-size:12px;line-height:20px}
  #yorgq-search input:focus{outline:2px solid #2f6fed;outline-offset:-1px}
  #yorgq-search select{border:1px solid #d1d5db;border-radius:6px;padding:3px 4px;font-size:12px;background:#fff}
  #yorgq-search .yq-panel{position:absolute;top:100%;left:0;margin-top:4px;z-index:9999;width:560px;max-height:420px;overflow:auto;background:#fff;border:1px solid #d1d5db;border-radius:8px;box-shadow:0 8px 24px rgba(0,0,0,.15);padding:6px 0;font-size:12px}
  #yorgq-search .yq-h{font-weight:600;color:#374151;padding:6px 10px 2px;border-top:1px solid #f3f4f6;margin-top:4px}
  #yorgq-search .yq-c{color:#6b7280;padding:2px 10px}
  #yorgq-search .yq-row .yq-c{padding:0}
  #yorgq-search .yq-row{display:flex;align-items:center;gap:6px;padding:4px 10px}
  #yorgq-search .yq-row .yq-p{flex:1;color:#111}
  #yorgq-search .yq-click{cursor:pointer}
  #yorgq-search .yq-click:hover{background:#eef4ff}
  #yorgq-search .yq-in{padding-left:34px}
  #yorgq-search .yq-done .yq-p{color:#2f6fed}
  #yorgq-search .yq-done .yq-p::after{content:' ✓'}
  #yorgq-search .yq-tog{border:0!important;background:none!important;padding:0 2px!important;font-size:13px!important;color:#6b7280;cursor:pointer;line-height:18px!important}
  #yorgq-search .yq-sub{background:#fafafa}
  #yorgq-toast{position:fixed;right:24px;bottom:24px;z-index:99999;background:#1f2937;color:#fff;padding:10px 14px;border-radius:8px;font-size:13px;max-width:460px;box-shadow:0 4px 16px rgba(0,0,0,.25);transition:opacity .3s}
  #yorgq-toast.err{background:#b91c1c}
  #yorgq-modal{position:fixed;inset:0;z-index:99998;background:rgba(0,0,0,.35);display:flex;align-items:center;justify-content:center}
  #yorgq-modal .yq-box{background:#fff;border-radius:10px;width:620px;max-height:90vh;overflow:auto;display:flex;flex-direction:column;padding:18px 20px;font-size:13px;gap:10px}
  #yorgq-modal h3{margin:0;font-size:15px}
  #yorgq-modal input[type=text],#yorgq-modal input[type=number]{border:1px solid #d1d5db;border-radius:6px;padding:6px 8px;font-size:13px}
  #yorgq-modal .yq-list{overflow:auto;border:1px solid #e5e7eb;border-radius:6px;max-height:22vh;min-height:36px}
  #yorgq-modal .yq-row{display:flex;align-items:center;gap:6px;padding:5px 8px;border-bottom:1px solid #f3f4f6}
  #yorgq-modal .yq-row:last-child{border-bottom:0}
  #yorgq-modal .yq-row .yq-p{flex:1;color:#111}
  #yorgq-modal .yq-row .yq-c{color:#6b7280;font-size:12px}
  #yorgq-modal button{border:1px solid #d1d5db;background:#fff;border-radius:6px;padding:3px 8px;font-size:12px;cursor:pointer}
  #yorgq-modal button.pri{background:#2f6fed;color:#fff;border-color:#2f6fed}
  #yorgq-modal .yq-foot{display:flex;gap:6px;justify-content:space-between;align-items:center;flex-wrap:wrap}
  #yorgq-modal .yq-hint{color:#6b7280;font-size:12px}`;

  function injectCss() {
    if (document.getElementById('yorgq-css')) return;
    const s = document.createElement('style'); s.id = 'yorgq-css'; s.textContent = CSS; document.head.appendChild(s);
  }

  let toastTimer;
  function toast(msg, err) {
    let t = document.getElementById('yorgq-toast');
    if (!t) { t = document.createElement('div'); t.id = 'yorgq-toast'; document.body.appendChild(t); }
    t.textContent = msg; t.className = err ? 'err' : ''; t.style.opacity = '1';
    clearTimeout(toastTimer); toastTimer = setTimeout(() => (t.style.opacity = '0'), err ? 6000 : 3500);
  }

  function el(tag, props = {}, ...kids) {
    const e = document.createElement(tag);
    Object.assign(e, props);
    for (const k of kids) e.append(k);
    return e;
  }

  // ───────── 부서·이름 검색 ─────────
  function buildSearch() {
    const wrap = el('div', { id: 'yorgq-search' });
    const q = el('input', { type: 'text', placeholder: '🔍 부서 또는 이름 검색', autocomplete: 'off' });
    const target = el('select', { title: '넣을 칸' });
    for (const [k, f] of Object.entries(FIELD)) target.append(el('option', { value: k, textContent: f.label }));
    const panel = el('div', { className: 'yq-panel', style: 'display:none' });
    wrap.append(q, target, panel);

    const kindOf = (e) => (e && e.altKey ? 'bcc' : e && e.shiftKey ? 'cc' : target.value);
    const close = () => { panel.style.display = 'none'; };
    const expanded = new Set();
    let timer, seq = 0;

    q.addEventListener('input', () => { clearTimeout(timer); timer = setTimeout(draw, 150); });
    q.addEventListener('focus', () => { if (q.value.trim()) draw(); });
    q.addEventListener('keydown', (e) => { if (e.key === 'Escape') { close(); q.blur(); } if (e.key === 'Enter') e.preventDefault(); });
    document.addEventListener('mousedown', (e) => { if (!wrap.contains(e.target)) close(); }, true);

    async function draw() {
      const words = q.value.trim().toLowerCase().split(/\s+/).filter(Boolean);
      if (!words.length) return close();
      const my = ++seq;
      panel.style.display = '';
      panel.replaceChildren(el('div', { className: 'yq-c', textContent: '검색 중…' }));
      let orgs, people, books = [];
      try { [orgs, people] = await Promise.all([getOrgs(), getPeople()]); } catch (e) { return toast(e.message, true); }
      // 주소록을 못 읽어도 조직도 검색은 계속 됩니다
      try {
        const [b, contacts] = await Promise.all([getBooks(), getMyContacts()]);
        books = b.filter((x) => words.every((w) => x.path.toLowerCase().includes(w)));
        const known = new Set(people.map((p) => p.email));
        people = [...people, ...contacts.filter((c) => !known.has(c.email))];
      } catch (e) { toast(e.message, true); }
      if (my !== seq) return;
      const depts = orgs.list
        .filter((o) => o.parentId && (o.includeCount ?? 1) > 0 && words.every((w) => o.path.toLowerCase().includes(w)))
        .sort((a, b) => a.displayName.length - b.displayName.length)
        .slice(0, 15);
      const persons = people
        .filter((p) => words.every((w) => p.name.toLowerCase().includes(w) || p.email.startsWith(w) || p.org.toLowerCase().includes(w)))
        .filter((p) => words.some((w) => p.name.toLowerCase().includes(w) || p.email.startsWith(w)))
        .slice(0, 30);
      panel.replaceChildren();
      panel.append(el('div', { className: 'yq-c', textContent: '부서 줄 클릭: 부서 전체 · ▸ 펼쳐서 한 명씩 · 사람 클릭: 한 명 · Shift: 참조 · Alt: 숨은 참조' }));

      if (books.length) panel.append(el('div', { className: 'yq-h', textContent: `내 주소록 목록 (${books.length})` }));
      for (const b of books) {
        const on = () => getFavs().some((f) => f.id === b.id);
        const star = el('button', { type: 'button', className: 'yq-tog', textContent: on() ? '★' : '☆', title: '즐겨찾기에 추가/빼기' });
        const row = el('div', { className: 'yq-row yq-click', title: '클릭하면 목록 전체를 넣습니다' },
          el('span', { className: 'yq-p', textContent: b.path }), star);
        row.addEventListener('click', async (e) => {
          if (e.target === star) return;
          e.preventDefault(); close();
          try { await addOrg(b, kindOf(e)); } catch (err) { toast(err.message, true); }
        });
        star.addEventListener('click', (e) => {
          e.stopPropagation();
          const had = on();
          setFavs(had ? getFavs().filter((f) => f.id !== b.id) : [...getFavs(), { ...b, alias: '' }]);
          star.textContent = had ? '☆' : '★';
          toast(had ? `${b.name}: 즐겨찾기에서 뺐습니다.` : `${b.name}: 즐겨찾기에 추가했습니다.`);
        });
        panel.append(row);
      }

      if (depts.length) panel.append(el('div', { className: 'yq-h', textContent: `부서 (${depts.length})` }));
      for (const o of depts) {
        const tog = el('button', { type: 'button', className: 'yq-tog', textContent: expanded.has(o.id) ? '▾' : '▸', title: '구성원 펼치기' });
        const favIds = new Set(getFavs().map((f) => f.id));
        const star = el('button', { type: 'button', className: 'yq-tog', textContent: favIds.has(o.id) ? '★' : '☆', title: '즐겨찾는 조직에 추가/빼기' });
        const row = el('div', { className: 'yq-row yq-click', title: '클릭하면 부서 전체를 넣습니다' },
          tog, el('span', { className: 'yq-p', textContent: o.path }), el('span', { className: 'yq-c', textContent: `${o.includeCount ?? '?'}명` }), star);
        const list = el('div', { className: 'yq-sub', style: expanded.has(o.id) ? '' : 'display:none' });
        row.addEventListener('click', async (e) => {
          if (e.target === tog || e.target === star) return;
          e.preventDefault(); close();
          toast(`${o.displayName} 구성원을 불러오는 중…`);
          try { await addPeople(await getMembersRaw(o.id), kindOf(e), o.displayName); } catch (err) { toast(err.message, true); }
        });
        star.addEventListener('click', (e) => {
          e.stopPropagation();
          const a = getFavs();
          const i = a.findIndex((f) => f.id === o.id);
          if (i >= 0) a.splice(i, 1); else a.push({ id: o.id, name: o.displayName, path: o.path, alias: '' });
          setFavs(a); star.textContent = i >= 0 ? '☆' : '★';
          toast(i >= 0 ? `${o.displayName}: 즐겨찾기에서 뺐습니다.` : `${o.displayName}: 즐겨찾기에 추가했습니다.`);
        });
        tog.addEventListener('click', async (e) => {
          e.stopPropagation();
          if (expanded.has(o.id)) { expanded.delete(o.id); tog.textContent = '▸'; list.style.display = 'none'; return; }
          expanded.add(o.id); tog.textContent = '▾'; list.style.display = '';
          if (!list.childElementCount) await fillMembers(o, list);
        });
        panel.append(row, list);
        if (expanded.has(o.id)) fillMembers(o, list);
      }

      if (persons.length) panel.append(el('div', { className: 'yq-h', textContent: `사람 (${persons.length}${persons.length === 30 ? '+' : ''})` }));
      for (const p of persons) panel.append(personRow(p));
      if (!books.length && !depts.length && !persons.length) panel.append(el('div', { className: 'yq-c', textContent: '검색 결과가 없습니다.' }));
    }

    async function fillMembers(o, list) {
      list.replaceChildren(el('div', { className: 'yq-c', textContent: '불러오는 중…' }));
      let ms;
      try { ms = await getMembersRaw(o.id); } catch (e) { list.replaceChildren(); return toast(e.message, true); }
      const extra = getFavs().find((f) => f.id === o.id)?.extra || [];
      const seen = new Set(ms.map((m) => m.email));
      ms = [...ms, ...extra.filter((m) => !seen.has(m.email))];
      list.replaceChildren();
      if (!ms.length) list.append(el('div', { className: 'yq-c', textContent: '구성원이 없습니다.' }));
      for (const m of ms) list.append(personRow(m, true));
    }

    function personRow(p, sub) {
      const r = el('div', { className: 'yq-row yq-click' + (sub ? ' yq-in' : ''), title: '클릭하면 이 사람을 넣습니다' },
        el('span', { className: 'yq-p', textContent: `${p.name} <${p.email}>` }), el('span', { className: 'yq-c', textContent: p.org || '' }));
      r.addEventListener('click', async (e) => {
        e.preventDefault(); e.stopPropagation();
        await addPeople([p], kindOf(e), p.name);
        r.classList.add('yq-done');
      });
      return r;
    }
    return wrap;
  }

  function renderBar() {
    const bar = document.getElementById('yorgq-favs');
    if (!bar) return;
    bar.replaceChildren(el('span', { className: 'yq-t', textContent: '⭐ 즐겨찾기' }));
    for (const f of getFavs()) {
      const b = el('button', { type: 'button', textContent: (f.src ? '📒 ' : '') + (f.alias || f.name),
        title: `${f.path || f.name}\n클릭: 받는 사람 · Shift+클릭: 참조 · Alt+클릭: 숨은 참조` });
      b.addEventListener('click', (e) => { e.preventDefault(); addOrg(f, e.altKey ? 'bcc' : e.shiftKey ? 'cc' : 'to'); });
      bar.append(b);
    }
    const cfg = el('button', { type: 'button', className: 'yq-cfg', textContent: getFavs().length ? '⚙ 관리' : '+ 즐겨찾기 추가' });
    cfg.addEventListener('click', (e) => { e.preventDefault(); openModal(); });
    bar.append(cfg);
  }

  function ensureBar() {
    const input = document.getElementById(FIELD.to.id);
    if (!input) return;
    const row = input.parentElement?.parentElement?.parentElement;   // 받는 사람 한 줄
    const cell = row?.parentElement;                                 // 받는 사람 칸(grid cell)
    if (!cell || cell.querySelector('#yorgq-bar')) return;
    injectCss();
    const bar = el('div', { id: 'yorgq-bar' }, buildSearch(), el('div', { id: 'yorgq-favs' }));
    cell.appendChild(bar);
    renderBar();
  }

  async function openModal() {
    if (document.getElementById('yorgq-modal')) return;
    injectCss();
    const favList = el('div', { className: 'yq-list' });
    const resList = el('div', { className: 'yq-list' });
    const search = el('input', { type: 'text', placeholder: '조직 이름 검색 (예: 방사선, 행정팀)' });
    const opts = getOpts();
    const confirmN = el('input', { type: 'number', value: opts.confirmOver, min: 0, style: 'width:64px' });
    const exSelf = el('input', { type: 'checkbox', checked: opts.excludeSelf });

    const bookList = el('div', { className: 'yq-list' });
    let books = null;
    function drawBooks() {
      bookList.replaceChildren();
      if (!books) return bookList.append(el('div', { className: 'yq-row yq-c', textContent: '내 주소록을 불러오는 중…' }));
      const favIds = new Set(getFavs().map((f) => f.id));
      for (const b of books) {
        const add = el('button', { type: 'button', className: favIds.has(b.id) ? '' : 'pri', textContent: favIds.has(b.id) ? '추가됨' : '추가', disabled: favIds.has(b.id) });
        add.onclick = () => { setFavs([...getFavs(), { ...b, alias: '' }]); drawFavs(); drawBooks(); };
        bookList.append(el('div', { className: 'yq-row' }, el('span', { className: 'yq-p', textContent: b.path }), add));
      }
      if (!books.length) bookList.append(el('div', { className: 'yq-row yq-c', textContent: '저장된 폴더나 그룹이 없습니다.' }));
    }

    const close = () => { save(OPT_KEY, { confirmOver: +confirmN.value || 0, excludeSelf: exSelf.checked }); modal.remove(); renderBar(); };

    function drawFavs() {
      const favs = getFavs();
      favList.replaceChildren();
      if (!favs.length) favList.append(el('div', { className: 'yq-row yq-c', textContent: '아직 등록한 조직이 없습니다. 아래에서 검색해 추가하세요.' }));
      favs.forEach((f, i) => {
        const alias = el('input', { type: 'text', value: f.alias || '', placeholder: '버튼 이름(선택)', style: 'width:120px' });
        alias.addEventListener('change', () => { const a = getFavs(); a[i].alias = alias.value.trim(); setFavs(a); });
        const up = el('button', { type: 'button', textContent: '↑', disabled: i === 0 });
        up.onclick = () => { const a = getFavs(); [a[i - 1], a[i]] = [a[i], a[i - 1]]; setFavs(a); drawFavs(); };
        const dn = el('button', { type: 'button', textContent: '↓', disabled: i === favs.length - 1 });
        dn.onclick = () => { const a = getFavs(); [a[i + 1], a[i]] = [a[i], a[i + 1]]; setFavs(a); drawFavs(); };
        const del = el('button', { type: 'button', textContent: '삭제' });
        del.onclick = () => { const a = getFavs(); a.splice(i, 1); setFavs(a); if (extraFor === f.id) extraFor = null; drawFavs(); drawRes(); drawBooks(); drawExtra(); };
        const ex = el('button', { type: 'button', className: extraFor === f.id ? 'pri' : '',
          textContent: `+ 추가 인원 ${(f.extra || []).length}`, title: '조직도에 없는 겸직자 등을 이 조직 버튼에 함께 넣기' });
        ex.onclick = () => { extraFor = extraFor === f.id ? null : f.id; drawFavs(); drawExtra(); };
        favList.append(el('div', { className: 'yq-row' }, el('span', { className: 'yq-p', textContent: f.path || f.name }), alias, ex, up, dn, del));
      });
    }

    // 추가 인원(겸직자 등) 편집
    let extraFor = null;
    const extraBox = el('div', { className: 'yq-list', style: 'display:none;padding:6px 8px' });
    const pSearch = el('input', { type: 'text', placeholder: '이름 또는 아이디로 사람 검색 (예: 서창우)', style: 'width:100%;box-sizing:border-box;margin:4px 0' });
    const pRes = el('div');
    const pCur = el('div');
    pSearch.addEventListener('input', () => drawPeople());
    const updateExtra = (fn) => { const a = getFavs(); const f = a.find((x) => x.id === extraFor); if (!f) return; f.extra = fn(f.extra || []); setFavs(a); drawFavs(); drawExtra(); };
    function drawExtra() {
      const f = getFavs().find((x) => x.id === extraFor);
      if (!f) { extraBox.style.display = 'none'; return; }
      extraBox.style.display = '';
      pCur.replaceChildren(el('div', { className: 'yq-c', textContent: `「${f.alias || f.name}」 버튼에 함께 넣을 사람` }));
      if (!(f.extra || []).length) pCur.append(el('div', { className: 'yq-c', textContent: '  (없음)' }));
      (f.extra || []).forEach((p) => {
        const rm = el('button', { type: 'button', textContent: '빼기' });
        rm.onclick = () => updateExtra((ex) => ex.filter((x) => x.email !== p.email));
        pCur.append(el('div', { className: 'yq-row' }, el('span', { className: 'yq-p', textContent: `${p.name} <${p.email}>` }), el('span', { className: 'yq-c', textContent: p.org || '' }), rm));
      });
      extraBox.replaceChildren(pCur, pSearch, pRes);
      drawPeople();
    }
    async function drawPeople() {
      const q = pSearch.value.trim().toLowerCase();
      pRes.replaceChildren();
      if (!q) return;
      let people;
      try { people = await getPeople(); } catch (e) { return toast(e.message, true); }
      if (pSearch.value.trim().toLowerCase() !== q) return;
      const f = getFavs().find((x) => x.id === extraFor);
      const have = new Set((f?.extra || []).map((x) => x.email));
      const hits = people.filter((p) => p.name.toLowerCase().includes(q) || p.email.startsWith(q)).slice(0, 30);
      if (!hits.length) pRes.append(el('div', { className: 'yq-row yq-c', textContent: '검색 결과가 없습니다.' }));
      for (const p of hits) {
        const add = el('button', { type: 'button', className: have.has(p.email) ? '' : 'pri', textContent: have.has(p.email) ? '추가됨' : '추가', disabled: have.has(p.email) });
        add.onclick = () => updateExtra((ex) => [...ex, p]);
        pRes.append(el('div', { className: 'yq-row' }, el('span', { className: 'yq-p', textContent: `${p.name} <${p.email}>` }), el('span', { className: 'yq-c', textContent: p.org }), add));
      }
    }

    let orgs = null;
    function drawRes() {
      resList.replaceChildren();
      if (!orgs) return resList.append(el('div', { className: 'yq-row yq-c', textContent: '조직도를 불러오는 중…' }));
      const q = search.value.trim().toLowerCase().split(/\s+/).filter(Boolean);
      if (!q.length) return resList.append(el('div', { className: 'yq-row yq-c', textContent: '검색어를 입력하세요.' }));
      const favIds = new Set(getFavs().map((f) => f.id));
      const hits = orgs.list.filter((o) => q.every((w) => o.path.toLowerCase().includes(w))).slice(0, 80);
      if (!hits.length) resList.append(el('div', { className: 'yq-row yq-c', textContent: '검색 결과가 없습니다.' }));
      for (const o of hits) {
        const add = el('button', { type: 'button', className: favIds.has(o.id) ? '' : 'pri', textContent: favIds.has(o.id) ? '추가됨' : '추가', disabled: favIds.has(o.id) });
        add.onclick = () => { setFavs([...getFavs(), { id: o.id, name: o.displayName, path: o.path, alias: '' }]); drawFavs(); drawRes(); };
        resList.append(el('div', { className: 'yq-row' },
          el('span', { className: 'yq-p', textContent: o.path }),
          el('span', { className: 'yq-c', textContent: `${o.includeCount ?? '?'}명` }), add));
      }
    }
    search.addEventListener('input', drawRes);

    const exportBtn = el('button', { type: 'button', textContent: '내보내기' });
    exportBtn.onclick = async () => {
      const txt = JSON.stringify(getFavs().filter((f) => !f.src)); // 개인 주소록 목록은 본인 계정에서만 쓸 수 있어 제외
      try { await navigator.clipboard.writeText(txt); toast('즐겨찾기 목록을 클립보드에 복사했습니다.'); }
      catch { prompt('아래 내용을 복사하세요', txt); }
    };
    const importBtn = el('button', { type: 'button', textContent: '가져오기' });
    importBtn.onclick = () => {
      const txt = prompt('내보내기로 복사한 내용을 붙여넣으세요');
      if (!txt) return;
      try {
        const arr = JSON.parse(txt);
        if (!Array.isArray(arr) || !arr.every((x) => x && x.id && x.name)) throw 0;
        const cur = getFavs(); const ids = new Set(cur.map((f) => f.id));
        setFavs([...cur, ...arr.filter((x) => !ids.has(x.id))]); drawFavs(); drawRes();
        toast('가져왔습니다.');
      } catch { toast('형식이 올바르지 않습니다.', true); }
    };
    const closeBtn = el('button', { type: 'button', className: 'pri', textContent: '닫기' });
    closeBtn.onclick = close;

    const modal = el('div', { id: 'yorgq-modal' },
      el('div', { className: 'yq-box' },
        el('h3', { textContent: '즐겨찾기 관리' }),
        el('div', { className: 'yq-hint', textContent: '주소록 조직도 기준 · 하위 조직 포함. 조직도에 없는 겸직자는 「+ 추가 인원」으로 붙여두세요. 버튼 클릭: 받는 사람 / Shift: 참조 / Alt: 숨은 참조' }),
        favList,
        extraBox,
        el('div', { className: 'yq-hint', textContent: '📒 내 주소록의 폴더 · 그룹' }),
        bookList,
        el('div', { className: 'yq-hint', textContent: '🏢 조직도에서 찾기' }),
        search,
        resList,
        el('div', { className: 'yq-foot' },
          el('label', {}, exSelf, ' 내 주소 제외  ·  ', confirmN, '명 넘으면 확인'),
          el('div', {}, exportBtn, ' ', importBtn, ' ', closeBtn))));
    modal.addEventListener('click', (e) => { if (e.target === modal) close(); });
    document.body.appendChild(modal);
    drawFavs(); drawBooks(); drawRes(); search.focus();
    getBooks().then((b) => { books = b; drawBooks(); }).catch((e) => { books = []; drawBooks(); toast(e.message, true); });
    try { orgs = await getOrgs(); drawRes(); } catch (e) { toast(e.message, true); }
  }

  // ───────── SPA 화면 전환 감시 ─────────
  let pending = false;
  new MutationObserver(() => {
    if (pending) return;
    pending = true;
    requestAnimationFrame(() => { pending = false; ensureBar(); });
  }).observe(document.body, { childList: true, subtree: true });
  ensureBar();
})();
