// ==UserScript==
// @name         YONSEI 구매도우미
// @namespace    yonsei-dungdae
// @version      2.3.2
// @updateURL    https://raw.githubusercontent.com/ggomaceo-art/yonsei-tools/main/yonsei-purchase-helper.user.js
// @downloadURL  https://raw.githubusercontent.com/ggomaceo-art/yonsei-tools/main/yonsei-purchase-helper.user.js
// @description  SAP 구매문서작성 > 품목정보에 엑셀(xlsx/csv) 품목을 한 줄씩 자동 입력하고 [품목추가]를 누릅니다.
// @match        https://*.yonsei.ac.kr/*
// @include      /^https?:\/\/[^\/]*yonsei\.ac\.kr(:\d+)?\/.*/
// @require      https://cdnjs.cloudflare.com/ajax/libs/xlsx/0.18.5/xlsx.full.min.js
// @grant        none
// @run-at       document-idle
// ==/UserScript==

(function () {
  'use strict';

  const TAG = '[대량품목 입력도우미]';
  const HEADER_ALIASES = {
    name: ['품명', '품목', '물품명', '물품/용역/공사명'],
    spec: ['규격', '모델명(규격)', '상세', '모델', '사양'],
    qty: ['수량'],
    unit: ['단위'],
    price: ['단가(VAT별도)', '단가', '단가(vat별도)'],
  };
  let rows = [];
  let running = false;
  let stopFlag = false;

  // ---------- 화면 요소 찾기 (라벨 텍스트 기준) ----------
  const norm = (s) => (s || '').replace(/[\u00a0\s]+/g, ' ').trim();
  const sleep = (ms) => new Promise((r) => setTimeout(r, ms));
  const inPanel = (el) => !!(el && el.closest && el.closest('#ysPH, #ysPHLauncher'));

  function findLabelEl(test) {
    const walker = document.createTreeWalker(document.body, NodeFilter.SHOW_TEXT);
    let n;
    while ((n = walker.nextNode())) {
      const p = n.parentElement;
      if (p && !inPanel(p) && p.offsetParent !== null && test(norm(n.nodeValue))) return p;
    }
    return null;
  }
  function isTextInput(el) {
    if (inPanel(el) || el.offsetParent === null) return false;
    if (el.tagName === 'TEXTAREA') return true;
    return el.tagName === 'INPUT' && ['text', 'number', 'tel', ''].includes((el.type || 'text').toLowerCase());
  }
  const after = (a, b) => a.compareDocumentPosition(b) & Node.DOCUMENT_POSITION_FOLLOWING;
  const nextInputAfter = (el) => [...document.querySelectorAll('input, textarea')].filter(isTextInput).find((i) => after(el, i)) || null;
  const inputByLabel = (test) => { const l = findLabelEl(test); return l ? nextInputAfter(l) : null; };

  function findButton(label) {
    const cands = [...document.querySelectorAll('button, a, input[type=button], input[type=submit], span, div')]
      .filter((e) => !inPanel(e) && e.offsetParent !== null && norm(e.innerText || e.value).replace(/^[^\w가-힣]+/, '') === label);
    if (!cands.length) return null;
    const el = cands.sort((a, b) => (a.contains(b) ? 1 : b.contains(a) ? -1 : 0))[0];
    return el.closest('button, a, [onclick], [role=button], input[type=button]') || el;
  }

  // 구매문서 종류에 따라 라벨이 조금씩 다름: '납품/용역/공사장소(호실)', '모델명(규격)' 등
  const isPlaceLabel = (t) => t.replace(/\s/g, '').startsWith('납품/용역/공사장소');
  const isSpecLabel = (t) => { const x = t.replace(/\s/g, ''); return x === '규격' || x === '모델명(규격)' || /^모델명\(규격\)/.test(x); };
  function getFields() {
    const f = {
      name: inputByLabel((t) => t === '물품/용역/공사명'),
      spec: inputByLabel(isSpecLabel),
      qty: inputByLabel((t) => t === '수량'),
      price: inputByLabel((t) => t.replace(/\s/g, '').startsWith('단가(VAT')),
      add: findButton('품목추가'),
    };
    f.unit = f.qty ? nextInputAfter(f.qty) : null; // 수량 오른쪽의 단위(EA) 칸
    return f;
  }

  // ---------- 값 입력 ----------
  async function setValue(el, value) {
    const v = value == null ? '' : String(value);
    el.focus();
    el.dispatchEvent(new Event('focus', { bubbles: true }));
    const proto = el.tagName === 'TEXTAREA' ? HTMLTextAreaElement.prototype : HTMLInputElement.prototype;
    Object.getOwnPropertyDescriptor(proto, 'value').set.call(el, v);
    el.dispatchEvent(new Event('input', { bubbles: true }));
    el.dispatchEvent(new KeyboardEvent('keyup', { bubbles: true }));
    el.dispatchEvent(new Event('change', { bubbles: true }));
    el.blur();
    el.dispatchEvent(new Event('blur', { bubbles: true }));
    await sleep(120);
  }

  const countText = (t) => (t ? document.body.innerText.split(t).length - 1 : 0);

  // ---------- 자동 스크롤 (8줄 넘으면 그리드가 아래 줄을 그리지 않는 문제 대응) ----------
  function isScrollable(el) {
    if (!el || el === document.body || el === document.documentElement) return false;
    const st = getComputedStyle(el);
    return /(auto|scroll)/.test(st.overflowY + st.overflow) && el.scrollHeight > el.clientHeight + 2;
  }
  // 품목 목록(그리드) 전체 영역: 머리글('납품장소')에서 위로 올라가 행들이 들어 있는 묶음
  function gridRoot() {
    const head = findLabelEl((t) => t === '납품장소') || findLabelEl((t) => t === '코스트 센터');
    if (!head) return null;
    let box = head;
    for (let i = 0; i < 10 && box.parentElement; i++) {
      box = box.parentElement;
      if (box.getBoundingClientRect().height > 120 && box.querySelectorAll('tr').length > 4) return box;
    }
    return box;
  }
  function gridSig() {
    const r = gridRoot();
    return r ? r.innerHTML.length + '|' + norm(r.innerText).length : '';
  }
  async function scrollGridToBottom() {
    const root = gridRoot();
    if (!root) return;
    const rr = root.getBoundingClientRect();
    // 1) 일반 스크롤 영역 (목록 안쪽 + 오른쪽 스크롤바 위치의 조상들)
    const cands = new Set([root, ...root.querySelectorAll('div')]);
    const atBar = document.elementFromPoint(rr.right - 6, rr.bottom - 12);
    for (let e = atBar; e && e !== document.body; e = e.parentElement) cands.add(e);
    let moved = false;
    cands.forEach((el) => {
      if (!inPanel(el) && isScrollable(el)) { el.scrollTop = el.scrollHeight; el.dispatchEvent(new Event('scroll', { bubbles: true })); moved = true; }
    });
    // 2) SAP 전용 스크롤바: 휠 신호 + 스크롤바 아래쪽(트랙) 클릭
    const rowsEls = [...root.querySelectorAll('tr')].filter((tr) => tr.offsetParent !== null);
    const target = (rowsEls[rowsEls.length - 1] || root).querySelector('td') || root;
    const r = target.getBoundingClientRect();
    for (let k = 0; k < 3; k++) {
      target.dispatchEvent(new WheelEvent('wheel', { deltaY: 1000, bubbles: true, cancelable: true, clientX: r.left + 5, clientY: r.top + 5 }));
    }
    if (!moved && atBar && !inPanel(atBar) && !atBar.closest('tr')) {
      const opt = { bubbles: true, cancelable: true, clientX: rr.right - 6, clientY: rr.bottom - 12, button: 0 };
      for (let k = 0; k < 3; k++) {
        atBar.dispatchEvent(new MouseEvent('mousedown', opt));
        atBar.dispatchEvent(new MouseEvent('mouseup', opt));
        atBar.dispatchEvent(new MouseEvent('click', opt));
        await sleep(80);
      }
    }
    await sleep(200);
  }
  async function bringIntoView(el) {
    if (!el) return;
    el.scrollIntoView({ block: 'center', inline: 'nearest' });
    await sleep(200);
  }
  async function addOne(row) {
    await scrollGridToBottom();
    let f0 = getFields();
    await bringIntoView(f0.name);
    const f = getFields();
    const missing = ['name', 'spec', 'price', 'qty', 'add'].filter((k) => !f[k]);
    if (missing.length) throw new Error('입력칸을 못 찾음: ' + missing.join(', '));
    const before = countText(row.name);
    await setValue(f.name, row.name);
    await setValue(f.spec, row.spec);
    await setValue(f.price, row.price);
    await setValue(f.qty, row.qty);
    if (row.unit && f.unit && norm(f.unit.value) !== row.unit) await setValue(f.unit, row.unit);
    await sleep(150);
    await bringIntoView(f.add);
    // 목록 영역이 바뀌는지 감시 (화면 밖 줄이 그려지지 않아도 추가 여부를 알 수 있음)
    // 목록 영역을 통째로 다시 그리는 경우도 잡기 위해 화면 전체(패널 제외)를 감시
    let changed = 0;
    const mo = new MutationObserver((ms) => {
      for (const m of ms) { const t = m.target.nodeType === 1 ? m.target : m.target.parentElement; if (t && !inPanel(t)) changed++; }
    });
    mo.observe(document.body, { childList: true, subtree: true, characterData: true, attributes: true, attributeFilter: ['style', 'class', 'src'] });
    const sig0 = gridSig();
    f.add.click();
    try {
      for (let i = 0; i < 50; i++) {
        await sleep(200);
        const g = getFields();
        if (countText(row.name) > before || (g.name && norm(g.name.value) === '')) return;
        if (i >= 2 && (gridSig() !== sig0 || changed > 0)) { await sleep(600); return; } // 목록이 갱신됨 → 추가된 것으로 판단
      }
    } finally {
      mo.disconnect();
      await scrollGridToBottom(); // 다음 줄을 위해 목록을 맨 아래로
    }
    throw new Error('품목추가 후 목록 반영을 확인하지 못함 (10초 초과)');
  }

  // ---------- 엑셀 ----------
  function toNum(v) {
    if (v == null || v === '') return '';
    const n = Number(String(v).replace(/[,\s원]/g, ''));
    return isNaN(n) ? '' : n;
  }
  function parseSheet(wb) {
    const ws = wb.Sheets['품목'] || wb.Sheets[wb.SheetNames[0]];
    const aoa = XLSX.utils.sheet_to_json(ws, { header: 1, defval: '', raw: true });
    const hi = aoa.findIndex((r) => r.some((c) => HEADER_ALIASES.name.includes(norm(String(c)))));
    if (hi < 0) throw new Error('머리글(품명)을 찾지 못했습니다. 양식 1행 머리글을 확인하세요.');
    const head = aoa[hi].map((c) => norm(String(c)).toLowerCase());
    const col = {};
    for (const [k, names] of Object.entries(HEADER_ALIASES)) col[k] = head.findIndex((h) => names.some((n) => n.toLowerCase() === h));
    const cell = (r, k) => (col[k] >= 0 ? norm(String(r[col[k]] ?? '')) : '');
    const out = [];
    for (const r of aoa.slice(hi + 1)) {
      const name = cell(r, 'name');
      if (!name || ['합계', '부가세', '총계'].some((w) => name.startsWith(w))) continue;
      const spec = cell(r, 'spec').replace(/^-\s+/, '');
      const it = { name, spec: spec || '-', qty: toNum(r[col.qty]), unit: cell(r, 'unit').toUpperCase(), price: toNum(r[col.price]) };
      it.err = !it.qty ? '수량 없음' : it.price === '' ? '단가 없음' : '';
      out.push(it);
    }
    return out;
  }
  function downloadTemplate() {
    const aoa = [['번호', '품명', '규격', '수량', '단위', '단가(VAT별도)']];
    for (let i = 1; i <= 30; i++) aoa.push([i, '', '', '', 'EA', '']);
    const ws = XLSX.utils.aoa_to_sheet(aoa);
    ws['!cols'] = [6, 28, 30, 8, 8, 15].map((w) => ({ wch: w }));
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, '품목');
    XLSX.writeFile(wb, '구매품목_일괄등록_양식.xlsx');
  }

  // ---------- UI ----------
  const esc = (s) => String(s ?? '').replace(/[&<>"]/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]));
  const won = (n) => (n === '' || n == null ? '' : Number(n).toLocaleString());

  const CSS = `
  #ysPHLauncher{display:inline-flex;align-items:center;justify-content:center;gap:4px;box-sizing:border-box;height:22px;padding:0 4px;background:linear-gradient(135deg,#002e6e,#0b4ea2);color:#fff;border:1px solid #002e6e;border-radius:2px;box-shadow:none;font:600 12px 'Malgun Gothic',sans-serif;white-space:nowrap;overflow:hidden;cursor:pointer;vertical-align:middle}
  #ysPHLauncher:hover{filter:brightness(1.12)}
  #ysPHLauncher.off{background:#c9d2df;border-color:#b8c2d1;color:#fff;cursor:not-allowed}
  #ysPHLauncher.float{position:fixed;right:118px;bottom:16px;z-index:2147483000;width:auto!important;height:34px!important;padding:0 14px;border-radius:8px!important}
  #ysPH{position:fixed;right:16px;bottom:64px;z-index:2147483001;width:430px;background:#fff;border-radius:14px;box-shadow:0 10px 32px rgba(0,30,80,.28);font:13px/1.45 'Malgun Gothic',sans-serif;color:#1d2433;overflow:hidden;display:none}
  #ysPH .hd{background:linear-gradient(135deg,#002e6e,#0b4ea2);color:#fff;padding:12px 14px 0;cursor:move}
  #ysPH .top{display:flex;align-items:center;gap:10px}
  #ysPH .ico{width:34px;height:34px;border-radius:8px;background:#fff;display:flex;align-items:center;justify-content:center;font-size:19px}
  #ysPH .ttl{font-weight:700;font-size:15px} #ysPH .sub{font-size:11px;opacity:.8}
  #ysPH .hbtn{margin-left:auto;display:flex;gap:6px}
  #ysPH .hbtn button{width:26px;height:26px;border:0;border-radius:6px;background:rgba(255,255,255,.18);color:#fff;font-size:14px;cursor:pointer}
  #ysPH .tabs{display:flex;margin-top:12px}
  #ysPH .tab{flex:1;text-align:center;padding:8px 0;font-weight:700;color:#fff;cursor:pointer;border-radius:10px 10px 0 0}
  #ysPH .tab.on{background:#fff;color:#003876}
  #ysPH .bd{padding:12px 14px 14px;max-height:62vh;overflow:auto}
  #ysPH .pane{display:none} #ysPH .pane.on{display:block}
  #ysPH .row{display:flex;align-items:center;gap:8px;margin-bottom:8px}
  #ysPH .row label{width:78px;flex:none;color:#5a6476;font-size:12px}
  #ysPH .row input,#ysPH .row select{flex:1;min-width:0;height:30px;padding:0 8px;border:1px solid #d5dbe5;border-radius:7px;font:13px 'Malgun Gothic';background:#fff}
  #ysPH .row input:focus,#ysPH .row select:focus{outline:2px solid #b9cdf0;border-color:#0b4ea2}
  #ysPH .btn{height:30px;padding:0 12px;border:1px solid #d5dbe5;border-radius:8px;background:#fff;color:#003876;font:600 12px 'Malgun Gothic';cursor:pointer;white-space:nowrap}
  #ysPH .btn.pri{background:#003876;color:#fff;border-color:#003876}
  #ysPH .btn:disabled{opacity:.45;cursor:default}
  #ysPH .bar{display:flex;gap:6px;flex-wrap:wrap;margin-bottom:10px}
  #ysPH .box{border:1px solid #e3e8f0;border-radius:10px;padding:10px;color:#5a6476;font-size:12px;background:#fbfcfe}
  #ysPH .hint{font-size:11px;color:#7a8394;margin:-2px 0 8px 86px}
  #ysPH table{width:100%;border-collapse:collapse;font-size:12px}
  #ysPH th{background:#f1f4f9;color:#44506a;font-weight:600}
  #ysPH th,#ysPH td{border-bottom:1px solid #edf0f5;padding:4px 5px;text-align:left}
  #ysPH td.n{text-align:right;white-space:nowrap}
  #ysPH tr.done td{background:#ecf8ef} #ysPH tr.fail td{background:#fdecec} #ysPH tr.now td{background:#fff7dc}
  #ysPH .sum{display:flex;justify-content:space-between;margin-top:8px;padding:8px 10px;border-radius:8px;background:#f1f4f9;font-size:12px}
  #ysPH .sum b{color:#003876}
  #ysPH .warn{color:#c0392b}
  #ysPH .st{margin-top:8px;white-space:pre-wrap;font-size:12px;color:#003876}`;

  function buildUI() {
    const style = document.createElement('style'); style.textContent = CSS; document.head.appendChild(style);
    // 실행 버튼: 납품/용역/공사장소 입력칸 바로 아래에 심기 (못 찾으면 오른쪽 아래 플로팅)
    const L = document.createElement('button');
    L.type = 'button';
    L.id = 'ysPHLauncher';
    L.innerHTML = '<span>🛒</span><span>대량품목 입력도우미</span>';
    function placeLauncher() {
      const place = inputByLabel(isPlaceLabel);
      if (!place) {
        if (!L.isConnected) { L.classList.add('float'); document.body.appendChild(L); }
        return;
      }
      L.classList.remove('float');
      // 위 입력칸과 같은 크기·모서리로 맞추기
      const cs = getComputedStyle(place);
      const w = place.offsetWidth, h = place.offsetHeight;
      if (w && h) {
        L.style.width = w + 'px';
        L.style.height = h + 'px';
        L.style.borderRadius = cs.borderRadius && cs.borderRadius !== '0px' ? cs.borderRadius : '2px';
        L.style.fontSize = Math.max(11, Math.min(12, Math.round(h * 0.55))) + 'px';
        // 칸이 좁아 글자가 넘치면 아이콘 숨기기
        L.querySelector('span').style.display = '';
        if (L.scrollWidth > L.clientWidth) L.querySelector('span').style.display = 'none';
      }
      const filled = norm(place.value) !== '';
      L.classList.toggle('off', !filled);
      L.title = filled ? '엑셀로 품목을 한 번에 추가합니다' : '납품/용역/공사장소까지 입력하면 사용할 수 있어요';
      let slot = document.getElementById('ysPHSlot');
      if (slot && slot.isConnected && slot.contains(L)) return;
      if (slot) slot.remove();
      const tr = place.closest('tr');
      if (tr) {
        // 표 구조: 납품장소 줄 바로 다음에 새 줄을 만들고 입력칸과 같은 칸에 버튼 배치
        const cells = [...tr.children];
        const idx = cells.findIndex((c) => c.contains(place));
        const row = document.createElement('tr');
        row.id = 'ysPHSlot';
        for (let i = 0; i < cells.length; i++) {
          const td = document.createElement('td');
          if (i === idx) { td.colSpan = cells.length - idx; td.style.padding = '2px 0 3px'; td.appendChild(L); row.appendChild(td); break; }
          row.appendChild(td);
        }
        tr.after(row);
      } else {
        const line = place.parentElement;
        const div = document.createElement('div');
        div.id = 'ysPHSlot';
        div.style.cssText = `padding:2px 0 3px ${Math.max(0, place.getBoundingClientRect().left - line.getBoundingClientRect().left)}px`;
        div.appendChild(L);
        line.after(div);
      }
    }
    placeLauncher();
    // SAP가 화면을 다시 그려 버튼이 사라지거나, 납품장소 입력 여부가 바뀌면 다시 반영
    setInterval(placeLauncher, 1000);
    document.addEventListener('input', (e) => { if (!inPanel(e.target)) placeLauncher(); }, true);

    const P = document.createElement('div');
    P.id = 'ysPH';
    P.innerHTML = `
      <div class="hd" style="padding-bottom:12px">
        <div class="top"><div class="ico">🛒</div>
          <div><div class="ttl">대량품목 입력도우미</div><div class="sub">구매문서작성 · 엑셀 품목 일괄등록</div></div>
          <div class="hbtn"><button id="ysPHMin" title="접기">–</button><button id="ysPHX" title="닫기">×</button></div></div>
      </div>
      <div class="bd" id="ysPHBody">
        <div class="bar"><button class="btn" id="ysITpl">📥 양식 다운로드</button><button class="btn" id="ysIPick">📤 엑셀 불러오기</button>
          <input type="file" id="ysIFile" accept=".xlsx,.xls,.csv" style="display:none">
          <button class="btn pri" id="ysIRun" disabled>▶ 일괄 추가</button><button class="btn" id="ysIStop" disabled>■ 중지</button></div>
        <div id="ysITbl"><div class="box">코스트센터·예산·품목분류·제조사·납품장소는 <b>화면에서 먼저 입력</b>해 두세요.<br>
          품명·규격·수량·단위·단가를 양식에 적어 <b>엑셀 불러오기</b>를 누르면 됩니다. 규격이 비어 있으면 '-'로 입력됩니다.</div></div>
        <div class="st" id="ysISt"></div>
      </div>`;
    document.body.appendChild(P);
    const $ = (id) => document.getElementById(id);
    const ist = (t) => ($('ysISt').textContent = t);

    L.onclick = (e) => {
      e.preventDefault(); e.stopPropagation();
      if (L.classList.contains('off')) {
        const place = inputByLabel(isPlaceLabel);
        L.querySelector('span:last-child').textContent = '납품/용역/공사장소를 먼저 입력하세요';
        setTimeout(() => (L.querySelector('span:last-child').textContent = '대량품목 입력도우미'), 2000);
        if (place) place.focus();
        return;
      }
      if (P.style.display === 'block') { P.style.display = 'none'; return; }
      // 버튼 바로 아래(화면 안쪽)에 패널 열기
      const r = L.getBoundingClientRect();
      P.style.display = 'block';
      const h = P.offsetHeight, w = P.offsetWidth;
      const top = r.bottom + 6 + h > innerHeight ? Math.max(8, innerHeight - h - 8) : r.bottom + 6;
      Object.assign(P.style, { left: Math.min(r.left, innerWidth - w - 8) + 'px', top: top + 'px', right: 'auto', bottom: 'auto' });
    };
    $('ysPHX').onclick = () => (P.style.display = 'none');
    $('ysPHMin').onclick = () => { const b = $('ysPHBody'); b.style.display = b.style.display === 'none' ? '' : 'none'; };
    P.querySelector('.hd').addEventListener('mousedown', (e) => {
      if (e.target.closest('button')) return;
      const r = P.getBoundingClientRect(), ox = e.clientX - r.left, oy = e.clientY - r.top;
      const mv = (ev) => Object.assign(P.style, { left: ev.clientX - ox + 'px', top: ev.clientY - oy + 'px', right: 'auto', bottom: 'auto' });
      const up = () => { document.removeEventListener('mousemove', mv); document.removeEventListener('mouseup', up); };
      document.addEventListener('mousemove', mv); document.addEventListener('mouseup', up);
    });

    function renderItems() {
      let sum = 0;
      const body = rows.map((r, i) => {
        if (r.qty && r.price !== '') sum += r.qty * r.price;
        const mark = r.err ? `<span class="warn">⚠ ${r.err}</span>` : r.state === 'done' ? '✔' : r.state === 'fail' ? '❌' : '';
        return `<tr class="${r.state || ''}"><td>${i + 1}</td><td>${esc(r.name)}</td><td>${esc(r.spec)}</td><td class="n">${won(r.qty)} ${esc(r.unit || 'EA')}</td><td class="n">${won(r.price)}</td><td>${mark}</td></tr>`;
      }).join('');
      $('ysITbl').innerHTML = `<table><tr><th>#</th><th>품명</th><th>규격</th><th>수량</th><th>단가</th><th></th></tr>${body}</table>
        <div class="sum"><span>합계 ${won(sum)} · 부가세 ${won(Math.round(sum * 0.1))}</span><span>총계 <b>${won(Math.round(sum * 1.1))}</b>원</span></div>`;
    }

    $('ysITpl').onclick = downloadTemplate;
    $('ysIPick').onclick = () => $('ysIFile').click();
    $('ysIFile').onchange = async (e) => {
      const file = e.target.files[0]; if (!file) return;
      try {
        rows = parseSheet(XLSX.read(await file.arrayBuffer(), { type: 'array' }));
        renderItems();
        const bad = rows.filter((r) => r.err).length;
        ist(`${file.name}: ${rows.length}개 품목${bad ? `, 확인 필요 ${bad}개(⚠ 줄은 건너뜀)` : ''}.\n총계를 거래명세서와 맞춰 본 뒤 [일괄 추가]를 누르세요.`);
        $('ysIRun').disabled = !rows.length;
      } catch (err) { ist('❌ ' + err.message); }
      e.target.value = '';
    };
    $('ysIStop').onclick = () => { stopFlag = true; ist('중지 요청됨 — 현재 줄까지만 처리합니다.'); };
    $('ysIRun').onclick = async () => {
      if (running) return;
      const f = getFields();
      const missing = ['name', 'spec', 'price', 'qty', 'add'].filter((k) => !f[k]);
      if (missing.length) { ist('❌ 품목정보 입력칸을 찾지 못했습니다: ' + missing.join(', ') + '\n품목정보 영역이 화면에 펼쳐져 있는지 확인하세요.'); return; }
      running = true; stopFlag = false;
      ['ysIRun', 'ysIPick'].forEach((id) => ($(id).disabled = true)); $('ysIStop').disabled = false;
      let ok = 0, fail = 0;
      for (let i = 0; i < rows.length; i++) {
        const r = rows[i];
        if (stopFlag) break;
        if (r.err || r.state === 'done') continue;
        r.state = 'now'; renderItems(); ist(`${i + 1}/${rows.length} 입력 중: ${r.name}`);
        try { await addOne(r); r.state = 'done'; ok++; }
        catch (err) { r.state = 'fail'; fail++; console.warn(TAG, r.name, err); renderItems(); ist(`❌ ${r.name}: ${err.message}\n문제를 확인한 뒤 [일괄 추가]를 누르면 이 줄부터 이어서 진행합니다.`); break; }
        renderItems(); await sleep(400);
      }
      if (!fail) ist(`완료: ${ok}개 추가${stopFlag ? ' (중지됨)' : ''}.\n아래 품목 목록과 금액을 확인한 뒤 저장·결재는 직접 진행하세요.`);
      running = false;
      ['ysIRun', 'ysIPick'].forEach((id) => ($(id).disabled = false)); $('ysIStop').disabled = true;
    };
  }

  // ---------- 구매문서작성 화면에서만 실행 ----------
  function tryInit() {
    if (document.getElementById('ysPHLauncher') || !document.body) return false;
    const txt = document.body.innerText || '';
    if (!txt.includes('품목추가') || !txt.includes('품목정보')) return false;
    if (typeof XLSX === 'undefined') { console.warn(TAG, 'SheetJS 로드 실패'); return false; }
    buildUI();
    console.log(TAG, '활성화');
    return true;
  }
  if (!tryInit()) {
    const t = setInterval(() => { if (tryInit()) clearInterval(t); }, 1500);
    setTimeout(() => clearInterval(t), 10 * 60 * 1000);
  }
})();
