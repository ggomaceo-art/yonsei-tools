// ==UserScript==
// @name         YONSEI 시설수리요청 바로가기 위젯
// @namespace    yonsei-tools-sooyoung
// @version      2.2
// @updateURL    https://raw.githubusercontent.com/ggomaceo-art/yonsei-tools/main/repair-request-widget.user.js
// @downloadURL  https://raw.githubusercontent.com/ggomaceo-art/yonsei-tools/main/repair-request-widget.user.js
// @description  그룹웨어 메인화면에서 시설수리요청(미래캠퍼스)을 드롭다운으로 골라 작성하면, 시설수리요청 시스템(space.yonsei.ac.kr)에 자동으로 채워줍니다. 최종 "저장"은 확인 후 직접 누릅니다.
// @match        https://ysgw.yonsei.ac.kr/gw/userMain.do*
// @match        https://space.yonsei.ac.kr/fm/fm.php*
// @grant        GM_setValue
// @grant        GM_getValue
// @grant        GM_deleteValue
// @grant        GM_addValueChangeListener
// @run-at       document-idle
// @noframes
// ==/UserScript==

(function () {
  'use strict';

  // ---------------- 공통 설정 ----------------
  const FM_URL = 'https://space.yonsei.ac.kr/fm/fm.php';
  const PENDING_KEY = 'yfm_pending_v2';   // 자동입력 대기 데이터
  const SYNC_KEY = 'yfm_sync_v2';         // 목록 업데이트 요청
  const CACHE_KEY = 'yfm_cache_v2';       // 건물/층/실, 수리유형/구분/내용 목록
  const LAST_KEY = 'yfm_last_loc_v2';     // 마지막으로 쓴 건물/층/실
  const CAMPUS_TEXT = '미래캠퍼스';       // 캠퍼스 고정
  const STALE_DAYS = 30;                  // 이 기간이 지나면 목록 업데이트 권장
  const REQUEST_TTL = 5 * 60 * 1000;      // 5분 지난 요청은 무시

  const sleep = (ms) => new Promise((r) => setTimeout(r, ms));

  if (location.hostname === 'ysgw.yonsei.ac.kr') initWidget();
  if (location.hostname === 'space.yonsei.ac.kr' && location.pathname.indexOf('/fm/fm.php') !== -1) onFmPage();

  // =====================================================================
  // 1) 그룹웨어 메인화면 : 플로팅 버튼 + 입력 패널
  //    (디자인·위치 계산은 "연세 SMS 바로가기 위젯"과 동일하게 맞춤)
  // =====================================================================
  function initWidget() {
    if (document.getElementById('ysw-fmr-fab')) return;

    // SMS 위젯과 같은 색상 (그룹웨어 상단 로고 바 색 #055AAF)
    const YONSEI_BLUE = '#055AAF';
    const YONSEI_BLUE_LIGHT = '#1c90fb';
    const YONSEI_BLUE_PALE = '#eaf3ff';

    const STYLE = `
      #ysw-fmr-fab {
        position: fixed; width: 52px; height: 52px; border-radius: 50%;
        background: ${YONSEI_BLUE};
        box-shadow: 0 3px 10px rgba(0,56,118,.35);
        display: flex; align-items: center; justify-content: center;
        color: #fff; font-size: 22px; cursor: pointer; z-index: 99998;
        transition: transform .15s ease, box-shadow .15s ease;
        user-select: none;
      }
      #ysw-fmr-fab:hover { transform: scale(1.06); box-shadow: 0 4px 14px rgba(28,144,251,.5); }
      #ysw-fmr-panel {
        position: fixed; width: 290px; z-index: 99999;
        background: #fff; border-radius: 10px; overflow: hidden;
        box-shadow: 0 8px 24px rgba(0,56,118,.2);
        border: 1px solid #e3e8ee;
        font-family: "Malgun Gothic", sans-serif; font-size: 12px; color: #2b2e33;
        display: none;
      }
      #ysw-fmr-panel.open { display: flex; flex-direction: column; }
      #ysw-fmr-panel .ysw-head {
        background: ${YONSEI_BLUE};
        color:#fff;
        padding: 11px 13px; display:flex; justify-content:space-between; align-items:center;
        font-size: 13px; font-weight: bold; letter-spacing: .2px; flex: none;
      }
      #ysw-fmr-panel .ysw-head span.close {
        cursor:pointer; font-size:17px; line-height:1; color: rgba(255,255,255,.75);
      }
      #ysw-fmr-panel .ysw-head span.close:hover { color:#fff; }
      #ysw-fmr-panel .ysw-badge {
        display:inline-block; margin-left:6px; padding: 1px 6px; border-radius: 10px;
        background: rgba(255,255,255,.18); color: #fff;
        font-size: 9px; font-weight: 700; letter-spacing: .5px; vertical-align: middle;
      }
      #ysw-fmr-panel .ysw-body { padding: 11px 13px; background:#fff; overflow-y: auto; }
      #ysw-fmr-panel label {
        display:block; margin: 9px 0 4px; font-weight:bold; color:#55606b;
        font-size: 11.5px;
      }
      #ysw-fmr-panel label .ysw-fixed { font-weight: normal; color:#8a93a0; }
      #ysw-fmr-panel textarea, #ysw-fmr-panel input[type=text], #ysw-fmr-panel select {
        width: 100%; box-sizing: border-box; border: 1px solid #d7dde3; border-radius: 6px;
        padding: 6px 8px; font-size: 12px; resize: vertical; background:#fff; color:#2b2e33;
        font-family: inherit;
      }
      #ysw-fmr-panel select { padding: 5px 6px; }
      #ysw-fmr-panel select:disabled { background:#f4f6f8; color:#8a93a0; }
      #ysw-fmr-panel textarea:focus, #ysw-fmr-panel input[type=text]:focus, #ysw-fmr-panel select:focus {
        outline: none; border-color: ${YONSEI_BLUE_LIGHT};
        box-shadow: 0 0 0 2px rgba(28,144,251,.18);
      }
      #ysw-fmr-panel .ysw-row { display:flex; gap:6px; margin-top:6px; }
      #ysw-fmr-panel .ysw-col { flex: 1; min-width: 0; }
      #ysw-fmr-panel .ysw-col label { margin-top: 3px; }
      #ysw-fmr-panel .ysw-sec {
        margin: 12px 0 2px; padding-bottom: 4px; border-bottom: 1px solid #e3e8ee;
        font-weight: 700; color: ${YONSEI_BLUE}; font-size: 12px;
      }
      #ysw-fmr-panel .ysw-sec:first-child { margin-top: 0; }
      #ysw-fmr-panel button.ysw-btn {
        flex: 1; border-radius: 6px; padding: 7px 0; font-size: 12px; cursor: pointer;
        transition: filter .15s ease, background .15s ease;
      }
      #ysw-fmr-panel button.ysw-secondary {
        background:#fff; color:${YONSEI_BLUE}; border: 1px solid ${YONSEI_BLUE}; font-weight: 600;
      }
      #ysw-fmr-panel button.ysw-secondary:hover { background:${YONSEI_BLUE_PALE}; }
      #ysw-fmr-panel button.ysw-primary {
        background: ${YONSEI_BLUE_LIGHT};
        border: none; color: #fff; font-weight: 700;
      }
      #ysw-fmr-panel button.ysw-primary:hover { background:#0d7fe8; }
      #ysw-fmr-panel button.ysw-primary:disabled { background:#c3cad2; color:#fff; cursor:not-allowed; }
      #ysw-fmr-panel .ysw-hint { color:#8a93a0; font-size:11px; margin-top:6px; line-height:1.45; }
      #ysw-fmr-panel .ysw-status { margin-top:8px; font-size:11px; min-height:14px; font-weight:600; }
      #ysw-fmr-panel .ysw-status.ok { color:#1a7a3a; }
      #ysw-fmr-panel .ysw-status.err { color:#c0392b; }
      #ysw-fmr-panel .ysw-status.busy { color:${YONSEI_BLUE}; }
      #ysw-fmr-panel .ysw-foot {
        display:flex; align-items:center; gap:8px; margin-top:10px; padding-top:8px;
        border-top: 1px dashed #e3e8ee;
      }
      #ysw-fmr-panel .ysw-cacheinfo { flex: 1; color:#8a93a0; font-size:11px; }
      #ysw-fmr-panel .ysw-cacheinfo.warn { color:#e67e22; }
      #ysw-fmr-panel .ysw-cacheinfo.err { color:#c0392b; }
      #ysw-fmr-panel .ysw-foot button.ysw-btn { flex: none; padding: 5px 10px; font-size: 11px; }
    `;
    const styleTag = document.createElement('style');
    styleTag.textContent = STYLE;
    document.head.appendChild(styleTag);

    const fab = document.createElement('div');
    fab.id = 'ysw-fmr-fab';
    fab.textContent = '🔧';
    fab.title = '시설수리요청 바로 입력';

    const panel = document.createElement('div');
    panel.id = 'ysw-fmr-panel';
    panel.innerHTML = `
      <div class="ysw-head">
        <span>🔧 시설수리요청 <span class="ysw-badge">YONSEI</span></span>
        <span class="close" title="최소화">×</span>
      </div>
      <div class="ysw-body">
        <div class="ysw-sec">위치 <span style="font-weight:normal;color:#8a93a0;">· ${CAMPUS_TEXT}</span></div>
        <label>건물</label>
        <select class="ysw-building"></select>
        <div class="ysw-row">
          <div class="ysw-col"><label>층</label><select class="ysw-floor"></select></div>
          <div class="ysw-col"><label>실</label><select class="ysw-room"></select></div>
        </div>

        <div class="ysw-sec">수리 항목</div>
        <div class="ysw-row">
          <div class="ysw-col"><label>수리유형</label><select class="ysw-gubun"></select></div>
          <div class="ysw-col"><label>수리구분</label><select class="ysw-type"></select></div>
        </div>
        <label>수리내용</label>
        <select class="ysw-cat"></select>

        <div class="ysw-sec">상세내용</div>
        <label>수리대상</label>
        <input type="text" class="ysw-target" placeholder="예: 천장 형광등 2개" />
        <label>고장증상</label>
        <textarea class="ysw-symptom" rows="2" placeholder="예: 깜빡거리다 꺼짐"></textarea>
        <label>신청사유</label>
        <textarea class="ysw-reason" rows="2" placeholder="예: 실습 수업 진행 불가"></textarea>
        <label>상세위치</label>
        <input type="text" class="ysw-loc" placeholder="예: 출입문 기준 왼쪽 창가 쪽" />

        <div class="ysw-row">
          <button type="button" class="ysw-btn ysw-primary ysw-send">시스템으로 보내기</button>
        </div>
        <div class="ysw-status"></div>
        <div class="ysw-hint">새 탭에서 자동으로 채워집니다. 사진을 첨부한 뒤 그 탭에서 직접 "저장"을 눌러 제출하세요.</div>

        <div class="ysw-foot">
          <span class="ysw-cacheinfo"></span>
          <button type="button" class="ysw-btn ysw-secondary ysw-sync">목록 업데이트</button>
        </div>
      </div>
    `;

    document.body.appendChild(fab);
    document.body.appendChild(panel);

    const q = (sel) => panel.querySelector(sel);
    const bSel = q('.ysw-building'), fSel = q('.ysw-floor'), rSel = q('.ysw-room');
    const gSel = q('.ysw-gubun'), tSel = q('.ysw-type'), cSel = q('.ysw-cat');
    const $status = q('.ysw-status');
    const $cacheInfo = q('.ysw-cacheinfo');

    function setStatus(msg, kind) {
      $status.textContent = msg || '';
      $status.className = 'ysw-status' + (kind ? ' ' + kind : '');
    }

    // ---- 위치: SMS 위젯과 같은 방식으로 계산하고, 📱 버튼 바로 아래(52px + 간격 10px)에 놓음 ----
    const FAB_GAP = 62;
    function positionWidgets() {
      const mw = document.querySelector('.main_wrap');
      const vw = window.innerWidth;
      let top = 90, left = vw - 60;
      if (mw) {
        const r = mw.getBoundingClientRect();
        top = Math.max(r.top + 5, 10);
        left = Math.min(r.right + 14, vw - 60);
      }
      const fabTop = top + FAB_GAP;
      fab.style.top = fabTop + 'px';
      fab.style.left = left + 'px';
      const panelTop = Math.max(Math.min(fabTop + 58, window.innerHeight - 420), 6);
      const panelLeft = Math.max(Math.min(left - 230, vw - 300), 6);
      panel.style.top = panelTop + 'px';
      panel.style.left = panelLeft + 'px';
      panel.style.maxHeight = (window.innerHeight - panelTop - 10) + 'px';
    }
    positionWidgets();
    window.addEventListener('resize', positionWidgets);
    window.addEventListener('scroll', positionWidgets, true);

    // 두 패널이 겹치지 않도록: 하나를 열면 다른 하나는 닫음
    fab.addEventListener('click', () => {
      const willOpen = !panel.classList.contains('open');
      panel.classList.toggle('open');
      if (willOpen) {
        const sms = document.getElementById('ysw-sms-panel');
        if (sms) sms.classList.remove('open');
      }
    });
    document.addEventListener('click', (e) => {
      if (e.target.closest && e.target.closest('#ysw-sms-fab')) panel.classList.remove('open');
    }, true);
    q('.close').addEventListener('click', () => panel.classList.remove('open'));

    // ---- 드롭다운 ----
    let cache = GM_getValue(CACHE_KEY, null);
    const findItem = (list, v) => (list || []).find((x) => x.v === v);

    function fillSelect(sel, items, placeholder, selectedV) {
      sel.innerHTML = '';
      const ph = document.createElement('option');
      ph.value = ''; ph.textContent = placeholder;
      sel.appendChild(ph);
      (items || []).forEach((it) => {
        const o = document.createElement('option');
        o.value = it.v; o.textContent = it.t;
        sel.appendChild(o);
      });
      sel.disabled = !items || items.length === 0;
      if (selectedV && findItem(items, selectedV)) sel.value = selectedV;
    }

    function curBuilding() { return cache && findItem(cache.buildings, bSel.value); }
    function curFloor() { const b = curBuilding(); return b && findItem(b.floors, fSel.value); }
    function curGubun() { return cache && findItem(cache.gubuns, gSel.value); }
    function curType() { const g = curGubun(); return g && findItem(g.types, tSel.value); }

    function onBuilding(fv, rv) { const b = curBuilding(); fillSelect(fSel, b ? b.floors : [], '층 선택', fv); onFloor(rv); }
    function onFloor(rv) { const f = curFloor(); fillSelect(rSel, f ? f.rooms : [], '실 선택', rv); }
    function onGubun() { const g = curGubun(); fillSelect(tSel, g ? g.types : [], '수리구분'); onType(); }
    function onType() {
      const t = curType();
      fillSelect(cSel, t ? t.cats : [], '수리내용 선택');
      if (t && t.cats.length === 1) cSel.value = t.cats[0].v; // 하나뿐이면 자동 선택
    }

    bSel.addEventListener('change', () => onBuilding());
    fSel.addEventListener('change', () => onFloor());
    gSel.addEventListener('change', onGubun);
    tSel.addEventListener('change', onType);

    function render() {
      if (!cache || !cache.buildings) {
        $cacheInfo.textContent = '목록 없음 → 목록 업데이트 필요';
        $cacheInfo.className = 'ysw-cacheinfo err';
        [bSel, fSel, rSel, gSel, tSel, cSel].forEach((s) => fillSelect(s, [], '목록 업데이트 필요'));
        return;
      }
      const d = new Date(cache.ts);
      const ageDays = (Date.now() - cache.ts) / 86400000;
      $cacheInfo.textContent = `목록 기준일 ${d.getFullYear()}.${d.getMonth() + 1}.${d.getDate()}` + (ageDays > STALE_DAYS ? ' (업데이트 권장)' : '');
      $cacheInfo.className = 'ysw-cacheinfo' + (ageDays > STALE_DAYS ? ' warn' : '');
      const last = GM_getValue(LAST_KEY, {}) || {};
      fillSelect(bSel, cache.buildings, '건물 선택', last.b);
      onBuilding(last.f, last.r);
      fillSelect(gSel, cache.gubuns, '수리유형');
      onGubun();
    }
    render();

    // 다른 탭에서 목록 업데이트가 끝나면 자동으로 반영
    GM_addValueChangeListener(CACHE_KEY, (key, oldV, newV) => {
      cache = newV;
      render();
      setStatus('목록이 업데이트되었습니다.', 'ok');
    });

    q('.ysw-sync').addEventListener('click', () => {
      if (!confirm('시설수리요청 시스템에서 최신 건물/층/실과 수리유형 목록을 가져옵니다.\n새 탭에서 2~4분 정도 걸리고, 끝나면 탭이 자동으로 닫혀요. 진행할까요?')) return;
      GM_setValue(SYNC_KEY, { ts: Date.now() });
      window.open(FM_URL, '_blank');
      setStatus('새 탭에서 목록을 가져오는 중입니다...', 'busy');
    });

    q('.ysw-send').addEventListener('click', () => {
      const pick = (sel) => (sel.value ? { v: sel.value, t: sel.options[sel.selectedIndex].text } : null);
      const data = {
        b: pick(bSel), f: pick(fSel), r: pick(rSel),
        g: pick(gSel), t: pick(tSel), c: pick(cSel),
        detail: {
          target: q('.ysw-target').value.trim(),
          symptom: q('.ysw-symptom').value.trim(),
          reason: q('.ysw-reason').value.trim(),
          loc: q('.ysw-loc').value.trim()
        },
        ts: Date.now()
      };
      const missing = [];
      if (!data.b) missing.push('건물');
      if (!data.f && !fSel.disabled) missing.push('층');
      if (!data.g) missing.push('수리유형');
      if (!data.t) missing.push('수리구분');
      if (!data.c && !cSel.disabled) missing.push('수리내용');
      if (!data.detail.symptom) missing.push('고장증상');
      if (missing.length) { setStatus('필수 항목을 확인하세요: ' + missing.join(', '), 'err'); return; }

      GM_setValue(LAST_KEY, { b: bSel.value, f: fSel.value, r: rSel.value }); // 다음번에 위치 기억
      GM_setValue(PENDING_KEY, data);
      window.open(FM_URL, '_blank');
      setStatus('새 탭에서 자동 입력을 시작합니다. 새로 열린 탭을 확인하세요.', 'ok');
    });
  }

  // =====================================================================
  // 2) 시설수리요청 시스템 : 목록 업데이트 / 자동 입력
  // =====================================================================
  async function onFmPage() {
    const sync = GM_getValue(SYNC_KEY, null);
    if (sync && Date.now() - sync.ts < REQUEST_TTL) { GM_deleteValue(SYNC_KEY); return runSync(); }
    const pending = GM_getValue(PENDING_KEY, null);
    if (pending && Date.now() - pending.ts < REQUEST_TTL) { GM_deleteValue(PENDING_KEY); return runFill(pending); }
  }

  // "요청 추가" 팝업을 열고, 팝업 안 문서를 돌려줌
  async function openForm() {
    const link = await waitFor(() => [...document.querySelectorAll('a')].find((a) => (a.textContent || '').trim() === '요청 추가'), 15000);
    if (!link) { banner('"요청 추가" 버튼을 찾지 못했습니다. 로그인 상태를 확인해주세요.', true); return null; }
    await sleep(300);
    link.click();
    const doc = await waitFor(() => {
      const f = document.getElementById('sb-player');
      const d = f && (f.contentDocument || (f.contentWindow && f.contentWindow.document));
      return d && d.getElementById('rGubun') ? d : null;
    }, 15000);
    if (!doc) banner('입력창을 찾지 못했습니다. 수동으로 입력해주세요.', true);
    return doc;
  }

  // 각 select를 바꿨을 때 시스템이 다시 불러오는 하위 목록들
  // (주의: 수리유형을 바꾸면 수리구분뿐 아니라 수리내용 목록도 한 번 더 불러옴)
  const WATCH = {
    uCampus: ['uBuilding', 'uFloor', 'uRoom'],
    uBuilding: ['uFloor', 'uRoom'],
    uFloor: ['uRoom'],
    rGubun: ['rType', 'reqCatC'],
    rType: ['reqCatC']
  };

  // select 값을 바꾸고, 하위 목록들이 "더 이상 바뀌지 않을 때까지(400ms 조용)" 기다림
  // → 늦게 도착하는 응답이 목록을 다시 덮어써서 선택이 풀리는 문제를 막음
  function changeAndWait(doc, id, value) {
    const watch = (WATCH[id] || []).map((w) => doc.getElementById(w)).filter(Boolean);
    return new Promise((resolve) => {
      const sel = doc.getElementById(id);
      if (!watch.length) {
        sel.value = value;
        sel.dispatchEvent(new Event('change', { bubbles: true }));
        setTimeout(() => resolve(true), 300);
        return;
      }
      let seen = false, last = Date.now();
      const start = Date.now();
      const mo = new MutationObserver(() => { seen = true; last = Date.now(); });
      watch.forEach((w) => mo.observe(w, { childList: true }));
      sel.value = value;
      sel.dispatchEvent(new Event('change', { bubbles: true }));
      const iv = setInterval(() => {
        const now = Date.now();
        if ((seen && now - last >= 400) || now - start > 6000) {
          clearInterval(iv); mo.disconnect(); resolve(seen);
        }
      }, 50);
    });
  }

  const realOptions = (doc, id) => [...doc.getElementById(id).options]
    .filter((o) => o.value !== '' && o.text.trim() !== '선택')
    .map((o) => ({ v: o.value, t: o.text.trim() }));

  function findOpt(doc, id, item) {
    const opts = [...doc.getElementById(id).options];
    return opts.find((o) => o.value === item.v) || opts.find((o) => o.text.trim() === item.t) || null;
  }

  // ---------- 목록 업데이트 ----------
  async function runSync() {
    banner('목록 업데이트를 준비합니다...');
    const doc = await openForm();
    if (!doc) return;
    let fails = 0;

    const campus = [...doc.getElementById('uCampus').options].find((o) => o.text.trim() === CAMPUS_TEXT);
    if (!campus) { banner('캠퍼스 목록에서 미래캠퍼스를 찾지 못했습니다.', true); return; }
    await changeAndWait(doc, 'uCampus', campus.value);

    const buildings = realOptions(doc, 'uBuilding');
    for (let i = 0; i < buildings.length; i++) {
      const b = buildings[i];
      banner(`건물/층/실 목록 가져오는 중 ${i + 1}/${buildings.length} (${b.t})`);
      const okB = await changeAndWait(doc, 'uBuilding', b.v);
      b.floors = okB ? realOptions(doc, 'uFloor') : [];
      if (!okB) fails++;
      for (const f of b.floors) {
        const okF = await changeAndWait(doc, 'uFloor', f.v);
        f.rooms = okF ? realOptions(doc, 'uRoom') : [];
        if (!okF) fails++;
      }
    }

    const gubuns = realOptions(doc, 'rGubun');
    for (let i = 0; i < gubuns.length; i++) {
      const g = gubuns[i];
      banner(`수리유형 목록 가져오는 중 ${i + 1}/${gubuns.length} (${g.t})`);
      const okG = await changeAndWait(doc, 'rGubun', g.v);
      g.types = okG ? realOptions(doc, 'rType') : [];
      if (!okG) fails++;
      for (const t of g.types) {
        const okT = await changeAndWait(doc, 'rType', t.v);
        t.cats = okT ? realOptions(doc, 'reqCatC') : [];
        if (!okT) fails++;
      }
    }

    GM_setValue(CACHE_KEY, { ts: Date.now(), buildings, gubuns });
    if (fails) {
      banner(`목록 업데이트 완료 (일부 ${fails}건은 응답이 늦어 비어 있을 수 있어요. 필요하면 한 번 더 업데이트해주세요). 이 탭은 닫아도 됩니다.`, true);
    } else {
      banner('목록 업데이트 완료! 이 탭은 잠시 후 자동으로 닫힙니다.');
      setTimeout(() => { try { window.close(); } catch (e) { /* 닫히지 않으면 직접 닫기 */ } }, 2500);
    }
  }

  // ---------- 자동 입력 ----------
  async function runFill(p) {
    banner('시설수리요청 자동 입력을 시작합니다...');
    const doc = await openForm();
    if (!doc) return;
    const warn = [];

    async function setStep(id, item, label) {
      if (!item) return false;
      const o = findOpt(doc, id, item);
      if (!o) { warn.push(`${label} "${item.t}"`); return false; }
      await changeAndWait(doc, id, o.value);
      return true;
    }

    const ta = doc.getElementById('reqText');
    const hasTemplate = () => !!(ta && /수리대상/.test(ta.value));

    try {
      await sleep(300);
      const campus = [...doc.getElementById('uCampus').options].find((o) => o.text.trim() === CAMPUS_TEXT);
      if (campus) await changeAndWait(doc, 'uCampus', campus.value);

      if (await setStep('uBuilding', p.b, '건물')) {
        if (await setStep('uFloor', p.f, '층')) await setStep('uRoom', p.r, '실');
      }

      if (await setStep('rGubun', p.g, '수리유형')) {
        if (await setStep('rType', p.t, '수리구분') && p.c) {
          // 수리내용 선택 → 선택이 유지되는지 확인하고, 풀리면 최대 3번 다시 선택
          let ok = false;
          for (let attempt = 0; attempt < 3 && !ok; attempt++) {
            const o = findOpt(doc, 'reqCatC', p.c);
            if (!o) { await sleep(500); continue; }
            if (ta) ta.value = '';
            const cat = doc.getElementById('reqCatC');
            cat.value = o.value;
            cat.dispatchEvent(new Event('change', { bubbles: true }));
            // 시스템이 상세내용 양식을 넣어줄 때까지 기다림
            await waitFor(() => (hasTemplate() ? true : null), 4000);
            await sleep(500);
            ok = doc.getElementById('reqCatC').value === o.value;
          }
          if (!ok) warn.push(`수리내용 "${p.c.t}"`);
        }
      }

      if (ta) {
        ta.value = mergeDetail(ta.value, p.detail);
        ta.dispatchEvent(new Event('input', { bubbles: true }));
        ta.dispatchEvent(new Event('change', { bubbles: true }));
        protectDetail(doc, ta);
      }

      // 일부 수리유형에서만 나타나는 추가 입력칸(시리얼번호 등) 확인
      const extra = ['reqSerial', 'reqNetwork', 'uBuildingMan', 'uFloorMan', 'uRoomMan', 'reqSerialMan', 'reqNetworkMan']
        .map((id) => doc.getElementById(id)).filter((e) => e && e.offsetParent !== null);

      let msg = '자동 입력 완료! 내용을 확인하고 필요하면 사진을 첨부한 뒤 "저장"을 직접 눌러주세요.';
      if (extra.length) msg += ' (추가 입력칸이 나타났어요 — 직접 채워주세요)';
      if (warn.length) {
        msg = '일부 항목을 찾지 못했어요: ' + warn.join(', ') + ' → 직접 선택해주시고, 위젯에서 "목록 업데이트"를 한 번 해주세요. 나머지는 입력되었습니다.';
        banner(msg, true);
      } else {
        banner(msg);
      }
    } catch (err) {
      banner('자동 입력 중 오류가 발생했습니다: ' + err.message + ' — 수동으로 입력해주세요.', true);
    }
  }

  // 자동 입력 뒤에 수리유형/구분/내용을 직접 바꾸면 시스템이 상세내용을 빈 양식으로 덮어씀
  // → 덮어쓰기가 일어나면 방금까지의 내용(직접 고친 내용 포함)으로 되돌림
  function protectDetail(doc, ta) {
    let saved = ta.value;
    ta.addEventListener('input', () => { saved = ta.value; });
    ['rGubun', 'rType', 'reqCatC'].forEach((id) => {
      const sel = doc.getElementById(id);
      if (!sel) return;
      sel.addEventListener('change', async () => {
        const before = saved;
        const changed = await waitFor(() => (ta.value !== before ? true : null), 4000);
        if (changed && ta.value !== before) {
          await sleep(300); // 양식이 다 들어간 뒤에 되돌림
          ta.value = before;
          ta.dispatchEvent(new Event('input', { bubbles: true }));
          banner('수리 항목을 바꾸면서 상세내용이 빈 양식으로 바뀌어, 작성한 내용으로 되돌렸어요.');
        }
      });
    });
  }

  // 시스템이 넣어주는 "- 수리대상:" 양식에 내용을 끼워 넣음 (양식이 없으면 같은 형식으로 새로 작성)
  function mergeDetail(tpl, d) {
    const map = [['수리대상', d.target], ['고장증상', d.symptom], ['신청사유', d.reason], ['상세위치', d.loc]];
    const fmt = (v) => (v || '').replace(/\n/g, '\n  ');
    if (tpl && /-\s*수리대상\s*:/.test(tpl)) {
      let out = tpl;
      map.forEach(([k, v]) => {
        out = out.replace(new RegExp('(-\\s*' + k + '\\s*:)[^\\n]*'), (m, p1) => p1 + ' ' + fmt(v));
      });
      return out;
    }
    return map.map(([k, v]) => `- ${k}: ${fmt(v)}`).join('\n\n');
  }

  function waitFor(fn, timeoutMs) {
    return new Promise((resolve) => {
      const start = Date.now();
      const iv = setInterval(() => {
        let v = null;
        try { v = fn(); } catch (e) { v = null; }
        if (v) { clearInterval(iv); resolve(v); return; }
        if (Date.now() - start > timeoutMs) { clearInterval(iv); resolve(null); }
      }, 200);
    });
  }

  function banner(msg, isError) {
    let b = document.getElementById('yfmBanner');
    if (!b) {
      b = document.createElement('div');
      b.id = 'yfmBanner';
      b.style.cssText = 'position:fixed;top:10px;left:50%;transform:translateX(-50%);z-index:9999999;padding:10px 18px;border-radius:6px;font-family:Malgun Gothic,sans-serif;font-size:13px;box-shadow:0 2px 10px rgba(0,0,0,.3);max-width:80vw;';
      document.body.appendChild(b);
    }
    b.style.background = isError ? '#fdecea' : '#eaf3ff';
    b.style.color = isError ? '#c0392b' : '#055AAF';
    b.style.border = '1px solid ' + (isError ? '#f5b7b1' : '#b9d7fb');
    b.textContent = msg;
  }
})();
