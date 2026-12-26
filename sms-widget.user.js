// ==UserScript==
// @name         연세 SMS 바로가기 위젯 (그룹웨어 메인화면 플로팅)
// @namespace    ysw-sms-widget
// @version      2.0.0
// @updateURL    https://raw.githubusercontent.com/ggomaceo-art/yonsei-tools/main/sms-widget.user.js
// @downloadURL  https://raw.githubusercontent.com/ggomaceo-art/yonsei-tools/main/sms-widget.user.js
// @description  그룹웨어(비즈박스) 메인화면 오른쪽에 플로팅 SMS 발송 위젯을 추가하고, message.yonsei.ac.kr(LG U+ SMS) 로 수신번호/내용을 자동 전달해 전송까지 자동으로 처리합니다.
// @author       수영
// @match        https://ysgw.yonsei.ac.kr/gw/userMain.do*
// @match        https://message.yonsei.ac.kr/*
// @run-at       document-idle
// @grant        GM_setValue
// @grant        GM_getValue
// @grant        GM_addValueChangeListener
// @grant        GM_removeValueChangeListener
// @grant        unsafeWindow
// @grant        GM_xmlhttpRequest
// @connect      message.yonsei.ac.kr
// ==/UserScript==

(function () {
  'use strict';

  // Tampermonkey는 기본적으로 유저스크립트를 샌드박스에서 실행해서, 여기서 쓰는 `window`가
  // 실제 페이지의 전역 객체가 아닐 수 있다. 그래서 페이지 자체가 정의한 전역 함수
  // (addPhoneNumber, sendMessageSMS_Ver2 등)는 `window.xxx`로는 안 보이고 반드시
  // `unsafeWindow.xxx`로 접근해야 한다. (DOM 조작은 document가 공유되므로 영향 없음.)
  const pageWindow = typeof unsafeWindow !== 'undefined' ? unsafeWindow : window;

  const JOB_KEY = 'ysw_sms_job';
  const RESULT_KEY = 'ysw_sms_result';
  const RECIPIENTS_KEY = 'ysw_sms_addressbook_recipients';
  const HELPER_WINDOW_NAME = 'yswSmsHelperWindow';
  const ADDRESS_POPUP_URL = 'https://message.yonsei.ac.kr/sms/popup_address_disp.jsp';
  const ADDRESS_POPUP_WINDOW_NAME = 'yswSmsAddressPopup';
  const FROM_NUMBER_KEY = 'ysw_sms_from_number';

  const onMainPage = location.hostname === 'ysgw.yonsei.ac.kr';
  const onSmsHost = location.hostname === 'message.yonsei.ac.kr';
  const onSmsComposeFrame = onSmsHost && !!document.getElementById('inputsms');
  const onAddressBookResultFrame = onSmsHost && location.pathname.includes('popup_address_proc.jsp');

  if (onMainPage) initMainWidget();
  if (onSmsComposeFrame) initSmsComposeAgent();
  if (onAddressBookResultFrame) initAddressBookResultAgent();

  // =========================================================
  // 1. 그룹웨어 메인화면 : 플로팅 위젯
  // =========================================================
  function initMainWidget() {
    // 그룹웨어 상단 로고 바(.freeb_header_wrap)의 실제 배경색 rgb(5,90,175)=#055AAF를
    // 기본색으로 사용 (이전 #003876은 로고 바보다 더 어두워서 칙칙해 보였음)
    const YONSEI_BLUE = '#055AAF';
    const YONSEI_BLUE_LIGHT = '#1c90fb';
    const YONSEI_BLUE_PALE = '#eaf3ff';

    const STYLE = `
      #ysw-sms-fab {
        position: fixed; width: 52px; height: 52px; border-radius: 50%;
        background: ${YONSEI_BLUE};
        box-shadow: 0 3px 10px rgba(0,56,118,.35);
        display: flex; align-items: center; justify-content: center;
        color: #fff; font-size: 22px; cursor: pointer; z-index: 99998;
        transition: transform .15s ease, box-shadow .15s ease;
        user-select: none;
      }
      #ysw-sms-fab:hover { transform: scale(1.06); box-shadow: 0 4px 14px rgba(28,144,251,.5); }
      #ysw-sms-panel {
        position: fixed; width: 290px; z-index: 99999;
        background: #fff; border-radius: 10px; overflow: hidden;
        box-shadow: 0 8px 24px rgba(0,56,118,.2);
        border: 1px solid #e3e8ee;
        font-family: "Malgun Gothic", sans-serif; font-size: 12px; color: #2b2e33;
        display: none;
      }
      #ysw-sms-panel.open { display: block; overflow-y: auto; }
      #ysw-sms-panel .ysw-pick button {
        display:block; width:100%; margin-top:4px; padding:5px 8px; text-align:left; cursor:pointer;
        border:1px solid ${YONSEI_BLUE}; border-radius:6px; background:#fff; color:${YONSEI_BLUE}; font-size:11.5px;
      }
      #ysw-sms-panel .ysw-pick button:hover { background:${YONSEI_BLUE_PALE}; }
      #ysw-sms-panel .ysw-head {
        background: ${YONSEI_BLUE};
        color:#fff;
        padding: 11px 13px; display:flex; justify-content:space-between; align-items:center;
        font-size: 13px; font-weight: bold; letter-spacing: .2px;
      }
      #ysw-sms-panel .ysw-head span.close {
        cursor:pointer; font-size:17px; line-height:1; color: rgba(255,255,255,.75);
      }
      #ysw-sms-panel .ysw-head span.close:hover { color:#fff; }
      #ysw-sms-panel .ysw-badge {
        display:inline-block; margin-left:6px; padding: 1px 6px; border-radius: 10px;
        background: rgba(255,255,255,.18); color: #fff;
        font-size: 9px; font-weight: 700; letter-spacing: .5px; vertical-align: middle;
      }
      #ysw-sms-panel .ysw-body { padding: 11px 13px; background:#fff; }
      #ysw-sms-panel label {
        display:block; margin: 9px 0 4px; font-weight:bold; color:#55606b;
        font-size: 11.5px;
      }
      #ysw-sms-panel textarea, #ysw-sms-panel input[type=text] {
        width: 100%; box-sizing: border-box; border: 1px solid #d7dde3; border-radius: 6px;
        padding: 6px 8px; font-size: 12px; resize: vertical; background:#fff; color:#2b2e33;
      }
      #ysw-sms-panel textarea:focus, #ysw-sms-panel input[type=text]:focus {
        outline: none; border-color: ${YONSEI_BLUE_LIGHT};
        box-shadow: 0 0 0 2px rgba(28,144,251,.18);
      }
      #ysw-sms-panel .ysw-recipients { height: 48px; }
      #ysw-sms-panel .ysw-content { height: 70px; }
      #ysw-sms-panel .ysw-row { display:flex; gap:6px; margin-top:6px; }
      #ysw-sms-panel button.ysw-btn {
        flex: 1; border-radius: 6px; padding: 7px 0; font-size: 12px; cursor: pointer;
        transition: filter .15s ease, background .15s ease;
      }
      #ysw-sms-panel button.ysw-secondary {
        background:#fff; color:${YONSEI_BLUE}; border: 1px solid ${YONSEI_BLUE}; font-weight: 600;
      }
      #ysw-sms-panel button.ysw-secondary:hover { background:${YONSEI_BLUE_PALE}; }
      #ysw-sms-panel button.ysw-primary {
        background: ${YONSEI_BLUE_LIGHT};
        border: none; color: #fff; font-weight: 700;
      }
      #ysw-sms-panel button.ysw-primary:hover { background:#0d7fe8; }
      #ysw-sms-panel button.ysw-primary:disabled { background:#c3cad2; color:#fff; cursor:not-allowed; }
      #ysw-sms-panel .ysw-byte { text-align:right; color:#8a93a0; font-size:11px; margin-top:2px; }
      #ysw-sms-panel .ysw-status { margin-top:8px; font-size:11px; min-height:14px; font-weight:600; }
      #ysw-sms-panel .ysw-status.ok { color:#1a7a3a; }
      #ysw-sms-panel .ysw-status.err { color:#c0392b; }
      #ysw-sms-panel .ysw-status.busy { color:${YONSEI_BLUE}; }
    `;
    const styleTag = document.createElement('style');
    styleTag.textContent = STYLE;
    document.head.appendChild(styleTag);

    const fab = document.createElement('div');
    fab.id = 'ysw-sms-fab';
    fab.textContent = '📱';
    fab.title = 'SMS 바로 보내기';

    const panel = document.createElement('div');
    panel.id = 'ysw-sms-panel';
    panel.innerHTML = `
      <div class="ysw-head">
        <span>📱 SMS 바로 보내기 <span class="ysw-badge">YONSEI</span></span>
        <span class="close" title="최소화">×</span>
      </div>
      <div class="ysw-body">
        <label>받는사람 (쉼표/줄바꿈 구분)</label>
        <textarea class="ysw-recipients" placeholder="01012345678, 01098765432"></textarea>
        <div class="ysw-row">
          <button type="button" class="ysw-btn ysw-secondary ysw-addressbook">주소록에서 가져오기</button>
          <button type="button" class="ysw-btn ysw-secondary ysw-clear">비우기</button>
        </div>
        <div class="ysw-pick"></div>
        <label>회신번호 (선택, 비워두면 자동 선택)</label>
        <input type="text" class="ysw-fromnumber" placeholder="01012345678" />
        <label>내용</label>
        <textarea class="ysw-content" placeholder="문자 내용을 입력하세요"></textarea>
        <div class="ysw-byte">0 byte (SMS 90byte 초과 시 자동 LMS 전환)</div>
        <div class="ysw-row">
          <button type="button" class="ysw-btn ysw-primary ysw-send">전송</button>
        </div>
        <div class="ysw-status"></div>
      </div>
    `;

    document.body.appendChild(fab);
    document.body.appendChild(panel);

    const $recipients = panel.querySelector('.ysw-recipients');
    const $fromNumber = panel.querySelector('.ysw-fromnumber');
    const $content = panel.querySelector('.ysw-content');
    const $byte = panel.querySelector('.ysw-byte');
    const $status = panel.querySelector('.ysw-status');
    const $sendBtn = panel.querySelector('.ysw-send');
    const $addrBtn = panel.querySelector('.ysw-addressbook');
    const $clearBtn = panel.querySelector('.ysw-clear');
    const $closeBtn = panel.querySelector('.close');

    function smsByteLength(str) {
      let len = 0;
      for (const ch of str) len += ch.charCodeAt(0) > 0x7F ? 2 : 1;
      return len;
    }
    function updateByteCount() {
      const n = smsByteLength($content.value);
      $byte.textContent = `${n} byte (SMS 90byte 초과 시 자동 LMS 전환)`;
    }
    $content.addEventListener('input', updateByteCount);

    function setStatus(msg, kind) {
      $status.textContent = msg || '';
      $status.className = 'ysw-status' + (kind ? ' ' + kind : '');
    }

    function positionWidgets() {
      const mw = document.querySelector('.main_wrap');
      const vw = window.innerWidth;
      let top = 90, left = vw - 60;
      if (mw) {
        const r = mw.getBoundingClientRect();
        top = Math.max(r.top + 5, 10);
        left = Math.min(r.right + 14, vw - 60);
      }
      fab.style.top = top + 'px';
      fab.style.left = left + 'px';
      const panelTop = Math.max(Math.min(top + 58, window.innerHeight - 500), 8);
      panel.style.maxHeight = (window.innerHeight - panelTop - 8) + 'px';
      const panelLeft = Math.max(Math.min(left - 230, vw - 300), 6);
      panel.style.top = panelTop + 'px';
      panel.style.left = panelLeft + 'px';
    }
    positionWidgets();
    window.addEventListener('resize', positionWidgets);
    window.addEventListener('scroll', positionWidgets, true);

    fab.addEventListener('click', () => {
      panel.classList.toggle('open');
    });
    $closeBtn.addEventListener('click', () => panel.classList.remove('open'));
    $clearBtn.addEventListener('click', () => { $recipients.value = ''; pending = null; $pick.replaceChildren(); setStatus(''); });

    // ───── 미결함의 '결재 요청 문자' 받기 ─────
    const $pick = panel.querySelector('.ysw-pick');
    let pending = null;   // 지금 작성 중인 결재 요청 { docKey, name, phone }
    let requestSeq = 0;   // 연달아 눌렀을 때 늦게 도착한 검색 결과를 버리기 위한 번호

    document.addEventListener('ysw-sms-request', (e) => {
      let req;
      try { req = JSON.parse(e.detail); } catch (err) { return; }
      if (!req || !req.name || !req.message) return;
      document.dispatchEvent(new CustomEvent('ysw-sms-ack'));
      panel.classList.add('open');
      if ($sendBtn.disabled) { setStatus('앞의 문자를 전송 중입니다. 끝난 뒤 다시 눌러주세요.', 'err'); return; }

      const seq = ++requestSeq;
      // 이전에 남아 있던 받는사람에게 잘못 가지 않도록 먼저 비웁니다
      $recipients.value = '';
      $pick.replaceChildren();
      $content.value = req.message;
      $content.style.height = '140px'; // 문구 전체가 보이도록
      updateByteCount();
      pending = { docKey: req.docKey, name: req.name, phone: '' };
      setStatus(`주소록에서 ${req.name} ${req.pos || ''} 연락처를 찾는 중…`, 'busy');

      searchAddressBook(req.name).then((people) => {
        if (seq !== requestSeq) return;
        if (!people.length) {
          setStatus(`주소록에서 ${req.name} 님의 번호를 찾지 못했습니다. 받는사람을 직접 입력해 주세요.`, 'err');
          return;
        }
        if (people.length === 1) { choose(people[0]); return; }
        setStatus(`${req.name} 이름의 번호가 ${people.length}개입니다. 받는 분을 골라주세요.`, 'busy');
        people.forEach((p) => {
          const b = document.createElement('button');
          b.type = 'button';
          b.textContent = `${p.depts.join(', ')} (번호 끝 ${p.phone.slice(-4)})`;
          b.addEventListener('click', () => choose(p));
          $pick.appendChild(b);
        });
      }).catch((err) => { if (seq === requestSeq) setStatus(err.message, 'err'); });

      function choose(p) {
        $pick.replaceChildren();
        $recipients.value = p.phone;
        pending.phone = p.phone;
        setStatus(`받는 분: ${req.name} (${p.depts.join(', ')}) · 확인 후 '전송'을 누르세요.`, 'ok');
      }
    });

    // 회신번호 저장/불러오기 (한번 입력해두면 다음에도 자동으로 채워짐)
    if (typeof GM_getValue === 'function') {
      $fromNumber.value = GM_getValue(FROM_NUMBER_KEY, '');
    }
    $fromNumber.addEventListener('change', () => {
      const digits = $fromNumber.value.replace(/[^0-9]/g, '');
      $fromNumber.value = digits;
      if (typeof GM_setValue === 'function') GM_setValue(FROM_NUMBER_KEY, digits);
    });

    $addrBtn.addEventListener('click', () => {
      setStatus('비상연락망 창에서 사람을 체크하고 "번호추가"를 누르면 자동으로 채워집니다.', 'busy');
      window.open(ADDRESS_POPUP_URL, ADDRESS_POPUP_WINDOW_NAME, 'width=820,height=600,resizable=yes,scrollbars=yes');
    });

    // 주소록에서 고른 번호 수신 대기
    if (typeof GM_addValueChangeListener === 'function') {
      GM_addValueChangeListener(RECIPIENTS_KEY, (name, oldVal, newVal) => {
        try {
          const data = JSON.parse(newVal);
          // 저장소에 쌓인 과거 번호 전체(nums)가 아니라 이번에 고른 번호(added)만 넣습니다
          if (!data || !Array.isArray(data.added) || !data.added.length) return;
          const existing = $recipients.value.split(/[\n,]+/).map(s => s.trim()).filter(Boolean);
          const merged = Array.from(new Set([...existing, ...data.added]));
          $recipients.value = merged.join('\n');
          const addedCount = data.added.length;
          setStatus(`주소록에서 ${addedCount}명을 가져왔습니다. (전화번호 창은 계속 열어두고 더 추가할 수 있어요)`, 'ok');
        } catch (e) { /* noop */ }
      });
    }

    $sendBtn.addEventListener('click', () => {
      const recipients = $recipients.value.split(/[\n,，\s]+/).map(s => s.replace(/[^0-9]/g, '')).filter(Boolean);
      const content = $content.value.trim();
      if (!recipients.length) { setStatus('받는사람을 입력하세요.', 'err'); return; }
      if (!content) { setStatus('내용을 입력하세요.', 'err'); return; }

      $sendBtn.disabled = true;
      setStatus('전송 창을 열어 자동으로 채우는 중...', 'busy');

      const fromNumber = $fromNumber.value.replace(/[^0-9]/g, '');
      const job = { recipients, content, fromNumber, ts: Date.now(), consumed: false };
      if (typeof GM_setValue === 'function') GM_setValue(JOB_KEY, JSON.stringify(job));

      window.open('https://message.yonsei.ac.kr/index.jsp', HELPER_WINDOW_NAME, 'width=1000,height=760');

      let settled = false;
      const timeout = setTimeout(() => {
        if (settled) return;
        settled = true;
        $sendBtn.disabled = false;
        setStatus('응답이 없습니다. 전송 창을 직접 확인해 주세요.', 'err');
      }, 15000);

      if (typeof GM_addValueChangeListener === 'function') {
        const listenerId = GM_addValueChangeListener(RESULT_KEY, (name, oldVal, newVal) => {
          if (settled) return;
          try {
            const result = JSON.parse(newVal);
            if (!result || result.ts < job.ts) return;
            settled = true;
            clearTimeout(timeout);
            $sendBtn.disabled = false;
            if (result.success) {
              if (pending && pending.phone && recipients.includes(pending.phone)) {
                document.dispatchEvent(new CustomEvent('ysw-sms-sent', { detail: JSON.stringify({ docKey: pending.docKey, name: pending.name }) }));
              }
              pending = null;
              setStatus('전송 완료: ' + (result.note || ''), 'ok');
              $recipients.value = '';
              $content.value = '';
              updateByteCount();
            } else {
              setStatus('전송 실패: ' + (result.note || '알 수 없는 오류'), 'err');
            }
          } catch (e) { /* noop */ }
          if (typeof GM_removeValueChangeListener === 'function') GM_removeValueChangeListener(listenerId);
        });
      }
    });
  }

  // =========================================================
  // 1-1. 문자 사이트 비상연락망에서 이름으로 번호 찾기 (번호는 저장하지 않음)
  // =========================================================
  let eucKrTable = null;
  // 비상연락망은 EUC-KR로 검색해야 해서 한글을 직접 변환합니다
  function encodeEucKr(text) {
    if (!eucKrTable) {
      const dec = new TextDecoder('euc-kr');
      eucKrTable = new Map();
      for (let a = 0x81; a <= 0xfe; a++) {
        for (let b = 0x41; b <= 0xfe; b++) {
          const ch = dec.decode(new Uint8Array([a, b]));
          if (ch.length === 1 && ch >= '가' && ch <= '힣' && !eucKrTable.has(ch)) eucKrTable.set(ch, [a, b]);
        }
      }
    }
    return Array.from(text).map((ch) => (eucKrTable.has(ch)
      ? eucKrTable.get(ch).map((x) => '%' + x.toString(16).toUpperCase()).join('')
      : encodeURIComponent(ch))).join('');
  }

  // 번호가 같은 사람(겸직)은 하나로 묶어 [{ phone, depts }] 로 돌려줍니다
  function searchAddressBook(name) {
    return new Promise((resolve, reject) => {
      const fail = () => reject(new Error('주소록에 연결하지 못했습니다. 받는사람을 직접 입력해 주세요.'));
      GM_xmlhttpRequest({
        method: 'POST',
        url: 'https://message.yonsei.ac.kr/sms/popup_address_proc.jsp',
        headers: { 'Content-Type': 'application/x-www-form-urlencoded' },
        data: 'groupcodeHdn=&groupnameHdn=&searchTxt=' + encodeEucKr(name) + '&positionSel=',
        responseType: 'arraybuffer',
        timeout: 15000,
        onerror: fail,
        ontimeout: fail,
        onload: (res) => {
          if (res.status !== 200) { fail(); return; }
          const html = new TextDecoder('euc-kr').decode(res.response);
          const doc = new DOMParser().parseFromString(html, 'text/html');
          if (!doc.querySelector('[name="listFrm"]')) {
            reject(new Error('주소록을 열 수 없습니다. message.yonsei.ac.kr에 로그인한 뒤 다시 눌러주세요.'));
            return;
          }
          const byPhone = new Map();
          doc.querySelectorAll('input[name="selectedChk"]').forEach((cb) => {
            const row = cb.closest('tr');
            if (!row) return;
            const cells = Array.from(row.querySelectorAll('td')).map((td) => td.textContent.trim());
            const found = row.querySelector('input[name="nameHdn"]');
            const tel = row.querySelector('input[name="phoneHdn"]');
            const who = ((found && found.value) || cells[1] || '').trim();
            const phone = ((tel && tel.value) || cells[4] || '').replace(/[^0-9]/g, '');
            if (who !== name || !/^01\d{8,9}$/.test(phone)) return;
            if (!byPhone.has(phone)) byPhone.set(phone, { phone, depts: [] });
            const dept = [cells[2], cells[3]].filter(Boolean).join(' ');
            if (dept) byPhone.get(phone).depts.push(dept);
          });
          resolve(Array.from(byPhone.values()));
        },
      });
    });
  }

  // =========================================================
  // 2. message.yonsei.ac.kr SMS 작성 프레임 : 자동 입력 + 자동 전송 에이전트
  // =========================================================
  function initSmsComposeAgent() {
    // 초기 로드시 폴링과 GM_addValueChangeListener가 같은 작업을 거의 동시에 잡아내
    // processJob이 두 번 실행(=중복 전송)되는 걸 막기 위한, 이 페이지 안에서만 쓰는
    // 동기 메모리 가드 (자바스크립트는 싱글 스레드이므로 이 비교는 안전하다).
    let lastHandledJobTs = null;
    function processJob(job) {
      if (!job || job.consumed) return;
      if (job.ts && job.ts === lastHandledJobTs) return;
      lastHandledJobTs = job.ts || Date.now();
      // 작업을 바로 소비 처리(중복 실행 방지) — 이후 단계는 비동기로 진행
      job.consumed = true;
      if (typeof GM_setValue === 'function') GM_setValue(JOB_KEY, JSON.stringify(job));

      // 1) 받는사람 입력 → "연락받을 사람" 목록(tonumberzone)에 실제로 추가됐는지 확인 후 다음 단계 진행
      const phoneBox = document.getElementById('inputPhoneNumber');
      const zone = document.getElementById('tonumberzone');
      const beforeCount = zone ? zone.options.length : 0;

      if (phoneBox) {
        phoneBox.value = job.recipients.join('\n');
        phoneBox.dispatchEvent(new Event('keyup', { bubbles: true }));
        phoneBox.dispatchEvent(new Event('input', { bubbles: true }));
        phoneBox.dispatchEvent(new Event('change', { bubbles: true }));
      }

      // addPhoneNumber()가 형식 오류 등으로 alert()을 띄우는 경우를 대비해 잠깐 가로채서 원인을 기록
      // (페이지 자체의 alert() 호출을 가로채려면 샌드박스 window가 아니라 실제 페이지의
      //  전역 객체인 pageWindow의 alert를 바꿔치기해야 한다.)
      const origAlertForAdd = pageWindow.alert;
      const addAlerts = [];
      pageWindow.alert = (m) => { addAlerts.push(String(m)); };
      let addErr = null;
      if (typeof pageWindow.addPhoneNumber === 'function') {
        try { pageWindow.addPhoneNumber(); } catch (e) { addErr = e.message; }
      } else {
        addErr = 'addPhoneNumber 함수를 찾을 수 없습니다. 페이지 구조가 변경되었을 수 있습니다.';
      }
      pageWindow.alert = origAlertForAdd;

      waitForRecipientsAdded(zone, beforeCount, 10, () => {
        continueJobAfterRecipientsAdded(job);
      }, () => {
        let note = '받는사람 번호가 "연락받을 사람" 목록에 추가되지 않았습니다.';
        if (addAlerts.length) note += ' 사이트 메시지: ' + addAlerts.join(' / ');
        else if (addErr) note += ' 오류: ' + addErr;
        else note += ' 번호 형식을 확인하거나 이 창에서 직접 추가해 주세요.';
        const result = { success: false, note, ts: Date.now() };
        if (typeof GM_setValue === 'function') GM_setValue(RESULT_KEY, JSON.stringify(result));
      });
    }

    // tonumberzone의 옵션 개수가 늘어났는지(=번호가 실제로 추가됐는지) 최대 약 3초간 재확인
    function waitForRecipientsAdded(zone, beforeCount, attemptsLeft, onSuccess, onFail) {
      const currentCount = zone ? zone.options.length : 0;
      if (currentCount > beforeCount) { onSuccess(); return; }
      if (attemptsLeft <= 0) { onFail(); return; }
      setTimeout(() => waitForRecipientsAdded(zone, beforeCount, attemptsLeft - 1, onSuccess, onFail), 300);
    }

    function continueJobAfterRecipientsAdded(job) {
      // 2) 메시지 내용 채우기
      const msgBox = document.getElementById('inputsms');
      if (msgBox) {
        msgBox.value = job.content;
        msgBox.dispatchEvent(new Event('keyup', { bubbles: true }));
        msgBox.dispatchEvent(new Event('input', { bubbles: true }));
        msgBox.dispatchEvent(new Event('change', { bubbles: true }));
      }

      // 3) 회신번호 설정: 위젯에 저장된 번호가 있으면 그 번호를, 없으면 비어있을 때만 자동 선택
      const fromEl = document.getElementById('fromnumber');
      const quickLinks = Array.from(document.querySelectorAll("a[onclick^='setFromNumber']"));
      if (job.fromNumber) {
        const match = quickLinks.find((a) => (a.getAttribute('onclick') || '').replace(/[^0-9]/g, '').includes(job.fromNumber));
        if (match) {
          try { match.click(); } catch (e) { /* noop */ }
        } else if (fromEl) {
          // 목록에 없는 번호면 직접 입력 시도
          fromEl.value = job.fromNumber;
          fromEl.dispatchEvent(new Event('change', { bubbles: true }));
        }
      } else if (fromEl && (!fromEl.value || fromEl.value === '회신번호')) {
        if (quickLinks[0]) { try { quickLinks[0].click(); } catch (e) { /* noop */ } }
      }

      // 4) 자동 확인창 수락 + 전송 실행, 결과(alert) 수집
      setTimeout(() => {
        const origAlert = pageWindow.alert;
        const origConfirm = pageWindow.confirm;
        const alerts = [];
        pageWindow.alert = (m) => { alerts.push(String(m)); };
        pageWindow.confirm = () => true;

        try {
          if (typeof pageWindow.sendMessageSMS_Ver2 === 'function') {
            pageWindow.sendMessageSMS_Ver2();
          } else {
            alerts.push('전송 함수(sendMessageSMS_Ver2)를 찾을 수 없습니다. 페이지 구조가 변경되었을 수 있습니다.');
          }
        } catch (e) {
          alerts.push('오류: ' + e.message);
        }

        // 비동기 전송 완료(성공/실패) 알림까지 기다렸다가 복원
        setTimeout(() => {
          pageWindow.alert = origAlert;
          pageWindow.confirm = origConfirm;
          const last = alerts[alerts.length - 1] || '';
          const failed = /실패|오류|입력하세요|선택하세요|없습니다|찾을 수 없습니다/.test(last);
          const result = {
            success: alerts.length > 0 && !failed,
            note: alerts.join(' / ') || '응답을 확인하지 못했습니다. 이 창에서 직접 확인해 주세요.',
            ts: Date.now(),
          };
          if (typeof GM_setValue === 'function') GM_setValue(RESULT_KEY, JSON.stringify(result));
        }, 4000);
      }, 300);
    }

    // 페이지 로드시 이미 대기 중인 작업이 있으면 처리
    // (메인 위젯이 GM_setValue(JOB_KEY, ...) 직후 바로 새 창을 띄우기 때문에,
    //  이 창의 Tampermonkey 스토리지 동기화가 아직 끝나지 않은 시점에 document-idle이
    //  실행될 수 있음 — 한 번만 읽고 끝내면 그 사이 타이밍에 작업을 놓칠 수 있어
    //  최대 약 3초간 짧게 재시도한다.)
    let jobPollAttempts = 0;
    function pollExistingJob() {
      if (typeof GM_getValue !== 'function') return;
      try {
        const existing = JSON.parse(GM_getValue(JOB_KEY, 'null'));
        if (existing && !existing.consumed) { processJob(existing); return; }
      } catch (e) { /* noop */ }
      jobPollAttempts += 1;
      if (jobPollAttempts < 10) setTimeout(pollExistingJob, 300);
    }
    pollExistingJob();

    // 새 작업이 들어오면 처리
    if (typeof GM_addValueChangeListener === 'function') {
      GM_addValueChangeListener(JOB_KEY, (name, oldVal, newVal) => {
        try { processJob(JSON.parse(newVal)); } catch (e) { /* noop */ }
      });
    }

    // 주소록(일반 SMS 작성화면)에서 선택된 받는사람 목록(tonumberzone)을 감시해 메인 위젯으로 전달
    const zone = document.getElementById('tonumberzone');
    if (zone && typeof GM_setValue === 'function') {
      const reportNums = () => {
        const nums = Array.from(zone.options).map(o => (o.value || o.text || '').replace(/[^0-9]/g, '')).filter(Boolean);
        if (nums.length) mergeAndStoreRecipients(nums);
      };
      new MutationObserver(reportNums).observe(zone, { childList: true });
    }
  }

  // =========================================================
  // 3. 비상연락망 팝업 결과 프레임 (popup_address_proc.jsp)
  //    : 체크한 사람의 번호를 읽어 메인 위젯으로 전달
  // =========================================================
  function initAddressBookResultAgent() {
    // "번호추가" 버튼은 텍스트가 아니라 아이콘 이미지(add.gif)로만 되어 있고
    // 클릭 핸들러도 inline onclick이 아니라 이 프레임 내부에서 등록되어 있음.
    // 이 팝업은 message.yonsei.ac.kr/sms/popup_address_disp.jsp 를 독립적으로 열었을 때는
    // window.opener가 없어 원래의 "본문창에 바로 추가" 동작은 조용히 실패할 수 있으므로,
    // 클릭 시점에 직접 체크된 행을 읽어서 Tampermonkey 저장소로 전달한다.
    function collectCheckedNumbers() {
      const checked = Array.from(document.querySelectorAll('input[name="selectedChk"]:checked'));
      const nums = [];
      checked.forEach((cb) => {
        const row = cb.closest('tr');
        if (!row) return;
        const tds = Array.from(row.querySelectorAll('td'));
        const phoneTd = tds.find((td) => /\d{2,3}-\d{3,4}-\d{4}/.test(td.textContent));
        if (phoneTd) nums.push(phoneTd.textContent.replace(/[^0-9]/g, ''));
      });
      return nums;
    }

    function handleAddClick() {
      const nums = collectCheckedNumbers();
      if (nums.length) mergeAndStoreRecipients(nums);
    }

    // add.gif 아이콘(또는 그 부모 클릭 영역)에 캡처 단계로 리스너를 붙여,
    // 페이지 자체의 클릭 처리와 별개로 항상 우리 로직도 실행되게 한다.
    document.addEventListener('click', (e) => {
      const img = e.target.closest ? e.target.closest('img[src*="add.gif"]') : null;
      const cell = e.target.closest ? e.target.closest('td') : null;
      if (img || (cell && cell.querySelector && cell.querySelector('img[src*="add.gif"]'))) {
        setTimeout(handleAddClick, 50);
      }
    }, true);
  }

  // =========================================================
  // 공통: 받는사람 번호를 GM 저장소에 누적 병합
  // =========================================================
  function mergeAndStoreRecipients(nums) {
    if (typeof GM_getValue !== 'function' || typeof GM_setValue !== 'function') return;
    let prev = [];
    try {
      const prevData = JSON.parse(GM_getValue(RECIPIENTS_KEY, 'null'));
      if (prevData && Array.isArray(prevData.nums)) prev = prevData.nums;
    } catch (e) { /* noop */ }
    const merged = Array.from(new Set([...prev, ...nums]));
    GM_setValue(RECIPIENTS_KEY, JSON.stringify({ nums: merged, added: nums, ts: Date.now() }));
  }
})();
