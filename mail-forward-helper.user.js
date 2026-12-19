// ==UserScript==
// @name         YONSEI 공문 메일발송 도우미
// @namespace    yonsei-mirae-lighthouse
// @version      1.6.6
// @updateURL    https://raw.githubusercontent.com/ggomaceo-art/yonsei-tools/main/mail-forward-helper.user.js
// @downloadURL  https://raw.githubusercontent.com/ggomaceo-art/yonsei-tools/main/mail-forward-helper.user.js
// @description  그룹웨어(비즈박스) 공문 보기 창에서 본문 PDF + 첨부파일을 일괄 다운로드하거나, 연세메일 쓰기 창에 자동 첨부하고 공문 제목을 메일 제목으로 입력합니다. (수신자 입력·발송은 직접)
// @author       등대
// @match        https://ysgw.yonsei.ac.kr/ea/*
// @match        https://mail.yonsei.ac.kr/*
// @run-at       document-idle
// @grant        GM_download
// @grant        unsafeWindow
// @sandbox      raw
// ==/UserScript==

(function () {
  'use strict';

  const GW_ORIGIN = 'https://ysgw.yonsei.ac.kr';
  const MAIL_ORIGIN = 'https://mail.yonsei.ac.kr';
  const MAIL_WRITE_URL = MAIL_ORIGIN + '/mail/write';
  const MAIL_WINDOW_NAME = 'popup_'; // 연세메일 자체 팝업과 같은 이름 규칙 → 메일 쓰기 단독 화면
  const TAG = 'YSGW_MAIL';
  // 페이지의 실제 window (그룹웨어 함수·팝업·메시지용)
  const W = typeof unsafeWindow !== 'undefined' ? unsafeWindow : window;

  /* ============================================================
   * 공통: 화면 우측 상단 안내 메시지
   * ============================================================ */
  function toast(msg, type) {
    let box = document.getElementById('ysgw-mail-toast');
    if (!box) {
      box = document.createElement('div');
      box.id = 'ysgw-mail-toast';
      box.style.cssText =
        'position:fixed;top:12px;right:12px;z-index:2147483647;max-width:420px;' +
        'padding:12px 16px;border-radius:8px;font:13px/1.5 "Malgun Gothic",sans-serif;' +
        'color:#fff;box-shadow:0 4px 16px rgba(0,0,0,.25);white-space:pre-line;';
      document.body.appendChild(box);
    }
    box.style.background = type === 'error' ? '#c0392b' : type === 'ok' ? '#1e7e34' : '#1f4e9c';
    box.textContent = msg;
    box.style.display = 'block';
    clearTimeout(box._t);
    if (type === 'ok' || type === 'error') box._t = setTimeout(() => (box.style.display = 'none'), 10000);
  }

  const sleep = (ms) => new Promise((r) => setTimeout(r, ms));
  const safeName = (s) => String(s || '공문').replace(/[\\/:*?"<>|\r\n\t]/g, '_').replace(/\s+/g, ' ').trim().slice(0, 150);

  /* ============================================================
   * 1. 그룹웨어 공문 보기 창
   * ============================================================ */
  if (location.origin === GW_ORIGIN) {
    // 공문 보기 창인지 확인 (commonApproval 객체가 있는 문서 창에서만 동작)
    // 편철접수 창(RegistArchiveDocDispatch.do)에서는 버튼을 표시하지 않음
    const EXCLUDED_PAGE = /RegistArchiveDocDispatch\.do/i; // 편철접수 창 주소만 정확히 제외
    const isDocView = () =>
      !EXCLUDED_PAGE.test(location.pathname) &&
      typeof W.commonApproval === 'object' && document.getElementById('showTabNumber');

    let job = null; // { subject, files:[{name,type,buf}] } 수집 완료 시 채워짐
    let jobError = null;
    let mailWin = null;
    let delivered = false;

    const curTab = () => (document.getElementById('showTabNumber') || {}).value || '1';

    // 공문 제목
    function getSubject() {
      const n = curTab();
      const el = document.getElementById('dname2_' + n) || document.getElementById('dname_' + n);
      let t = el && (el.value || el.textContent);
      if (!t) {
        // 예비: 본문 중 "제목" 줄
        const m = (document.body.innerText || '').match(/제\s*목\s+(.+)/);
        t = m ? m[1] : document.title;
      }
      return String(t).trim();
    }

    // 본문 PDF ① 그룹웨어 [PDF저장] 기능(서버 변환) 사용
    function bodyPdfViaDocToPdf() {
      return new Promise((resolve, reject) => {
        const origSubmit = W.HTMLFormElement.prototype.submit;
        const timer = setTimeout(() => {
          W.HTMLFormElement.prototype.submit = origSubmit;
          reject(new Error('본문 PDF 변환 시간 초과'));
        }, 60000);
        W.HTMLFormElement.prototype.submit = function () {
          if (/docToPdf\.do/.test(this.action)) {
            W.HTMLFormElement.prototype.submit = origSubmit;
            const body = new URLSearchParams(new FormData(this));
            W.fetch(this.action, { method: 'POST', body, credentials: 'include' })
              .then((r) => {
                if (!r.ok) throw new Error('PDF 변환 응답 오류 ' + r.status);
                return r.arrayBuffer();
              })
              .then((buf) => {
                clearTimeout(timer);
                resolve(buf);
              })
              .catch((e) => {
                clearTimeout(timer);
                reject(e);
              });
          } else {
            origSubmit.call(this);
          }
        };
        try {
          W.commonApproval.docToPdf();
        } catch (e) {
          W.HTMLFormElement.prototype.submit = origSubmit;
          clearTimeout(timer);
          reject(e);
        }
      });
    }

    // 본문 PDF ② 수신 공문처럼 본문이 원래 PDF(pdf.js 뷰어)인 경우
    async function bodyPdfViaViewer() {
      const fr = document.getElementById('pdfObj');
      const app = fr && fr.contentWindow && fr.contentWindow.PDFViewerApplication;
      if (!app || !app.url) return null;
      const r = await W.fetch(new URL(app.url, fr.contentWindow.location.href).href, { credentials: 'include' });
      if (!r.ok) throw new Error('본문 PDF 다운로드 오류 ' + r.status);
      return r.arrayBuffer();
    }

    async function getBodyPdf() {
      const hasPdfBtn = [...document.querySelectorAll('input[type=button],button')].some(
        (b) => (b.value || b.innerText || '').trim() === 'PDF저장' && b.offsetWidth
      );
      let buf = null;
      if (hasPdfBtn) buf = await bodyPdfViaDocToPdf();
      else buf = await bodyPdfViaViewer();
      if (!buf) throw new Error('본문 PDF를 만들 수 있는 방법을 찾지 못했습니다.');
      const head = String.fromCharCode(...new Uint8Array(buf.slice(0, 5)));
      if (head !== '%PDF-') throw new Error('본문 PDF 형식이 아닙니다(로그인 만료 여부 확인).');
      return buf;
    }

    // 첨부파일 (현재 문서 탭의 첨부 영역)
    async function getAttachments() {
      const fr = document.getElementById('uploaderView_' + curTab());
      if (!fr || !fr.contentWindow || typeof fr.contentWindow.fnGetFileInfoFromId !== 'function') return [];
      const w = fr.contentWindow;
      const seen = new Set();
      const out = [];
      for (const el of w.document.querySelectorAll('[fileunit=Y]')) {
        const id = el.getAttribute('fileid');
        const sn = el.getAttribute('filesn');
        if (!id || id.indexOf('addFile_') > -1 || seen.has(id + sn)) continue;
        seen.add(id + sn);
        const info = w.fnGetFileInfoFromId(id, sn);
        if (!info || !info.fileUrl) continue;
        const r = await W.fetch(new URL(info.fileUrl, w.location.href).href, { credentials: 'include' });
        if (!r.ok) throw new Error('첨부파일 다운로드 오류: ' + info.fileNm);
        out.push({ name: info.fileNm, type: 'application/octet-stream', buf: await r.arrayBuffer() });
      }
      return out;
    }

    function sendJobIfReady(target) {
      if (!target || delivered) return;
      if (jobError) {
        target.postMessage({ tag: TAG, cmd: 'error', message: jobError }, MAIL_ORIGIN);
        return;
      }
      if (!job) return; // 아직 수집 중 → 메일 창이 다시 ready를 보내면 그때 전송
      target.postMessage({ tag: TAG, cmd: 'payload', job }, MAIL_ORIGIN);
    }

    // 메일 창 → 그룹웨어 창 메시지
    W.addEventListener('message', (ev) => {
      if (ev.origin !== MAIL_ORIGIN || !ev.data || ev.data.tag !== TAG) return;
      const d = ev.data;
      if (d.cmd === 'ready') {
        if (d.page === 'login') {
          toast('연세메일 로그인이 필요합니다.\n열린 메일 창에서 로그인하면 자동으로 이어서 진행됩니다.');
        } else if (d.page === 'other') {
          ev.source.postMessage({ tag: TAG, cmd: 'gotoWrite' }, MAIL_ORIGIN);
        } else if (d.page === 'write') {
          sendJobIfReady(ev.source);
        }
      } else if (d.cmd === 'done') {
        delivered = true;
        toast('메일 쓰기 창에 제목과 파일 ' + d.count + '개를 넣었습니다.\n받는 사람을 입력하고 직접 보내 주세요.', 'ok');
      } else if (d.cmd === 'fail') {
        toast('메일 창 입력 실패: ' + d.message, 'error');
      }
    });

    // 본문 PDF + 첨부파일 수집 (메일 발송·일괄 다운로드 공용)
    async function collectFiles() {
      toast('① 본문 PDF 만드는 중…');
      const subject = getSubject();
      const pdf = await getBodyPdf();
      toast('② 첨부파일 받는 중…');
      const atts = await getAttachments();
      return { subject, files: [{ name: safeName(subject) + '.pdf', type: 'application/pdf', buf: pdf }, ...atts] };
    }

    /* ---------- 일괄 다운로드 ----------
     * 저장 위치(톱니바퀴 설정):  [브라우저 지정 폴더 = Chrome 다운로드 위치] \ [지정 폴더] \ [공문 제목 폴더] \ 파일
     *   - 지정 폴더·제목 폴더를 모두 쓰지 않으면 다운로드 폴더에 파일로 바로 저장 (별도 설정 없음)
     *   - 폴더를 쓰면 Tampermonkey 다운로드 기능(GM_download, '브라우저 API' 모드)으로 저장
     *     → 사용할 수 없으면 다운로드 폴더에 파일로 저장하고 설정 방법을 안내
     *   - Chrome 규칙상 폴더는 '다운로드 폴더 안'에만 만들 수 있음
     */
    const LS_MKDIR = 'ysgwDlMakeDir';
    const LS_SUB = 'ysgwDlSubFolder';
    const getMakeDir = () => localStorage.getItem(LS_MKDIR) === '1';
    const getSub = () => (localStorage.getItem(LS_SUB) || '').trim();

    // 이전 버전(1.3~1.4)이 자동으로 넣었던 '연세공문'/'공문' 저장 폴더 값과 쓰지 않는 설정을 한 번만 정리
    if (localStorage.getItem('ysgwDlSettingsVer') !== '1.6') {
      localStorage.removeItem(LS_SUB);
      localStorage.removeItem(LS_MKDIR);
      localStorage.removeItem('ysgwDlMode');
      localStorage.setItem('ysgwDlSettingsVer', '1.6');
    }
    // 빈 칸은 그대로 빈 값(= 다운로드 폴더) — safeName은 빈 값을 '공문'으로 바꾸므로 먼저 걸러냄
    const cleanPath = (v) => String(v || '').split(/[\\/]+/).map((x) => x.trim()).filter(Boolean)
      .map((x) => safeName(x).replace(/^\.+$/, '')).filter(Boolean).join('/');

    const tmMode = () => (typeof GM_info !== 'undefined' && GM_info.downloadMode) || 'unknown';
    const tmReady = () => typeof GM_download === 'function' && tmMode() === 'browser';

    function describeTarget() {
      const parts = ['[브라우저 지정 폴더]'];
      if (getSub()) parts.push(...getSub().split('/'));
      if (getMakeDir()) parts.push('공문 제목');
      return parts.join(' \\ ');
    }

    function refreshGear() {
      const gear = document.getElementById('ysgw-gear-btn');
      if (!gear) return;
      gear.title = '저장 위치: ' + describeTarget() + '\n(클릭해서 설정)';
      gear.classList.toggle('ysgw-set', !!getSub() || getMakeDir());
    }

    function anchorDownload(f) {
      const url = URL.createObjectURL(new Blob([f.buf], { type: f.type }));
      const a = document.createElement('a');
      a.href = url;
      a.download = f.name;
      document.body.appendChild(a);
      a.click();
      a.remove();
      setTimeout(() => URL.revokeObjectURL(url), 60000);
    }

    function gmDownload(f, relPath) {
      return new Promise((resolve, reject) => {
        if (typeof GM_download !== 'function') return reject(new Error('not_supported'));
        GM_download({
          url: new Blob([f.buf], { type: f.type }),
          name: relPath,
          conflictAction: 'overwrite',
          onload: () => resolve(),
          onerror: (e) => reject(new Error((e && e.error) || 'not_succeeded')),
          ontimeout: () => reject(new Error('timeout')),
        });
      });
    }

    const TM_STEPS =
      'Tampermonkey 대시보드 → 설정 → 설정 모드 [고급] → 다운로드 항목에서\n' +
      ' · 다운로드 모드: [브라우저 API] (권한 요청 시 허용)\n' +
      ' · 허용 확장자에 추가: /\\.(pdf|hwp|hwpx|xlsx?|docx?|pptx?|zip|jpe?g|png)$/';
    const TM_GUIDE = '폴더를 만들 수 없어 [브라우저 지정 폴더]에 파일로 저장했습니다.\n폴더 저장을 쓰려면 Tampermonkey 설정이 한 번 필요합니다:\n' + TM_STEPS;

    async function saveFlat(files) {
      for (const f of files) {
        anchorDownload(f);
        await sleep(400); // 연속 다운로드 간격
      }
    }

    async function runDownload(btn) {
      btn.disabled = true;
      try {
        const job = await collectFiles();
        toast('③ 저장하는 중… (파일 ' + job.files.length + '개)');

        const base = (getSub() ? getSub() + '/' : '') + (getMakeDir() ? safeName(job.subject) + '/' : '');
        if (!base) {
          await saveFlat(job.files);
          toast('[브라우저 지정 폴더]에 ' + job.files.length + '개 파일을 저장했습니다.', 'ok');
          return;
        }
        if (tmReady()) {
          try {
            for (const f of job.files) await gmDownload(f, base + safeName(f.name));
            toast('[브라우저 지정 폴더] \\ ' + base.replace(/\/$/, '').split('/').join(' \\ ') + ' 폴더에 ' +
              job.files.length + '개 파일을 저장했습니다.', 'ok');
            return;
          } catch (e) {
            console.warn('[공문 도우미] 폴더 저장 실패 → 파일로 저장', e);
          }
        }
        await saveFlat(job.files);
        toast(TM_GUIDE, 'error');
      } catch (e) {
        toast('일괄 다운로드 실패: ' + (e.message || e), 'error');
      } finally {
        btn.disabled = false;
      }
    }

    // 톱니바퀴 → 저장 위치 설정 창
    function openSettings() {
      const old = document.getElementById('ysgw-settings');
      if (old) { old.remove(); return; }
      const gear = document.getElementById('ysgw-gear-btn');
      const box = document.createElement('div');
      box.id = 'ysgw-settings';
      box.innerHTML = `
        <div class="ysgw-st-head"><span>일괄 다운로드 저장 위치</span><button type="button" class="ysgw-st-x" title="닫기">✕</button></div>
        <div class="ysgw-st-body">
          <div class="ysgw-st-row"><span class="ysgw-st-label">저장 폴더</span>
            <span class="ysgw-st-path"><span class="ysgw-st-base" title="Chrome 설정 → 다운로드 → [위치]에 지정된 폴더">브라우저 지정 폴더</span>\\ <input type="text" id="ysgw-sub" maxlength="80" placeholder="비우면 브라우저 지정 폴더에 바로 저장"></span></div>
          <label class="ysgw-st-chk"><input type="checkbox" id="ysgw-mkdir"> 공문마다 제목 이름의 폴더 만들기</label>
          <div class="ysgw-st-preview"><span>저장 위치</span><b id="ysgw-preview"></b></div>
          <div class="ysgw-st-btns"><button type="button" id="ysgw-st-close">닫기</button><button type="button" id="ysgw-st-save">저장</button></div>
        </div>`;
      document.body.appendChild(box);
      const r = gear.getBoundingClientRect();
      box.style.top = r.bottom + 6 + 'px';
      box.style.right = Math.max(8, W.innerWidth - r.right) + 'px';

      const subInput = box.querySelector('#ysgw-sub');
      const mkInput = box.querySelector('#ysgw-mkdir');
      subInput.value = getSub().split('/').join('\\');
      mkInput.checked = getMakeDir();
      const preview = () => {
        const parts = ['[브라우저 지정 폴더]'];
        const sub = cleanPath(subInput.value);
        if (sub) parts.push(...sub.split('/'));
        if (mkInput.checked) parts.push('공문 제목');
        box.querySelector('#ysgw-preview').textContent = parts.join(' \\ ');
      };
      subInput.addEventListener('input', preview);
      mkInput.addEventListener('change', preview);
      preview();
      subInput.focus();

      box.querySelector('#ysgw-st-close').addEventListener('click', () => box.remove());
      box.querySelector('.ysgw-st-x').addEventListener('click', () => box.remove());
      box.querySelector('#ysgw-st-save').addEventListener('click', () => {
        localStorage.setItem(LS_SUB, cleanPath(subInput.value));
        localStorage.setItem(LS_MKDIR, mkInput.checked ? '1' : '0');
        box.remove();
        refreshGear();
        toast('저장 위치: ' + describeTarget(), 'ok');
      });
    }

    async function run(btn) {
      // 팝업 차단을 피하려고 클릭 즉시 메일 창부터 엽니다 (로그인 확인 겸)
      // 창 이름이 'popup_'으로 시작해야 연세메일이 왼쪽 메뉴 없이 '메일 쓰기' 화면만 보여 줍니다
      mailWin = W.open(MAIL_WRITE_URL, MAIL_WINDOW_NAME + Date.now(), 'width=1100,height=900,scrollbars=yes,resizable=yes');
      if (!mailWin) {
        toast('팝업이 차단되었습니다. 이 사이트의 팝업을 허용해 주세요.', 'error');
        return;
      }
      job = null;
      jobError = null;
      delivered = false;
      btn.disabled = true;
      try {
        job = await collectFiles();
        toast('③ 연세메일 쓰기 창으로 전달 대기 중… (파일 ' + job.files.length + '개)');
      } catch (e) {
        jobError = e.message || String(e);
        toast('실패: ' + jobError, 'error');
      } finally {
        btn.disabled = false;
      }
    }

    // 연세대학교 상징색(Yonsei Blue #003876) 기반 버튼 스타일
    function addStyle() {
      if (document.getElementById('ysgw-mail-style')) return;
      const st = document.createElement('style');
      st.id = 'ysgw-mail-style';
      st.textContent = `
        #ysgw-toolbar{position:absolute;right:0;top:50%;transform:translateY(-50%);z-index:5;
          display:flex;align-items:center;gap:6px;}
        #ysgw-toolbar.ysgw-fixed{position:fixed;top:52px;right:20px;transform:none;z-index:2147483646;}
        #ysgw-toolbar button{
          display:inline-flex;align-items:center;justify-content:center;gap:7px;height:30px;
          border-radius:4px;cursor:pointer;box-sizing:border-box;margin:0;
          font-family:NSR,"Noto Sans KR","Malgun Gothic",Dotum,sans-serif;font-size:12px;
          font-weight:bold;letter-spacing:-0.2px;white-space:nowrap;line-height:1;
          transition:background .15s,box-shadow .15s,color .15s,border-color .15s;
        }
        #ysgw-toolbar button:active{transform:translateY(1px);}
        #ysgw-toolbar button:disabled{opacity:.6;cursor:wait;}
        #ysgw-toolbar svg{flex:none;}
        #ysgw-toolbar .ysgw-sep{width:1px;height:12px;}
        /* 연세메일로 보내기: 연세 블루 채움 */
        #ysgw-mail-btn{padding:0 16px 0 13px;color:#fff;border:1px solid #002a5c;
          background:linear-gradient(180deg,#0a4a92 0%,#003876 100%);box-shadow:0 1px 2px rgba(0,42,92,.25);}
        #ysgw-mail-btn:hover{background:linear-gradient(180deg,#1158a8 0%,#0a4a92 100%);box-shadow:0 2px 6px rgba(0,56,118,.35);}
        #ysgw-mail-btn .ysgw-sep{background:rgba(255,255,255,.35);}
        /* 일괄 다운로드 + 톱니바퀴(저장 위치 설정): 흰 바탕 연세 블루 테두리 (한 묶음) */
        #ysgw-dl-group{display:inline-flex;align-items:stretch;}
        #ysgw-dl-btn{padding:0 13px 0 12px;color:#003876;background:#fff;border:1px solid #003876;
          border-radius:4px 0 0 4px !important;}
        #ysgw-gear-btn{width:30px;padding:0 !important;color:#003876;background:#fff;border:1px solid #003876;
          border-left:1px solid #c5d3e6;border-radius:0 4px 4px 0 !important;}
        #ysgw-gear-btn:hover{background:#eef3fa;}
        #ysgw-gear-btn svg{transition:transform .3s;}
        #ysgw-gear-btn:hover svg{transform:rotate(60deg);}
        #ysgw-gear-btn.ysgw-set{color:#fff;background:#003876;border-left-color:#003876;}
        #ysgw-gear-btn.ysgw-set:hover{background:#0a4a92;}
        #ysgw-settings{position:fixed;z-index:2147483647;width:440px;background:#fff;border:1px solid #003876;
          border-radius:6px;box-shadow:0 8px 28px rgba(0,42,92,.28);overflow:hidden;box-sizing:border-box;
          font:12px/1.6 NSR,"Noto Sans KR","Malgun Gothic",Dotum,sans-serif;color:#222;text-align:left;}
        #ysgw-settings .ysgw-st-head{display:flex;align-items:center;justify-content:space-between;height:38px;padding:0 10px 0 16px;
          background:linear-gradient(180deg,#0a4a92 0%,#003876 100%);color:#fff;font-size:13px;font-weight:bold;letter-spacing:-0.2px;}
        #ysgw-settings .ysgw-st-x{width:24px;height:24px;border:0;background:transparent;color:rgba(255,255,255,.8);
          font-size:13px;cursor:pointer;border-radius:3px;padding:0;}
        #ysgw-settings .ysgw-st-x:hover{background:rgba(255,255,255,.15);color:#fff;}
        #ysgw-settings .ysgw-st-body{padding:16px 16px 14px;}
        #ysgw-settings .ysgw-st-row{display:flex;align-items:center;gap:10px;}
        #ysgw-settings .ysgw-st-label{font-weight:bold;color:#003876;white-space:nowrap;}
        #ysgw-settings .ysgw-st-path{color:#555;display:flex;align-items:center;gap:5px;flex:1;}
        #ysgw-settings .ysgw-st-base{display:inline-flex;align-items:center;height:24px;padding:0 8px;border-radius:12px;
          background:#e8eef7;color:#003876;font-size:11px;font-weight:bold;white-space:nowrap;cursor:help;}
        #ysgw-settings #ysgw-sub{flex:1;height:28px;border:1px solid #b9c7da;border-radius:3px;padding:0 8px;font:inherit;box-sizing:border-box;}
        #ysgw-settings #ysgw-sub:focus{outline:none;border-color:#003876;box-shadow:0 0 0 2px rgba(0,56,118,.15);}
        #ysgw-settings .ysgw-st-chk{display:flex;align-items:center;gap:6px;margin:12px 0 0;color:#222;cursor:pointer;}
        #ysgw-settings .ysgw-st-chk input{accent-color:#003876;margin:0;width:14px;height:14px;}
        #ysgw-settings .ysgw-st-preview{display:flex;gap:10px;align-items:center;margin-top:12px;padding:8px 12px;
          background:#f2f6fb;border-left:3px solid #003876;border-radius:0 4px 4px 0;color:#555;}
        #ysgw-settings .ysgw-st-preview span{font-size:11px;color:#6b7c93;white-space:nowrap;}
        #ysgw-settings .ysgw-st-preview b{color:#003876;word-break:break-all;}
        #ysgw-settings .ysgw-st-btns{display:flex;justify-content:flex-end;gap:6px;margin-top:14px;}
        #ysgw-settings .ysgw-st-btns button{height:28px;min-width:60px;padding:0 14px;border-radius:4px;cursor:pointer;font:inherit;font-weight:bold;
          border:1px solid #003876;background:#fff;color:#003876;}
        #ysgw-settings .ysgw-st-btns button:hover{background:#eef3fa;}
        #ysgw-settings #ysgw-st-save{background:linear-gradient(180deg,#0a4a92 0%,#003876 100%);color:#fff;}
        #ysgw-settings #ysgw-st-save:hover{background:linear-gradient(180deg,#1158a8 0%,#0a4a92 100%);}
      `;
      document.head.appendChild(st);
    }

    const ICON_MAIL =
      '<svg width="15" height="15" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" ' +
      'stroke-linecap="round" stroke-linejoin="round"><rect x="3" y="5" width="18" height="14" rx="2"/>' +
      '<path d="M3 7l9 6 9-6"/></svg>';
    const ICON_DOWN =
      '<svg width="15" height="15" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" ' +
      'stroke-linecap="round" stroke-linejoin="round"><path d="M12 4v11"/><path d="M7 10l5 5 5-5"/>' +
      '<path d="M4 19h16"/></svg>';

    const ICON_GEAR =
      '<svg width="14" height="14" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" ' +
      'stroke-linecap="round" stroke-linejoin="round"><circle cx="12" cy="12" r="3"/>' +
      '<path d="M19.4 15a1.65 1.65 0 0 0 .33 1.82l.06.06a2 2 0 1 1-2.83 2.83l-.06-.06a1.65 1.65 0 0 0-1.82-.33 ' +
      '1.65 1.65 0 0 0-1 1.51V21a2 2 0 1 1-4 0v-.09a1.65 1.65 0 0 0-1-1.51 1.65 1.65 0 0 0-1.82.33l-.06.06a2 2 0 ' +
      '1 1-2.83-2.83l.06-.06a1.65 1.65 0 0 0 .33-1.82 1.65 1.65 0 0 0-1.51-1H3a2 2 0 1 1 0-4h.09a1.65 1.65 0 0 0 ' +
      '1.51-1 1.65 1.65 0 0 0-.33-1.82l-.06-.06a2 2 0 1 1 2.83-2.83l.06.06a1.65 1.65 0 0 0 1.82.33H9a1.65 1.65 0 0 0 ' +
      '1-1.51V3a2 2 0 1 1 4 0v.09a1.65 1.65 0 0 0 1 1.51 1.65 1.65 0 0 0 1.82-.33l.06-.06a2 2 0 1 1 2.83 2.83l-.06.06' +
      'a1.65 1.65 0 0 0-.33 1.82V9a1.65 1.65 0 0 0 1.51 1H21a2 2 0 1 1 0 4h-.09a1.65 1.65 0 0 0-1.51 1z"/></svg>';

    function mkBtn(id, html, title) {
      const b = document.createElement('button');
      b.type = 'button';
      b.id = id;
      b.title = title;
      b.innerHTML = html;
      return b;
    }

    function addButton() {
      if (!isDocView() || document.getElementById('ysgw-toolbar')) return;
      addStyle();
      const bar = document.createElement('div');
      bar.id = 'ysgw-toolbar';

      const group = document.createElement('div');
      group.id = 'ysgw-dl-group';
      const dl = mkBtn('ysgw-dl-btn', ICON_DOWN + '<span class="ysgw-sep"></span><span>일괄 다운로드</span>',
        '본문 PDF와 첨부파일을 한 번에 내려받습니다');
      const gear = mkBtn('ysgw-gear-btn', ICON_GEAR, '저장 위치 설정');
      group.append(dl, gear);

      const mail = mkBtn('ysgw-mail-btn', ICON_MAIL + '<span class="ysgw-sep"></span><span>연세메일로 보내기</span>',
        '본문 PDF와 첨부파일을 연세메일 쓰기 창에 첨부합니다');
      bar.append(mail, group); // [연세메일로 보내기] [일괄 다운로드][⚙]

      // 문서 탭(기안문서1) 줄의 오른쪽 끝에 배치
      const tabUl = document.getElementById('docDraftTabSubject');
      const tabRow = tabUl && tabUl.closest('.tab_nor');
      if (tabRow) {
        if (getComputedStyle(tabRow).position === 'static') tabRow.style.position = 'relative';
        tabRow.appendChild(bar);
      } else {
        bar.classList.add('ysgw-fixed');
        document.body.appendChild(bar);
      }
      dl.addEventListener('click', () => runDownload(dl));
      gear.addEventListener('click', () => openSettings());
      mail.addEventListener('click', () => run(mail));
      refreshGear();
    }

    // 문서 창은 내용이 늦게 그려지므로 몇 번 재시도
    let tries = 0;
    const iv = setInterval(() => {
      addButton();
      if (document.getElementById('ysgw-toolbar') || ++tries > 30) clearInterval(iv);
    }, 1000);
    return;
  }

  /* ============================================================
   * 2. 연세메일 (mail.yonsei.ac.kr)
   * ============================================================ */
  if (location.origin === MAIL_ORIGIN) {
    const opener = W.opener;
    if (!opener) return; // 그룹웨어에서 연 창에서만 동작 (메시지는 그룹웨어 출처만 받음)

    const page = /\/member\/login/.test(location.pathname)
      ? 'login'
      : /\/mail\/write/.test(location.pathname)
      ? 'write'
      : 'other';

    if (page === 'login') toast('연세메일에 로그인해 주세요.\n로그인하면 공문 제목·파일 첨부가 자동으로 이어집니다.');

    let received = false;

    async function waitFor(sel, ms) {
      const end = Date.now() + ms;
      while (Date.now() < end) {
        const el = document.querySelector(sel);
        if (el) return el;
        await sleep(300);
      }
      return null;
    }

    async function fill(job) {
      const subj = await waitFor('#input-subject', 20000);
      const fileInput = await waitFor('#input-files', 20000);
      if (!subj || !fileInput) throw new Error('메일 쓰기 화면의 제목/첨부 칸을 찾지 못했습니다.');
      await sleep(800); // 화면 초기화(서명 등) 완료 대기

      // 제목 (React 입력칸이라 네이티브 setter + input 이벤트)
      const setter = Object.getOwnPropertyDescriptor(HTMLInputElement.prototype, 'value').set;
      setter.call(subj, job.subject);
      subj.dispatchEvent(new Event('input', { bubbles: true }));
      subj.dispatchEvent(new Event('change', { bubbles: true }));

      // 파일 첨부
      const dt = new DataTransfer();
      for (const f of job.files) dt.items.add(new File([f.buf], f.name, { type: f.type }));
      fileInput.files = dt.files;
      fileInput.dispatchEvent(new Event('change', { bubbles: true }));
      return job.files.length;
    }

    W.addEventListener('message', async (ev) => {
      if (ev.origin !== GW_ORIGIN || !ev.data || ev.data.tag !== TAG) return;
      const d = ev.data;
      if (d.cmd === 'gotoWrite') {
        location.href = MAIL_WRITE_URL;
      } else if (d.cmd === 'error') {
        received = true;
        toast('그룹웨어에서 파일 준비 실패: ' + d.message, 'error');
      } else if (d.cmd === 'payload' && !received) {
        received = true;
        try {
          toast('공문 제목과 파일을 넣는 중…');
          const n = await fill(d.job);
          toast('제목과 파일 ' + n + '개를 넣었습니다.\n받는 사람을 입력하고 내용 확인 후 직접 보내 주세요.', 'ok');
          opener.postMessage({ tag: TAG, cmd: 'done', count: n }, GW_ORIGIN);
        } catch (e) {
          toast('입력 실패: ' + e.message, 'error');
          opener.postMessage({ tag: TAG, cmd: 'fail', message: e.message }, GW_ORIGIN);
        }
      }
    });

    // 그룹웨어 창에 준비 신호를 반복 전송 (그룹웨어 쪽 수집이 끝날 때까지, 최대 5분)
    const started = Date.now();
    (function ping() {
      if (received || opener.closed || Date.now() - started > 300000) return;
      try {
        opener.postMessage({ tag: TAG, cmd: 'ready', page }, GW_ORIGIN);
      } catch (e) {
        return;
      }
      setTimeout(ping, page === 'login' ? 3000 : 1000);
    })();
  }
})();
