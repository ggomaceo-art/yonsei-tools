// ==UserScript==
// @name         연세 결산 도우미
// @namespace    yonsei-settlement-helper
// @version      2.7.0
// @updateURL    https://raw.githubusercontent.com/ggomaceo-art/yonsei-tools/main/settlement-helper.user.js
// @downloadURL  https://raw.githubusercontent.com/ggomaceo-art/yonsei-tools/main/settlement-helper.user.js
// @description  전표통합관리(SAP)에서 전기/후기 결산 전표를 수집 → 엑셀·한글 표지 생성 → 결재문서(G/W) 본문을 순서대로 출력 (+ 법인카드 결산 모드)
// @match        https://yserp.yonsei.ac.kr:8443/sap/bc/webdynpro/sap/zwfi0501*
// @match        https://yserp.yonsei.ac.kr:8443/sap/bc/webdynpro/sap/ZWFI0501*
// @match        https://yserp.yonsei.ac.kr:8443/sap/bc/webdynpro/sap/zwfi0306*
// @match        https://yserp.yonsei.ac.kr:8443/sap/bc/webdynpro/sap/ZWFI0306*
// @match        https://gwgw.yonsei.ac.kr/*
// @match        https://ysgw.yonsei.ac.kr/*
// @require      https://cdn.jsdelivr.net/npm/xlsx@0.18.5/dist/xlsx.full.min.js
// @grant        GM_getValue
// @grant        GM_setValue
// @grant        GM_addValueChangeListener
// @grant        GM_removeValueChangeListener
// @grant        GM_openInTab
// @grant        unsafeWindow
// @run-at       document-start
// ==/UserScript==

(function () {
  'use strict';

  const W = typeof unsafeWindow !== 'undefined' ? unsafeWindow : window;
  const sleep = (ms) => new Promise((r) => setTimeout(r, ms));
  const TYPE_ORDER = ['HR', 'KA', 'KR', 'RE', 'SA', 'DR'];
  const JOB_TTL = 5 * 60 * 1000; // 출력 작업 유효시간(5분)

  /* ================================================================
   *  공통: 출력 작업(job) 신호  — SAP 화면 ↔ 그룹웨어 탭
   * ================================================================ */
  const getJob = () => {
    const j = GM_getValue('ysk_job', null);
    if (!j || j.state !== 'print' || Date.now() - j.ts > JOB_TTL) return null;
    return j;
  };
  const toast = (m) => {
    const show = () => {
      let t = document.getElementById('ysk-toast');
      if (!t) { t = document.createElement('div'); t.id = 'ysk-toast'; t.style.cssText = 'position:fixed;top:10px;left:50%;transform:translateX(-50%);z-index:2147483647;background:#1d4f91;color:#fff;padding:8px 14px;border-radius:6px;font:13px "Malgun Gothic",sans-serif;box-shadow:0 4px 14px rgba(0,0,0,.25)'; document.body.appendChild(t); }
      t.textContent = '연세 결산 도우미: ' + m;
    };
    if (document.body) show(); else document.addEventListener('DOMContentLoaded', show);
  };
  // 진행 단계 기록 → SAP 패널에 실시간 표시(문제 위치 확인용)
  const dbg = (job, step) => {
    try {
      const d = GM_getValue('ysk_dbg', null);
      const steps = d && d.token === job.token ? d.steps : [];
      steps.push(step);
      GM_setValue('ysk_dbg', { token: job.token, steps: steps.slice(-12), ts: Date.now() });
    } catch (e) {}
  };
  const finishJob = (job, how) => {
    const cur = GM_getValue('ysk_job', null);
    if (!cur || cur.token !== job.token) return;
    GM_setValue('ysk_job', Object.assign({}, cur, { state: 'done' }));
    GM_setValue('ysk_done', { token: job.token, idx: job.idx, how, ts: Date.now() });
  };

  /* ================================================================
   *  그룹웨어(gwgw.yonsei.ac.kr) 쪽 자동화
   * ================================================================ */
  if (/^(gwgw|ysgw)\.yonsei\.ac\.kr$/.test(location.host)) {
    const job = getJob();
    if (!job) return;
    const path = location.pathname;
    // 이 탭이 도우미가 연 결재문서 탭인지 확인 (다른 그룹웨어 화면은 건드리지 않음)
    // gwgw → ysgw 로 주소가 바뀌므로, 탭이 바뀌어도 유지되는 window.name 에 표시를 남김
    const mark = 'ysk:' + job.token;
    const where = location.host.split('.')[0] + path.replace(/^.*\//, '/');
    try {
      if (W === W.top && W.name !== mark) {
        const key = new URLSearchParams(location.search).get('approkey');
        const fresh = !job.marked && Date.now() - job.ts < 60000; // 도우미가 방금 연 탭
        if ((key && key === job.approkey) || fresh) {
          W.name = mark;
          GM_setValue('ysk_job', Object.assign({}, job, { marked: true }));
          dbg(job, '탭표시 ' + where);
        }
      }
    } catch (e) { dbg(job, '표시오류 ' + e.message); }
    let topName = '';
    try { topName = W.top.name; } catch (e) {}
    if (topName !== mark) { if (W === W.top) dbg(job, '다른탭 무시 ' + where); return; }
    if (W === W.top) { dbg(job, '열림 ' + where); toast('인쇄 준비 중…'); }

    // ① 인쇄 페이지(docPrintHtml.do) — 숨김 iframe 안에서 열림
    if (/docPrintHtml\.do/i.test(path)) {
      let printedByPage = false;
      let signalled = false;
      const signal = (how) => { if (!signalled) { signalled = true; finishJob(job, how); } };
      const origPrint = W.print.bind(W);
      W.print = function () { printedByPage = true; const r = origPrint(); signal('page-print'); return r; };
      W.addEventListener('afterprint', () => signal('afterprint'));
      // 그룹웨어 인쇄 페이지는 로드 2초 후 스스로 window.print()를 호출함 → 그때 신호를 보냄.
      // 혹시 자동 인쇄가 없을 때만 7초 뒤 직접 인쇄.
      W.addEventListener('load', async () => {
        await sleep(7000);
        if (!printedByPage && !signalled) { origPrint(); signal('script-print'); }
      });
      return;
    }

    // ② 사용자 부서선택 팝업(그리드) — 결재문서 부서를 자동 선택
    const pickDept = async () => {
      const want = (job.gwDept || '').trim();
      for (let i = 0; i < 60; i++) {
        await sleep(300);
        const grid = document.querySelector('#grid');
        if (!grid) continue;
        const tds = [...grid.querySelectorAll('td')].filter((td) => td.textContent.trim());
        if (!tds.length) continue;
        let target = null;
        if (want) {
          target = tds.find((td) => td.textContent.trim() === want) ||
                   tds.find((td) => td.textContent.trim().endsWith(' ' + want)) ||
                   tds.find((td) => td.textContent.trim().includes(want));
        }
        const rows = [...new Set(tds.map((td) => td.closest('tr')))];
        if (!target && rows.length === 1) target = rows[0].children[1] || rows[0].children[0];
        if (!target) { toast('결재 부서를 직접 선택해 주세요 (자동 선택할 부서명: ' + (want || '미지정') + ')'); return; }
        const o = { bubbles: true, cancelable: true, view: W };
        dbg(job, '부서선택 ' + target.textContent.trim());
        target.dispatchEvent(new MouseEvent('click', o));
        target.dispatchEvent(new MouseEvent('dblclick', Object.assign({ detail: 2 }, o)));
        return;
      }
    };

    // ③ 결재문서 보기 화면 — [인쇄] 클릭, 인쇄창은 숨김 iframe으로 받기
    const hookPrintPopup = () => {
      const origOpen = W.open;
      W.open = function (url, name, feat) {
        if (name === 'printPop' || name === 'popApprovalPrint') {
          let f = document.querySelector('iframe[name="' + name + '"]');
          if (!f) {
            f = document.createElement('iframe');
            f.name = name;
            // 인쇄 페이지가 열릴 때마다 부모(결재문서 화면)에서 직접 인쇄 종료를 감지 — 인쇄든 취소든 afterprint 발생
            f.addEventListener('load', () => {
              try {
                const cw = f.contentWindow;
                dbg(job, '인쇄페이지 로드');
                cw.addEventListener('afterprint', () => { dbg(job, '인쇄창 닫힘'); finishJob(job, 'afterprint-parent'); });
                const op = cw.print.bind(cw);
                cw.print = function () { const r = op(); finishJob(job, 'print-parent'); return r; };
              } catch (e) {}
            });
            f.style.cssText = 'position:fixed;left:-10000px;top:0;width:900px;height:1200px;border:0;';
            document.body.appendChild(f);
          }
          if (url) f.src = url;
          dbg(job, '인쇄창(숨김) 생성 ' + name);
          return f.contentWindow;
        }
        return origOpen.apply(this, arguments);
      };
    };
    const clickPrint = async () => {
      for (let i = 0; i < 80; i++) {
        await sleep(300);
        const btn = [...document.querySelectorAll('input,button')].find((b) => (b.value || b.textContent || '').trim() === '인쇄');
        if (!btn || document.readyState !== 'complete') continue;
        await sleep(1200); // 본문 렌더링 대기
        dbg(job, '[인쇄] 클릭');
        btn.click();
        await sleep(600);
        const layer = document.querySelector('.layer_print');
        if (layer && layer.offsetParent !== null) {
          const basic = [...layer.querySelectorAll('input,a,button,li,span')].find((x) => (x.value || x.textContent || '').trim() === '기본인쇄');
          if (basic) basic.click();
        }
        return;
      }
      toast('[인쇄] 버튼을 찾지 못했습니다. 직접 인쇄해 주세요.');
    };

    const start = () => {
      if (document.querySelector('#grid') || /outProcess\.do/i.test(path)) pickDept();
      if (/docCommonDraftView\.do/i.test(path) && W === W.top) { hookPrintPopup(); clickPrint(); }
    };
    if (document.readyState === 'loading') document.addEventListener('DOMContentLoaded', start); else start();
    return;
  }

  /* ================================================================
   *  SAP 전표통합관리(zwfi0501) 쪽
   * ================================================================ */
  const CARD_PAGE = /zwfi0306/i.test(location.pathname); // 법인카드 사용내역(반려 내역 확인) 화면
  if (!/zwfi0501/i.test(location.pathname) && !CARD_PAGE) return;

  // ---------- WebDynpro 화면 조작 ----------
  const lsKey = (el, k) => {
    const s = (el && el.getAttribute('lsdata')) || '';
    const m = s.match(new RegExp('[{,]' + k + ':(\\d+)'));
    return m ? +m[1] : null;
  };
  const byLabel = (txt) => {
    const l = [...document.querySelectorAll('label')].find((x) => x.textContent.replace(/[:\s]/g, '') === txt);
    return l ? document.getElementById(l.htmlFor) : null;
  };
  const dateInputs = () => {
    const from = byLabel('전기일');
    let to = byLabel('~');
    if (!to && from) { const all = [...document.querySelectorAll('input')]; to = all[all.indexOf(from) + 1]; }
    return [from, to];
  };
  const setVal = (el, v) => {
    if (!el) throw new Error('입력칸을 찾지 못했습니다');
    el.focus();
    el.value = v;
    el.dispatchEvent(new Event('input', { bubbles: true }));
    el.dispatchEvent(new Event('change', { bubbles: true }));
    el.blur();
  };
  const wdButton = (txt) => [...document.querySelectorAll('[ct=B]')].find((b) => b.textContent.trim() === txt && b.offsetParent !== null);
  const table = () => [...document.querySelectorAll('table[ct=ST]')].find((t) => t.textContent.includes('결재문서번호'));
  const headers = (t) => [...t.querySelectorAll('[role=columnheader]')].map((h) => h.textContent.trim()).filter(Boolean);
  const dataRows = (t) => [...t.querySelectorAll('tr[rr]')];
  const rowCells = (tr) => {
    const c = [...tr.children];
    return c[0] && !c[0].hasAttribute('data-sap-ls-style') ? c.slice(1) : c;
  };
  const popupOk = () => [...document.querySelectorAll('[ct=B],[role=button],button')]
    .find((b) => b.textContent.trim() === '확인' && b.offsetParent !== null && !b.closest('table[ct=ST]'));
  const popupText = () => {
    const ok = popupOk();
    if (!ok) return '';
    let p = ok;
    for (let i = 0; i < 8 && p; i++) { p = p.parentElement; if (p && p.textContent.trim().length > 5) break; }
    return p ? p.textContent.trim() : '';
  };
  const signature = () => {
    const t = table();
    return t ? (t.getAttribute('lsdata') || '') + '|' + dataRows(t).map((r) => r.textContent).join('§') : '';
  };

  async function runQueryOnce({ dept, year, from, to, type, no }) {
    let ok = popupOk(); if (ok) { ok.click(); await sleep(600); }
    const before = signature();
    setVal(byLabel('부서'), dept);
    setVal(byLabel('회계연도'), String(year));
    setVal(byLabel('전표유형'), type || '');
    setVal(byLabel('전표번호'), no || '');
    const [f, t] = dateInputs();
    setVal(f, from); setVal(t, to);
    await sleep(300);
    const btn = wdButton('조회');
    if (!btn) throw new Error('[조회] 버튼을 찾지 못했습니다');
    btn.click();
    const t0 = Date.now();
    let empty = false;
    while (Date.now() - t0 < 6000) {
      await sleep(250);
      if (popupOk()) { empty = /없/.test(popupText()); break; }
      if (signature() !== before) break;
    }
    // 화면이 안정될 때까지
    let s1 = signature();
    for (let i = 0; i < 10; i++) { await sleep(300); const s2 = signature(); if (s2 === s1) break; s1 = s2; }
    ok = popupOk();
    if (ok) { empty = empty || /없/.test(popupText()); ok.click(); await sleep(600); }
    const tb = table();
    const total = empty ? 0 : (lsKey(tb, 2) || 0);
    const visible = lsKey(tb, 5) || 16;
    const changed = signature() !== before;
    return { empty, total, visible, changed, overflow: !empty && total > visible };
  }
  // 조회 결과가 요청한 기간·유형과 맞는지 확인하고, 아니면 다시 조회
  async function runQuery(q, log) {
    for (let attempt = 1; attempt <= 4; attempt++) {
      const res = await runQueryOnce(q);
      if (res.empty) return res;
      const rows = readRows();
      // 해당 기간 전표가 없으면 팝업 없이 빈 표만 나오는 경우가 있음 → 빈 결과로 처리
      if (!rows.length && !res.total && (res.changed || attempt >= 2)) return Object.assign(res, { empty: true });
      if (rows.length && rows.every((r) => r.date >= q.from && r.date <= q.to && (!q.type || r.type === q.type) && (!q.no || r.no === q.no))) return res;
      if (log) log(`조회 결과 재확인 중… (${attempt}회)`);
      await sleep(1500);
    }
    throw new Error(`조회 결과가 갱신되지 않습니다 (${q.from}~${q.to}). 화면을 새로고침한 뒤 다시 시도해 주세요.`);
  }

  function readRows() {
    const t = table(); if (!t) return [];
    const H = headers(t);
    const ix = (name) => H.findIndex((h) => h.replace(/\s/g, '') === name.replace(/\s/g, ''));
    const I = { y: ix('회계연도'), ty: ix('전표유형'), d: ix('전기일'), no: ix('전표번호'), amt: ix('전표금액'),
                memo: ix('전표적요'), st: ix('전표상태'), doc: ix('결재문서번호'), gw: ix('G/W'), rej: ix('재무팀반려사유') };
    return dataRows(t).map((tr) => {
      const c = rowCells(tr); const v = (k) => (I[k] >= 0 && c[I[k]] ? c[I[k]].textContent.trim() : '');
      return { tr, gwCell: I.gw >= 0 ? c[I.gw] : null, year: v('y'), type: v('ty'), date: v('d'), no: v('no'),
               amount: v('amt'), memo: v('memo'), status: v('st'), docNo: v('doc'), reject: v('rej') };
    }).filter((r) => /^\d{6,}$/.test(r.no));
  }

  // G/W 버튼 → window.open 가로채서 결재문서 URL만 확보(창은 열지 않음)
  let capturing = null;
  let sink = null; // 기다리는 문서가 없을 때 들어온(늦게 도착한) 창 열기 요청을 모아 버리는 곳
  const fakeWin = () => ({ closed: true, focus() {}, close() {}, blur() {} });
  const origOpen = W.open;
  W.open = function (url) {
    if (capturing) { const c = capturing; capturing = null; c(String(url)); return fakeWin(); }
    if (sink) { sink.push(String(url)); return fakeWin(); }
    return origOpen.apply(this, arguments);
  };
  // ms 동안 들어오는 창 열기 요청을 열지 않고 모아서 돌려줌
  const drainOpens = async (ms) => { const mine = []; sink = mine; await sleep(ms); if (sink === mine) sink = null; return mine; };
  async function captureGW(no) {
    for (let attempt = 1; attempt <= 3; attempt++) {
      const r = readRows().find((x) => x.no === no);
      const btn = r && r.gwCell && r.gwCell.querySelector('[ct=B]');
      if (!btn) return null;
      const p = new Promise((res) => { capturing = res; setTimeout(() => { if (capturing === res) { capturing = null; res(null); } }, 5000); });
      btn.click();
      const url = await p;
      await sleep(1500); // 서버 왕복이 끝날 때까지
      const ok = popupOk(); if (ok) { ok.click(); await sleep(600); }
      if (url) return new URL(url, location.href).href;
    }
    return null;
  }

  // ---------- 기간 계산 ----------
  const pad = (n) => String(n).padStart(2, '0');
  const fmt = (d) => `${d.getFullYear()}.${pad(d.getMonth() + 1)}.${pad(d.getDate())}`;
  const period = (year, half) => half === 'H2'
    ? { from: new Date(year, 8, 1), to: new Date(year + 1, 2, 0) }   // 09.01 ~ 익년 02.말일
    : { from: new Date(year, 2, 1), to: new Date(year, 8, 0) };      // 03.01 ~ 08.31
  const months = (from, to) => {
    const out = []; let d = new Date(from);
    while (d <= to) { const e = new Date(d.getFullYear(), d.getMonth() + 1, 0); out.push([new Date(d), e > to ? new Date(to) : e]); d = new Date(d.getFullYear(), d.getMonth() + 1, 1); }
    return out;
  };

  // ---------- 수집 ----------
  async function collect(cfg, log) {
    const { from, to } = period(cfg.year, cfg.half);
    const map = new Map(); const warn = [];
    let rejected = 0; let q = 0;

    const harvest = async () => {
      for (const r of readRows()) {
        if (r.reject) { rejected++; continue; }
        if (map.has(r.no)) continue;
        map.set(r.no, { year: r.year, type: r.type, date: r.date, no: r.no, amount: r.amount, memo: r.memo, status: r.status, docNo: r.docNo, url: null });
      }
      // 결재문서별 G/W 링크 확보
      for (const r of readRows()) {
        const item = map.get(r.no);
        if (!item || item.url || !r.gwCell || !r.gwCell.querySelector('[ct=B]')) continue;
        const same = item.docNo && [...map.values()].find((x) => x.docNo === item.docNo && x.url);
        if (same) { item.url = same.url; continue; }
        log(`G/W 링크 확보 중… ${item.docNo || item.no}`);
        item.url = await captureGW(r.no);
      }
    };

    const walk = async (a, b, type) => {
      q++; log(`조회 ${q}: ${fmt(a)} ~ ${fmt(b)}${type ? ' [' + type + ']' : ''}`);
      const res = await runQuery({ dept: cfg.dept, year: cfg.year, from: fmt(a), to: fmt(b), type }, log);
      if (res.empty) return;
      if (!res.overflow) { await harvest(); return; }
      const days = Math.round((b - a) / 86400000);
      if (days >= 1) {
        const mid = new Date(a.getFullYear(), a.getMonth(), a.getDate() + Math.floor(days / 2));
        await walk(a, mid, type);
        await walk(new Date(mid.getFullYear(), mid.getMonth(), mid.getDate() + 1), b, type);
      } else if (!type) {
        for (const ty of TYPE_ORDER) await walk(a, b, ty);
      } else {
        warn.push(`${fmt(a)} ${type} 전표가 한 화면(${res.visible - 1}건)을 넘습니다 — 일부 누락 가능`);
        await harvest();
      }
    };
    for (const [a, b] of months(from, to)) await walk(a, b, '');

    const rank = (t) => { const i = TYPE_ORDER.indexOf(t); return i < 0 ? 99 : i; };
    const rows = [...map.values()].sort((x, y) => rank(x.type) - rank(y.type) || (+x.no) - (+y.no));
    return { rows, rejected, warn, queries: q };
  }

  // ---------- 엑셀 ----------
  const num = (s) => +String(s).replace(/[^\d.-]/g, '') || 0;
  // 일반 회계전표 리스트: 법인카드 리스트와 같은 서식(A4 가로·폭 맞춤·머리글 반복), 총계 없음
  function makeXlsx(rows) {
    const H = ['회계연도', '전표유형', '전기일', '전표번호', '전표금액', '전표적요', '결재문서번호'];
    const W = [8.5, 8.5, 10.5, 12, 12, 66, 20]; // 합계 약 138자 ≒ A4 가로 인쇄폭
    return makeTableXlsx(H, W, rows.map((r) => [['id', r.year], ['c', r.type], ['c', r.date], ['id', r.no], ['amt', num(r.amount)], ['t', r.memo], ['t', r.docNo]]));
  }

  // ---------- 한글 표지(hwpx) ----------
  // 양식 파일을 압축 해제한 상태로 내장 → 외부 라이브러리 없이 바로(동기) 생성
  const COVER_FILES = [["mimetype", "YXBwbGljYXRpb24vaHdwK3ppcA=="], ["version.xml", "PD94bWwgdmVyc2lvbj0iMS4wIiBlbmNvZGluZz0iVVRGLTgiIHN0YW5kYWxvbmU9InllcyIgPz48aHY6SENGVmVyc2lvbiB4bWxuczpodj0iaHR0cDovL3d3dy5oYW5jb20uY28ua3IvaHdwbWwvMjAxMS92ZXJzaW9uIiB0YWdldEFwcGxpY2F0aW9uPSJXT1JEUFJPQ0VTU09SIiBtYWpvcj0iNSIgbWlub3I9IjEiIG1pY3JvPSIxIiBidWlsZE51bWJlcj0iMCIgb3M9IjEiIHhtbFZlcnNpb249IjEuNSIgYXBwbGljYXRpb249IkhhbmNvbSBPZmZpY2UgSGFuZ3VsIiBhcHBWZXJzaW9uPSIxMiwgMCwgMCwgNDY0NSBXSU4zMkxFV2luZG93c18xMCIvPg=="], ["Contents/header.xml", "PD94bWwgdmVyc2lvbj0iMS4wIiBlbmNvZGluZz0iVVRGLTgiIHN0YW5kYWxvbmU9InllcyIgPz48aGg6aGVhZCB4bWxuczpoYT0iaHR0cDovL3d3dy5oYW5jb20uY28ua3IvaHdwbWwvMjAxMS9hcHAiIHhtbG5zOmhwPSJodHRwOi8vd3d3LmhhbmNvbS5jby5rci9od3BtbC8yMDExL3BhcmFncmFwaCIgeG1sbnM6aHAxMD0iaHR0cDovL3d3dy5oYW5jb20uY28ua3IvaHdwbWwvMjAxNi9wYXJhZ3JhcGgiIHhtbG5zOmhzPSJodHRwOi8vd3d3LmhhbmNvbS5jby5rci9od3BtbC8yMDExL3NlY3Rpb24iIHhtbG5zOmhjPSJodHRwOi8vd3d3LmhhbmNvbS5jby5rci9od3BtbC8yMDExL2NvcmUiIHhtbG5zOmhoPSJodHRwOi8vd3d3LmhhbmNvbS5jby5rci9od3BtbC8yMDExL2hlYWQiIHhtbG5zOmhocz0iaHR0cDovL3d3dy5oYW5jb20uY28ua3IvaHdwbWwvMjAxMS9oaXN0b3J5IiB4bWxuczpobT0iaHR0cDovL3d3dy5oYW5jb20uY28ua3IvaHdwbWwvMjAxMS9tYXN0ZXItcGFnZSIgeG1sbnM6aHBmPSJodHRwOi8vd3d3LmhhbmNvbS5jby5rci9zY2hlbWEvMjAxMS9ocGYiIHhtbG5zOmRjPSJodHRwOi8vcHVybC5vcmcvZGMvZWxlbWVudHMvMS4xLyIgeG1sbnM6b3BmPSJodHRwOi8vd3d3LmlkcGYub3JnLzIwMDcvb3BmLyIgeG1sbnM6b294bWxjaGFydD0iaHR0cDovL3d3dy5oYW5jb20uY28ua3IvaHdwbWwvMjAxNi9vb3htbGNoYXJ0IiB4bWxuczpod3B1bml0Y2hhcj0iaHR0cDovL3d3dy5oYW5jb20uY28ua3IvaHdwbWwvMjAxNi9Id3BVbml0Q2hhciIgeG1sbnM6ZXB1Yj0iaHR0cDovL3d3dy5pZHBmLm9yZy8yMDA3L29wcyIgeG1sbnM6Y29uZmlnPSJ1cm46b2FzaXM6bmFtZXM6dGM6b3BlbmRvY3VtZW50OnhtbG5zOmNvbmZpZzoxLjAiIHZlcnNpb249IjEuNSIgc2VjQ250PSIxIj48aGg6YmVnaW5OdW0gcGFnZT0iMSIgZm9vdG5vdGU9IjEiIGVuZG5vdGU9IjEiIHBpYz0iMSIgdGJsPSIxIiBlcXVhdGlvbj0iMSIvPjxoaDpyZWZMaXN0PjxoaDpmb250ZmFjZXMgaXRlbUNudD0iNyI+PGhoOmZvbnRmYWNlIGxhbmc9IkhBTkdVTCIgZm9udENudD0iNyI+PGhoOmZvbnQgaWQ9IjAiIGZhY2U9IuunkeydgCDqs6DrlJUiIHR5cGU9IlRURiIgaXNFbWJlZGRlZD0iMCI+PGhoOnR5cGVJbmZvIGZhbWlseVR5cGU9IkZDQVRfR09USElDIiB3ZWlnaHQ9IjUiIHByb3BvcnRpb249IjMiIGNvbnRyYXN0PSIyIiBzdHJva2VWYXJpYXRpb249IjAiIGFybVN0eWxlPSIwIiBsZXR0ZXJmb3JtPSIyIiBtaWRsaW5lPSIwIiB4SGVpZ2h0PSI0Ii8+PC9oaDpmb250PjxoaDpmb250IGlkPSIxIiBmYWNlPSLtlajstIjroazrj4vsm4AiIHR5cGU9IlRURiIgaXNFbWJlZGRlZD0iMCI+PGhoOnR5cGVJbmZvIGZhbWlseVR5cGU9IkZDQVRfR09USElDIiB3ZWlnaHQ9IjYiIHByb3BvcnRpb249IjQiIGNvbnRyYXN0PSIwIiBzdHJva2VWYXJpYXRpb249IjEiIGFybVN0eWxlPSIxIiBsZXR0ZXJmb3JtPSIxIiBtaWRsaW5lPSIxIiB4SGVpZ2h0PSIxIi8+PC9oaDpmb250PjxoaDpmb250IGlkPSIyIiBmYWNlPSLtlajstIjroazrsJTtg5UiIHR5cGU9IlRURiIgaXNFbWJlZGRlZD0iMCI+PGhoOnR5cGVJbmZvIGZhbWlseVR5cGU9IkZDQVRfR09USElDIiB3ZWlnaHQ9IjYiIHByb3BvcnRpb249IjQiIGNvbnRyYXN0PSIwIiBzdHJva2VWYXJpYXRpb249IjEiIGFybVN0eWxlPSIxIiBsZXR0ZXJmb3JtPSIxIiBtaWRsaW5lPSIxIiB4SGVpZ2h0PSIxIi8+PC9oaDpmb250PjxoaDpmb250IGlkPSIzIiBmYWNlPSLsl7DshLjshozsoJzrqqnssrQiIHR5cGU9IlRURiIgaXNFbWJlZGRlZD0iMCI+PGhoOnN1YnN0Rm9udCBmYWNlPSLtlZzsu7TrsJTtg5UiIHR5cGU9IlRURiIgaXNFbWJlZGRlZD0iMCIgYmluYXJ5SXRlbUlEUmVmPSIiLz48aGg6dHlwZUluZm8gZmFtaWx5VHlwZT0iRkNBVF9HT1RISUMiIHdlaWdodD0iNSIgcHJvcG9ydGlvbj0iNCIgY29udHJhc3Q9IjAiIHN0cm9rZVZhcmlhdGlvbj0iMSIgYXJtU3R5bGU9IjEiIGxldHRlcmZvcm09IjEiIG1pZGxpbmU9IjEiIHhIZWlnaHQ9IjEiLz48L2hoOmZvbnQ+PGhoOmZvbnQgaWQ9IjQiIGZhY2U9Ii3snKTrqoXsobAxNDAiIHR5cGU9IlRURiIgaXNFbWJlZGRlZD0iMCI+PGhoOnN1YnN0Rm9udCBmYWNlPSLtlZzsu7TrsJTtg5UiIHR5cGU9IlRURiIgaXNFbWJlZGRlZD0iMCIgYmluYXJ5SXRlbUlEUmVmPSIiLz48aGg6dHlwZUluZm8gZmFtaWx5VHlwZT0iRkNBVF9HT1RISUMiIHdlaWdodD0iNSIgcHJvcG9ydGlvbj0iNCIgY29udHJhc3Q9IjAiIHN0cm9rZVZhcmlhdGlvbj0iMSIgYXJtU3R5bGU9IjEiIGxldHRlcmZvcm09IjEiIG1pZGxpbmU9IjEiIHhIZWlnaHQ9IjEiLz48L2hoOmZvbnQ+PGhoOmZvbnQgaWQ9IjUiIGZhY2U9Ii3snKTqs6DrlJUxNDAiIHR5cGU9IlRURiIgaXNFbWJlZGRlZD0iMCI+PGhoOnN1YnN0Rm9udCBmYWNlPSLtlZzsu7TrsJTtg5UiIHR5cGU9IlRURiIgaXNFbWJlZGRlZD0iMCIgYmluYXJ5SXRlbUlEUmVmPSIiLz48aGg6dHlwZUluZm8gZmFtaWx5VHlwZT0iRkNBVF9HT1RISUMiIHdlaWdodD0iNSIgcHJvcG9ydGlvbj0iNCIgY29udHJhc3Q9IjAiIHN0cm9rZVZhcmlhdGlvbj0iMSIgYXJtU3R5bGU9IjEiIGxldHRlcmZvcm09IjEiIG1pZGxpbmU9IjEiIHhIZWlnaHQ9IjEiLz48L2hoOmZvbnQ+PGhoOmZvbnQgaWQ9IjYiIGZhY2U9Ii3snKTrqoXsobAxMzAiIHR5cGU9IlRURiIgaXNFbWJlZGRlZD0iMCI+PGhoOnN1YnN0Rm9udCBmYWNlPSLtlZzsu7TrsJTtg5UiIHR5cGU9IlRURiIgaXNFbWJlZGRlZD0iMCIgYmluYXJ5SXRlbUlEUmVmPSIiLz48aGg6dHlwZUluZm8gZmFtaWx5VHlwZT0iRkNBVF9HT1RISUMiIHdlaWdodD0iNSIgcHJvcG9ydGlvbj0iNCIgY29udHJhc3Q9IjAiIHN0cm9rZVZhcmlhdGlvbj0iMSIgYXJtU3R5bGU9IjEiIGxldHRlcmZvcm09IjEiIG1pZGxpbmU9IjEiIHhIZWlnaHQ9IjEiLz48L2hoOmZvbnQ+PC9oaDpmb250ZmFjZT48aGg6Zm9udGZhY2UgbGFuZz0iTEFUSU4iIGZvbnRDbnQ9IjciPjxoaDpmb250IGlkPSIwIiBmYWNlPSLrp5HsnYAg6rOg65SVIiB0eXBlPSJUVEYiIGlzRW1iZWRkZWQ9IjAiPjxoaDp0eXBlSW5mbyBmYW1pbHlUeXBlPSJGQ0FUX0dPVEhJQyIgd2VpZ2h0PSI1IiBwcm9wb3J0aW9uPSIzIiBjb250cmFzdD0iMiIgc3Ryb2tlVmFyaWF0aW9uPSIwIiBhcm1TdHlsZT0iMCIgbGV0dGVyZm9ybT0iMiIgbWlkbGluZT0iMCIgeEhlaWdodD0iNCIvPjwvaGg6Zm9udD48aGg6Zm9udCBpZD0iMSIgZmFjZT0i7ZWo7LSI66Gs64+L7JuAIiB0eXBlPSJUVEYiIGlzRW1iZWRkZWQ9IjAiPjxoaDp0eXBlSW5mbyBmYW1pbHlUeXBlPSJGQ0FUX0dPVEhJQyIgd2VpZ2h0PSI2IiBwcm9wb3J0aW9uPSI0IiBjb250cmFzdD0iMCIgc3Ryb2tlVmFyaWF0aW9uPSIxIiBhcm1TdHlsZT0iMSIgbGV0dGVyZm9ybT0iMSIgbWlkbGluZT0iMSIgeEhlaWdodD0iMSIvPjwvaGg6Zm9udD48aGg6Zm9udCBpZD0iMiIgZmFjZT0i7ZWo7LSI66Gs67CU7YOVIiB0eXBlPSJUVEYiIGlzRW1iZWRkZWQ9IjAiPjxoaDp0eXBlSW5mbyBmYW1pbHlUeXBlPSJGQ0FUX0dPVEhJQyIgd2VpZ2h0PSI2IiBwcm9wb3J0aW9uPSI0IiBjb250cmFzdD0iMCIgc3Ryb2tlVmFyaWF0aW9uPSIxIiBhcm1TdHlsZT0iMSIgbGV0dGVyZm9ybT0iMSIgbWlkbGluZT0iMSIgeEhlaWdodD0iMSIvPjwvaGg6Zm9udD48aGg6Zm9udCBpZD0iMyIgZmFjZT0i7Jew7IS47IaM7KCc66qp7LK0IiB0eXBlPSJUVEYiIGlzRW1iZWRkZWQ9IjAiPjxoaDpzdWJzdEZvbnQgZmFjZT0i7ZWc7Lu067CU7YOVIiB0eXBlPSJUVEYiIGlzRW1iZWRkZWQ9IjAiIGJpbmFyeUl0ZW1JRFJlZj0iIi8+PGhoOnR5cGVJbmZvIGZhbWlseVR5cGU9IkZDQVRfR09USElDIiB3ZWlnaHQ9IjUiIHByb3BvcnRpb249IjQiIGNvbnRyYXN0PSIwIiBzdHJva2VWYXJpYXRpb249IjEiIGFybVN0eWxlPSIxIiBsZXR0ZXJmb3JtPSIxIiBtaWRsaW5lPSIxIiB4SGVpZ2h0PSIxIi8+PC9oaDpmb250PjxoaDpmb250IGlkPSI0IiBmYWNlPSIt7Jyk66qF7KGwMTQwIiB0eXBlPSJUVEYiIGlzRW1iZWRkZWQ9IjAiPjxoaDpzdWJzdEZvbnQgZmFjZT0i7ZWc7Lu067CU7YOVIiB0eXBlPSJUVEYiIGlzRW1iZWRkZWQ9IjAiIGJpbmFyeUl0ZW1JRFJlZj0iIi8+PGhoOnR5cGVJbmZvIGZhbWlseVR5cGU9IkZDQVRfR09USElDIiB3ZWlnaHQ9IjUiIHByb3BvcnRpb249IjQiIGNvbnRyYXN0PSIwIiBzdHJva2VWYXJpYXRpb249IjEiIGFybVN0eWxlPSIxIiBsZXR0ZXJmb3JtPSIxIiBtaWRsaW5lPSIxIiB4SGVpZ2h0PSIxIi8+PC9oaDpmb250PjxoaDpmb250IGlkPSI1IiBmYWNlPSIt7Jyk6rOg65SVMTQwIiB0eXBlPSJUVEYiIGlzRW1iZWRkZWQ9IjAiPjxoaDpzdWJzdEZvbnQgZmFjZT0i7ZWc7Lu067CU7YOVIiB0eXBlPSJUVEYiIGlzRW1iZWRkZWQ9IjAiIGJpbmFyeUl0ZW1JRFJlZj0iIi8+PGhoOnR5cGVJbmZvIGZhbWlseVR5cGU9IkZDQVRfR09USElDIiB3ZWlnaHQ9IjUiIHByb3BvcnRpb249IjQiIGNvbnRyYXN0PSIwIiBzdHJva2VWYXJpYXRpb249IjEiIGFybVN0eWxlPSIxIiBsZXR0ZXJmb3JtPSIxIiBtaWRsaW5lPSIxIiB4SGVpZ2h0PSIxIi8+PC9oaDpmb250PjxoaDpmb250IGlkPSI2IiBmYWNlPSIt7Jyk66qF7KGwMTMwIiB0eXBlPSJUVEYiIGlzRW1iZWRkZWQ9IjAiPjxoaDpzdWJzdEZvbnQgZmFjZT0i7ZWc7Lu067CU7YOVIiB0eXBlPSJUVEYiIGlzRW1iZWRkZWQ9IjAiIGJpbmFyeUl0ZW1JRFJlZj0iIi8+PGhoOnR5cGVJbmZvIGZhbWlseVR5cGU9IkZDQVRfR09USElDIiB3ZWlnaHQ9IjUiIHByb3BvcnRpb249IjQiIGNvbnRyYXN0PSIwIiBzdHJva2VWYXJpYXRpb249IjEiIGFybVN0eWxlPSIxIiBsZXR0ZXJmb3JtPSIxIiBtaWRsaW5lPSIxIiB4SGVpZ2h0PSIxIi8+PC9oaDpmb250PjwvaGg6Zm9udGZhY2U+PGhoOmZvbnRmYWNlIGxhbmc9IkhBTkpBIiBmb250Q250PSI3Ij48aGg6Zm9udCBpZD0iMCIgZmFjZT0i66eR7J2AIOqzoOuUlSIgdHlwZT0iVFRGIiBpc0VtYmVkZGVkPSIwIj48aGg6dHlwZUluZm8gZmFtaWx5VHlwZT0iRkNBVF9HT1RISUMiIHdlaWdodD0iNSIgcHJvcG9ydGlvbj0iMyIgY29udHJhc3Q9IjIiIHN0cm9rZVZhcmlhdGlvbj0iMCIgYXJtU3R5bGU9IjAiIGxldHRlcmZvcm09IjIiIG1pZGxpbmU9IjAiIHhIZWlnaHQ9IjQiLz48L2hoOmZvbnQ+PGhoOmZvbnQgaWQ9IjEiIGZhY2U9Iu2VqOy0iOuhrOuPi+ybgCIgdHlwZT0iVFRGIiBpc0VtYmVkZGVkPSIwIj48aGg6dHlwZUluZm8gZmFtaWx5VHlwZT0iRkNBVF9HT1RISUMiIHdlaWdodD0iNiIgcHJvcG9ydGlvbj0iNCIgY29udHJhc3Q9IjAiIHN0cm9rZVZhcmlhdGlvbj0iMSIgYXJtU3R5bGU9IjEiIGxldHRlcmZvcm09IjEiIG1pZGxpbmU9IjEiIHhIZWlnaHQ9IjEiLz48L2hoOmZvbnQ+PGhoOmZvbnQgaWQ9IjIiIGZhY2U9Iu2VqOy0iOuhrOuwlO2DlSIgdHlwZT0iVFRGIiBpc0VtYmVkZGVkPSIwIj48aGg6dHlwZUluZm8gZmFtaWx5VHlwZT0iRkNBVF9HT1RISUMiIHdlaWdodD0iNiIgcHJvcG9ydGlvbj0iNCIgY29udHJhc3Q9IjAiIHN0cm9rZVZhcmlhdGlvbj0iMSIgYXJtU3R5bGU9IjEiIGxldHRlcmZvcm09IjEiIG1pZGxpbmU9IjEiIHhIZWlnaHQ9IjEiLz48L2hoOmZvbnQ+PGhoOmZvbnQgaWQ9IjMiIGZhY2U9IuyXsOyEuOyGjOygnOuqqeyytCIgdHlwZT0iVFRGIiBpc0VtYmVkZGVkPSIwIj48aGg6c3Vic3RGb250IGZhY2U9Iu2VqOy0iOuhrOuwlO2DlSIgdHlwZT0iVFRGIiBpc0VtYmVkZGVkPSIwIiBiaW5hcnlJdGVtSURSZWY9IiIvPjxoaDp0eXBlSW5mbyBmYW1pbHlUeXBlPSJGQ0FUX0dPVEhJQyIgd2VpZ2h0PSI1IiBwcm9wb3J0aW9uPSI0IiBjb250cmFzdD0iMCIgc3Ryb2tlVmFyaWF0aW9uPSIxIiBhcm1TdHlsZT0iMSIgbGV0dGVyZm9ybT0iMSIgbWlkbGluZT0iMSIgeEhlaWdodD0iMSIvPjwvaGg6Zm9udD48aGg6Zm9udCBpZD0iNCIgZmFjZT0iLeycpOuqheyhsDE0MCIgdHlwZT0iVFRGIiBpc0VtYmVkZGVkPSIwIj48aGg6c3Vic3RGb250IGZhY2U9Iu2VnOy7tOuwlO2DlSIgdHlwZT0iVFRGIiBpc0VtYmVkZGVkPSIwIiBiaW5hcnlJdGVtSURSZWY9IiIvPjxoaDp0eXBlSW5mbyBmYW1pbHlUeXBlPSJGQ0FUX0dPVEhJQyIgd2VpZ2h0PSI1IiBwcm9wb3J0aW9uPSI0IiBjb250cmFzdD0iMCIgc3Ryb2tlVmFyaWF0aW9uPSIxIiBhcm1TdHlsZT0iMSIgbGV0dGVyZm9ybT0iMSIgbWlkbGluZT0iMSIgeEhlaWdodD0iMSIvPjwvaGg6Zm9udD48aGg6Zm9udCBpZD0iNSIgZmFjZT0iLeycpOqzoOuUlTE0MCIgdHlwZT0iVFRGIiBpc0VtYmVkZGVkPSIwIj48aGg6c3Vic3RGb250IGZhY2U9Iu2VnOy7tOuwlO2DlSIgdHlwZT0iVFRGIiBpc0VtYmVkZGVkPSIwIiBiaW5hcnlJdGVtSURSZWY9IiIvPjxoaDp0eXBlSW5mbyBmYW1pbHlUeXBlPSJGQ0FUX0dPVEhJQyIgd2VpZ2h0PSI1IiBwcm9wb3J0aW9uPSI0IiBjb250cmFzdD0iMCIgc3Ryb2tlVmFyaWF0aW9uPSIxIiBhcm1TdHlsZT0iMSIgbGV0dGVyZm9ybT0iMSIgbWlkbGluZT0iMSIgeEhlaWdodD0iMSIvPjwvaGg6Zm9udD48aGg6Zm9udCBpZD0iNiIgZmFjZT0iLeycpOuqheyhsDEzMCIgdHlwZT0iVFRGIiBpc0VtYmVkZGVkPSIwIj48aGg6c3Vic3RGb250IGZhY2U9Iu2VnOy7tOuwlO2DlSIgdHlwZT0iVFRGIiBpc0VtYmVkZGVkPSIwIiBiaW5hcnlJdGVtSURSZWY9IiIvPjxoaDp0eXBlSW5mbyBmYW1pbHlUeXBlPSJGQ0FUX0dPVEhJQyIgd2VpZ2h0PSI1IiBwcm9wb3J0aW9uPSI0IiBjb250cmFzdD0iMCIgc3Ryb2tlVmFyaWF0aW9uPSIxIiBhcm1TdHlsZT0iMSIgbGV0dGVyZm9ybT0iMSIgbWlkbGluZT0iMSIgeEhlaWdodD0iMSIvPjwvaGg6Zm9udD48L2hoOmZvbnRmYWNlPjxoaDpmb250ZmFjZSBsYW5nPSJKQVBBTkVTRSIgZm9udENudD0iNyI+PGhoOmZvbnQgaWQ9IjAiIGZhY2U9IuunkeydgCDqs6DrlJUiIHR5cGU9IlRURiIgaXNFbWJlZGRlZD0iMCI+PGhoOnR5cGVJbmZvIGZhbWlseVR5cGU9IkZDQVRfR09USElDIiB3ZWlnaHQ9IjUiIHByb3BvcnRpb249IjMiIGNvbnRyYXN0PSIyIiBzdHJva2VWYXJpYXRpb249IjAiIGFybVN0eWxlPSIwIiBsZXR0ZXJmb3JtPSIyIiBtaWRsaW5lPSIwIiB4SGVpZ2h0PSI0Ii8+PC9oaDpmb250PjxoaDpmb250IGlkPSIxIiBmYWNlPSLtlajstIjroazrj4vsm4AiIHR5cGU9IlRURiIgaXNFbWJlZGRlZD0iMCI+PGhoOnR5cGVJbmZvIGZhbWlseVR5cGU9IkZDQVRfR09USElDIiB3ZWlnaHQ9IjYiIHByb3BvcnRpb249IjQiIGNvbnRyYXN0PSIwIiBzdHJva2VWYXJpYXRpb249IjEiIGFybVN0eWxlPSIxIiBsZXR0ZXJmb3JtPSIxIiBtaWRsaW5lPSIxIiB4SGVpZ2h0PSIxIi8+PC9oaDpmb250PjxoaDpmb250IGlkPSIyIiBmYWNlPSLtlajstIjroazrsJTtg5UiIHR5cGU9IlRURiIgaXNFbWJlZGRlZD0iMCI+PGhoOnR5cGVJbmZvIGZhbWlseVR5cGU9IkZDQVRfR09USElDIiB3ZWlnaHQ9IjYiIHByb3BvcnRpb249IjQiIGNvbnRyYXN0PSIwIiBzdHJva2VWYXJpYXRpb249IjEiIGFybVN0eWxlPSIxIiBsZXR0ZXJmb3JtPSIxIiBtaWRsaW5lPSIxIiB4SGVpZ2h0PSIxIi8+PC9oaDpmb250PjxoaDpmb250IGlkPSIzIiBmYWNlPSLsl7DshLjshozsoJzrqqnssrQiIHR5cGU9IlRURiIgaXNFbWJlZGRlZD0iMCI+PGhoOnN1YnN0Rm9udCBmYWNlPSLtlZzsu7TrsJTtg5UiIHR5cGU9IlRURiIgaXNFbWJlZGRlZD0iMCIgYmluYXJ5SXRlbUlEUmVmPSIiLz48aGg6dHlwZUluZm8gZmFtaWx5VHlwZT0iRkNBVF9HT1RISUMiIHdlaWdodD0iNSIgcHJvcG9ydGlvbj0iNCIgY29udHJhc3Q9IjAiIHN0cm9rZVZhcmlhdGlvbj0iMSIgYXJtU3R5bGU9IjEiIGxldHRlcmZvcm09IjEiIG1pZGxpbmU9IjEiIHhIZWlnaHQ9IjEiLz48L2hoOmZvbnQ+PGhoOmZvbnQgaWQ9IjQiIGZhY2U9Ii3snKTrqoXsobAxNDAiIHR5cGU9IlRURiIgaXNFbWJlZGRlZD0iMCI+PGhoOnN1YnN0Rm9udCBmYWNlPSLtlZzsu7TrsJTtg5UiIHR5cGU9IlRURiIgaXNFbWJlZGRlZD0iMCIgYmluYXJ5SXRlbUlEUmVmPSIiLz48aGg6dHlwZUluZm8gZmFtaWx5VHlwZT0iRkNBVF9HT1RISUMiIHdlaWdodD0iNSIgcHJvcG9ydGlvbj0iNCIgY29udHJhc3Q9IjAiIHN0cm9rZVZhcmlhdGlvbj0iMSIgYXJtU3R5bGU9IjEiIGxldHRlcmZvcm09IjEiIG1pZGxpbmU9IjEiIHhIZWlnaHQ9IjEiLz48L2hoOmZvbnQ+PGhoOmZvbnQgaWQ9IjUiIGZhY2U9Ii3snKTqs6DrlJUxNDAiIHR5cGU9IlRURiIgaXNFbWJlZGRlZD0iMCI+PGhoOnN1YnN0Rm9udCBmYWNlPSLtlZzsu7TrsJTtg5UiIHR5cGU9IlRURiIgaXNFbWJlZGRlZD0iMCIgYmluYXJ5SXRlbUlEUmVmPSIiLz48aGg6dHlwZUluZm8gZmFtaWx5VHlwZT0iRkNBVF9HT1RISUMiIHdlaWdodD0iNSIgcHJvcG9ydGlvbj0iNCIgY29udHJhc3Q9IjAiIHN0cm9rZVZhcmlhdGlvbj0iMSIgYXJtU3R5bGU9IjEiIGxldHRlcmZvcm09IjEiIG1pZGxpbmU9IjEiIHhIZWlnaHQ9IjEiLz48L2hoOmZvbnQ+PGhoOmZvbnQgaWQ9IjYiIGZhY2U9Ii3snKTrqoXsobAxMzAiIHR5cGU9IlRURiIgaXNFbWJlZGRlZD0iMCI+PGhoOnN1YnN0Rm9udCBmYWNlPSLtlZzsu7TrsJTtg5UiIHR5cGU9IlRURiIgaXNFbWJlZGRlZD0iMCIgYmluYXJ5SXRlbUlEUmVmPSIiLz48aGg6dHlwZUluZm8gZmFtaWx5VHlwZT0iRkNBVF9HT1RISUMiIHdlaWdodD0iNSIgcHJvcG9ydGlvbj0iNCIgY29udHJhc3Q9IjAiIHN0cm9rZVZhcmlhdGlvbj0iMSIgYXJtU3R5bGU9IjEiIGxldHRlcmZvcm09IjEiIG1pZGxpbmU9IjEiIHhIZWlnaHQ9IjEiLz48L2hoOmZvbnQ+PC9oaDpmb250ZmFjZT48aGg6Zm9udGZhY2UgbGFuZz0iT1RIRVIiIGZvbnRDbnQ9IjciPjxoaDpmb250IGlkPSIwIiBmYWNlPSLrp5HsnYAg6rOg65SVIiB0eXBlPSJUVEYiIGlzRW1iZWRkZWQ9IjAiPjxoaDp0eXBlSW5mbyBmYW1pbHlUeXBlPSJGQ0FUX0dPVEhJQyIgd2VpZ2h0PSI1IiBwcm9wb3J0aW9uPSIzIiBjb250cmFzdD0iMiIgc3Ryb2tlVmFyaWF0aW9uPSIwIiBhcm1TdHlsZT0iMCIgbGV0dGVyZm9ybT0iMiIgbWlkbGluZT0iMCIgeEhlaWdodD0iNCIvPjwvaGg6Zm9udD48aGg6Zm9udCBpZD0iMSIgZmFjZT0i7ZWo7LSI66Gs64+L7JuAIiB0eXBlPSJUVEYiIGlzRW1iZWRkZWQ9IjAiPjxoaDp0eXBlSW5mbyBmYW1pbHlUeXBlPSJGQ0FUX0dPVEhJQyIgd2VpZ2h0PSI2IiBwcm9wb3J0aW9uPSI0IiBjb250cmFzdD0iMCIgc3Ryb2tlVmFyaWF0aW9uPSIxIiBhcm1TdHlsZT0iMSIgbGV0dGVyZm9ybT0iMSIgbWlkbGluZT0iMSIgeEhlaWdodD0iMSIvPjwvaGg6Zm9udD48aGg6Zm9udCBpZD0iMiIgZmFjZT0i7ZWo7LSI66Gs67CU7YOVIiB0eXBlPSJUVEYiIGlzRW1iZWRkZWQ9IjAiPjxoaDp0eXBlSW5mbyBmYW1pbHlUeXBlPSJGQ0FUX0dPVEhJQyIgd2VpZ2h0PSI2IiBwcm9wb3J0aW9uPSI0IiBjb250cmFzdD0iMCIgc3Ryb2tlVmFyaWF0aW9uPSIxIiBhcm1TdHlsZT0iMSIgbGV0dGVyZm9ybT0iMSIgbWlkbGluZT0iMSIgeEhlaWdodD0iMSIvPjwvaGg6Zm9udD48aGg6Zm9udCBpZD0iMyIgZmFjZT0i7Jew7IS47IaM7KCc66qp7LK0IiB0eXBlPSJUVEYiIGlzRW1iZWRkZWQ9IjAiPjxoaDpzdWJzdEZvbnQgZmFjZT0i7ZWc7Lu067CU7YOVIiB0eXBlPSJUVEYiIGlzRW1iZWRkZWQ9IjAiIGJpbmFyeUl0ZW1JRFJlZj0iIi8+PGhoOnR5cGVJbmZvIGZhbWlseVR5cGU9IkZDQVRfR09USElDIiB3ZWlnaHQ9IjYiIHByb3BvcnRpb249IjQiIGNvbnRyYXN0PSIyIiBzdHJva2VWYXJpYXRpb249IjIiIGFybVN0eWxlPSIyIiBsZXR0ZXJmb3JtPSIyIiBtaWRsaW5lPSIyIiB4SGVpZ2h0PSI0Ii8+PC9oaDpmb250PjxoaDpmb250IGlkPSI0IiBmYWNlPSIt7Jyk66qF7KGwMTQwIiB0eXBlPSJUVEYiIGlzRW1iZWRkZWQ9IjAiPjxoaDpzdWJzdEZvbnQgZmFjZT0i7ZWc7Lu067CU7YOVIiB0eXBlPSJUVEYiIGlzRW1iZWRkZWQ9IjAiIGJpbmFyeUl0ZW1JRFJlZj0iIi8+PGhoOnR5cGVJbmZvIGZhbWlseVR5cGU9IkZDQVRfR09USElDIiB3ZWlnaHQ9IjUiIHByb3BvcnRpb249IjQiIGNvbnRyYXN0PSIwIiBzdHJva2VWYXJpYXRpb249IjEiIGFybVN0eWxlPSIxIiBsZXR0ZXJmb3JtPSIxIiBtaWRsaW5lPSIxIiB4SGVpZ2h0PSIxIi8+PC9oaDpmb250PjxoaDpmb250IGlkPSI1IiBmYWNlPSIt7Jyk6rOg65SVMTQwIiB0eXBlPSJUVEYiIGlzRW1iZWRkZWQ9IjAiPjxoaDpzdWJzdEZvbnQgZmFjZT0i7ZWc7Lu067CU7YOVIiB0eXBlPSJUVEYiIGlzRW1iZWRkZWQ9IjAiIGJpbmFyeUl0ZW1JRFJlZj0iIi8+PGhoOnR5cGVJbmZvIGZhbWlseVR5cGU9IkZDQVRfR09USElDIiB3ZWlnaHQ9IjUiIHByb3BvcnRpb249IjQiIGNvbnRyYXN0PSIwIiBzdHJva2VWYXJpYXRpb249IjEiIGFybVN0eWxlPSIxIiBsZXR0ZXJmb3JtPSIxIiBtaWRsaW5lPSIxIiB4SGVpZ2h0PSIxIi8+PC9oaDpmb250PjxoaDpmb250IGlkPSI2IiBmYWNlPSIt7Jyk66qF7KGwMTMwIiB0eXBlPSJUVEYiIGlzRW1iZWRkZWQ9IjAiPjxoaDpzdWJzdEZvbnQgZmFjZT0i7ZWc7Lu067CU7YOVIiB0eXBlPSJUVEYiIGlzRW1iZWRkZWQ9IjAiIGJpbmFyeUl0ZW1JRFJlZj0iIi8+PGhoOnR5cGVJbmZvIGZhbWlseVR5cGU9IkZDQVRfR09USElDIiB3ZWlnaHQ9IjUiIHByb3BvcnRpb249IjQiIGNvbnRyYXN0PSIwIiBzdHJva2VWYXJpYXRpb249IjEiIGFybVN0eWxlPSIxIiBsZXR0ZXJmb3JtPSIxIiBtaWRsaW5lPSIxIiB4SGVpZ2h0PSIxIi8+PC9oaDpmb250PjwvaGg6Zm9udGZhY2U+PGhoOmZvbnRmYWNlIGxhbmc9IlNZTUJPTCIgZm9udENudD0iNyI+PGhoOmZvbnQgaWQ9IjAiIGZhY2U9IuunkeydgCDqs6DrlJUiIHR5cGU9IlRURiIgaXNFbWJlZGRlZD0iMCI+PGhoOnR5cGVJbmZvIGZhbWlseVR5cGU9IkZDQVRfR09USElDIiB3ZWlnaHQ9IjUiIHByb3BvcnRpb249IjMiIGNvbnRyYXN0PSIyIiBzdHJva2VWYXJpYXRpb249IjAiIGFybVN0eWxlPSIwIiBsZXR0ZXJmb3JtPSIyIiBtaWRsaW5lPSIwIiB4SGVpZ2h0PSI0Ii8+PC9oaDpmb250PjxoaDpmb250IGlkPSIxIiBmYWNlPSLtlajstIjroazrj4vsm4AiIHR5cGU9IlRURiIgaXNFbWJlZGRlZD0iMCI+PGhoOnR5cGVJbmZvIGZhbWlseVR5cGU9IkZDQVRfR09USElDIiB3ZWlnaHQ9IjYiIHByb3BvcnRpb249IjQiIGNvbnRyYXN0PSIwIiBzdHJva2VWYXJpYXRpb249IjEiIGFybVN0eWxlPSIxIiBsZXR0ZXJmb3JtPSIxIiBtaWRsaW5lPSIxIiB4SGVpZ2h0PSIxIi8+PC9oaDpmb250PjxoaDpmb250IGlkPSIyIiBmYWNlPSLtlajstIjroazrsJTtg5UiIHR5cGU9IlRURiIgaXNFbWJlZGRlZD0iMCI+PGhoOnR5cGVJbmZvIGZhbWlseVR5cGU9IkZDQVRfR09USElDIiB3ZWlnaHQ9IjYiIHByb3BvcnRpb249IjQiIGNvbnRyYXN0PSIwIiBzdHJva2VWYXJpYXRpb249IjEiIGFybVN0eWxlPSIxIiBsZXR0ZXJmb3JtPSIxIiBtaWRsaW5lPSIxIiB4SGVpZ2h0PSIxIi8+PC9oaDpmb250PjxoaDpmb250IGlkPSIzIiBmYWNlPSLsl7DshLjshozsoJzrqqnssrQiIHR5cGU9IlRURiIgaXNFbWJlZGRlZD0iMCI+PGhoOnN1YnN0Rm9udCBmYWNlPSLtlZzsu7TrsJTtg5UiIHR5cGU9IlRURiIgaXNFbWJlZGRlZD0iMCIgYmluYXJ5SXRlbUlEUmVmPSIiLz48aGg6dHlwZUluZm8gZmFtaWx5VHlwZT0iRkNBVF9HT1RISUMiIHdlaWdodD0iNSIgcHJvcG9ydGlvbj0iNCIgY29udHJhc3Q9IjAiIHN0cm9rZVZhcmlhdGlvbj0iMSIgYXJtU3R5bGU9IjEiIGxldHRlcmZvcm09IjEiIG1pZGxpbmU9IjEiIHhIZWlnaHQ9IjEiLz48L2hoOmZvbnQ+PGhoOmZvbnQgaWQ9IjQiIGZhY2U9Ii3snKTrqoXsobAxNDAiIHR5cGU9IlRURiIgaXNFbWJlZGRlZD0iMCI+PGhoOnN1YnN0Rm9udCBmYWNlPSLtlZzsu7TrsJTtg5UiIHR5cGU9IlRURiIgaXNFbWJlZGRlZD0iMCIgYmluYXJ5SXRlbUlEUmVmPSIiLz48aGg6dHlwZUluZm8gZmFtaWx5VHlwZT0iRkNBVF9HT1RISUMiIHdlaWdodD0iNSIgcHJvcG9ydGlvbj0iNCIgY29udHJhc3Q9IjAiIHN0cm9rZVZhcmlhdGlvbj0iMSIgYXJtU3R5bGU9IjEiIGxldHRlcmZvcm09IjEiIG1pZGxpbmU9IjEiIHhIZWlnaHQ9IjEiLz48L2hoOmZvbnQ+PGhoOmZvbnQgaWQ9IjUiIGZhY2U9Ii3snKTqs6DrlJUxNDAiIHR5cGU9IlRURiIgaXNFbWJlZGRlZD0iMCI+PGhoOnN1YnN0Rm9udCBmYWNlPSLtlZzsu7TrsJTtg5UiIHR5cGU9IlRURiIgaXNFbWJlZGRlZD0iMCIgYmluYXJ5SXRlbUlEUmVmPSIiLz48aGg6dHlwZUluZm8gZmFtaWx5VHlwZT0iRkNBVF9HT1RISUMiIHdlaWdodD0iNSIgcHJvcG9ydGlvbj0iNCIgY29udHJhc3Q9IjAiIHN0cm9rZVZhcmlhdGlvbj0iMSIgYXJtU3R5bGU9IjEiIGxldHRlcmZvcm09IjEiIG1pZGxpbmU9IjEiIHhIZWlnaHQ9IjEiLz48L2hoOmZvbnQ+PGhoOmZvbnQgaWQ9IjYiIGZhY2U9Ii3snKTrqoXsobAxMzAiIHR5cGU9IlRURiIgaXNFbWJlZGRlZD0iMCI+PGhoOnN1YnN0Rm9udCBmYWNlPSLtlZzsu7TrsJTtg5UiIHR5cGU9IlRURiIgaXNFbWJlZGRlZD0iMCIgYmluYXJ5SXRlbUlEUmVmPSIiLz48aGg6dHlwZUluZm8gZmFtaWx5VHlwZT0iRkNBVF9HT1RISUMiIHdlaWdodD0iNSIgcHJvcG9ydGlvbj0iNCIgY29udHJhc3Q9IjAiIHN0cm9rZVZhcmlhdGlvbj0iMSIgYXJtU3R5bGU9IjEiIGxldHRlcmZvcm09IjEiIG1pZGxpbmU9IjEiIHhIZWlnaHQ9IjEiLz48L2hoOmZvbnQ+PC9oaDpmb250ZmFjZT48aGg6Zm9udGZhY2UgbGFuZz0iVVNFUiIgZm9udENudD0iNyI+PGhoOmZvbnQgaWQ9IjAiIGZhY2U9IuunkeydgCDqs6DrlJUiIHR5cGU9IlRURiIgaXNFbWJlZGRlZD0iMCI+PGhoOnR5cGVJbmZvIGZhbWlseVR5cGU9IkZDQVRfR09USElDIiB3ZWlnaHQ9IjUiIHByb3BvcnRpb249IjMiIGNvbnRyYXN0PSIyIiBzdHJva2VWYXJpYXRpb249IjAiIGFybVN0eWxlPSIwIiBsZXR0ZXJmb3JtPSIyIiBtaWRsaW5lPSIwIiB4SGVpZ2h0PSI0Ii8+PC9oaDpmb250PjxoaDpmb250IGlkPSIxIiBmYWNlPSLtlajstIjroazrj4vsm4AiIHR5cGU9IlRURiIgaXNFbWJlZGRlZD0iMCI+PGhoOnR5cGVJbmZvIGZhbWlseVR5cGU9IkZDQVRfR09USElDIiB3ZWlnaHQ9IjYiIHByb3BvcnRpb249IjQiIGNvbnRyYXN0PSIwIiBzdHJva2VWYXJpYXRpb249IjEiIGFybVN0eWxlPSIxIiBsZXR0ZXJmb3JtPSIxIiBtaWRsaW5lPSIxIiB4SGVpZ2h0PSIxIi8+PC9oaDpmb250PjxoaDpmb250IGlkPSIyIiBmYWNlPSLtlajstIjroazrsJTtg5UiIHR5cGU9IlRURiIgaXNFbWJlZGRlZD0iMCI+PGhoOnR5cGVJbmZvIGZhbWlseVR5cGU9IkZDQVRfR09USElDIiB3ZWlnaHQ9IjYiIHByb3BvcnRpb249IjQiIGNvbnRyYXN0PSIwIiBzdHJva2VWYXJpYXRpb249IjEiIGFybVN0eWxlPSIxIiBsZXR0ZXJmb3JtPSIxIiBtaWRsaW5lPSIxIiB4SGVpZ2h0PSIxIi8+PC9oaDpmb250PjxoaDpmb250IGlkPSIzIiBmYWNlPSLsl7DshLjshozsoJzrqqnssrQiIHR5cGU9IlRURiIgaXNFbWJlZGRlZD0iMCI+PGhoOnN1YnN0Rm9udCBmYWNlPSLtlZzsu7TrsJTtg5UiIHR5cGU9IlRURiIgaXNFbWJlZGRlZD0iMCIgYmluYXJ5SXRlbUlEUmVmPSIiLz48aGg6dHlwZUluZm8gZmFtaWx5VHlwZT0iRkNBVF9HT1RISUMiIHdlaWdodD0iNSIgcHJvcG9ydGlvbj0iNCIgY29udHJhc3Q9IjAiIHN0cm9rZVZhcmlhdGlvbj0iMSIgYXJtU3R5bGU9IjEiIGxldHRlcmZvcm09IjEiIG1pZGxpbmU9IjEiIHhIZWlnaHQ9IjEiLz48L2hoOmZvbnQ+PGhoOmZvbnQgaWQ9IjQiIGZhY2U9Ii3snKTrqoXsobAxNDAiIHR5cGU9IlRURiIgaXNFbWJlZGRlZD0iMCI+PGhoOnN1YnN0Rm9udCBmYWNlPSLtlZzsu7TrsJTtg5UiIHR5cGU9IlRURiIgaXNFbWJlZGRlZD0iMCIgYmluYXJ5SXRlbUlEUmVmPSIiLz48aGg6dHlwZUluZm8gZmFtaWx5VHlwZT0iRkNBVF9HT1RISUMiIHdlaWdodD0iNSIgcHJvcG9ydGlvbj0iNCIgY29udHJhc3Q9IjAiIHN0cm9rZVZhcmlhdGlvbj0iMSIgYXJtU3R5bGU9IjEiIGxldHRlcmZvcm09IjEiIG1pZGxpbmU9IjEiIHhIZWlnaHQ9IjEiLz48L2hoOmZvbnQ+PGhoOmZvbnQgaWQ9IjUiIGZhY2U9Ii3snKTqs6DrlJUxNDAiIHR5cGU9IlRURiIgaXNFbWJlZGRlZD0iMCI+PGhoOnN1YnN0Rm9udCBmYWNlPSLtlZzsu7TrsJTtg5UiIHR5cGU9IlRURiIgaXNFbWJlZGRlZD0iMCIgYmluYXJ5SXRlbUlEUmVmPSIiLz48aGg6dHlwZUluZm8gZmFtaWx5VHlwZT0iRkNBVF9HT1RISUMiIHdlaWdodD0iNSIgcHJvcG9ydGlvbj0iNCIgY29udHJhc3Q9IjAiIHN0cm9rZVZhcmlhdGlvbj0iMSIgYXJtU3R5bGU9IjEiIGxldHRlcmZvcm09IjEiIG1pZGxpbmU9IjEiIHhIZWlnaHQ9IjEiLz48L2hoOmZvbnQ+PGhoOmZvbnQgaWQ9IjYiIGZhY2U9Ii3snKTrqoXsobAxMzAiIHR5cGU9IlRURiIgaXNFbWJlZGRlZD0iMCI+PGhoOnN1YnN0Rm9udCBmYWNlPSLtlZzsu7TrsJTtg5UiIHR5cGU9IlRURiIgaXNFbWJlZGRlZD0iMCIgYmluYXJ5SXRlbUlEUmVmPSIiLz48aGg6dHlwZUluZm8gZmFtaWx5VHlwZT0iRkNBVF9HT1RISUMiIHdlaWdodD0iNSIgcHJvcG9ydGlvbj0iNCIgY29udHJhc3Q9IjAiIHN0cm9rZVZhcmlhdGlvbj0iMSIgYXJtU3R5bGU9IjEiIGxldHRlcmZvcm09IjEiIG1pZGxpbmU9IjEiIHhIZWlnaHQ9IjEiLz48L2hoOmZvbnQ+PC9oaDpmb250ZmFjZT48L2hoOmZvbnRmYWNlcz48aGg6Ym9yZGVyRmlsbHMgaXRlbUNudD0iNSI+PGhoOmJvcmRlckZpbGwgaWQ9IjEiIHRocmVlRD0iMCIgc2hhZG93PSIwIiBjZW50ZXJMaW5lPSJOT05FIiBicmVha0NlbGxTZXBhcmF0ZUxpbmU9IjAiPjxoaDpzbGFzaCB0eXBlPSJOT05FIiBDcm9va2VkPSIwIiBpc0NvdW50ZXI9IjAiLz48aGg6YmFja1NsYXNoIHR5cGU9Ik5PTkUiIENyb29rZWQ9IjAiIGlzQ291bnRlcj0iMCIvPjxoaDpsZWZ0Qm9yZGVyIHR5cGU9Ik5PTkUiIHdpZHRoPSIwLjEgbW0iIGNvbG9yPSIjMDAwMDAwIi8+PGhoOnJpZ2h0Qm9yZGVyIHR5cGU9Ik5PTkUiIHdpZHRoPSIwLjEgbW0iIGNvbG9yPSIjMDAwMDAwIi8+PGhoOnRvcEJvcmRlciB0eXBlPSJOT05FIiB3aWR0aD0iMC4xIG1tIiBjb2xvcj0iIzAwMDAwMCIvPjxoaDpib3R0b21Cb3JkZXIgdHlwZT0iTk9ORSIgd2lkdGg9IjAuMSBtbSIgY29sb3I9IiMwMDAwMDAiLz48aGg6ZGlhZ29uYWwgdHlwZT0iU09MSUQiIHdpZHRoPSIwLjEgbW0iIGNvbG9yPSIjMDAwMDAwIi8+PC9oaDpib3JkZXJGaWxsPjxoaDpib3JkZXJGaWxsIGlkPSIyIiB0aHJlZUQ9IjAiIHNoYWRvdz0iMCIgY2VudGVyTGluZT0iTk9ORSIgYnJlYWtDZWxsU2VwYXJhdGVMaW5lPSIwIj48aGg6c2xhc2ggdHlwZT0iTk9ORSIgQ3Jvb2tlZD0iMCIgaXNDb3VudGVyPSIwIi8+PGhoOmJhY2tTbGFzaCB0eXBlPSJOT05FIiBDcm9va2VkPSIwIiBpc0NvdW50ZXI9IjAiLz48aGg6bGVmdEJvcmRlciB0eXBlPSJOT05FIiB3aWR0aD0iMC4xIG1tIiBjb2xvcj0iIzAwMDAwMCIvPjxoaDpyaWdodEJvcmRlciB0eXBlPSJOT05FIiB3aWR0aD0iMC4xIG1tIiBjb2xvcj0iIzAwMDAwMCIvPjxoaDp0b3BCb3JkZXIgdHlwZT0iTk9ORSIgd2lkdGg9IjAuMSBtbSIgY29sb3I9IiMwMDAwMDAiLz48aGg6Ym90dG9tQm9yZGVyIHR5cGU9Ik5PTkUiIHdpZHRoPSIwLjEgbW0iIGNvbG9yPSIjMDAwMDAwIi8+PGhoOmRpYWdvbmFsIHR5cGU9IlNPTElEIiB3aWR0aD0iMC4xIG1tIiBjb2xvcj0iIzAwMDAwMCIvPjxoYzpmaWxsQnJ1c2g+PGhjOndpbkJydXNoIGZhY2VDb2xvcj0ibm9uZSIgaGF0Y2hDb2xvcj0iIzAwMDAwMCIgYWxwaGE9IjAiLz48L2hjOmZpbGxCcnVzaD48L2hoOmJvcmRlckZpbGw+PGhoOmJvcmRlckZpbGwgaWQ9IjMiIHRocmVlRD0iMCIgc2hhZG93PSIwIiBjZW50ZXJMaW5lPSJOT05FIiBicmVha0NlbGxTZXBhcmF0ZUxpbmU9IjAiPjxoaDpzbGFzaCB0eXBlPSJOT05FIiBDcm9va2VkPSIwIiBpc0NvdW50ZXI9IjAiLz48aGg6YmFja1NsYXNoIHR5cGU9Ik5PTkUiIENyb29rZWQ9IjAiIGlzQ291bnRlcj0iMCIvPjxoaDpsZWZ0Qm9yZGVyIHR5cGU9Ik5PTkUiIHdpZHRoPSIwLjEgbW0iIGNvbG9yPSIjMDAwMDAwIi8+PGhoOnJpZ2h0Qm9yZGVyIHR5cGU9Ik5PTkUiIHdpZHRoPSIwLjEgbW0iIGNvbG9yPSIjMDAwMDAwIi8+PGhoOnRvcEJvcmRlciB0eXBlPSJOT05FIiB3aWR0aD0iMC4xIG1tIiBjb2xvcj0iIzAwMDAwMCIvPjxoaDpib3R0b21Cb3JkZXIgdHlwZT0iTk9ORSIgd2lkdGg9IjAuMSBtbSIgY29sb3I9IiMwMDAwMDAiLz48aGg6ZGlhZ29uYWwgdHlwZT0iU09MSUQiIHdpZHRoPSIwLjEgbW0iIGNvbG9yPSIjMDAwMDAwIi8+PGhjOmZpbGxCcnVzaD48aGM6d2luQnJ1c2ggZmFjZUNvbG9yPSJub25lIiBoYXRjaENvbG9yPSIjRkYwMDAwMDAiIGFscGhhPSIwIi8+PC9oYzpmaWxsQnJ1c2g+PC9oaDpib3JkZXJGaWxsPjxoaDpib3JkZXJGaWxsIGlkPSI0IiB0aHJlZUQ9IjAiIHNoYWRvdz0iMCIgY2VudGVyTGluZT0iTk9ORSIgYnJlYWtDZWxsU2VwYXJhdGVMaW5lPSIwIj48aGg6c2xhc2ggdHlwZT0iTk9ORSIgQ3Jvb2tlZD0iMCIgaXNDb3VudGVyPSIwIi8+PGhoOmJhY2tTbGFzaCB0eXBlPSJOT05FIiBDcm9va2VkPSIwIiBpc0NvdW50ZXI9IjAiLz48aGg6bGVmdEJvcmRlciB0eXBlPSJOT05FIiB3aWR0aD0iMC4xIG1tIiBjb2xvcj0iIzAwMDAwMCIvPjxoaDpyaWdodEJvcmRlciB0eXBlPSJOT05FIiB3aWR0aD0iMC4xIG1tIiBjb2xvcj0iIzAwMDAwMCIvPjxoaDp0b3BCb3JkZXIgdHlwZT0iTk9ORSIgd2lkdGg9IjAuMSBtbSIgY29sb3I9IiMwMDAwMDAiLz48aGg6Ym90dG9tQm9yZGVyIHR5cGU9Ik5PTkUiIHdpZHRoPSIwLjEgbW0iIGNvbG9yPSIjMDAwMDAwIi8+PGhoOmRpYWdvbmFsIHR5cGU9IlNPTElEIiB3aWR0aD0iMC4xIG1tIiBjb2xvcj0iIzAwMDAwMCIvPjxoYzpmaWxsQnJ1c2g+PGhjOndpbkJydXNoIGZhY2VDb2xvcj0iI0NDQ0NDQyIgaGF0Y2hDb2xvcj0iIzAwMDAwMCIgYWxwaGE9IjAiLz48L2hjOmZpbGxCcnVzaD48L2hoOmJvcmRlckZpbGw+PGhoOmJvcmRlckZpbGwgaWQ9IjUiIHRocmVlRD0iMCIgc2hhZG93PSIwIiBjZW50ZXJMaW5lPSJOT05FIiBicmVha0NlbGxTZXBhcmF0ZUxpbmU9IjAiPjxoaDpzbGFzaCB0eXBlPSJOT05FIiBDcm9va2VkPSIwIiBpc0NvdW50ZXI9IjAiLz48aGg6YmFja1NsYXNoIHR5cGU9Ik5PTkUiIENyb29rZWQ9IjAiIGlzQ291bnRlcj0iMCIvPjxoaDpsZWZ0Qm9yZGVyIHR5cGU9IlNPTElEIiB3aWR0aD0iMC4xMiBtbSIgY29sb3I9IiMwMDAwMDAiLz48aGg6cmlnaHRCb3JkZXIgdHlwZT0iU09MSUQiIHdpZHRoPSIwLjEyIG1tIiBjb2xvcj0iIzAwMDAwMCIvPjxoaDp0b3BCb3JkZXIgdHlwZT0iU09MSUQiIHdpZHRoPSIwLjEyIG1tIiBjb2xvcj0iIzAwMDAwMCIvPjxoaDpib3R0b21Cb3JkZXIgdHlwZT0iU09MSUQiIHdpZHRoPSIwLjEyIG1tIiBjb2xvcj0iIzAwMDAwMCIvPjxoaDpkaWFnb25hbCB0eXBlPSJTT0xJRCIgd2lkdGg9IjAuMSBtbSIgY29sb3I9IiMwMDAwMDAiLz48L2hoOmJvcmRlckZpbGw+PC9oaDpib3JkZXJGaWxscz48aGg6Y2hhclByb3BlcnRpZXMgaXRlbUNudD0iMTciPjxoaDpjaGFyUHIgaWQ9IjAiIGhlaWdodD0iMTAwMCIgdGV4dENvbG9yPSIjMDAwMDAwIiBzaGFkZUNvbG9yPSJub25lIiB1c2VGb250U3BhY2U9IjAiIHVzZUtlcm5pbmc9IjAiIHN5bU1hcms9Ik5PTkUiIGJvcmRlckZpbGxJRFJlZj0iMyI+PGhoOmZvbnRSZWYgaGFuZ3VsPSIxIiBsYXRpbj0iMSIgaGFuamE9IjEiIGphcGFuZXNlPSIxIiBvdGhlcj0iMSIgc3ltYm9sPSIxIiB1c2VyPSIxIi8+PGhoOnJhdGlvIGhhbmd1bD0iMTAwIiBsYXRpbj0iMTAwIiBoYW5qYT0iMTAwIiBqYXBhbmVzZT0iMTAwIiBvdGhlcj0iMTAwIiBzeW1ib2w9IjEwMCIgdXNlcj0iMTAwIi8+PGhoOnNwYWNpbmcgaGFuZ3VsPSIwIiBsYXRpbj0iMCIgaGFuamE9IjAiIGphcGFuZXNlPSIwIiBvdGhlcj0iMCIgc3ltYm9sPSIwIiB1c2VyPSIwIi8+PGhoOnJlbFN6IGhhbmd1bD0iMTAwIiBsYXRpbj0iMTAwIiBoYW5qYT0iMTAwIiBqYXBhbmVzZT0iMTAwIiBvdGhlcj0iMTAwIiBzeW1ib2w9IjEwMCIgdXNlcj0iMTAwIi8+PGhoOm9mZnNldCBoYW5ndWw9IjAiIGxhdGluPSIwIiBoYW5qYT0iMCIgamFwYW5lc2U9IjAiIG90aGVyPSIwIiBzeW1ib2w9IjAiIHVzZXI9IjAiLz48aGg6dW5kZXJsaW5lIHR5cGU9Ik5PTkUiIHNoYXBlPSJTT0xJRCIgY29sb3I9IiMwMDAwMDAiLz48aGg6c3RyaWtlb3V0IHNoYXBlPSJOT05FIiBjb2xvcj0iIzAwMDAwMCIvPjxoaDpvdXRsaW5lIHR5cGU9Ik5PTkUiLz48aGg6c2hhZG93IHR5cGU9Ik5PTkUiIGNvbG9yPSIjQjJCMkIyIiBvZmZzZXRYPSIxMCIgb2Zmc2V0WT0iMTAiLz48L2hoOmNoYXJQcj48aGg6Y2hhclByIGlkPSIxIiBoZWlnaHQ9IjkwMCIgdGV4dENvbG9yPSIjMDAwMDAwIiBzaGFkZUNvbG9yPSJub25lIiB1c2VGb250U3BhY2U9IjAiIHVzZUtlcm5pbmc9IjAiIHN5bU1hcms9Ik5PTkUiIGJvcmRlckZpbGxJRFJlZj0iMyI+PGhoOmZvbnRSZWYgaGFuZ3VsPSIxIiBsYXRpbj0iMSIgaGFuamE9IjEiIGphcGFuZXNlPSIxIiBvdGhlcj0iMSIgc3ltYm9sPSIxIiB1c2VyPSIxIi8+PGhoOnJhdGlvIGhhbmd1bD0iMTAwIiBsYXRpbj0iMTAwIiBoYW5qYT0iMTAwIiBqYXBhbmVzZT0iMTAwIiBvdGhlcj0iMTAwIiBzeW1ib2w9IjEwMCIgdXNlcj0iMTAwIi8+PGhoOnNwYWNpbmcgaGFuZ3VsPSIwIiBsYXRpbj0iMCIgaGFuamE9IjAiIGphcGFuZXNlPSIwIiBvdGhlcj0iMCIgc3ltYm9sPSIwIiB1c2VyPSIwIi8+PGhoOnJlbFN6IGhhbmd1bD0iMTAwIiBsYXRpbj0iMTAwIiBoYW5qYT0iMTAwIiBqYXBhbmVzZT0iMTAwIiBvdGhlcj0iMTAwIiBzeW1ib2w9IjEwMCIgdXNlcj0iMTAwIi8+PGhoOm9mZnNldCBoYW5ndWw9IjAiIGxhdGluPSIwIiBoYW5qYT0iMCIgamFwYW5lc2U9IjAiIG90aGVyPSIwIiBzeW1ib2w9IjAiIHVzZXI9IjAiLz48aGg6dW5kZXJsaW5lIHR5cGU9Ik5PTkUiIHNoYXBlPSJTT0xJRCIgY29sb3I9IiMwMDAwMDAiLz48aGg6c3RyaWtlb3V0IHNoYXBlPSJOT05FIiBjb2xvcj0iIzAwMDAwMCIvPjxoaDpvdXRsaW5lIHR5cGU9Ik5PTkUiLz48aGg6c2hhZG93IHR5cGU9Ik5PTkUiIGNvbG9yPSIjQjJCMkIyIiBvZmZzZXRYPSIxMCIgb2Zmc2V0WT0iMTAiLz48L2hoOmNoYXJQcj48aGg6Y2hhclByIGlkPSIyIiBoZWlnaHQ9IjkwMCIgdGV4dENvbG9yPSIjMDAwMDAwIiBzaGFkZUNvbG9yPSJub25lIiB1c2VGb250U3BhY2U9IjAiIHVzZUtlcm5pbmc9IjAiIHN5bU1hcms9Ik5PTkUiIGJvcmRlckZpbGxJRFJlZj0iMyI+PGhoOmZvbnRSZWYgaGFuZ3VsPSIyIiBsYXRpbj0iMiIgaGFuamE9IjIiIGphcGFuZXNlPSIyIiBvdGhlcj0iMiIgc3ltYm9sPSIyIiB1c2VyPSIyIi8+PGhoOnJhdGlvIGhhbmd1bD0iMTAwIiBsYXRpbj0iMTAwIiBoYW5qYT0iMTAwIiBqYXBhbmVzZT0iMTAwIiBvdGhlcj0iMTAwIiBzeW1ib2w9IjEwMCIgdXNlcj0iMTAwIi8+PGhoOnNwYWNpbmcgaGFuZ3VsPSIwIiBsYXRpbj0iMCIgaGFuamE9IjAiIGphcGFuZXNlPSIwIiBvdGhlcj0iMCIgc3ltYm9sPSIwIiB1c2VyPSIwIi8+PGhoOnJlbFN6IGhhbmd1bD0iMTAwIiBsYXRpbj0iMTAwIiBoYW5qYT0iMTAwIiBqYXBhbmVzZT0iMTAwIiBvdGhlcj0iMTAwIiBzeW1ib2w9IjEwMCIgdXNlcj0iMTAwIi8+PGhoOm9mZnNldCBoYW5ndWw9IjAiIGxhdGluPSIwIiBoYW5qYT0iMCIgamFwYW5lc2U9IjAiIG90aGVyPSIwIiBzeW1ib2w9IjAiIHVzZXI9IjAiLz48aGg6dW5kZXJsaW5lIHR5cGU9Ik5PTkUiIHNoYXBlPSJTT0xJRCIgY29sb3I9IiMwMDAwMDAiLz48aGg6c3RyaWtlb3V0IHNoYXBlPSJOT05FIiBjb2xvcj0iIzAwMDAwMCIvPjxoaDpvdXRsaW5lIHR5cGU9Ik5PTkUiLz48aGg6c2hhZG93IHR5cGU9Ik5PTkUiIGNvbG9yPSIjQjJCMkIyIiBvZmZzZXRYPSIxMCIgb2Zmc2V0WT0iMTAiLz48L2hoOmNoYXJQcj48aGg6Y2hhclByIGlkPSIzIiBoZWlnaHQ9IjkwMCIgdGV4dENvbG9yPSIjMDAwMDAwIiBzaGFkZUNvbG9yPSJub25lIiB1c2VGb250U3BhY2U9IjAiIHVzZUtlcm5pbmc9IjAiIHN5bU1hcms9Ik5PTkUiIGJvcmRlckZpbGxJRFJlZj0iMyI+PGhoOmZvbnRSZWYgaGFuZ3VsPSIxIiBsYXRpbj0iMSIgaGFuamE9IjEiIGphcGFuZXNlPSIxIiBvdGhlcj0iMSIgc3ltYm9sPSIxIiB1c2VyPSIxIi8+PGhoOnJhdGlvIGhhbmd1bD0iMTAwIiBsYXRpbj0iMTAwIiBoYW5qYT0iMTAwIiBqYXBhbmVzZT0iMTAwIiBvdGhlcj0iMTAwIiBzeW1ib2w9IjEwMCIgdXNlcj0iMTAwIi8+PGhoOnNwYWNpbmcgaGFuZ3VsPSItNSIgbGF0aW49Ii01IiBoYW5qYT0iLTUiIGphcGFuZXNlPSItNSIgb3RoZXI9Ii01IiBzeW1ib2w9Ii01IiB1c2VyPSItNSIvPjxoaDpyZWxTeiBoYW5ndWw9IjEwMCIgbGF0aW49IjEwMCIgaGFuamE9IjEwMCIgamFwYW5lc2U9IjEwMCIgb3RoZXI9IjEwMCIgc3ltYm9sPSIxMDAiIHVzZXI9IjEwMCIvPjxoaDpvZmZzZXQgaGFuZ3VsPSIwIiBsYXRpbj0iMCIgaGFuamE9IjAiIGphcGFuZXNlPSIwIiBvdGhlcj0iMCIgc3ltYm9sPSIwIiB1c2VyPSIwIi8+PGhoOnVuZGVybGluZSB0eXBlPSJOT05FIiBzaGFwZT0iU09MSUQiIGNvbG9yPSIjMDAwMDAwIi8+PGhoOnN0cmlrZW91dCBzaGFwZT0iTk9ORSIgY29sb3I9IiMwMDAwMDAiLz48aGg6b3V0bGluZSB0eXBlPSJOT05FIi8+PGhoOnNoYWRvdyB0eXBlPSJOT05FIiBjb2xvcj0iI0IyQjJCMiIgb2Zmc2V0WD0iMTAiIG9mZnNldFk9IjEwIi8+PC9oaDpjaGFyUHI+PGhoOmNoYXJQciBpZD0iNCIgaGVpZ2h0PSIxMDAwIiB0ZXh0Q29sb3I9IiMwMDAwMDAiIHNoYWRlQ29sb3I9Im5vbmUiIHVzZUZvbnRTcGFjZT0iMCIgdXNlS2VybmluZz0iMCIgc3ltTWFyaz0iTk9ORSIgYm9yZGVyRmlsbElEUmVmPSIzIj48aGg6Zm9udFJlZiBoYW5ndWw9IjIiIGxhdGluPSIyIiBoYW5qYT0iMiIgamFwYW5lc2U9IjIiIG90aGVyPSIyIiBzeW1ib2w9IjIiIHVzZXI9IjIiLz48aGg6cmF0aW8gaGFuZ3VsPSIxMDAiIGxhdGluPSIxMDAiIGhhbmphPSIxMDAiIGphcGFuZXNlPSIxMDAiIG90aGVyPSIxMDAiIHN5bWJvbD0iMTAwIiB1c2VyPSIxMDAiLz48aGg6c3BhY2luZyBoYW5ndWw9IjAiIGxhdGluPSIwIiBoYW5qYT0iMCIgamFwYW5lc2U9IjAiIG90aGVyPSIwIiBzeW1ib2w9IjAiIHVzZXI9IjAiLz48aGg6cmVsU3ogaGFuZ3VsPSIxMDAiIGxhdGluPSIxMDAiIGhhbmphPSIxMDAiIGphcGFuZXNlPSIxMDAiIG90aGVyPSIxMDAiIHN5bWJvbD0iMTAwIiB1c2VyPSIxMDAiLz48aGg6b2Zmc2V0IGhhbmd1bD0iMCIgbGF0aW49IjAiIGhhbmphPSIwIiBqYXBhbmVzZT0iMCIgb3RoZXI9IjAiIHN5bWJvbD0iMCIgdXNlcj0iMCIvPjxoaDp1bmRlcmxpbmUgdHlwZT0iTk9ORSIgc2hhcGU9IlNPTElEIiBjb2xvcj0iIzAwMDAwMCIvPjxoaDpzdHJpa2VvdXQgc2hhcGU9Ik5PTkUiIGNvbG9yPSIjMDAwMDAwIi8+PGhoOm91dGxpbmUgdHlwZT0iTk9ORSIvPjxoaDpzaGFkb3cgdHlwZT0iTk9ORSIgY29sb3I9IiNCMkIyQjIiIG9mZnNldFg9IjEwIiBvZmZzZXRZPSIxMCIvPjwvaGg6Y2hhclByPjxoaDpjaGFyUHIgaWQ9IjUiIGhlaWdodD0iMTAwMCIgdGV4dENvbG9yPSIjMDAwMDAwIiBzaGFkZUNvbG9yPSJub25lIiB1c2VGb250U3BhY2U9IjAiIHVzZUtlcm5pbmc9IjAiIHN5bU1hcms9Ik5PTkUiIGJvcmRlckZpbGxJRFJlZj0iMSI+PGhoOmZvbnRSZWYgaGFuZ3VsPSIwIiBsYXRpbj0iMCIgaGFuamE9IjAiIGphcGFuZXNlPSIwIiBvdGhlcj0iMCIgc3ltYm9sPSIwIiB1c2VyPSIwIi8+PGhoOnJhdGlvIGhhbmd1bD0iMTAwIiBsYXRpbj0iMTAwIiBoYW5qYT0iMTAwIiBqYXBhbmVzZT0iMTAwIiBvdGhlcj0iMTAwIiBzeW1ib2w9IjEwMCIgdXNlcj0iMTAwIi8+PGhoOnNwYWNpbmcgaGFuZ3VsPSIwIiBsYXRpbj0iMCIgaGFuamE9IjAiIGphcGFuZXNlPSIwIiBvdGhlcj0iMCIgc3ltYm9sPSIwIiB1c2VyPSIwIi8+PGhoOnJlbFN6IGhhbmd1bD0iMTAwIiBsYXRpbj0iMTAwIiBoYW5qYT0iMTAwIiBqYXBhbmVzZT0iMTAwIiBvdGhlcj0iMTAwIiBzeW1ib2w9IjEwMCIgdXNlcj0iMTAwIi8+PGhoOm9mZnNldCBoYW5ndWw9IjAiIGxhdGluPSIwIiBoYW5qYT0iMCIgamFwYW5lc2U9IjAiIG90aGVyPSIwIiBzeW1ib2w9IjAiIHVzZXI9IjAiLz48aGg6dW5kZXJsaW5lIHR5cGU9Ik5PTkUiIHNoYXBlPSJTT0xJRCIgY29sb3I9IiMwMDAwMDAiLz48aGg6c3RyaWtlb3V0IHNoYXBlPSJOT05FIiBjb2xvcj0iIzAwMDAwMCIvPjxoaDpvdXRsaW5lIHR5cGU9Ik5PTkUiLz48aGg6c2hhZG93IHR5cGU9Ik5PTkUiIGNvbG9yPSIjQjJCMkIyIiBvZmZzZXRYPSIxMCIgb2Zmc2V0WT0iMTAiLz48L2hoOmNoYXJQcj48aGg6Y2hhclByIGlkPSI2IiBoZWlnaHQ9IjE2MDAiIHRleHRDb2xvcj0iIzAwMDAwMCIgc2hhZGVDb2xvcj0ibm9uZSIgdXNlRm9udFNwYWNlPSIwIiB1c2VLZXJuaW5nPSIwIiBzeW1NYXJrPSJOT05FIiBib3JkZXJGaWxsSURSZWY9IjIiPjxoaDpmb250UmVmIGhhbmd1bD0iNCIgbGF0aW49IjQiIGhhbmphPSI0IiBqYXBhbmVzZT0iNCIgb3RoZXI9IjQiIHN5bWJvbD0iNCIgdXNlcj0iNCIvPjxoaDpyYXRpbyBoYW5ndWw9IjEwMCIgbGF0aW49IjEwMCIgaGFuamE9IjEwMCIgamFwYW5lc2U9IjEwMCIgb3RoZXI9IjEwMCIgc3ltYm9sPSIxMDAiIHVzZXI9IjEwMCIvPjxoaDpzcGFjaW5nIGhhbmd1bD0iMCIgbGF0aW49IjAiIGhhbmphPSIwIiBqYXBhbmVzZT0iMCIgb3RoZXI9IjAiIHN5bWJvbD0iMCIgdXNlcj0iMCIvPjxoaDpyZWxTeiBoYW5ndWw9IjEwMCIgbGF0aW49IjEwMCIgaGFuamE9IjEwMCIgamFwYW5lc2U9IjEwMCIgb3RoZXI9IjEwMCIgc3ltYm9sPSIxMDAiIHVzZXI9IjEwMCIvPjxoaDpvZmZzZXQgaGFuZ3VsPSIwIiBsYXRpbj0iMCIgaGFuamE9IjAiIGphcGFuZXNlPSIwIiBvdGhlcj0iMCIgc3ltYm9sPSIwIiB1c2VyPSIwIi8+PGhoOnVuZGVybGluZSB0eXBlPSJOT05FIiBzaGFwZT0iU09MSUQiIGNvbG9yPSIjMDAwMDAwIi8+PGhoOnN0cmlrZW91dCBzaGFwZT0iTk9ORSIgY29sb3I9IiMwMDAwMDAiLz48aGg6b3V0bGluZSB0eXBlPSJOT05FIi8+PGhoOnNoYWRvdyB0eXBlPSJOT05FIiBjb2xvcj0iI0IyQjJCMiIgb2Zmc2V0WD0iMTAiIG9mZnNldFk9IjEwIi8+PC9oaDpjaGFyUHI+PGhoOmNoYXJQciBpZD0iNyIgaGVpZ2h0PSIxNjAwIiB0ZXh0Q29sb3I9IiMwMDAwMDAiIHNoYWRlQ29sb3I9Im5vbmUiIHVzZUZvbnRTcGFjZT0iMCIgdXNlS2VybmluZz0iMCIgc3ltTWFyaz0iTk9ORSIgYm9yZGVyRmlsbElEUmVmPSIyIj48aGg6Zm9udFJlZiBoYW5ndWw9IjMiIGxhdGluPSIzIiBoYW5qYT0iMyIgamFwYW5lc2U9IjMiIG90aGVyPSIzIiBzeW1ib2w9IjMiIHVzZXI9IjMiLz48aGg6cmF0aW8gaGFuZ3VsPSIxMDAiIGxhdGluPSIxMDAiIGhhbmphPSIxMDAiIGphcGFuZXNlPSIxMDAiIG90aGVyPSIxMDAiIHN5bWJvbD0iMTAwIiB1c2VyPSIxMDAiLz48aGg6c3BhY2luZyBoYW5ndWw9IjAiIGxhdGluPSIwIiBoYW5qYT0iMCIgamFwYW5lc2U9IjAiIG90aGVyPSIwIiBzeW1ib2w9IjAiIHVzZXI9IjAiLz48aGg6cmVsU3ogaGFuZ3VsPSIxMDAiIGxhdGluPSIxMDAiIGhhbmphPSIxMDAiIGphcGFuZXNlPSIxMDAiIG90aGVyPSIxMDAiIHN5bWJvbD0iMTAwIiB1c2VyPSIxMDAiLz48aGg6b2Zmc2V0IGhhbmd1bD0iMCIgbGF0aW49IjAiIGhhbmphPSIwIiBqYXBhbmVzZT0iMCIgb3RoZXI9IjAiIHN5bWJvbD0iMCIgdXNlcj0iMCIvPjxoaDp1bmRlcmxpbmUgdHlwZT0iTk9ORSIgc2hhcGU9IlNPTElEIiBjb2xvcj0iIzAwMDAwMCIvPjxoaDpzdHJpa2VvdXQgc2hhcGU9Ik5PTkUiIGNvbG9yPSIjMDAwMDAwIi8+PGhoOm91dGxpbmUgdHlwZT0iTk9ORSIvPjxoaDpzaGFkb3cgdHlwZT0iTk9ORSIgY29sb3I9IiNCMkIyQjIiIG9mZnNldFg9IjEwIiBvZmZzZXRZPSIxMCIvPjwvaGg6Y2hhclByPjxoaDpjaGFyUHIgaWQ9IjgiIGhlaWdodD0iMzIwMCIgdGV4dENvbG9yPSIjMDAwMDAwIiBzaGFkZUNvbG9yPSJub25lIiB1c2VGb250U3BhY2U9IjAiIHVzZUtlcm5pbmc9IjAiIHN5bU1hcms9Ik5PTkUiIGJvcmRlckZpbGxJRFJlZj0iMiI+PGhoOmZvbnRSZWYgaGFuZ3VsPSI1IiBsYXRpbj0iNSIgaGFuamE9IjUiIGphcGFuZXNlPSI1IiBvdGhlcj0iNSIgc3ltYm9sPSI1IiB1c2VyPSI1Ii8+PGhoOnJhdGlvIGhhbmd1bD0iMTAwIiBsYXRpbj0iMTAwIiBoYW5qYT0iMTAwIiBqYXBhbmVzZT0iMTAwIiBvdGhlcj0iMTAwIiBzeW1ib2w9IjEwMCIgdXNlcj0iMTAwIi8+PGhoOnNwYWNpbmcgaGFuZ3VsPSIwIiBsYXRpbj0iMCIgaGFuamE9IjAiIGphcGFuZXNlPSIwIiBvdGhlcj0iMCIgc3ltYm9sPSIwIiB1c2VyPSIwIi8+PGhoOnJlbFN6IGhhbmd1bD0iMTAwIiBsYXRpbj0iMTAwIiBoYW5qYT0iMTAwIiBqYXBhbmVzZT0iMTAwIiBvdGhlcj0iMTAwIiBzeW1ib2w9IjEwMCIgdXNlcj0iMTAwIi8+PGhoOm9mZnNldCBoYW5ndWw9IjAiIGxhdGluPSIwIiBoYW5qYT0iMCIgamFwYW5lc2U9IjAiIG90aGVyPSIwIiBzeW1ib2w9IjAiIHVzZXI9IjAiLz48aGg6dW5kZXJsaW5lIHR5cGU9Ik5PTkUiIHNoYXBlPSJTT0xJRCIgY29sb3I9IiMwMDAwMDAiLz48aGg6c3RyaWtlb3V0IHNoYXBlPSJOT05FIiBjb2xvcj0iIzAwMDAwMCIvPjxoaDpvdXRsaW5lIHR5cGU9Ik5PTkUiLz48aGg6c2hhZG93IHR5cGU9Ik5PTkUiIGNvbG9yPSIjQjJCMkIyIiBvZmZzZXRYPSIxMCIgb2Zmc2V0WT0iMTAiLz48L2hoOmNoYXJQcj48aGg6Y2hhclByIGlkPSI5IiBoZWlnaHQ9IjE0MDAiIHRleHRDb2xvcj0iIzAwMDAwMCIgc2hhZGVDb2xvcj0ibm9uZSIgdXNlRm9udFNwYWNlPSIwIiB1c2VLZXJuaW5nPSIwIiBzeW1NYXJrPSJOT05FIiBib3JkZXJGaWxsSURSZWY9IjIiPjxoaDpmb250UmVmIGhhbmd1bD0iNiIgbGF0aW49IjYiIGhhbmphPSI2IiBqYXBhbmVzZT0iNiIgb3RoZXI9IjYiIHN5bWJvbD0iNiIgdXNlcj0iNiIvPjxoaDpyYXRpbyBoYW5ndWw9IjEwMCIgbGF0aW49IjEwMCIgaGFuamE9IjEwMCIgamFwYW5lc2U9IjEwMCIgb3RoZXI9IjEwMCIgc3ltYm9sPSIxMDAiIHVzZXI9IjEwMCIvPjxoaDpzcGFjaW5nIGhhbmd1bD0iMCIgbGF0aW49IjAiIGhhbmphPSIwIiBqYXBhbmVzZT0iMCIgb3RoZXI9IjAiIHN5bWJvbD0iMCIgdXNlcj0iMCIvPjxoaDpyZWxTeiBoYW5ndWw9IjEwMCIgbGF0aW49IjEwMCIgaGFuamE9IjEwMCIgamFwYW5lc2U9IjEwMCIgb3RoZXI9IjEwMCIgc3ltYm9sPSIxMDAiIHVzZXI9IjEwMCIvPjxoaDpvZmZzZXQgaGFuZ3VsPSIwIiBsYXRpbj0iMCIgaGFuamE9IjAiIGphcGFuZXNlPSIwIiBvdGhlcj0iMCIgc3ltYm9sPSIwIiB1c2VyPSIwIi8+PGhoOnVuZGVybGluZSB0eXBlPSJOT05FIiBzaGFwZT0iU09MSUQiIGNvbG9yPSIjMDAwMDAwIi8+PGhoOnN0cmlrZW91dCBzaGFwZT0iTk9ORSIgY29sb3I9IiMwMDAwMDAiLz48aGg6b3V0bGluZSB0eXBlPSJOT05FIi8+PGhoOnNoYWRvdyB0eXBlPSJOT05FIiBjb2xvcj0iI0IyQjJCMiIgb2Zmc2V0WD0iMTAiIG9mZnNldFk9IjEwIi8+PC9oaDpjaGFyUHI+PGhoOmNoYXJQciBpZD0iMTAiIGhlaWdodD0iMTUwMCIgdGV4dENvbG9yPSIjMDAwMDAwIiBzaGFkZUNvbG9yPSJub25lIiB1c2VGb250U3BhY2U9IjAiIHVzZUtlcm5pbmc9IjAiIHN5bU1hcms9Ik5PTkUiIGJvcmRlckZpbGxJRFJlZj0iMiI+PGhoOmZvbnRSZWYgaGFuZ3VsPSI2IiBsYXRpbj0iNiIgaGFuamE9IjYiIGphcGFuZXNlPSI2IiBvdGhlcj0iNiIgc3ltYm9sPSI2IiB1c2VyPSI2Ii8+PGhoOnJhdGlvIGhhbmd1bD0iMTAwIiBsYXRpbj0iMTAwIiBoYW5qYT0iMTAwIiBqYXBhbmVzZT0iMTAwIiBvdGhlcj0iMTAwIiBzeW1ib2w9IjEwMCIgdXNlcj0iMTAwIi8+PGhoOnNwYWNpbmcgaGFuZ3VsPSIwIiBsYXRpbj0iMCIgaGFuamE9IjAiIGphcGFuZXNlPSIwIiBvdGhlcj0iMCIgc3ltYm9sPSIwIiB1c2VyPSIwIi8+PGhoOnJlbFN6IGhhbmd1bD0iMTAwIiBsYXRpbj0iMTAwIiBoYW5qYT0iMTAwIiBqYXBhbmVzZT0iMTAwIiBvdGhlcj0iMTAwIiBzeW1ib2w9IjEwMCIgdXNlcj0iMTAwIi8+PGhoOm9mZnNldCBoYW5ndWw9IjAiIGxhdGluPSIwIiBoYW5qYT0iMCIgamFwYW5lc2U9IjAiIG90aGVyPSIwIiBzeW1ib2w9IjAiIHVzZXI9IjAiLz48aGg6dW5kZXJsaW5lIHR5cGU9Ik5PTkUiIHNoYXBlPSJTT0xJRCIgY29sb3I9IiMwMDAwMDAiLz48aGg6c3RyaWtlb3V0IHNoYXBlPSJOT05FIiBjb2xvcj0iIzAwMDAwMCIvPjxoaDpvdXRsaW5lIHR5cGU9Ik5PTkUiLz48aGg6c2hhZG93IHR5cGU9Ik5PTkUiIGNvbG9yPSIjQjJCMkIyIiBvZmZzZXRYPSIxMCIgb2Zmc2V0WT0iMTAiLz48L2hoOmNoYXJQcj48aGg6Y2hhclByIGlkPSIxMSIgaGVpZ2h0PSIxNTAwIiB0ZXh0Q29sb3I9IiMwMDAwMDAiIHNoYWRlQ29sb3I9Im5vbmUiIHVzZUZvbnRTcGFjZT0iMCIgdXNlS2VybmluZz0iMCIgc3ltTWFyaz0iTk9ORSIgYm9yZGVyRmlsbElEUmVmPSIyIj48aGg6Zm9udFJlZiBoYW5ndWw9IjMiIGxhdGluPSIzIiBoYW5qYT0iMyIgamFwYW5lc2U9IjMiIG90aGVyPSIzIiBzeW1ib2w9IjMiIHVzZXI9IjMiLz48aGg6cmF0aW8gaGFuZ3VsPSIxMDAiIGxhdGluPSIxMDAiIGhhbmphPSIxMDAiIGphcGFuZXNlPSIxMDAiIG90aGVyPSIxMDAiIHN5bWJvbD0iMTAwIiB1c2VyPSIxMDAiLz48aGg6c3BhY2luZyBoYW5ndWw9IjAiIGxhdGluPSIwIiBoYW5qYT0iMCIgamFwYW5lc2U9IjAiIG90aGVyPSIwIiBzeW1ib2w9IjAiIHVzZXI9IjAiLz48aGg6cmVsU3ogaGFuZ3VsPSIxMDAiIGxhdGluPSIxMDAiIGhhbmphPSIxMDAiIGphcGFuZXNlPSIxMDAiIG90aGVyPSIxMDAiIHN5bWJvbD0iMTAwIiB1c2VyPSIxMDAiLz48aGg6b2Zmc2V0IGhhbmd1bD0iMCIgbGF0aW49IjAiIGhhbmphPSIwIiBqYXBhbmVzZT0iMCIgb3RoZXI9IjAiIHN5bWJvbD0iMCIgdXNlcj0iMCIvPjxoaDp1bmRlcmxpbmUgdHlwZT0iTk9ORSIgc2hhcGU9IlNPTElEIiBjb2xvcj0iIzAwMDAwMCIvPjxoaDpzdHJpa2VvdXQgc2hhcGU9Ik5PTkUiIGNvbG9yPSIjMDAwMDAwIi8+PGhoOm91dGxpbmUgdHlwZT0iTk9ORSIvPjxoaDpzaGFkb3cgdHlwZT0iTk9ORSIgY29sb3I9IiNCMkIyQjIiIG9mZnNldFg9IjEwIiBvZmZzZXRZPSIxMCIvPjwvaGg6Y2hhclByPjxoaDpjaGFyUHIgaWQ9IjEyIiBoZWlnaHQ9IjExMDAiIHRleHRDb2xvcj0iIzE5MTkxOSIgc2hhZGVDb2xvcj0ibm9uZSIgdXNlRm9udFNwYWNlPSIwIiB1c2VLZXJuaW5nPSIwIiBzeW1NYXJrPSJOT05FIiBib3JkZXJGaWxsSURSZWY9IjIiPjxoaDpmb250UmVmIGhhbmd1bD0iNiIgbGF0aW49IjYiIGhhbmphPSI2IiBqYXBhbmVzZT0iNiIgb3RoZXI9IjYiIHN5bWJvbD0iNiIgdXNlcj0iNiIvPjxoaDpyYXRpbyBoYW5ndWw9IjEwMCIgbGF0aW49IjEwMCIgaGFuamE9IjEwMCIgamFwYW5lc2U9IjEwMCIgb3RoZXI9IjEwMCIgc3ltYm9sPSIxMDAiIHVzZXI9IjEwMCIvPjxoaDpzcGFjaW5nIGhhbmd1bD0iMCIgbGF0aW49IjAiIGhhbmphPSIwIiBqYXBhbmVzZT0iMCIgb3RoZXI9IjAiIHN5bWJvbD0iMCIgdXNlcj0iMCIvPjxoaDpyZWxTeiBoYW5ndWw9IjEwMCIgbGF0aW49IjEwMCIgaGFuamE9IjEwMCIgamFwYW5lc2U9IjEwMCIgb3RoZXI9IjEwMCIgc3ltYm9sPSIxMDAiIHVzZXI9IjEwMCIvPjxoaDpvZmZzZXQgaGFuZ3VsPSIwIiBsYXRpbj0iMCIgaGFuamE9IjAiIGphcGFuZXNlPSIwIiBvdGhlcj0iMCIgc3ltYm9sPSIwIiB1c2VyPSIwIi8+PGhoOnVuZGVybGluZSB0eXBlPSJOT05FIiBzaGFwZT0iU09MSUQiIGNvbG9yPSIjMDAwMDAwIi8+PGhoOnN0cmlrZW91dCBzaGFwZT0iTk9ORSIgY29sb3I9IiMwMDAwMDAiLz48aGg6b3V0bGluZSB0eXBlPSJOT05FIi8+PGhoOnNoYWRvdyB0eXBlPSJOT05FIiBjb2xvcj0iI0IyQjJCMiIgb2Zmc2V0WD0iMTAiIG9mZnNldFk9IjEwIi8+PC9oaDpjaGFyUHI+PGhoOmNoYXJQciBpZD0iMTMiIGhlaWdodD0iMTAwMCIgdGV4dENvbG9yPSIjMTkxOTE5IiBzaGFkZUNvbG9yPSJub25lIiB1c2VGb250U3BhY2U9IjAiIHVzZUtlcm5pbmc9IjAiIHN5bU1hcms9Ik5PTkUiIGJvcmRlckZpbGxJRFJlZj0iMiI+PGhoOmZvbnRSZWYgaGFuZ3VsPSIyIiBsYXRpbj0iMiIgaGFuamE9IjIiIGphcGFuZXNlPSIyIiBvdGhlcj0iMiIgc3ltYm9sPSIyIiB1c2VyPSIyIi8+PGhoOnJhdGlvIGhhbmd1bD0iMTAwIiBsYXRpbj0iMTAwIiBoYW5qYT0iMTAwIiBqYXBhbmVzZT0iMTAwIiBvdGhlcj0iMTAwIiBzeW1ib2w9IjEwMCIgdXNlcj0iMTAwIi8+PGhoOnNwYWNpbmcgaGFuZ3VsPSIwIiBsYXRpbj0iMCIgaGFuamE9IjAiIGphcGFuZXNlPSIwIiBvdGhlcj0iMCIgc3ltYm9sPSIwIiB1c2VyPSIwIi8+PGhoOnJlbFN6IGhhbmd1bD0iMTAwIiBsYXRpbj0iMTAwIiBoYW5qYT0iMTAwIiBqYXBhbmVzZT0iMTAwIiBvdGhlcj0iMTAwIiBzeW1ib2w9IjEwMCIgdXNlcj0iMTAwIi8+PGhoOm9mZnNldCBoYW5ndWw9IjAiIGxhdGluPSIwIiBoYW5qYT0iMCIgamFwYW5lc2U9IjAiIG90aGVyPSIwIiBzeW1ib2w9IjAiIHVzZXI9IjAiLz48aGg6dW5kZXJsaW5lIHR5cGU9Ik5PTkUiIHNoYXBlPSJTT0xJRCIgY29sb3I9IiMwMDAwMDAiLz48aGg6c3RyaWtlb3V0IHNoYXBlPSJOT05FIiBjb2xvcj0iIzAwMDAwMCIvPjxoaDpvdXRsaW5lIHR5cGU9Ik5PTkUiLz48aGg6c2hhZG93IHR5cGU9Ik5PTkUiIGNvbG9yPSIjQjJCMkIyIiBvZmZzZXRYPSIxMCIgb2Zmc2V0WT0iMTAiLz48L2hoOmNoYXJQcj48aGg6Y2hhclByIGlkPSIxNCIgaGVpZ2h0PSIxNjAwIiB0ZXh0Q29sb3I9IiMxOTE5MTkiIHNoYWRlQ29sb3I9Im5vbmUiIHVzZUZvbnRTcGFjZT0iMCIgdXNlS2VybmluZz0iMCIgc3ltTWFyaz0iTk9ORSIgYm9yZGVyRmlsbElEUmVmPSIyIj48aGg6Zm9udFJlZiBoYW5ndWw9IjMiIGxhdGluPSIzIiBoYW5qYT0iMyIgamFwYW5lc2U9IjMiIG90aGVyPSIzIiBzeW1ib2w9IjMiIHVzZXI9IjMiLz48aGg6cmF0aW8gaGFuZ3VsPSIxMDAiIGxhdGluPSIxMDAiIGhhbmphPSIxMDAiIGphcGFuZXNlPSIxMDAiIG90aGVyPSIxMDAiIHN5bWJvbD0iMTAwIiB1c2VyPSIxMDAiLz48aGg6c3BhY2luZyBoYW5ndWw9IjAiIGxhdGluPSIwIiBoYW5qYT0iMCIgamFwYW5lc2U9IjAiIG90aGVyPSIwIiBzeW1ib2w9IjAiIHVzZXI9IjAiLz48aGg6cmVsU3ogaGFuZ3VsPSIxMDAiIGxhdGluPSIxMDAiIGhhbmphPSIxMDAiIGphcGFuZXNlPSIxMDAiIG90aGVyPSIxMDAiIHN5bWJvbD0iMTAwIiB1c2VyPSIxMDAiLz48aGg6b2Zmc2V0IGhhbmd1bD0iMCIgbGF0aW49IjAiIGhhbmphPSIwIiBqYXBhbmVzZT0iMCIgb3RoZXI9IjAiIHN5bWJvbD0iMCIgdXNlcj0iMCIvPjxoaDpib2xkLz48aGg6dW5kZXJsaW5lIHR5cGU9Ik5PTkUiIHNoYXBlPSJTT0xJRCIgY29sb3I9IiMwMDAwMDAiLz48aGg6c3RyaWtlb3V0IHNoYXBlPSJOT05FIiBjb2xvcj0iIzAwMDAwMCIvPjxoaDpvdXRsaW5lIHR5cGU9Ik5PTkUiLz48aGg6c2hhZG93IHR5cGU9Ik5PTkUiIGNvbG9yPSIjQjJCMkIyIiBvZmZzZXRYPSIxMCIgb2Zmc2V0WT0iMTAiLz48L2hoOmNoYXJQcj48aGg6Y2hhclByIGlkPSIxNSIgaGVpZ2h0PSIxNjAwIiB0ZXh0Q29sb3I9IiMxOTE5MTkiIHNoYWRlQ29sb3I9Im5vbmUiIHVzZUZvbnRTcGFjZT0iMCIgdXNlS2VybmluZz0iMCIgc3ltTWFyaz0iTk9ORSIgYm9yZGVyRmlsbElEUmVmPSIyIj48aGg6Zm9udFJlZiBoYW5ndWw9IjMiIGxhdGluPSIzIiBoYW5qYT0iMyIgamFwYW5lc2U9IjMiIG90aGVyPSIzIiBzeW1ib2w9IjMiIHVzZXI9IjMiLz48aGg6cmF0aW8gaGFuZ3VsPSIxMDAiIGxhdGluPSIxMDAiIGhhbmphPSIxMDAiIGphcGFuZXNlPSIxMDAiIG90aGVyPSIxMDAiIHN5bWJvbD0iMTAwIiB1c2VyPSIxMDAiLz48aGg6c3BhY2luZyBoYW5ndWw9IjAiIGxhdGluPSIwIiBoYW5qYT0iMCIgamFwYW5lc2U9IjAiIG90aGVyPSIwIiBzeW1ib2w9IjAiIHVzZXI9IjAiLz48aGg6cmVsU3ogaGFuZ3VsPSIxMDAiIGxhdGluPSIxMDAiIGhhbmphPSIxMDAiIGphcGFuZXNlPSIxMDAiIG90aGVyPSIxMDAiIHN5bWJvbD0iMTAwIiB1c2VyPSIxMDAiLz48aGg6b2Zmc2V0IGhhbmd1bD0iMCIgbGF0aW49IjAiIGhhbmphPSIwIiBqYXBhbmVzZT0iMCIgb3RoZXI9IjAiIHN5bWJvbD0iMCIgdXNlcj0iMCIvPjxoaDpib2xkLz48aGg6dW5kZXJsaW5lIHR5cGU9IkJPVFRPTSIgc2hhcGU9IlNPTElEIiBjb2xvcj0iIzAwMDAwMCIvPjxoaDpzdHJpa2VvdXQgc2hhcGU9Ik5PTkUiIGNvbG9yPSIjMDAwMDAwIi8+PGhoOm91dGxpbmUgdHlwZT0iTk9ORSIvPjxoaDpzaGFkb3cgdHlwZT0iTk9ORSIgY29sb3I9IiNCMkIyQjIiIG9mZnNldFg9IjEwIiBvZmZzZXRZPSIxMCIvPjwvaGg6Y2hhclByPjxoaDpjaGFyUHIgaWQ9IjE2IiBoZWlnaHQ9IjExMDAiIHRleHRDb2xvcj0iIzAwMDAwMCIgc2hhZGVDb2xvcj0ibm9uZSIgdXNlRm9udFNwYWNlPSIwIiB1c2VLZXJuaW5nPSIwIiBzeW1NYXJrPSJOT05FIiBib3JkZXJGaWxsSURSZWY9IjIiPjxoaDpmb250UmVmIGhhbmd1bD0iNiIgbGF0aW49IjYiIGhhbmphPSI2IiBqYXBhbmVzZT0iNiIgb3RoZXI9IjYiIHN5bWJvbD0iNiIgdXNlcj0iNiIvPjxoaDpyYXRpbyBoYW5ndWw9IjEwMCIgbGF0aW49IjEwMCIgaGFuamE9IjEwMCIgamFwYW5lc2U9IjEwMCIgb3RoZXI9IjEwMCIgc3ltYm9sPSIxMDAiIHVzZXI9IjEwMCIvPjxoaDpzcGFjaW5nIGhhbmd1bD0iMCIgbGF0aW49IjAiIGhhbmphPSIwIiBqYXBhbmVzZT0iMCIgb3RoZXI9IjAiIHN5bWJvbD0iMCIgdXNlcj0iMCIvPjxoaDpyZWxTeiBoYW5ndWw9IjEwMCIgbGF0aW49IjEwMCIgaGFuamE9IjEwMCIgamFwYW5lc2U9IjEwMCIgb3RoZXI9IjEwMCIgc3ltYm9sPSIxMDAiIHVzZXI9IjEwMCIvPjxoaDpvZmZzZXQgaGFuZ3VsPSIwIiBsYXRpbj0iMCIgaGFuamE9IjAiIGphcGFuZXNlPSIwIiBvdGhlcj0iMCIgc3ltYm9sPSIwIiB1c2VyPSIwIi8+PGhoOnVuZGVybGluZSB0eXBlPSJOT05FIiBzaGFwZT0iU09MSUQiIGNvbG9yPSIjMDAwMDAwIi8+PGhoOnN0cmlrZW91dCBzaGFwZT0iTk9ORSIgY29sb3I9IiMwMDAwMDAiLz48aGg6b3V0bGluZSB0eXBlPSJOT05FIi8+PGhoOnNoYWRvdyB0eXBlPSJOT05FIiBjb2xvcj0iI0IyQjJCMiIgb2Zmc2V0WD0iMTAiIG9mZnNldFk9IjEwIi8+PC9oaDpjaGFyUHI+PC9oaDpjaGFyUHJvcGVydGllcz48aGg6dGFiUHJvcGVydGllcyBpdGVtQ250PSIyIj48aGg6dGFiUHIgaWQ9IjAiIGF1dG9UYWJMZWZ0PSIwIiBhdXRvVGFiUmlnaHQ9IjAiLz48aGg6dGFiUHIgaWQ9IjEiIGF1dG9UYWJMZWZ0PSIxIiBhdXRvVGFiUmlnaHQ9IjAiLz48L2hoOnRhYlByb3BlcnRpZXM+PGhoOm51bWJlcmluZ3MgaXRlbUNudD0iMSI+PGhoOm51bWJlcmluZyBpZD0iMSIgc3RhcnQ9IjAiPjxoaDpwYXJhSGVhZCBzdGFydD0iMSIgbGV2ZWw9IjEiIGFsaWduPSJMRUZUIiB1c2VJbnN0V2lkdGg9IjAiIGF1dG9JbmRlbnQ9IjEiIHdpZHRoQWRqdXN0PSIwIiB0ZXh0T2Zmc2V0VHlwZT0iUEVSQ0VOVCIgdGV4dE9mZnNldD0iNTAiIG51bUZvcm1hdD0iRElHSVQiIGNoYXJQcklEUmVmPSI0Mjk0OTY3Mjk1IiBjaGVja2FibGU9IjAiPl5OPC9oaDpwYXJhSGVhZD48aGg6cGFyYUhlYWQgc3RhcnQ9IjEiIGxldmVsPSIyIiBhbGlnbj0iTEVGVCIgdXNlSW5zdFdpZHRoPSIwIiBhdXRvSW5kZW50PSIxIiB3aWR0aEFkanVzdD0iMCIgdGV4dE9mZnNldFR5cGU9IlBFUkNFTlQiIHRleHRPZmZzZXQ9IjUwIiBudW1Gb3JtYXQ9IkRJR0lUIiBjaGFyUHJJRFJlZj0iNDI5NDk2NzI5NSIgY2hlY2thYmxlPSIwIj5eTjwvaGg6cGFyYUhlYWQ+PGhoOnBhcmFIZWFkIHN0YXJ0PSIxIiBsZXZlbD0iMyIgYWxpZ249IkxFRlQiIHVzZUluc3RXaWR0aD0iMCIgYXV0b0luZGVudD0iMSIgd2lkdGhBZGp1c3Q9IjAiIHRleHRPZmZzZXRUeXBlPSJQRVJDRU5UIiB0ZXh0T2Zmc2V0PSI1MCIgbnVtRm9ybWF0PSJESUdJVCIgY2hhclBySURSZWY9IjQyOTQ5NjcyOTUiIGNoZWNrYWJsZT0iMCI+Xk48L2hoOnBhcmFIZWFkPjxoaDpwYXJhSGVhZCBzdGFydD0iMSIgbGV2ZWw9IjQiIGFsaWduPSJMRUZUIiB1c2VJbnN0V2lkdGg9IjAiIGF1dG9JbmRlbnQ9IjEiIHdpZHRoQWRqdXN0PSIwIiB0ZXh0T2Zmc2V0VHlwZT0iUEVSQ0VOVCIgdGV4dE9mZnNldD0iNTAiIG51bUZvcm1hdD0iRElHSVQiIGNoYXJQcklEUmVmPSI0Mjk0OTY3Mjk1IiBjaGVja2FibGU9IjAiPl5OPC9oaDpwYXJhSGVhZD48aGg6cGFyYUhlYWQgc3RhcnQ9IjEiIGxldmVsPSI1IiBhbGlnbj0iTEVGVCIgdXNlSW5zdFdpZHRoPSIwIiBhdXRvSW5kZW50PSIxIiB3aWR0aEFkanVzdD0iMCIgdGV4dE9mZnNldFR5cGU9IlBFUkNFTlQiIHRleHRPZmZzZXQ9IjUwIiBudW1Gb3JtYXQ9IkRJR0lUIiBjaGFyUHJJRFJlZj0iNDI5NDk2NzI5NSIgY2hlY2thYmxlPSIwIj5eTjwvaGg6cGFyYUhlYWQ+PGhoOnBhcmFIZWFkIHN0YXJ0PSIxIiBsZXZlbD0iNiIgYWxpZ249IkxFRlQiIHVzZUluc3RXaWR0aD0iMCIgYXV0b0luZGVudD0iMSIgd2lkdGhBZGp1c3Q9IjAiIHRleHRPZmZzZXRUeXBlPSJQRVJDRU5UIiB0ZXh0T2Zmc2V0PSI1MCIgbnVtRm9ybWF0PSJESUdJVCIgY2hhclBySURSZWY9IjQyOTQ5NjcyOTUiIGNoZWNrYWJsZT0iMCI+Xk48L2hoOnBhcmFIZWFkPjxoaDpwYXJhSGVhZCBzdGFydD0iMSIgbGV2ZWw9IjciIGFsaWduPSJMRUZUIiB1c2VJbnN0V2lkdGg9IjAiIGF1dG9JbmRlbnQ9IjEiIHdpZHRoQWRqdXN0PSIwIiB0ZXh0T2Zmc2V0VHlwZT0iUEVSQ0VOVCIgdGV4dE9mZnNldD0iNTAiIG51bUZvcm1hdD0iRElHSVQiIGNoYXJQcklEUmVmPSI0Mjk0OTY3Mjk1IiBjaGVja2FibGU9IjAiPl5OPC9oaDpwYXJhSGVhZD48aGg6cGFyYUhlYWQgc3RhcnQ9IjEiIGxldmVsPSI4IiBhbGlnbj0iTEVGVCIgdXNlSW5zdFdpZHRoPSIwIiBhdXRvSW5kZW50PSIxIiB3aWR0aEFkanVzdD0iMCIgdGV4dE9mZnNldFR5cGU9IlBFUkNFTlQiIHRleHRPZmZzZXQ9IjUwIiBudW1Gb3JtYXQ9IkRJR0lUIiBjaGFyUHJJRFJlZj0iNDI5NDk2NzI5NSIgY2hlY2thYmxlPSIwIj5eTjwvaGg6cGFyYUhlYWQ+PGhoOnBhcmFIZWFkIHN0YXJ0PSIxIiBsZXZlbD0iOSIgYWxpZ249IkxFRlQiIHVzZUluc3RXaWR0aD0iMCIgYXV0b0luZGVudD0iMSIgd2lkdGhBZGp1c3Q9IjAiIHRleHRPZmZzZXRUeXBlPSJQRVJDRU5UIiB0ZXh0T2Zmc2V0PSI1MCIgbnVtRm9ybWF0PSJESUdJVCIgY2hhclBySURSZWY9IjQyOTQ5NjcyOTUiIGNoZWNrYWJsZT0iMCI+Xk48L2hoOnBhcmFIZWFkPjxoaDpwYXJhSGVhZCBzdGFydD0iMSIgbGV2ZWw9IjEwIiBhbGlnbj0iTEVGVCIgdXNlSW5zdFdpZHRoPSIwIiBhdXRvSW5kZW50PSIxIiB3aWR0aEFkanVzdD0iMCIgdGV4dE9mZnNldFR5cGU9IlBFUkNFTlQiIHRleHRPZmZzZXQ9IjUwIiBudW1Gb3JtYXQ9IkRJR0lUIiBjaGFyUHJJRFJlZj0iNDI5NDk2NzI5NSIgY2hlY2thYmxlPSIwIj5eTjwvaGg6cGFyYUhlYWQ+PC9oaDpudW1iZXJpbmc+PC9oaDpudW1iZXJpbmdzPjxoaDpwYXJhUHJvcGVydGllcyBpdGVtQ250PSIxNSI+PGhoOnBhcmFQciBpZD0iMCIgdGFiUHJJRFJlZj0iMCIgY29uZGVuc2U9IjAiIGZvbnRMaW5lSGVpZ2h0PSIwIiBzbmFwVG9HcmlkPSIxIiBzdXBwcmVzc0xpbmVOdW1iZXJzPSIwIiBjaGVja2VkPSIwIj48aGg6YWxpZ24gaG9yaXpvbnRhbD0iSlVTVElGWSIgdmVydGljYWw9IkJBU0VMSU5FIi8+PGhoOmhlYWRpbmcgdHlwZT0iTk9ORSIgaWRSZWY9IjAiIGxldmVsPSIwIi8+PGhoOmJyZWFrU2V0dGluZyBicmVha0xhdGluV29yZD0iS0VFUF9XT1JEIiBicmVha05vbkxhdGluV29yZD0iS0VFUF9XT1JEIiB3aWRvd09ycGhhbj0iMCIga2VlcFdpdGhOZXh0PSIwIiBrZWVwTGluZXM9IjAiIHBhZ2VCcmVha0JlZm9yZT0iMCIgbGluZVdyYXA9IkJSRUFLIi8+PGhoOmF1dG9TcGFjaW5nIGVBc2lhbkVuZz0iMCIgZUFzaWFuTnVtPSIwIi8+PGhwOnN3aXRjaD48aHA6Y2FzZSBocDpyZXF1aXJlZC1uYW1lc3BhY2U9Imh0dHA6Ly93d3cuaGFuY29tLmNvLmtyL2h3cG1sLzIwMTYvSHdwVW5pdENoYXIiPjxoaDptYXJnaW4+PGhjOmludGVudCB2YWx1ZT0iMCIgdW5pdD0iSFdQVU5JVCIvPjxoYzpsZWZ0IHZhbHVlPSIwIiB1bml0PSJIV1BVTklUIi8+PGhjOnJpZ2h0IHZhbHVlPSIwIiB1bml0PSJIV1BVTklUIi8+PGhjOnByZXYgdmFsdWU9IjAiIHVuaXQ9IkhXUFVOSVQiLz48aGM6bmV4dCB2YWx1ZT0iMCIgdW5pdD0iSFdQVU5JVCIvPjwvaGg6bWFyZ2luPjxoaDpsaW5lU3BhY2luZyB0eXBlPSJQRVJDRU5UIiB2YWx1ZT0iMTYwIiB1bml0PSJIV1BVTklUIi8+PC9ocDpjYXNlPjxocDpkZWZhdWx0PjxoaDptYXJnaW4+PGhjOmludGVudCB2YWx1ZT0iMCIgdW5pdD0iSFdQVU5JVCIvPjxoYzpsZWZ0IHZhbHVlPSIwIiB1bml0PSJIV1BVTklUIi8+PGhjOnJpZ2h0IHZhbHVlPSIwIiB1bml0PSJIV1BVTklUIi8+PGhjOnByZXYgdmFsdWU9IjAiIHVuaXQ9IkhXUFVOSVQiLz48aGM6bmV4dCB2YWx1ZT0iMCIgdW5pdD0iSFdQVU5JVCIvPjwvaGg6bWFyZ2luPjxoaDpsaW5lU3BhY2luZyB0eXBlPSJQRVJDRU5UIiB2YWx1ZT0iMTYwIiB1bml0PSJIV1BVTklUIi8+PC9ocDpkZWZhdWx0PjwvaHA6c3dpdGNoPjxoaDpib3JkZXIgYm9yZGVyRmlsbElEUmVmPSIzIiBvZmZzZXRMZWZ0PSIwIiBvZmZzZXRSaWdodD0iMCIgb2Zmc2V0VG9wPSIwIiBvZmZzZXRCb3R0b209IjAiIGNvbm5lY3Q9IjAiIGlnbm9yZU1hcmdpbj0iMCIvPjwvaGg6cGFyYVByPjxoaDpwYXJhUHIgaWQ9IjEiIHRhYlBySURSZWY9IjAiIGNvbmRlbnNlPSIwIiBmb250TGluZUhlaWdodD0iMCIgc25hcFRvR3JpZD0iMSIgc3VwcHJlc3NMaW5lTnVtYmVycz0iMCIgY2hlY2tlZD0iMCI+PGhoOmFsaWduIGhvcml6b250YWw9IkxFRlQiIHZlcnRpY2FsPSJCQVNFTElORSIvPjxoaDpoZWFkaW5nIHR5cGU9Ik5PTkUiIGlkUmVmPSIwIiBsZXZlbD0iMCIvPjxoaDpicmVha1NldHRpbmcgYnJlYWtMYXRpbldvcmQ9IktFRVBfV09SRCIgYnJlYWtOb25MYXRpbldvcmQ9IkJSRUFLX1dPUkQiIHdpZG93T3JwaGFuPSIwIiBrZWVwV2l0aE5leHQ9IjAiIGtlZXBMaW5lcz0iMCIgcGFnZUJyZWFrQmVmb3JlPSIwIiBsaW5lV3JhcD0iQlJFQUsiLz48aGg6YXV0b1NwYWNpbmcgZUFzaWFuRW5nPSIwIiBlQXNpYW5OdW09IjAiLz48aHA6c3dpdGNoPjxocDpjYXNlIGhwOnJlcXVpcmVkLW5hbWVzcGFjZT0iaHR0cDovL3d3dy5oYW5jb20uY28ua3IvaHdwbWwvMjAxNi9Id3BVbml0Q2hhciI+PGhoOm1hcmdpbj48aGM6aW50ZW50IHZhbHVlPSIwIiB1bml0PSJIV1BVTklUIi8+PGhjOmxlZnQgdmFsdWU9IjAiIHVuaXQ9IkhXUFVOSVQiLz48aGM6cmlnaHQgdmFsdWU9IjAiIHVuaXQ9IkhXUFVOSVQiLz48aGM6cHJldiB2YWx1ZT0iMCIgdW5pdD0iSFdQVU5JVCIvPjxoYzpuZXh0IHZhbHVlPSIwIiB1bml0PSJIV1BVTklUIi8+PC9oaDptYXJnaW4+PGhoOmxpbmVTcGFjaW5nIHR5cGU9IlBFUkNFTlQiIHZhbHVlPSIxMzAiIHVuaXQ9IkhXUFVOSVQiLz48L2hwOmNhc2U+PGhwOmRlZmF1bHQ+PGhoOm1hcmdpbj48aGM6aW50ZW50IHZhbHVlPSIwIiB1bml0PSJIV1BVTklUIi8+PGhjOmxlZnQgdmFsdWU9IjAiIHVuaXQ9IkhXUFVOSVQiLz48aGM6cmlnaHQgdmFsdWU9IjAiIHVuaXQ9IkhXUFVOSVQiLz48aGM6cHJldiB2YWx1ZT0iMCIgdW5pdD0iSFdQVU5JVCIvPjxoYzpuZXh0IHZhbHVlPSIwIiB1bml0PSJIV1BVTklUIi8+PC9oaDptYXJnaW4+PGhoOmxpbmVTcGFjaW5nIHR5cGU9IlBFUkNFTlQiIHZhbHVlPSIxMzAiIHVuaXQ9IkhXUFVOSVQiLz48L2hwOmRlZmF1bHQ+PC9ocDpzd2l0Y2g+PGhoOmJvcmRlciBib3JkZXJGaWxsSURSZWY9IjMiIG9mZnNldExlZnQ9IjAiIG9mZnNldFJpZ2h0PSIwIiBvZmZzZXRUb3A9IjAiIG9mZnNldEJvdHRvbT0iMCIgY29ubmVjdD0iMCIgaWdub3JlTWFyZ2luPSIwIi8+PC9oaDpwYXJhUHI+PGhoOnBhcmFQciBpZD0iMiIgdGFiUHJJRFJlZj0iMCIgY29uZGVuc2U9IjAiIGZvbnRMaW5lSGVpZ2h0PSIwIiBzbmFwVG9HcmlkPSIxIiBzdXBwcmVzc0xpbmVOdW1iZXJzPSIwIiBjaGVja2VkPSIwIj48aGg6YWxpZ24gaG9yaXpvbnRhbD0iSlVTVElGWSIgdmVydGljYWw9IkJBU0VMSU5FIi8+PGhoOmhlYWRpbmcgdHlwZT0iTk9ORSIgaWRSZWY9IjAiIGxldmVsPSIwIi8+PGhoOmJyZWFrU2V0dGluZyBicmVha0xhdGluV29yZD0iS0VFUF9XT1JEIiBicmVha05vbkxhdGluV29yZD0iS0VFUF9XT1JEIiB3aWRvd09ycGhhbj0iMCIga2VlcFdpdGhOZXh0PSIwIiBrZWVwTGluZXM9IjAiIHBhZ2VCcmVha0JlZm9yZT0iMCIgbGluZVdyYXA9IkJSRUFLIi8+PGhoOmF1dG9TcGFjaW5nIGVBc2lhbkVuZz0iMCIgZUFzaWFuTnVtPSIwIi8+PGhwOnN3aXRjaD48aHA6Y2FzZSBocDpyZXF1aXJlZC1uYW1lc3BhY2U9Imh0dHA6Ly93d3cuaGFuY29tLmNvLmtyL2h3cG1sLzIwMTYvSHdwVW5pdENoYXIiPjxoaDptYXJnaW4+PGhjOmludGVudCB2YWx1ZT0iLTEzMTAiIHVuaXQ9IkhXUFVOSVQiLz48aGM6bGVmdCB2YWx1ZT0iMCIgdW5pdD0iSFdQVU5JVCIvPjxoYzpyaWdodCB2YWx1ZT0iMCIgdW5pdD0iSFdQVU5JVCIvPjxoYzpwcmV2IHZhbHVlPSIwIiB1bml0PSJIV1BVTklUIi8+PGhjOm5leHQgdmFsdWU9IjAiIHVuaXQ9IkhXUFVOSVQiLz48L2hoOm1hcmdpbj48aGg6bGluZVNwYWNpbmcgdHlwZT0iUEVSQ0VOVCIgdmFsdWU9IjEzMCIgdW5pdD0iSFdQVU5JVCIvPjwvaHA6Y2FzZT48aHA6ZGVmYXVsdD48aGg6bWFyZ2luPjxoYzppbnRlbnQgdmFsdWU9Ii0yNjIwIiB1bml0PSJIV1BVTklUIi8+PGhjOmxlZnQgdmFsdWU9IjAiIHVuaXQ9IkhXUFVOSVQiLz48aGM6cmlnaHQgdmFsdWU9IjAiIHVuaXQ9IkhXUFVOSVQiLz48aGM6cHJldiB2YWx1ZT0iMCIgdW5pdD0iSFdQVU5JVCIvPjxoYzpuZXh0IHZhbHVlPSIwIiB1bml0PSJIV1BVTklUIi8+PC9oaDptYXJnaW4+PGhoOmxpbmVTcGFjaW5nIHR5cGU9IlBFUkNFTlQiIHZhbHVlPSIxMzAiIHVuaXQ9IkhXUFVOSVQiLz48L2hwOmRlZmF1bHQ+PC9ocDpzd2l0Y2g+PGhoOmJvcmRlciBib3JkZXJGaWxsSURSZWY9IjMiIG9mZnNldExlZnQ9IjAiIG9mZnNldFJpZ2h0PSIwIiBvZmZzZXRUb3A9IjAiIG9mZnNldEJvdHRvbT0iMCIgY29ubmVjdD0iMCIgaWdub3JlTWFyZ2luPSIwIi8+PC9oaDpwYXJhUHI+PGhoOnBhcmFQciBpZD0iMyIgdGFiUHJJRFJlZj0iMCIgY29uZGVuc2U9IjAiIGZvbnRMaW5lSGVpZ2h0PSIwIiBzbmFwVG9HcmlkPSIxIiBzdXBwcmVzc0xpbmVOdW1iZXJzPSIwIiBjaGVja2VkPSIwIj48aGg6YWxpZ24gaG9yaXpvbnRhbD0iSlVTVElGWSIgdmVydGljYWw9IkJBU0VMSU5FIi8+PGhoOmhlYWRpbmcgdHlwZT0iTk9ORSIgaWRSZWY9IjAiIGxldmVsPSIwIi8+PGhoOmJyZWFrU2V0dGluZyBicmVha0xhdGluV29yZD0iS0VFUF9XT1JEIiBicmVha05vbkxhdGluV29yZD0iQlJFQUtfV09SRCIgd2lkb3dPcnBoYW49IjAiIGtlZXBXaXRoTmV4dD0iMCIga2VlcExpbmVzPSIwIiBwYWdlQnJlYWtCZWZvcmU9IjAiIGxpbmVXcmFwPSJCUkVBSyIvPjxoaDphdXRvU3BhY2luZyBlQXNpYW5Fbmc9IjAiIGVBc2lhbk51bT0iMCIvPjxocDpzd2l0Y2g+PGhwOmNhc2UgaHA6cmVxdWlyZWQtbmFtZXNwYWNlPSJodHRwOi8vd3d3LmhhbmNvbS5jby5rci9od3BtbC8yMDE2L0h3cFVuaXRDaGFyIj48aGg6bWFyZ2luPjxoYzppbnRlbnQgdmFsdWU9IjAiIHVuaXQ9IkhXUFVOSVQiLz48aGM6bGVmdCB2YWx1ZT0iMCIgdW5pdD0iSFdQVU5JVCIvPjxoYzpyaWdodCB2YWx1ZT0iMCIgdW5pdD0iSFdQVU5JVCIvPjxoYzpwcmV2IHZhbHVlPSIwIiB1bml0PSJIV1BVTklUIi8+PGhjOm5leHQgdmFsdWU9IjAiIHVuaXQ9IkhXUFVOSVQiLz48L2hoOm1hcmdpbj48aGg6bGluZVNwYWNpbmcgdHlwZT0iUEVSQ0VOVCIgdmFsdWU9IjE1MCIgdW5pdD0iSFdQVU5JVCIvPjwvaHA6Y2FzZT48aHA6ZGVmYXVsdD48aGg6bWFyZ2luPjxoYzppbnRlbnQgdmFsdWU9IjAiIHVuaXQ9IkhXUFVOSVQiLz48aGM6bGVmdCB2YWx1ZT0iMCIgdW5pdD0iSFdQVU5JVCIvPjxoYzpyaWdodCB2YWx1ZT0iMCIgdW5pdD0iSFdQVU5JVCIvPjxoYzpwcmV2IHZhbHVlPSIwIiB1bml0PSJIV1BVTklUIi8+PGhjOm5leHQgdmFsdWU9IjAiIHVuaXQ9IkhXUFVOSVQiLz48L2hoOm1hcmdpbj48aGg6bGluZVNwYWNpbmcgdHlwZT0iUEVSQ0VOVCIgdmFsdWU9IjE1MCIgdW5pdD0iSFdQVU5JVCIvPjwvaHA6ZGVmYXVsdD48L2hwOnN3aXRjaD48aGg6Ym9yZGVyIGJvcmRlckZpbGxJRFJlZj0iMyIgb2Zmc2V0TGVmdD0iMCIgb2Zmc2V0UmlnaHQ9IjAiIG9mZnNldFRvcD0iMCIgb2Zmc2V0Qm90dG9tPSIwIiBjb25uZWN0PSIwIiBpZ25vcmVNYXJnaW49IjAiLz48L2hoOnBhcmFQcj48aGg6cGFyYVByIGlkPSI0IiB0YWJQcklEUmVmPSIxIiBjb25kZW5zZT0iMjAiIGZvbnRMaW5lSGVpZ2h0PSIwIiBzbmFwVG9HcmlkPSIxIiBzdXBwcmVzc0xpbmVOdW1iZXJzPSIwIiBjaGVja2VkPSIwIj48aGg6YWxpZ24gaG9yaXpvbnRhbD0iSlVTVElGWSIgdmVydGljYWw9IkJBU0VMSU5FIi8+PGhoOmhlYWRpbmcgdHlwZT0iT1VUTElORSIgaWRSZWY9IjAiIGxldmVsPSI2Ii8+PGhoOmJyZWFrU2V0dGluZyBicmVha0xhdGluV29yZD0iS0VFUF9XT1JEIiBicmVha05vbkxhdGluV29yZD0iS0VFUF9XT1JEIiB3aWRvd09ycGhhbj0iMCIga2VlcFdpdGhOZXh0PSIwIiBrZWVwTGluZXM9IjAiIHBhZ2VCcmVha0JlZm9yZT0iMCIgbGluZVdyYXA9IkJSRUFLIi8+PGhoOmF1dG9TcGFjaW5nIGVBc2lhbkVuZz0iMCIgZUFzaWFuTnVtPSIwIi8+PGhwOnN3aXRjaD48aHA6Y2FzZSBocDpyZXF1aXJlZC1uYW1lc3BhY2U9Imh0dHA6Ly93d3cuaGFuY29tLmNvLmtyL2h3cG1sLzIwMTYvSHdwVW5pdENoYXIiPjxoaDptYXJnaW4+PGhjOmludGVudCB2YWx1ZT0iMCIgdW5pdD0iSFdQVU5JVCIvPjxoYzpsZWZ0IHZhbHVlPSI3MDAwIiB1bml0PSJIV1BVTklUIi8+PGhjOnJpZ2h0IHZhbHVlPSIwIiB1bml0PSJIV1BVTklUIi8+PGhjOnByZXYgdmFsdWU9IjAiIHVuaXQ9IkhXUFVOSVQiLz48aGM6bmV4dCB2YWx1ZT0iMCIgdW5pdD0iSFdQVU5JVCIvPjwvaGg6bWFyZ2luPjxoaDpsaW5lU3BhY2luZyB0eXBlPSJQRVJDRU5UIiB2YWx1ZT0iMTYwIiB1bml0PSJIV1BVTklUIi8+PC9ocDpjYXNlPjxocDpkZWZhdWx0PjxoaDptYXJnaW4+PGhjOmludGVudCB2YWx1ZT0iMCIgdW5pdD0iSFdQVU5JVCIvPjxoYzpsZWZ0IHZhbHVlPSIxNDAwMCIgdW5pdD0iSFdQVU5JVCIvPjxoYzpyaWdodCB2YWx1ZT0iMCIgdW5pdD0iSFdQVU5JVCIvPjxoYzpwcmV2IHZhbHVlPSIwIiB1bml0PSJIV1BVTklUIi8+PGhjOm5leHQgdmFsdWU9IjAiIHVuaXQ9IkhXUFVOSVQiLz48L2hoOm1hcmdpbj48aGg6bGluZVNwYWNpbmcgdHlwZT0iUEVSQ0VOVCIgdmFsdWU9IjE2MCIgdW5pdD0iSFdQVU5JVCIvPjwvaHA6ZGVmYXVsdD48L2hwOnN3aXRjaD48aGg6Ym9yZGVyIGJvcmRlckZpbGxJRFJlZj0iMyIgb2Zmc2V0TGVmdD0iMCIgb2Zmc2V0UmlnaHQ9IjAiIG9mZnNldFRvcD0iMCIgb2Zmc2V0Qm90dG9tPSIwIiBjb25uZWN0PSIwIiBpZ25vcmVNYXJnaW49IjAiLz48L2hoOnBhcmFQcj48aGg6cGFyYVByIGlkPSI1IiB0YWJQcklEUmVmPSIxIiBjb25kZW5zZT0iMjAiIGZvbnRMaW5lSGVpZ2h0PSIwIiBzbmFwVG9HcmlkPSIxIiBzdXBwcmVzc0xpbmVOdW1iZXJzPSIwIiBjaGVja2VkPSIwIj48aGg6YWxpZ24gaG9yaXpvbnRhbD0iSlVTVElGWSIgdmVydGljYWw9IkJBU0VMSU5FIi8+PGhoOmhlYWRpbmcgdHlwZT0iT1VUTElORSIgaWRSZWY9IjAiIGxldmVsPSI1Ii8+PGhoOmJyZWFrU2V0dGluZyBicmVha0xhdGluV29yZD0iS0VFUF9XT1JEIiBicmVha05vbkxhdGluV29yZD0iS0VFUF9XT1JEIiB3aWRvd09ycGhhbj0iMCIga2VlcFdpdGhOZXh0PSIwIiBrZWVwTGluZXM9IjAiIHBhZ2VCcmVha0JlZm9yZT0iMCIgbGluZVdyYXA9IkJSRUFLIi8+PGhoOmF1dG9TcGFjaW5nIGVBc2lhbkVuZz0iMCIgZUFzaWFuTnVtPSIwIi8+PGhwOnN3aXRjaD48aHA6Y2FzZSBocDpyZXF1aXJlZC1uYW1lc3BhY2U9Imh0dHA6Ly93d3cuaGFuY29tLmNvLmtyL2h3cG1sLzIwMTYvSHdwVW5pdENoYXIiPjxoaDptYXJnaW4+PGhjOmludGVudCB2YWx1ZT0iMCIgdW5pdD0iSFdQVU5JVCIvPjxoYzpsZWZ0IHZhbHVlPSI2MDAwIiB1bml0PSJIV1BVTklUIi8+PGhjOnJpZ2h0IHZhbHVlPSIwIiB1bml0PSJIV1BVTklUIi8+PGhjOnByZXYgdmFsdWU9IjAiIHVuaXQ9IkhXUFVOSVQiLz48aGM6bmV4dCB2YWx1ZT0iMCIgdW5pdD0iSFdQVU5JVCIvPjwvaGg6bWFyZ2luPjxoaDpsaW5lU3BhY2luZyB0eXBlPSJQRVJDRU5UIiB2YWx1ZT0iMTYwIiB1bml0PSJIV1BVTklUIi8+PC9ocDpjYXNlPjxocDpkZWZhdWx0PjxoaDptYXJnaW4+PGhjOmludGVudCB2YWx1ZT0iMCIgdW5pdD0iSFdQVU5JVCIvPjxoYzpsZWZ0IHZhbHVlPSIxMjAwMCIgdW5pdD0iSFdQVU5JVCIvPjxoYzpyaWdodCB2YWx1ZT0iMCIgdW5pdD0iSFdQVU5JVCIvPjxoYzpwcmV2IHZhbHVlPSIwIiB1bml0PSJIV1BVTklUIi8+PGhjOm5leHQgdmFsdWU9IjAiIHVuaXQ9IkhXUFVOSVQiLz48L2hoOm1hcmdpbj48aGg6bGluZVNwYWNpbmcgdHlwZT0iUEVSQ0VOVCIgdmFsdWU9IjE2MCIgdW5pdD0iSFdQVU5JVCIvPjwvaHA6ZGVmYXVsdD48L2hwOnN3aXRjaD48aGg6Ym9yZGVyIGJvcmRlckZpbGxJRFJlZj0iMyIgb2Zmc2V0TGVmdD0iMCIgb2Zmc2V0UmlnaHQ9IjAiIG9mZnNldFRvcD0iMCIgb2Zmc2V0Qm90dG9tPSIwIiBjb25uZWN0PSIwIiBpZ25vcmVNYXJnaW49IjAiLz48L2hoOnBhcmFQcj48aGg6cGFyYVByIGlkPSI2IiB0YWJQcklEUmVmPSIxIiBjb25kZW5zZT0iMjAiIGZvbnRMaW5lSGVpZ2h0PSIwIiBzbmFwVG9HcmlkPSIxIiBzdXBwcmVzc0xpbmVOdW1iZXJzPSIwIiBjaGVja2VkPSIwIj48aGg6YWxpZ24gaG9yaXpvbnRhbD0iSlVTVElGWSIgdmVydGljYWw9IkJBU0VMSU5FIi8+PGhoOmhlYWRpbmcgdHlwZT0iT1VUTElORSIgaWRSZWY9IjAiIGxldmVsPSI0Ii8+PGhoOmJyZWFrU2V0dGluZyBicmVha0xhdGluV29yZD0iS0VFUF9XT1JEIiBicmVha05vbkxhdGluV29yZD0iS0VFUF9XT1JEIiB3aWRvd09ycGhhbj0iMCIga2VlcFdpdGhOZXh0PSIwIiBrZWVwTGluZXM9IjAiIHBhZ2VCcmVha0JlZm9yZT0iMCIgbGluZVdyYXA9IkJSRUFLIi8+PGhoOmF1dG9TcGFjaW5nIGVBc2lhbkVuZz0iMCIgZUFzaWFuTnVtPSIwIi8+PGhwOnN3aXRjaD48aHA6Y2FzZSBocDpyZXF1aXJlZC1uYW1lc3BhY2U9Imh0dHA6Ly93d3cuaGFuY29tLmNvLmtyL2h3cG1sLzIwMTYvSHdwVW5pdENoYXIiPjxoaDptYXJnaW4+PGhjOmludGVudCB2YWx1ZT0iMCIgdW5pdD0iSFdQVU5JVCIvPjxoYzpsZWZ0IHZhbHVlPSI1MDAwIiB1bml0PSJIV1BVTklUIi8+PGhjOnJpZ2h0IHZhbHVlPSIwIiB1bml0PSJIV1BVTklUIi8+PGhjOnByZXYgdmFsdWU9IjAiIHVuaXQ9IkhXUFVOSVQiLz48aGM6bmV4dCB2YWx1ZT0iMCIgdW5pdD0iSFdQVU5JVCIvPjwvaGg6bWFyZ2luPjxoaDpsaW5lU3BhY2luZyB0eXBlPSJQRVJDRU5UIiB2YWx1ZT0iMTYwIiB1bml0PSJIV1BVTklUIi8+PC9ocDpjYXNlPjxocDpkZWZhdWx0PjxoaDptYXJnaW4+PGhjOmludGVudCB2YWx1ZT0iMCIgdW5pdD0iSFdQVU5JVCIvPjxoYzpsZWZ0IHZhbHVlPSIxMDAwMCIgdW5pdD0iSFdQVU5JVCIvPjxoYzpyaWdodCB2YWx1ZT0iMCIgdW5pdD0iSFdQVU5JVCIvPjxoYzpwcmV2IHZhbHVlPSIwIiB1bml0PSJIV1BVTklUIi8+PGhjOm5leHQgdmFsdWU9IjAiIHVuaXQ9IkhXUFVOSVQiLz48L2hoOm1hcmdpbj48aGg6bGluZVNwYWNpbmcgdHlwZT0iUEVSQ0VOVCIgdmFsdWU9IjE2MCIgdW5pdD0iSFdQVU5JVCIvPjwvaHA6ZGVmYXVsdD48L2hwOnN3aXRjaD48aGg6Ym9yZGVyIGJvcmRlckZpbGxJRFJlZj0iMyIgb2Zmc2V0TGVmdD0iMCIgb2Zmc2V0UmlnaHQ9IjAiIG9mZnNldFRvcD0iMCIgb2Zmc2V0Qm90dG9tPSIwIiBjb25uZWN0PSIwIiBpZ25vcmVNYXJnaW49IjAiLz48L2hoOnBhcmFQcj48aGg6cGFyYVByIGlkPSI3IiB0YWJQcklEUmVmPSIxIiBjb25kZW5zZT0iMjAiIGZvbnRMaW5lSGVpZ2h0PSIwIiBzbmFwVG9HcmlkPSIxIiBzdXBwcmVzc0xpbmVOdW1iZXJzPSIwIiBjaGVja2VkPSIwIj48aGg6YWxpZ24gaG9yaXpvbnRhbD0iSlVTVElGWSIgdmVydGljYWw9IkJBU0VMSU5FIi8+PGhoOmhlYWRpbmcgdHlwZT0iT1VUTElORSIgaWRSZWY9IjAiIGxldmVsPSIzIi8+PGhoOmJyZWFrU2V0dGluZyBicmVha0xhdGluV29yZD0iS0VFUF9XT1JEIiBicmVha05vbkxhdGluV29yZD0iS0VFUF9XT1JEIiB3aWRvd09ycGhhbj0iMCIga2VlcFdpdGhOZXh0PSIwIiBrZWVwTGluZXM9IjAiIHBhZ2VCcmVha0JlZm9yZT0iMCIgbGluZVdyYXA9IkJSRUFLIi8+PGhoOmF1dG9TcGFjaW5nIGVBc2lhbkVuZz0iMCIgZUFzaWFuTnVtPSIwIi8+PGhwOnN3aXRjaD48aHA6Y2FzZSBocDpyZXF1aXJlZC1uYW1lc3BhY2U9Imh0dHA6Ly93d3cuaGFuY29tLmNvLmtyL2h3cG1sLzIwMTYvSHdwVW5pdENoYXIiPjxoaDptYXJnaW4+PGhjOmludGVudCB2YWx1ZT0iMCIgdW5pdD0iSFdQVU5JVCIvPjxoYzpsZWZ0IHZhbHVlPSI0MDAwIiB1bml0PSJIV1BVTklUIi8+PGhjOnJpZ2h0IHZhbHVlPSIwIiB1bml0PSJIV1BVTklUIi8+PGhjOnByZXYgdmFsdWU9IjAiIHVuaXQ9IkhXUFVOSVQiLz48aGM6bmV4dCB2YWx1ZT0iMCIgdW5pdD0iSFdQVU5JVCIvPjwvaGg6bWFyZ2luPjxoaDpsaW5lU3BhY2luZyB0eXBlPSJQRVJDRU5UIiB2YWx1ZT0iMTYwIiB1bml0PSJIV1BVTklUIi8+PC9ocDpjYXNlPjxocDpkZWZhdWx0PjxoaDptYXJnaW4+PGhjOmludGVudCB2YWx1ZT0iMCIgdW5pdD0iSFdQVU5JVCIvPjxoYzpsZWZ0IHZhbHVlPSI4MDAwIiB1bml0PSJIV1BVTklUIi8+PGhjOnJpZ2h0IHZhbHVlPSIwIiB1bml0PSJIV1BVTklUIi8+PGhjOnByZXYgdmFsdWU9IjAiIHVuaXQ9IkhXUFVOSVQiLz48aGM6bmV4dCB2YWx1ZT0iMCIgdW5pdD0iSFdQVU5JVCIvPjwvaGg6bWFyZ2luPjxoaDpsaW5lU3BhY2luZyB0eXBlPSJQRVJDRU5UIiB2YWx1ZT0iMTYwIiB1bml0PSJIV1BVTklUIi8+PC9ocDpkZWZhdWx0PjwvaHA6c3dpdGNoPjxoaDpib3JkZXIgYm9yZGVyRmlsbElEUmVmPSIzIiBvZmZzZXRMZWZ0PSIwIiBvZmZzZXRSaWdodD0iMCIgb2Zmc2V0VG9wPSIwIiBvZmZzZXRCb3R0b209IjAiIGNvbm5lY3Q9IjAiIGlnbm9yZU1hcmdpbj0iMCIvPjwvaGg6cGFyYVByPjxoaDpwYXJhUHIgaWQ9IjgiIHRhYlBySURSZWY9IjEiIGNvbmRlbnNlPSIyMCIgZm9udExpbmVIZWlnaHQ9IjAiIHNuYXBUb0dyaWQ9IjEiIHN1cHByZXNzTGluZU51bWJlcnM9IjAiIGNoZWNrZWQ9IjAiPjxoaDphbGlnbiBob3Jpem9udGFsPSJKVVNUSUZZIiB2ZXJ0aWNhbD0iQkFTRUxJTkUiLz48aGg6aGVhZGluZyB0eXBlPSJPVVRMSU5FIiBpZFJlZj0iMCIgbGV2ZWw9IjIiLz48aGg6YnJlYWtTZXR0aW5nIGJyZWFrTGF0aW5Xb3JkPSJLRUVQX1dPUkQiIGJyZWFrTm9uTGF0aW5Xb3JkPSJLRUVQX1dPUkQiIHdpZG93T3JwaGFuPSIwIiBrZWVwV2l0aE5leHQ9IjAiIGtlZXBMaW5lcz0iMCIgcGFnZUJyZWFrQmVmb3JlPSIwIiBsaW5lV3JhcD0iQlJFQUsiLz48aGg6YXV0b1NwYWNpbmcgZUFzaWFuRW5nPSIwIiBlQXNpYW5OdW09IjAiLz48aHA6c3dpdGNoPjxocDpjYXNlIGhwOnJlcXVpcmVkLW5hbWVzcGFjZT0iaHR0cDovL3d3dy5oYW5jb20uY28ua3IvaHdwbWwvMjAxNi9Id3BVbml0Q2hhciI+PGhoOm1hcmdpbj48aGM6aW50ZW50IHZhbHVlPSIwIiB1bml0PSJIV1BVTklUIi8+PGhjOmxlZnQgdmFsdWU9IjMwMDAiIHVuaXQ9IkhXUFVOSVQiLz48aGM6cmlnaHQgdmFsdWU9IjAiIHVuaXQ9IkhXUFVOSVQiLz48aGM6cHJldiB2YWx1ZT0iMCIgdW5pdD0iSFdQVU5JVCIvPjxoYzpuZXh0IHZhbHVlPSIwIiB1bml0PSJIV1BVTklUIi8+PC9oaDptYXJnaW4+PGhoOmxpbmVTcGFjaW5nIHR5cGU9IlBFUkNFTlQiIHZhbHVlPSIxNjAiIHVuaXQ9IkhXUFVOSVQiLz48L2hwOmNhc2U+PGhwOmRlZmF1bHQ+PGhoOm1hcmdpbj48aGM6aW50ZW50IHZhbHVlPSIwIiB1bml0PSJIV1BVTklUIi8+PGhjOmxlZnQgdmFsdWU9IjYwMDAiIHVuaXQ9IkhXUFVOSVQiLz48aGM6cmlnaHQgdmFsdWU9IjAiIHVuaXQ9IkhXUFVOSVQiLz48aGM6cHJldiB2YWx1ZT0iMCIgdW5pdD0iSFdQVU5JVCIvPjxoYzpuZXh0IHZhbHVlPSIwIiB1bml0PSJIV1BVTklUIi8+PC9oaDptYXJnaW4+PGhoOmxpbmVTcGFjaW5nIHR5cGU9IlBFUkNFTlQiIHZhbHVlPSIxNjAiIHVuaXQ9IkhXUFVOSVQiLz48L2hwOmRlZmF1bHQ+PC9ocDpzd2l0Y2g+PGhoOmJvcmRlciBib3JkZXJGaWxsSURSZWY9IjMiIG9mZnNldExlZnQ9IjAiIG9mZnNldFJpZ2h0PSIwIiBvZmZzZXRUb3A9IjAiIG9mZnNldEJvdHRvbT0iMCIgY29ubmVjdD0iMCIgaWdub3JlTWFyZ2luPSIwIi8+PC9oaDpwYXJhUHI+PGhoOnBhcmFQciBpZD0iOSIgdGFiUHJJRFJlZj0iMSIgY29uZGVuc2U9IjIwIiBmb250TGluZUhlaWdodD0iMCIgc25hcFRvR3JpZD0iMSIgc3VwcHJlc3NMaW5lTnVtYmVycz0iMCIgY2hlY2tlZD0iMCI+PGhoOmFsaWduIGhvcml6b250YWw9IkpVU1RJRlkiIHZlcnRpY2FsPSJCQVNFTElORSIvPjxoaDpoZWFkaW5nIHR5cGU9Ik9VVExJTkUiIGlkUmVmPSIwIiBsZXZlbD0iMSIvPjxoaDpicmVha1NldHRpbmcgYnJlYWtMYXRpbldvcmQ9IktFRVBfV09SRCIgYnJlYWtOb25MYXRpbldvcmQ9IktFRVBfV09SRCIgd2lkb3dPcnBoYW49IjAiIGtlZXBXaXRoTmV4dD0iMCIga2VlcExpbmVzPSIwIiBwYWdlQnJlYWtCZWZvcmU9IjAiIGxpbmVXcmFwPSJCUkVBSyIvPjxoaDphdXRvU3BhY2luZyBlQXNpYW5Fbmc9IjAiIGVBc2lhbk51bT0iMCIvPjxocDpzd2l0Y2g+PGhwOmNhc2UgaHA6cmVxdWlyZWQtbmFtZXNwYWNlPSJodHRwOi8vd3d3LmhhbmNvbS5jby5rci9od3BtbC8yMDE2L0h3cFVuaXRDaGFyIj48aGg6bWFyZ2luPjxoYzppbnRlbnQgdmFsdWU9IjAiIHVuaXQ9IkhXUFVOSVQiLz48aGM6bGVmdCB2YWx1ZT0iMjAwMCIgdW5pdD0iSFdQVU5JVCIvPjxoYzpyaWdodCB2YWx1ZT0iMCIgdW5pdD0iSFdQVU5JVCIvPjxoYzpwcmV2IHZhbHVlPSIwIiB1bml0PSJIV1BVTklUIi8+PGhjOm5leHQgdmFsdWU9IjAiIHVuaXQ9IkhXUFVOSVQiLz48L2hoOm1hcmdpbj48aGg6bGluZVNwYWNpbmcgdHlwZT0iUEVSQ0VOVCIgdmFsdWU9IjE2MCIgdW5pdD0iSFdQVU5JVCIvPjwvaHA6Y2FzZT48aHA6ZGVmYXVsdD48aGg6bWFyZ2luPjxoYzppbnRlbnQgdmFsdWU9IjAiIHVuaXQ9IkhXUFVOSVQiLz48aGM6bGVmdCB2YWx1ZT0iNDAwMCIgdW5pdD0iSFdQVU5JVCIvPjxoYzpyaWdodCB2YWx1ZT0iMCIgdW5pdD0iSFdQVU5JVCIvPjxoYzpwcmV2IHZhbHVlPSIwIiB1bml0PSJIV1BVTklUIi8+PGhjOm5leHQgdmFsdWU9IjAiIHVuaXQ9IkhXUFVOSVQiLz48L2hoOm1hcmdpbj48aGg6bGluZVNwYWNpbmcgdHlwZT0iUEVSQ0VOVCIgdmFsdWU9IjE2MCIgdW5pdD0iSFdQVU5JVCIvPjwvaHA6ZGVmYXVsdD48L2hwOnN3aXRjaD48aGg6Ym9yZGVyIGJvcmRlckZpbGxJRFJlZj0iMyIgb2Zmc2V0TGVmdD0iMCIgb2Zmc2V0UmlnaHQ9IjAiIG9mZnNldFRvcD0iMCIgb2Zmc2V0Qm90dG9tPSIwIiBjb25uZWN0PSIwIiBpZ25vcmVNYXJnaW49IjAiLz48L2hoOnBhcmFQcj48aGg6cGFyYVByIGlkPSIxMCIgdGFiUHJJRFJlZj0iMSIgY29uZGVuc2U9IjIwIiBmb250TGluZUhlaWdodD0iMCIgc25hcFRvR3JpZD0iMSIgc3VwcHJlc3NMaW5lTnVtYmVycz0iMCIgY2hlY2tlZD0iMCI+PGhoOmFsaWduIGhvcml6b250YWw9IkpVU1RJRlkiIHZlcnRpY2FsPSJCQVNFTElORSIvPjxoaDpoZWFkaW5nIHR5cGU9Ik9VVExJTkUiIGlkUmVmPSIwIiBsZXZlbD0iMCIvPjxoaDpicmVha1NldHRpbmcgYnJlYWtMYXRpbldvcmQ9IktFRVBfV09SRCIgYnJlYWtOb25MYXRpbldvcmQ9IktFRVBfV09SRCIgd2lkb3dPcnBoYW49IjAiIGtlZXBXaXRoTmV4dD0iMCIga2VlcExpbmVzPSIwIiBwYWdlQnJlYWtCZWZvcmU9IjAiIGxpbmVXcmFwPSJCUkVBSyIvPjxoaDphdXRvU3BhY2luZyBlQXNpYW5Fbmc9IjAiIGVBc2lhbk51bT0iMCIvPjxocDpzd2l0Y2g+PGhwOmNhc2UgaHA6cmVxdWlyZWQtbmFtZXNwYWNlPSJodHRwOi8vd3d3LmhhbmNvbS5jby5rci9od3BtbC8yMDE2L0h3cFVuaXRDaGFyIj48aGg6bWFyZ2luPjxoYzppbnRlbnQgdmFsdWU9IjAiIHVuaXQ9IkhXUFVOSVQiLz48aGM6bGVmdCB2YWx1ZT0iMTAwMCIgdW5pdD0iSFdQVU5JVCIvPjxoYzpyaWdodCB2YWx1ZT0iMCIgdW5pdD0iSFdQVU5JVCIvPjxoYzpwcmV2IHZhbHVlPSIwIiB1bml0PSJIV1BVTklUIi8+PGhjOm5leHQgdmFsdWU9IjAiIHVuaXQ9IkhXUFVOSVQiLz48L2hoOm1hcmdpbj48aGg6bGluZVNwYWNpbmcgdHlwZT0iUEVSQ0VOVCIgdmFsdWU9IjE2MCIgdW5pdD0iSFdQVU5JVCIvPjwvaHA6Y2FzZT48aHA6ZGVmYXVsdD48aGg6bWFyZ2luPjxoYzppbnRlbnQgdmFsdWU9IjAiIHVuaXQ9IkhXUFVOSVQiLz48aGM6bGVmdCB2YWx1ZT0iMjAwMCIgdW5pdD0iSFdQVU5JVCIvPjxoYzpyaWdodCB2YWx1ZT0iMCIgdW5pdD0iSFdQVU5JVCIvPjxoYzpwcmV2IHZhbHVlPSIwIiB1bml0PSJIV1BVTklUIi8+PGhjOm5leHQgdmFsdWU9IjAiIHVuaXQ9IkhXUFVOSVQiLz48L2hoOm1hcmdpbj48aGg6bGluZVNwYWNpbmcgdHlwZT0iUEVSQ0VOVCIgdmFsdWU9IjE2MCIgdW5pdD0iSFdQVU5JVCIvPjwvaHA6ZGVmYXVsdD48L2hwOnN3aXRjaD48aGg6Ym9yZGVyIGJvcmRlckZpbGxJRFJlZj0iMyIgb2Zmc2V0TGVmdD0iMCIgb2Zmc2V0UmlnaHQ9IjAiIG9mZnNldFRvcD0iMCIgb2Zmc2V0Qm90dG9tPSIwIiBjb25uZWN0PSIwIiBpZ25vcmVNYXJnaW49IjAiLz48L2hoOnBhcmFQcj48aGg6cGFyYVByIGlkPSIxMSIgdGFiUHJJRFJlZj0iMCIgY29uZGVuc2U9IjAiIGZvbnRMaW5lSGVpZ2h0PSIwIiBzbmFwVG9HcmlkPSIxIiBzdXBwcmVzc0xpbmVOdW1iZXJzPSIwIiBjaGVja2VkPSIwIj48aGg6YWxpZ24gaG9yaXpvbnRhbD0iSlVTVElGWSIgdmVydGljYWw9IkJBU0VMSU5FIi8+PGhoOmhlYWRpbmcgdHlwZT0iTk9ORSIgaWRSZWY9IjAiIGxldmVsPSIwIi8+PGhoOmJyZWFrU2V0dGluZyBicmVha0xhdGluV29yZD0iS0VFUF9XT1JEIiBicmVha05vbkxhdGluV29yZD0iS0VFUF9XT1JEIiB3aWRvd09ycGhhbj0iMCIga2VlcFdpdGhOZXh0PSIwIiBrZWVwTGluZXM9IjAiIHBhZ2VCcmVha0JlZm9yZT0iMCIgbGluZVdyYXA9IkJSRUFLIi8+PGhoOmF1dG9TcGFjaW5nIGVBc2lhbkVuZz0iMCIgZUFzaWFuTnVtPSIwIi8+PGhwOnN3aXRjaD48aHA6Y2FzZSBocDpyZXF1aXJlZC1uYW1lc3BhY2U9Imh0dHA6Ly93d3cuaGFuY29tLmNvLmtyL2h3cG1sLzIwMTYvSHdwVW5pdENoYXIiPjxoaDptYXJnaW4+PGhjOmludGVudCB2YWx1ZT0iMCIgdW5pdD0iSFdQVU5JVCIvPjxoYzpsZWZ0IHZhbHVlPSIxNTAwIiB1bml0PSJIV1BVTklUIi8+PGhjOnJpZ2h0IHZhbHVlPSIwIiB1bml0PSJIV1BVTklUIi8+PGhjOnByZXYgdmFsdWU9IjAiIHVuaXQ9IkhXUFVOSVQiLz48aGM6bmV4dCB2YWx1ZT0iMCIgdW5pdD0iSFdQVU5JVCIvPjwvaGg6bWFyZ2luPjxoaDpsaW5lU3BhY2luZyB0eXBlPSJQRVJDRU5UIiB2YWx1ZT0iMTYwIiB1bml0PSJIV1BVTklUIi8+PC9ocDpjYXNlPjxocDpkZWZhdWx0PjxoaDptYXJnaW4+PGhjOmludGVudCB2YWx1ZT0iMCIgdW5pdD0iSFdQVU5JVCIvPjxoYzpsZWZ0IHZhbHVlPSIzMDAwIiB1bml0PSJIV1BVTklUIi8+PGhjOnJpZ2h0IHZhbHVlPSIwIiB1bml0PSJIV1BVTklUIi8+PGhjOnByZXYgdmFsdWU9IjAiIHVuaXQ9IkhXUFVOSVQiLz48aGM6bmV4dCB2YWx1ZT0iMCIgdW5pdD0iSFdQVU5JVCIvPjwvaGg6bWFyZ2luPjxoaDpsaW5lU3BhY2luZyB0eXBlPSJQRVJDRU5UIiB2YWx1ZT0iMTYwIiB1bml0PSJIV1BVTklUIi8+PC9ocDpkZWZhdWx0PjwvaHA6c3dpdGNoPjxoaDpib3JkZXIgYm9yZGVyRmlsbElEUmVmPSIzIiBvZmZzZXRMZWZ0PSIwIiBvZmZzZXRSaWdodD0iMCIgb2Zmc2V0VG9wPSIwIiBvZmZzZXRCb3R0b209IjAiIGNvbm5lY3Q9IjAiIGlnbm9yZU1hcmdpbj0iMCIvPjwvaGg6cGFyYVByPjxoaDpwYXJhUHIgaWQ9IjEyIiB0YWJQcklEUmVmPSIwIiBjb25kZW5zZT0iMCIgZm9udExpbmVIZWlnaHQ9IjAiIHNuYXBUb0dyaWQ9IjEiIHN1cHByZXNzTGluZU51bWJlcnM9IjAiIGNoZWNrZWQ9IjAiPjxoaDphbGlnbiBob3Jpem9udGFsPSJMRUZUIiB2ZXJ0aWNhbD0iQ0VOVEVSIi8+PGhoOmhlYWRpbmcgdHlwZT0iTk9ORSIgaWRSZWY9IjAiIGxldmVsPSIwIi8+PGhoOmJyZWFrU2V0dGluZyBicmVha0xhdGluV29yZD0iS0VFUF9XT1JEIiBicmVha05vbkxhdGluV29yZD0iQlJFQUtfV09SRCIgd2lkb3dPcnBoYW49IjAiIGtlZXBXaXRoTmV4dD0iMCIga2VlcExpbmVzPSIwIiBwYWdlQnJlYWtCZWZvcmU9IjAiIGxpbmVXcmFwPSJCUkVBSyIvPjxoaDphdXRvU3BhY2luZyBlQXNpYW5Fbmc9IjAiIGVBc2lhbk51bT0iMCIvPjxocDpzd2l0Y2g+PGhwOmNhc2UgaHA6cmVxdWlyZWQtbmFtZXNwYWNlPSJodHRwOi8vd3d3LmhhbmNvbS5jby5rci9od3BtbC8yMDE2L0h3cFVuaXRDaGFyIj48aGg6bWFyZ2luPjxoYzppbnRlbnQgdmFsdWU9IjAiIHVuaXQ9IkhXUFVOSVQiLz48aGM6bGVmdCB2YWx1ZT0iMCIgdW5pdD0iSFdQVU5JVCIvPjxoYzpyaWdodCB2YWx1ZT0iMCIgdW5pdD0iSFdQVU5JVCIvPjxoYzpwcmV2IHZhbHVlPSIwIiB1bml0PSJIV1BVTklUIi8+PGhjOm5leHQgdmFsdWU9IjAiIHVuaXQ9IkhXUFVOSVQiLz48L2hoOm1hcmdpbj48aGg6bGluZVNwYWNpbmcgdHlwZT0iUEVSQ0VOVCIgdmFsdWU9IjEwMCIgdW5pdD0iSFdQVU5JVCIvPjwvaHA6Y2FzZT48aHA6ZGVmYXVsdD48aGg6bWFyZ2luPjxoYzppbnRlbnQgdmFsdWU9IjAiIHVuaXQ9IkhXUFVOSVQiLz48aGM6bGVmdCB2YWx1ZT0iMCIgdW5pdD0iSFdQVU5JVCIvPjxoYzpyaWdodCB2YWx1ZT0iMCIgdW5pdD0iSFdQVU5JVCIvPjxoYzpwcmV2IHZhbHVlPSIwIiB1bml0PSJIV1BVTklUIi8+PGhjOm5leHQgdmFsdWU9IjAiIHVuaXQ9IkhXUFVOSVQiLz48L2hoOm1hcmdpbj48aGg6bGluZVNwYWNpbmcgdHlwZT0iUEVSQ0VOVCIgdmFsdWU9IjEwMCIgdW5pdD0iSFdQVU5JVCIvPjwvaHA6ZGVmYXVsdD48L2hwOnN3aXRjaD48aGg6Ym9yZGVyIGJvcmRlckZpbGxJRFJlZj0iNCIgb2Zmc2V0TGVmdD0iMCIgb2Zmc2V0UmlnaHQ9IjAiIG9mZnNldFRvcD0iMCIgb2Zmc2V0Qm90dG9tPSIwIiBjb25uZWN0PSIwIiBpZ25vcmVNYXJnaW49IjAiLz48L2hoOnBhcmFQcj48aGg6cGFyYVByIGlkPSIxMyIgdGFiUHJJRFJlZj0iMCIgY29uZGVuc2U9IjAiIGZvbnRMaW5lSGVpZ2h0PSIwIiBzbmFwVG9HcmlkPSIxIiBzdXBwcmVzc0xpbmVOdW1iZXJzPSIwIiBjaGVja2VkPSIwIj48aGg6YWxpZ24gaG9yaXpvbnRhbD0iQ0VOVEVSIiB2ZXJ0aWNhbD0iQkFTRUxJTkUiLz48aGg6aGVhZGluZyB0eXBlPSJOT05FIiBpZFJlZj0iMCIgbGV2ZWw9IjAiLz48aGg6YnJlYWtTZXR0aW5nIGJyZWFrTGF0aW5Xb3JkPSJLRUVQX1dPUkQiIGJyZWFrTm9uTGF0aW5Xb3JkPSJCUkVBS19XT1JEIiB3aWRvd09ycGhhbj0iMCIga2VlcFdpdGhOZXh0PSIwIiBrZWVwTGluZXM9IjAiIHBhZ2VCcmVha0JlZm9yZT0iMCIgbGluZVdyYXA9IkJSRUFLIi8+PGhoOmF1dG9TcGFjaW5nIGVBc2lhbkVuZz0iMCIgZUFzaWFuTnVtPSIwIi8+PGhwOnN3aXRjaD48aHA6Y2FzZSBocDpyZXF1aXJlZC1uYW1lc3BhY2U9Imh0dHA6Ly93d3cuaGFuY29tLmNvLmtyL2h3cG1sLzIwMTYvSHdwVW5pdENoYXIiPjxoaDptYXJnaW4+PGhjOmludGVudCB2YWx1ZT0iMCIgdW5pdD0iSFdQVU5JVCIvPjxoYzpsZWZ0IHZhbHVlPSIwIiB1bml0PSJIV1BVTklUIi8+PGhjOnJpZ2h0IHZhbHVlPSIwIiB1bml0PSJIV1BVTklUIi8+PGhjOnByZXYgdmFsdWU9IjAiIHVuaXQ9IkhXUFVOSVQiLz48aGM6bmV4dCB2YWx1ZT0iMCIgdW5pdD0iSFdQVU5JVCIvPjwvaGg6bWFyZ2luPjxoaDpsaW5lU3BhY2luZyB0eXBlPSJQRVJDRU5UIiB2YWx1ZT0iMTYwIiB1bml0PSJIV1BVTklUIi8+PC9ocDpjYXNlPjxocDpkZWZhdWx0PjxoaDptYXJnaW4+PGhjOmludGVudCB2YWx1ZT0iMCIgdW5pdD0iSFdQVU5JVCIvPjxoYzpsZWZ0IHZhbHVlPSIwIiB1bml0PSJIV1BVTklUIi8+PGhjOnJpZ2h0IHZhbHVlPSIwIiB1bml0PSJIV1BVTklUIi8+PGhjOnByZXYgdmFsdWU9IjAiIHVuaXQ9IkhXUFVOSVQiLz48aGM6bmV4dCB2YWx1ZT0iMCIgdW5pdD0iSFdQVU5JVCIvPjwvaGg6bWFyZ2luPjxoaDpsaW5lU3BhY2luZyB0eXBlPSJQRVJDRU5UIiB2YWx1ZT0iMTYwIiB1bml0PSJIV1BVTklUIi8+PC9ocDpkZWZhdWx0PjwvaHA6c3dpdGNoPjxoaDpib3JkZXIgYm9yZGVyRmlsbElEUmVmPSIzIiBvZmZzZXRMZWZ0PSIwIiBvZmZzZXRSaWdodD0iMCIgb2Zmc2V0VG9wPSIwIiBvZmZzZXRCb3R0b209IjAiIGNvbm5lY3Q9IjAiIGlnbm9yZU1hcmdpbj0iMCIvPjwvaGg6cGFyYVByPjxoaDpwYXJhUHIgaWQ9IjE0IiB0YWJQcklEUmVmPSIwIiBjb25kZW5zZT0iMCIgZm9udExpbmVIZWlnaHQ9IjAiIHNuYXBUb0dyaWQ9IjEiIHN1cHByZXNzTGluZU51bWJlcnM9IjAiIGNoZWNrZWQ9IjAiPjxoaDphbGlnbiBob3Jpem9udGFsPSJDRU5URVIiIHZlcnRpY2FsPSJCQVNFTElORSIvPjxoaDpoZWFkaW5nIHR5cGU9Ik5PTkUiIGlkUmVmPSIwIiBsZXZlbD0iMCIvPjxoaDpicmVha1NldHRpbmcgYnJlYWtMYXRpbldvcmQ9IktFRVBfV09SRCIgYnJlYWtOb25MYXRpbldvcmQ9IkJSRUFLX1dPUkQiIHdpZG93T3JwaGFuPSIwIiBrZWVwV2l0aE5leHQ9IjAiIGtlZXBMaW5lcz0iMCIgcGFnZUJyZWFrQmVmb3JlPSIwIiBsaW5lV3JhcD0iQlJFQUsiLz48aGg6YXV0b1NwYWNpbmcgZUFzaWFuRW5nPSIwIiBlQXNpYW5OdW09IjAiLz48aHA6c3dpdGNoPjxocDpjYXNlIGhwOnJlcXVpcmVkLW5hbWVzcGFjZT0iaHR0cDovL3d3dy5oYW5jb20uY28ua3IvaHdwbWwvMjAxNi9Id3BVbml0Q2hhciI+PGhoOm1hcmdpbj48aGM6aW50ZW50IHZhbHVlPSIwIiB1bml0PSJIV1BVTklUIi8+PGhjOmxlZnQgdmFsdWU9IjAiIHVuaXQ9IkhXUFVOSVQiLz48aGM6cmlnaHQgdmFsdWU9IjAiIHVuaXQ9IkhXUFVOSVQiLz48aGM6cHJldiB2YWx1ZT0iMCIgdW5pdD0iSFdQVU5JVCIvPjxoYzpuZXh0IHZhbHVlPSIwIiB1bml0PSJIV1BVTklUIi8+PC9oaDptYXJnaW4+PGhoOmxpbmVTcGFjaW5nIHR5cGU9IlBFUkNFTlQiIHZhbHVlPSIxMzAiIHVuaXQ9IkhXUFVOSVQiLz48L2hwOmNhc2U+PGhwOmRlZmF1bHQ+PGhoOm1hcmdpbj48aGM6aW50ZW50IHZhbHVlPSIwIiB1bml0PSJIV1BVTklUIi8+PGhjOmxlZnQgdmFsdWU9IjAiIHVuaXQ9IkhXUFVOSVQiLz48aGM6cmlnaHQgdmFsdWU9IjAiIHVuaXQ9IkhXUFVOSVQiLz48aGM6cHJldiB2YWx1ZT0iMCIgdW5pdD0iSFdQVU5JVCIvPjxoYzpuZXh0IHZhbHVlPSIwIiB1bml0PSJIV1BVTklUIi8+PC9oaDptYXJnaW4+PGhoOmxpbmVTcGFjaW5nIHR5cGU9IlBFUkNFTlQiIHZhbHVlPSIxMzAiIHVuaXQ9IkhXUFVOSVQiLz48L2hwOmRlZmF1bHQ+PC9ocDpzd2l0Y2g+PGhoOmJvcmRlciBib3JkZXJGaWxsSURSZWY9IjMiIG9mZnNldExlZnQ9IjAiIG9mZnNldFJpZ2h0PSIwIiBvZmZzZXRUb3A9IjAiIG9mZnNldEJvdHRvbT0iMCIgY29ubmVjdD0iMCIgaWdub3JlTWFyZ2luPSIwIi8+PC9oaDpwYXJhUHI+PC9oaDpwYXJhUHJvcGVydGllcz48aGg6c3R5bGVzIGl0ZW1DbnQ9IjE1Ij48aGg6c3R5bGUgaWQ9IjAiIHR5cGU9IlBBUkEiIG5hbWU9IuuwlO2Dleq4gCIgZW5nTmFtZT0iTm9ybWFsIiBwYXJhUHJJRFJlZj0iMCIgY2hhclBySURSZWY9IjQiIG5leHRTdHlsZUlEUmVmPSIwIiBsYW5nSUQ9IjEwNDIiIGxvY2tGb3JtPSIwIi8+PGhoOnN0eWxlIGlkPSIxIiB0eXBlPSJQQVJBIiBuYW1lPSLrs7jrrLgiIGVuZ05hbWU9IkJvZHkiIHBhcmFQcklEUmVmPSIxMSIgY2hhclBySURSZWY9IjQiIG5leHRTdHlsZUlEUmVmPSIxIiBsYW5nSUQ9IjEwNDIiIGxvY2tGb3JtPSIwIi8+PGhoOnN0eWxlIGlkPSIyIiB0eXBlPSJQQVJBIiBuYW1lPSLqsJzsmpQgMSIgZW5nTmFtZT0iT3V0bGluZSAxIiBwYXJhUHJJRFJlZj0iMTAiIGNoYXJQcklEUmVmPSI0IiBuZXh0U3R5bGVJRFJlZj0iMiIgbGFuZ0lEPSIxMDQyIiBsb2NrRm9ybT0iMCIvPjxoaDpzdHlsZSBpZD0iMyIgdHlwZT0iUEFSQSIgbmFtZT0i6rCc7JqUIDIiIGVuZ05hbWU9Ik91dGxpbmUgMiIgcGFyYVBySURSZWY9IjkiIGNoYXJQcklEUmVmPSI0IiBuZXh0U3R5bGVJRFJlZj0iMyIgbGFuZ0lEPSIxMDQyIiBsb2NrRm9ybT0iMCIvPjxoaDpzdHlsZSBpZD0iNCIgdHlwZT0iUEFSQSIgbmFtZT0i6rCc7JqUIDMiIGVuZ05hbWU9Ik91dGxpbmUgMyIgcGFyYVBySURSZWY9IjgiIGNoYXJQcklEUmVmPSI0IiBuZXh0U3R5bGVJRFJlZj0iNCIgbGFuZ0lEPSIxMDQyIiBsb2NrRm9ybT0iMCIvPjxoaDpzdHlsZSBpZD0iNSIgdHlwZT0iUEFSQSIgbmFtZT0i6rCc7JqUIDQiIGVuZ05hbWU9Ik91dGxpbmUgNCIgcGFyYVBySURSZWY9IjciIGNoYXJQcklEUmVmPSI0IiBuZXh0U3R5bGVJRFJlZj0iNSIgbGFuZ0lEPSIxMDQyIiBsb2NrRm9ybT0iMCIvPjxoaDpzdHlsZSBpZD0iNiIgdHlwZT0iUEFSQSIgbmFtZT0i6rCc7JqUIDUiIGVuZ05hbWU9Ik91dGxpbmUgNSIgcGFyYVBySURSZWY9IjYiIGNoYXJQcklEUmVmPSI0IiBuZXh0U3R5bGVJRFJlZj0iNiIgbGFuZ0lEPSIxMDQyIiBsb2NrRm9ybT0iMCIvPjxoaDpzdHlsZSBpZD0iNyIgdHlwZT0iUEFSQSIgbmFtZT0i6rCc7JqUIDYiIGVuZ05hbWU9Ik91dGxpbmUgNiIgcGFyYVBySURSZWY9IjUiIGNoYXJQcklEUmVmPSI0IiBuZXh0U3R5bGVJRFJlZj0iNyIgbGFuZ0lEPSIxMDQyIiBsb2NrRm9ybT0iMCIvPjxoaDpzdHlsZSBpZD0iOCIgdHlwZT0iUEFSQSIgbmFtZT0i6rCc7JqUIDciIGVuZ05hbWU9Ik91dGxpbmUgNyIgcGFyYVBySURSZWY9IjQiIGNoYXJQcklEUmVmPSI0IiBuZXh0U3R5bGVJRFJlZj0iOCIgbGFuZ0lEPSIxMDQyIiBsb2NrRm9ybT0iMCIvPjxoaDpzdHlsZSBpZD0iOSIgdHlwZT0iUEFSQSIgbmFtZT0i7Kq9IOuyiO2YuCIgZW5nTmFtZT0iUGFnZSBOdW1iZXIiIHBhcmFQcklEUmVmPSIwIiBjaGFyUHJJRFJlZj0iMCIgbmV4dFN0eWxlSURSZWY9IjkiIGxhbmdJRD0iMTA0MiIgbG9ja0Zvcm09IjAiLz48aGg6c3R5bGUgaWQ9IjEwIiB0eXBlPSJQQVJBIiBuYW1lPSLrqLjrpqzrp5AiIGVuZ05hbWU9IkhlYWRlciIgcGFyYVBySURSZWY9IjMiIGNoYXJQcklEUmVmPSIxIiBuZXh0U3R5bGVJRFJlZj0iMTAiIGxhbmdJRD0iMTA0MiIgbG9ja0Zvcm09IjAiLz48aGg6c3R5bGUgaWQ9IjExIiB0eXBlPSJQQVJBIiBuYW1lPSLqsIHso7wiIGVuZ05hbWU9IkZvb3Rub3RlIiBwYXJhUHJJRFJlZj0iMiIgY2hhclBySURSZWY9IjIiIG5leHRTdHlsZUlEUmVmPSIxMSIgbGFuZ0lEPSIxMDQyIiBsb2NrRm9ybT0iMCIvPjxoaDpzdHlsZSBpZD0iMTIiIHR5cGU9IlBBUkEiIG5hbWU9IuuvuOyjvCIgZW5nTmFtZT0iRW5kbm90ZSIgcGFyYVBySURSZWY9IjIiIGNoYXJQcklEUmVmPSIyIiBuZXh0U3R5bGVJRFJlZj0iMTIiIGxhbmdJRD0iMTA0MiIgbG9ja0Zvcm09IjAiLz48aGg6c3R5bGUgaWQ9IjEzIiB0eXBlPSJQQVJBIiBuYW1lPSLrqZTrqqgiIGVuZ05hbWU9Ik1lbW8iIHBhcmFQcklEUmVmPSIxIiBjaGFyUHJJRFJlZj0iMyIgbmV4dFN0eWxlSURSZWY9IjEzIiBsYW5nSUQ9IjEwNDIiIGxvY2tGb3JtPSIwIi8+PGhoOnN0eWxlIGlkPSIxNCIgdHlwZT0iUEFSQSIgbmFtZT0ieGw2NSIgZW5nTmFtZT0ieGw2NSIgcGFyYVBySURSZWY9IjEyIiBjaGFyUHJJRFJlZj0iNSIgbmV4dFN0eWxlSURSZWY9IjE0IiBsYW5nSUQ9IjEwNDIiIGxvY2tGb3JtPSIwIi8+PC9oaDpzdHlsZXM+PC9oaDpyZWZMaXN0PjxoaDpjb21wYXRpYmxlRG9jdW1lbnQgdGFyZ2V0UHJvZ3JhbT0iSFdQMjAxWCI+PGhoOmxheW91dENvbXBhdGliaWxpdHkvPjwvaGg6Y29tcGF0aWJsZURvY3VtZW50PjxoaDpkb2NPcHRpb24+PGhoOmxpbmtpbmZvIHBhdGg9IiIgcGFnZUluaGVyaXQ9IjAiIGZvb3Rub3RlSW5oZXJpdD0iMCIvPjwvaGg6ZG9jT3B0aW9uPjxoaDp0cmFja2NoYWdlQ29uZmlnIGZsYWdzPSI1NiIvPjwvaGg6aGVhZD4="], ["Contents/section0.xml", "PD94bWwgdmVyc2lvbj0iMS4wIiBlbmNvZGluZz0iVVRGLTgiIHN0YW5kYWxvbmU9InllcyIgPz48aHM6c2VjIHhtbG5zOmhhPSJodHRwOi8vd3d3LmhhbmNvbS5jby5rci9od3BtbC8yMDExL2FwcCIgeG1sbnM6aHA9Imh0dHA6Ly93d3cuaGFuY29tLmNvLmtyL2h3cG1sLzIwMTEvcGFyYWdyYXBoIiB4bWxuczpocDEwPSJodHRwOi8vd3d3LmhhbmNvbS5jby5rci9od3BtbC8yMDE2L3BhcmFncmFwaCIgeG1sbnM6aHM9Imh0dHA6Ly93d3cuaGFuY29tLmNvLmtyL2h3cG1sLzIwMTEvc2VjdGlvbiIgeG1sbnM6aGM9Imh0dHA6Ly93d3cuaGFuY29tLmNvLmtyL2h3cG1sLzIwMTEvY29yZSIgeG1sbnM6aGg9Imh0dHA6Ly93d3cuaGFuY29tLmNvLmtyL2h3cG1sLzIwMTEvaGVhZCIgeG1sbnM6aGhzPSJodHRwOi8vd3d3LmhhbmNvbS5jby5rci9od3BtbC8yMDExL2hpc3RvcnkiIHhtbG5zOmhtPSJodHRwOi8vd3d3LmhhbmNvbS5jby5rci9od3BtbC8yMDExL21hc3Rlci1wYWdlIiB4bWxuczpocGY9Imh0dHA6Ly93d3cuaGFuY29tLmNvLmtyL3NjaGVtYS8yMDExL2hwZiIgeG1sbnM6ZGM9Imh0dHA6Ly9wdXJsLm9yZy9kYy9lbGVtZW50cy8xLjEvIiB4bWxuczpvcGY9Imh0dHA6Ly93d3cuaWRwZi5vcmcvMjAwNy9vcGYvIiB4bWxuczpvb3htbGNoYXJ0PSJodHRwOi8vd3d3LmhhbmNvbS5jby5rci9od3BtbC8yMDE2L29veG1sY2hhcnQiIHhtbG5zOmh3cHVuaXRjaGFyPSJodHRwOi8vd3d3LmhhbmNvbS5jby5rci9od3BtbC8yMDE2L0h3cFVuaXRDaGFyIiB4bWxuczplcHViPSJodHRwOi8vd3d3LmlkcGYub3JnLzIwMDcvb3BzIiB4bWxuczpjb25maWc9InVybjpvYXNpczpuYW1lczp0YzpvcGVuZG9jdW1lbnQ6eG1sbnM6Y29uZmlnOjEuMCI+PGhwOnAgaWQ9IjAiIHBhcmFQcklEUmVmPSIxMyIgc3R5bGVJRFJlZj0iMCIgcGFnZUJyZWFrPSIwIiBjb2x1bW5CcmVhaz0iMCIgbWVyZ2VkPSIwIj48aHA6cnVuIGNoYXJQcklEUmVmPSI2Ij48aHA6c2VjUHIgaWQ9IiIgdGV4dERpcmVjdGlvbj0iSE9SSVpPTlRBTCIgc3BhY2VDb2x1bW5zPSIxMTM0IiB0YWJTdG9wPSI4MDAwIiB0YWJTdG9wVmFsPSI0MDAwIiB0YWJTdG9wVW5pdD0iSFdQVU5JVCIgb3V0bGluZVNoYXBlSURSZWY9IjEiIG1lbW9TaGFwZUlEUmVmPSIwIiB0ZXh0VmVydGljYWxXaWR0aEhlYWQ9IjAiIG1hc3RlclBhZ2VDbnQ9IjAiPjxocDpncmlkIGxpbmVHcmlkPSIwIiBjaGFyR3JpZD0iMCIgd29uZ2dvamlGb3JtYXQ9IjAiLz48aHA6c3RhcnROdW0gcGFnZVN0YXJ0c09uPSJCT1RIIiBwYWdlPSIwIiBwaWM9IjAiIHRibD0iMCIgZXF1YXRpb249IjAiLz48aHA6dmlzaWJpbGl0eSBoaWRlRmlyc3RIZWFkZXI9IjAiIGhpZGVGaXJzdEZvb3Rlcj0iMCIgaGlkZUZpcnN0TWFzdGVyUGFnZT0iMCIgYm9yZGVyPSJTSE9XX0FMTCIgZmlsbD0iU0hPV19BTEwiIGhpZGVGaXJzdFBhZ2VOdW09IjAiIGhpZGVGaXJzdEVtcHR5TGluZT0iMCIgc2hvd0xpbmVOdW1iZXI9IjAiLz48aHA6bGluZU51bWJlclNoYXBlIHJlc3RhcnRUeXBlPSIwIiBjb3VudEJ5PSIwIiBkaXN0YW5jZT0iMCIgc3RhcnROdW1iZXI9IjAiLz48aHA6cGFnZVByIGxhbmRzY2FwZT0iTkFSUk9XTFkiIHdpZHRoPSI1OTUyOCIgaGVpZ2h0PSI4NDE4OCIgZ3V0dGVyVHlwZT0iTEVGVF9PTkxZIj48aHA6bWFyZ2luIGhlYWRlcj0iNDI1MiIgZm9vdGVyPSI0MjUyIiBndXR0ZXI9IjAiIGxlZnQ9Ijg1MDQiIHJpZ2h0PSI4NTA0IiB0b3A9IjU2NjgiIGJvdHRvbT0iNDI1MiIvPjwvaHA6cGFnZVByPjxocDpmb290Tm90ZVByPjxocDphdXRvTnVtRm9ybWF0IHR5cGU9IkRJR0lUIiB1c2VyQ2hhcj0iIiBwcmVmaXhDaGFyPSIiIHN1ZmZpeENoYXI9IikiIHN1cHNjcmlwdD0iMCIvPjxocDpub3RlTGluZSBsZW5ndGg9Ii0xIiB0eXBlPSJTT0xJRCIgd2lkdGg9IjAuMTIgbW0iIGNvbG9yPSIjMDAwMDAwIi8+PGhwOm5vdGVTcGFjaW5nIGJldHdlZW5Ob3Rlcz0iMjgzIiBiZWxvd0xpbmU9IjU2NyIgYWJvdmVMaW5lPSI4NTAiLz48aHA6bnVtYmVyaW5nIHR5cGU9IkNPTlRJTlVPVVMiIG5ld051bT0iMSIvPjxocDpwbGFjZW1lbnQgcGxhY2U9IkVBQ0hfQ09MVU1OIiBiZW5lYXRoVGV4dD0iMCIvPjwvaHA6Zm9vdE5vdGVQcj48aHA6ZW5kTm90ZVByPjxocDphdXRvTnVtRm9ybWF0IHR5cGU9IkRJR0lUIiB1c2VyQ2hhcj0iIiBwcmVmaXhDaGFyPSIiIHN1ZmZpeENoYXI9IikiIHN1cHNjcmlwdD0iMCIvPjxocDpub3RlTGluZSBsZW5ndGg9IjEwODAwMCIgdHlwZT0iU09MSUQiIHdpZHRoPSIwLjEyIG1tIiBjb2xvcj0iIzAwMDAwMCIvPjxocDpub3RlU3BhY2luZyBiZXR3ZWVuTm90ZXM9IjAiIGJlbG93TGluZT0iNTY3IiBhYm92ZUxpbmU9Ijg1MCIvPjxocDpudW1iZXJpbmcgdHlwZT0iQ09OVElOVU9VUyIgbmV3TnVtPSIxIi8+PGhwOnBsYWNlbWVudCBwbGFjZT0iRU5EX09GX0RPQ1VNRU5UIiBiZW5lYXRoVGV4dD0iMCIvPjwvaHA6ZW5kTm90ZVByPjxocDpwYWdlQm9yZGVyRmlsbCB0eXBlPSJCT1RIIiBib3JkZXJGaWxsSURSZWY9IjEiIHRleHRCb3JkZXI9IlBBUEVSIiBoZWFkZXJJbnNpZGU9IjAiIGZvb3Rlckluc2lkZT0iMCIgZmlsbEFyZWE9IlBBUEVSIj48aHA6b2Zmc2V0IGxlZnQ9IjE0MTciIHJpZ2h0PSIxNDE3IiB0b3A9IjE0MTciIGJvdHRvbT0iMTQxNyIvPjwvaHA6cGFnZUJvcmRlckZpbGw+PGhwOnBhZ2VCb3JkZXJGaWxsIHR5cGU9IkVWRU4iIGJvcmRlckZpbGxJRFJlZj0iMSIgdGV4dEJvcmRlcj0iUEFQRVIiIGhlYWRlckluc2lkZT0iMCIgZm9vdGVySW5zaWRlPSIwIiBmaWxsQXJlYT0iUEFQRVIiPjxocDpvZmZzZXQgbGVmdD0iMTQxNyIgcmlnaHQ9IjE0MTciIHRvcD0iMTQxNyIgYm90dG9tPSIxNDE3Ii8+PC9ocDpwYWdlQm9yZGVyRmlsbD48aHA6cGFnZUJvcmRlckZpbGwgdHlwZT0iT0REIiBib3JkZXJGaWxsSURSZWY9IjEiIHRleHRCb3JkZXI9IlBBUEVSIiBoZWFkZXJJbnNpZGU9IjAiIGZvb3Rlckluc2lkZT0iMCIgZmlsbEFyZWE9IlBBUEVSIj48aHA6b2Zmc2V0IGxlZnQ9IjE0MTciIHJpZ2h0PSIxNDE3IiB0b3A9IjE0MTciIGJvdHRvbT0iMTQxNyIvPjwvaHA6cGFnZUJvcmRlckZpbGw+PC9ocDpzZWNQcj48aHA6Y3RybD48aHA6Y29sUHIgaWQ9IiIgdHlwZT0iTkVXU1BBUEVSIiBsYXlvdXQ9IkxFRlQiIGNvbENvdW50PSIxIiBzYW1lU3o9IjEiIHNhbWVHYXA9IjAiLz48L2hwOmN0cmw+PC9ocDpydW4+PGhwOnJ1biBjaGFyUHJJRFJlZj0iNiI+PGhwOnQ+X19fX1/tmozqs4Tsl7Drj4Qg7ZWY67CY6riwPC9ocDp0PjwvaHA6cnVuPjxocDpsaW5lc2VnYXJyYXk+PGhwOmxpbmVzZWcgdGV4dHBvcz0iMCIgdmVydHBvcz0iMCIgdmVydHNpemU9IjE2MDAiIHRleHRoZWlnaHQ9IjE2MDAiIGJhc2VsaW5lPSIxMzYwIiBzcGFjaW5nPSI5NjAiIGhvcnpwb3M9IjAiIGhvcnpzaXplPSI2NzE4MCIgZmxhZ3M9IjM5MzIxNiIvPjwvaHA6bGluZXNlZ2FycmF5PjwvaHA6cD48aHA6cCBpZD0iMjE0NzQ4MzY0OCIgcGFyYVBySURSZWY9IjEzIiBzdHlsZUlEUmVmPSIwIiBwYWdlQnJlYWs9IjAiIGNvbHVtbkJyZWFrPSIwIiBtZXJnZWQ9IjAiPjxocDpydW4gY2hhclBySURSZWY9IjciLz48aHA6bGluZXNlZ2FycmF5PjxocDpsaW5lc2VnIHRleHRwb3M9IjAiIHZlcnRwb3M9IjI1NjAiIHZlcnRzaXplPSIxNjAwIiB0ZXh0aGVpZ2h0PSIxNjAwIiBiYXNlbGluZT0iMTM2MCIgc3BhY2luZz0iOTYwIiBob3J6cG9zPSIwIiBob3J6c2l6ZT0iNjcxODAiIGZsYWdzPSIzOTMyMTYiLz48L2hwOmxpbmVzZWdhcnJheT48L2hwOnA+PGhwOnAgaWQ9IjIxNDc0ODM2NDgiIHBhcmFQcklEUmVmPSIxNCIgc3R5bGVJRFJlZj0iMCIgcGFnZUJyZWFrPSIwIiBjb2x1bW5CcmVhaz0iMCIgbWVyZ2VkPSIwIj48aHA6cnVuIGNoYXJQcklEUmVmPSI4Ij48aHA6ZWxsaXBzZSBpZD0iMTc0OTY2NDc3MSIgek9yZGVyPSIyIiBudW1iZXJpbmdUeXBlPSJQSUNUVVJFIiB0ZXh0V3JhcD0iSU5fRlJPTlRfT0ZfVEVYVCIgdGV4dEZsb3c9IkJPVEhfU0lERVMiIGxvY2s9IjAiIGRyb3BjYXBzdHlsZT0iTm9uZSIgaHJlZj0iIiBncm91cExldmVsPSIwIiBpbnN0aWQ9IjY3NTkyMjk0OCIgaW50ZXJ2YWxEaXJ0eT0iMCIgaGFzQXJjUHI9IjAiIGFyY1R5cGU9Ik5PUk1BTCI+PGhwOm9mZnNldCB4PSIwIiB5PSIwIi8+PGhwOm9yZ1N6IHdpZHRoPSIyNTgwIiBoZWlnaHQ9IjIyMjAiLz48aHA6Y3VyU3ogd2lkdGg9IjMxMjAiIGhlaWdodD0iMjEwMCIvPjxocDpmbGlwIGhvcml6b250YWw9IjAiIHZlcnRpY2FsPSIwIi8+PGhwOnJvdGF0aW9uSW5mbyBhbmdsZT0iMCIgY2VudGVyWD0iMTU2MCIgY2VudGVyWT0iMTA1MCIgcm90YXRlaW1hZ2U9IjEiLz48aHA6cmVuZGVyaW5nSW5mbz48aGM6dHJhbnNNYXRyaXggZTE9IjEiIGUyPSIwIiBlMz0iMCIgZTQ9IjAiIGU1PSIxIiBlNj0iMCIvPjxoYzpzY2FNYXRyaXggZTE9IjEuMjA5MzAyIiBlMj0iMCIgZTM9IjAiIGU0PSIwIiBlNT0iMC45NDU5NDYiIGU2PSIwIi8+PGhjOnJvdE1hdHJpeCBlMT0iMSIgZTI9IjAiIGUzPSIwIiBlND0iMCIgZTU9IjEiIGU2PSIwIi8+PC9ocDpyZW5kZXJpbmdJbmZvPjxocDpsaW5lU2hhcGUgY29sb3I9IiNEOTA5MDkiIHdpZHRoPSIyODMiIHN0eWxlPSJTT0xJRCIgZW5kQ2FwPSJGTEFUIiBoZWFkU3R5bGU9Ik5PUk1BTCIgdGFpbFN0eWxlPSJOT1JNQUwiIGhlYWRmaWxsPSIxIiB0YWlsZmlsbD0iMSIgaGVhZFN6PSJNRURJVU1fTUVESVVNIiB0YWlsU3o9Ik1FRElVTV9NRURJVU0iIG91dGxpbmVTdHlsZT0iTk9STUFMIiBhbHBoYT0iMCIvPjxocDpzaGFkb3cgdHlwZT0iTk9ORSIgY29sb3I9IiNCMkIyQjIiIG9mZnNldFg9IjAiIG9mZnNldFk9IjAiIGFscGhhPSIwIi8+PGhjOmNlbnRlciB4PSIxMjkwIiB5PSIxMTEwIi8+PGhjOmF4MSB4PSIyNTgwIiB5PSIxMTEwIi8+PGhjOmF4MiB4PSIxMjkwIiB5PSIwIi8+PGhjOnN0YXJ0MSB4PSIwIiB5PSIwIi8+PGhjOmVuZDEgeD0iMCIgeT0iMCIvPjxoYzpzdGFydDIgeD0iMCIgeT0iMCIvPjxoYzplbmQyIHg9IjAiIHk9IjEzMiIvPjxocDpzeiB3aWR0aD0iMzEyMCIgd2lkdGhSZWxUbz0iQUJTT0xVVEUiIGhlaWdodD0iMjEwMCIgaGVpZ2h0UmVsVG89IkFCU09MVVRFIiBwcm90ZWN0PSIwIi8+PGhwOnBvcyB0cmVhdEFzQ2hhcj0iMCIgYWZmZWN0TFNwYWNpbmc9IjAiIGZsb3dXaXRoVGV4dD0iMCIgYWxsb3dPdmVybGFwPSIxIiBob2xkQW5jaG9yQW5kU089IjAiIHZlcnRSZWxUbz0iUEFQRVIiIGhvcnpSZWxUbz0iUEFQRVIiIHZlcnRBbGlnbj0iVE9QIiBob3J6QWxpZ249IkxFRlQiIHZlcnRPZmZzZXQ9IjE4NzgwIiBob3J6T2Zmc2V0PSIzMzcxNiIvPjxocDpvdXRNYXJnaW4gbGVmdD0iMCIgcmlnaHQ9IjAiIHRvcD0iMCIgYm90dG9tPSIwIi8+PGhwOnNoYXBlQ29tbWVudD7tg4Dsm5DsnoXri4jri6QuPC9ocDpzaGFwZUNvbW1lbnQ+PC9ocDplbGxpcHNlPjxocDp0Pu2ajCDqs4Qg7KCEIO2RnCDrpqwg7IqkIO2KuDwvaHA6dD48L2hwOnJ1bj48aHA6bGluZXNlZ2FycmF5PjxocDpsaW5lc2VnIHRleHRwb3M9IjAiIHZlcnRwb3M9IjUxMjAiIHZlcnRzaXplPSIzMjAwIiB0ZXh0aGVpZ2h0PSIzMjAwIiBiYXNlbGluZT0iMjcyMCIgc3BhY2luZz0iOTYwIiBob3J6cG9zPSIwIiBob3J6c2l6ZT0iNjcxODAiIGZsYWdzPSIzOTMyMTYiLz48L2hwOmxpbmVzZWdhcnJheT48L2hwOnA+PGhwOnAgaWQ9IjIxNDc0ODM2NDgiIHBhcmFQcklEUmVmPSIxNCIgc3R5bGVJRFJlZj0iMCIgcGFnZUJyZWFrPSIwIiBjb2x1bW5CcmVhaz0iMCIgbWVyZ2VkPSIwIj48aHA6cnVuIGNoYXJQcklEUmVmPSI5Ij48aHA6dD5b7KCE7ZGc7Jyg7ZiVIDogS1IgUkUg64yA7LK07KCE7ZGcIOunpOy2nOyghO2RnCDrspXsnbjsubTrk5xdPC9ocDp0PjwvaHA6cnVuPjxocDpsaW5lc2VnYXJyYXk+PGhwOmxpbmVzZWcgdGV4dHBvcz0iMCIgdmVydHBvcz0iOTI4MCIgdmVydHNpemU9IjE0MDAiIHRleHRoZWlnaHQ9IjE0MDAiIGJhc2VsaW5lPSIxMTkwIiBzcGFjaW5nPSI0MjAiIGhvcnpwb3M9IjAiIGhvcnpzaXplPSI2NzE4MCIgZmxhZ3M9IjM5MzIxNiIvPjwvaHA6bGluZXNlZ2FycmF5PjwvaHA6cD48aHA6cCBpZD0iMjE0NzQ4MzY0OCIgcGFyYVBySURSZWY9IjE0IiBzdHlsZUlEUmVmPSIwIiBwYWdlQnJlYWs9IjAiIGNvbHVtbkJyZWFrPSIwIiBtZXJnZWQ9IjAiPjxocDpydW4gY2hhclBySURSZWY9IjkiLz48aHA6bGluZXNlZ2FycmF5PjxocDpsaW5lc2VnIHRleHRwb3M9IjAiIHZlcnRwb3M9IjExMTAwIiB2ZXJ0c2l6ZT0iMTQwMCIgdGV4dGhlaWdodD0iMTQwMCIgYmFzZWxpbmU9IjExOTAiIHNwYWNpbmc9IjQyMCIgaG9yenBvcz0iMCIgaG9yenNpemU9IjY3MTgwIiBmbGFncz0iMzkzMjE2Ii8+PC9ocDpsaW5lc2VnYXJyYXk+PC9ocDpwPjxocDpwIGlkPSIyMTQ3NDgzNjQ4IiBwYXJhUHJJRFJlZj0iMTQiIHN0eWxlSURSZWY9IjAiIHBhZ2VCcmVhaz0iMCIgY29sdW1uQnJlYWs9IjAiIG1lcmdlZD0iMCI+PGhwOnJ1biBjaGFyUHJJRFJlZj0iMTAiPjxocDp0PuuMgOyDgeq4sOqwhCA6IF9fX19fLiA5LiAxLiB+IF9fX19fLiAyLiAyOC48L2hwOnQ+PC9ocDpydW4+PGhwOmxpbmVzZWdhcnJheT48aHA6bGluZXNlZyB0ZXh0cG9zPSIwIiB2ZXJ0cG9zPSIxMjkyMCIgdmVydHNpemU9IjE1MDAiIHRleHRoZWlnaHQ9IjE1MDAiIGJhc2VsaW5lPSIxMjc1IiBzcGFjaW5nPSI0NTIiIGhvcnpwb3M9IjAiIGhvcnpzaXplPSI2NzE4MCIgZmxhZ3M9IjM5MzIxNiIvPjwvaHA6bGluZXNlZ2FycmF5PjwvaHA6cD48aHA6cCBpZD0iMjE0NzQ4MzY0OCIgcGFyYVBySURSZWY9IjE0IiBzdHlsZUlEUmVmPSIwIiBwYWdlQnJlYWs9IjAiIGNvbHVtbkJyZWFrPSIwIiBtZXJnZWQ9IjAiPjxocDpydW4gY2hhclBySURSZWY9IjExIi8+PGhwOmxpbmVzZWdhcnJheT48aHA6bGluZXNlZyB0ZXh0cG9zPSIwIiB2ZXJ0cG9zPSIxNDg3MiIgdmVydHNpemU9IjE1MDAiIHRleHRoZWlnaHQ9IjE1MDAiIGJhc2VsaW5lPSIxMjc1IiBzcGFjaW5nPSI0NTIiIGhvcnpwb3M9IjAiIGhvcnpzaXplPSI2NzE4MCIgZmxhZ3M9IjM5MzIxNiIvPjwvaHA6bGluZXNlZ2FycmF5PjwvaHA6cD48aHA6cCBpZD0iMjE0NzQ4MzY0OCIgcGFyYVBySURSZWY9IjAiIHN0eWxlSURSZWY9IjAiIHBhZ2VCcmVhaz0iMCIgY29sdW1uQnJlYWs9IjAiIG1lcmdlZD0iMCI+PGhwOnJ1biBjaGFyUHJJRFJlZj0iNCI+PGhwOnRibCBpZD0iMTc0OTY2NDc3MyIgek9yZGVyPSIxIiBudW1iZXJpbmdUeXBlPSJUQUJMRSIgdGV4dFdyYXA9IlRPUF9BTkRfQk9UVE9NIiB0ZXh0Rmxvdz0iQk9USF9TSURFUyIgbG9jaz0iMCIgZHJvcGNhcHN0eWxlPSJOb25lIiBwYWdlQnJlYWs9IkNFTEwiIHJlcGVhdEhlYWRlcj0iMSIgcm93Q250PSI0IiBjb2xDbnQ9IjUiIGNlbGxTcGFjaW5nPSIwIiBib3JkZXJGaWxsSURSZWY9IjUiIG5vQWRqdXN0PSIwIj48aHA6c3ogd2lkdGg9IjUyNDYwIiB3aWR0aFJlbFRvPSJBQlNPTFVURSIgaGVpZ2h0PSIxMDc4OCIgaGVpZ2h0UmVsVG89IkFCU09MVVRFIiBwcm90ZWN0PSIwIi8+PGhwOnBvcyB0cmVhdEFzQ2hhcj0iMCIgYWZmZWN0TFNwYWNpbmc9IjAiIGZsb3dXaXRoVGV4dD0iMSIgYWxsb3dPdmVybGFwPSIwIiBob2xkQW5jaG9yQW5kU089IjAiIHZlcnRSZWxUbz0iUEFSQSIgaG9yelJlbFRvPSJDT0xVTU4iIHZlcnRBbGlnbj0iVE9QIiBob3J6QWxpZ249IkxFRlQiIHZlcnRPZmZzZXQ9IjI2OCIgaG9yek9mZnNldD0iNzE0MCIvPjxocDpvdXRNYXJnaW4gbGVmdD0iMjgzIiByaWdodD0iMjgzIiB0b3A9IjI4MyIgYm90dG9tPSIyODMiLz48aHA6aW5NYXJnaW4gbGVmdD0iNTEwIiByaWdodD0iNTEwIiB0b3A9IjE0MSIgYm90dG9tPSIxNDEiLz48aHA6dHI+PGhwOnRjIG5hbWU9IiIgaGVhZGVyPSIwIiBoYXNNYXJnaW49IjAiIHByb3RlY3Q9IjAiIGVkaXRhYmxlPSIwIiBkaXJ0eT0iMCIgYm9yZGVyRmlsbElEUmVmPSI1Ij48aHA6c3ViTGlzdCBpZD0iIiB0ZXh0RGlyZWN0aW9uPSJIT1JJWk9OVEFMIiBsaW5lV3JhcD0iQlJFQUsiIHZlcnRBbGlnbj0iQ0VOVEVSIiBsaW5rTGlzdElEUmVmPSIwIiBsaW5rTGlzdE5leHRJRFJlZj0iMCIgdGV4dFdpZHRoPSIwIiB0ZXh0SGVpZ2h0PSIwIiBoYXNUZXh0UmVmPSIwIiBoYXNOdW1SZWY9IjAiPjxocDpwIGlkPSIyMTQ3NDgzNjQ4IiBwYXJhUHJJRFJlZj0iMTMiIHN0eWxlSURSZWY9IjAiIHBhZ2VCcmVhaz0iMCIgY29sdW1uQnJlYWs9IjAiIG1lcmdlZD0iMCI+PGhwOnJ1biBjaGFyUHJJRFJlZj0iMTIiPjxocDp0PuygnOy2nOu2gOyEnDwvaHA6dD48L2hwOnJ1bj48aHA6bGluZXNlZ2FycmF5PjxocDpsaW5lc2VnIHRleHRwb3M9IjAiIHZlcnRwb3M9IjAiIHZlcnRzaXplPSIxMTAwIiB0ZXh0aGVpZ2h0PSIxMTAwIiBiYXNlbGluZT0iOTM1IiBzcGFjaW5nPSI2NjAiIGhvcnpwb3M9IjAiIGhvcnpzaXplPSI5NDcyIiBmbGFncz0iMzkzMjE2Ii8+PC9ocDpsaW5lc2VnYXJyYXk+PC9ocDpwPjwvaHA6c3ViTGlzdD48aHA6Y2VsbEFkZHIgY29sQWRkcj0iMCIgcm93QWRkcj0iMCIvPjxocDpjZWxsU3BhbiBjb2xTcGFuPSIxIiByb3dTcGFuPSIyIi8+PGhwOmNlbGxTeiB3aWR0aD0iMTA0OTIiIGhlaWdodD0iNTM5NCIvPjxocDpjZWxsTWFyZ2luIGxlZnQ9IjUxMCIgcmlnaHQ9IjUxMCIgdG9wPSIxNDEiIGJvdHRvbT0iMTQxIi8+PC9ocDp0Yz48aHA6dGMgbmFtZT0iIiBoZWFkZXI9IjAiIGhhc01hcmdpbj0iMCIgcHJvdGVjdD0iMCIgZWRpdGFibGU9IjAiIGRpcnR5PSIwIiBib3JkZXJGaWxsSURSZWY9IjUiPjxocDpzdWJMaXN0IGlkPSIiIHRleHREaXJlY3Rpb249IkhPUklaT05UQUwiIGxpbmVXcmFwPSJCUkVBSyIgdmVydEFsaWduPSJDRU5URVIiIGxpbmtMaXN0SURSZWY9IjAiIGxpbmtMaXN0TmV4dElEUmVmPSIwIiB0ZXh0V2lkdGg9IjAiIHRleHRIZWlnaHQ9IjAiIGhhc1RleHRSZWY9IjAiIGhhc051bVJlZj0iMCI+PGhwOnAgaWQ9IjIxNDc0ODM2NDgiIHBhcmFQcklEUmVmPSIxMyIgc3R5bGVJRFJlZj0iMCIgcGFnZUJyZWFrPSIwIiBjb2x1bW5CcmVhaz0iMCIgbWVyZ2VkPSIwIj48aHA6cnVuIGNoYXJQcklEUmVmPSIxMiI+PGhwOnQ+67aA7ISc66qFPC9ocDp0PjwvaHA6cnVuPjxocDpsaW5lc2VnYXJyYXk+PGhwOmxpbmVzZWcgdGV4dHBvcz0iMCIgdmVydHBvcz0iMCIgdmVydHNpemU9IjExMDAiIHRleHRoZWlnaHQ9IjExMDAiIGJhc2VsaW5lPSI5MzUiIHNwYWNpbmc9IjY2MCIgaG9yenBvcz0iMCIgaG9yenNpemU9IjMwNDU2IiBmbGFncz0iMzkzMjE2Ii8+PC9ocDpsaW5lc2VnYXJyYXk+PC9ocDpwPjwvaHA6c3ViTGlzdD48aHA6Y2VsbEFkZHIgY29sQWRkcj0iMSIgcm93QWRkcj0iMCIvPjxocDpjZWxsU3BhbiBjb2xTcGFuPSIzIiByb3dTcGFuPSIxIi8+PGhwOmNlbGxTeiB3aWR0aD0iMzE0NzYiIGhlaWdodD0iMjY5NyIvPjxocDpjZWxsTWFyZ2luIGxlZnQ9IjUxMCIgcmlnaHQ9IjUxMCIgdG9wPSIxNDEiIGJvdHRvbT0iMTQxIi8+PC9ocDp0Yz48aHA6dGMgbmFtZT0iIiBoZWFkZXI9IjAiIGhhc01hcmdpbj0iMCIgcHJvdGVjdD0iMCIgZWRpdGFibGU9IjAiIGRpcnR5PSIwIiBib3JkZXJGaWxsSURSZWY9IjUiPjxocDpzdWJMaXN0IGlkPSIiIHRleHREaXJlY3Rpb249IkhPUklaT05UQUwiIGxpbmVXcmFwPSJCUkVBSyIgdmVydEFsaWduPSJDRU5URVIiIGxpbmtMaXN0SURSZWY9IjAiIGxpbmtMaXN0TmV4dElEUmVmPSIwIiB0ZXh0V2lkdGg9IjAiIHRleHRIZWlnaHQ9IjAiIGhhc1RleHRSZWY9IjAiIGhhc051bVJlZj0iMCI+PGhwOnAgaWQ9IjIxNDc0ODM2NDgiIHBhcmFQcklEUmVmPSIxMyIgc3R5bGVJRFJlZj0iMCIgcGFnZUJyZWFrPSIwIiBjb2x1bW5CcmVhaz0iMCIgbWVyZ2VkPSIwIj48aHA6cnVuIGNoYXJQcklEUmVmPSIxMiI+PGhwOnQ+67aA7ISc7L2U65OcPC9ocDp0PjwvaHA6cnVuPjxocDpsaW5lc2VnYXJyYXk+PGhwOmxpbmVzZWcgdGV4dHBvcz0iMCIgdmVydHBvcz0iMCIgdmVydHNpemU9IjExMDAiIHRleHRoZWlnaHQ9IjExMDAiIGJhc2VsaW5lPSI5MzUiIHNwYWNpbmc9IjY2MCIgaG9yenBvcz0iMCIgaG9yenNpemU9Ijk0NzIiIGZsYWdzPSIzOTMyMTYiLz48L2hwOmxpbmVzZWdhcnJheT48L2hwOnA+PC9ocDpzdWJMaXN0PjxocDpjZWxsQWRkciBjb2xBZGRyPSI0IiByb3dBZGRyPSIwIi8+PGhwOmNlbGxTcGFuIGNvbFNwYW49IjEiIHJvd1NwYW49IjEiLz48aHA6Y2VsbFN6IHdpZHRoPSIxMDQ5MiIgaGVpZ2h0PSIyNjk3Ii8+PGhwOmNlbGxNYXJnaW4gbGVmdD0iNTEwIiByaWdodD0iNTEwIiB0b3A9IjE0MSIgYm90dG9tPSIxNDEiLz48L2hwOnRjPjwvaHA6dHI+PGhwOnRyPjxocDp0YyBuYW1lPSIiIGhlYWRlcj0iMCIgaGFzTWFyZ2luPSIwIiBwcm90ZWN0PSIwIiBlZGl0YWJsZT0iMCIgZGlydHk9IjAiIGJvcmRlckZpbGxJRFJlZj0iNSI+PGhwOnN1Ykxpc3QgaWQ9IiIgdGV4dERpcmVjdGlvbj0iSE9SSVpPTlRBTCIgbGluZVdyYXA9IkJSRUFLIiB2ZXJ0QWxpZ249IkNFTlRFUiIgbGlua0xpc3RJRFJlZj0iMCIgbGlua0xpc3ROZXh0SURSZWY9IjAiIHRleHRXaWR0aD0iMCIgdGV4dEhlaWdodD0iMCIgaGFzVGV4dFJlZj0iMCIgaGFzTnVtUmVmPSIwIj48aHA6cCBpZD0iMjE0NzQ4MzY0OCIgcGFyYVBySURSZWY9IjEzIiBzdHlsZUlEUmVmPSIwIiBwYWdlQnJlYWs9IjAiIGNvbHVtbkJyZWFrPSIwIiBtZXJnZWQ9IjAiPjxocDpydW4gY2hhclBySURSZWY9IjEyIi8+PGhwOmxpbmVzZWdhcnJheT48aHA6bGluZXNlZyB0ZXh0cG9zPSIwIiB2ZXJ0cG9zPSIwIiB2ZXJ0c2l6ZT0iMTEwMCIgdGV4dGhlaWdodD0iMTEwMCIgYmFzZWxpbmU9IjkzNSIgc3BhY2luZz0iNjYwIiBob3J6cG9zPSIwIiBob3J6c2l6ZT0iMzA0NTYiIGZsYWdzPSIzOTMyMTYiLz48L2hwOmxpbmVzZWdhcnJheT48L2hwOnA+PC9ocDpzdWJMaXN0PjxocDpjZWxsQWRkciBjb2xBZGRyPSIxIiByb3dBZGRyPSIxIi8+PGhwOmNlbGxTcGFuIGNvbFNwYW49IjMiIHJvd1NwYW49IjEiLz48aHA6Y2VsbFN6IHdpZHRoPSIzMTQ3NiIgaGVpZ2h0PSIyNjk3Ii8+PGhwOmNlbGxNYXJnaW4gbGVmdD0iNTEwIiByaWdodD0iNTEwIiB0b3A9IjE0MSIgYm90dG9tPSIxNDEiLz48L2hwOnRjPjxocDp0YyBuYW1lPSIiIGhlYWRlcj0iMCIgaGFzTWFyZ2luPSIwIiBwcm90ZWN0PSIwIiBlZGl0YWJsZT0iMCIgZGlydHk9IjAiIGJvcmRlckZpbGxJRFJlZj0iNSI+PGhwOnN1Ykxpc3QgaWQ9IiIgdGV4dERpcmVjdGlvbj0iSE9SSVpPTlRBTCIgbGluZVdyYXA9IkJSRUFLIiB2ZXJ0QWxpZ249IkNFTlRFUiIgbGlua0xpc3RJRFJlZj0iMCIgbGlua0xpc3ROZXh0SURSZWY9IjAiIHRleHRXaWR0aD0iMCIgdGV4dEhlaWdodD0iMCIgaGFzVGV4dFJlZj0iMCIgaGFzTnVtUmVmPSIwIj48aHA6cCBpZD0iMjE0NzQ4MzY0OCIgcGFyYVBySURSZWY9IjEzIiBzdHlsZUlEUmVmPSIwIiBwYWdlQnJlYWs9IjAiIGNvbHVtbkJyZWFrPSIwIiBtZXJnZWQ9IjAiPjxocDpydW4gY2hhclBySURSZWY9IjEyIi8+PGhwOmxpbmVzZWdhcnJheT48aHA6bGluZXNlZyB0ZXh0cG9zPSIwIiB2ZXJ0cG9zPSIwIiB2ZXJ0c2l6ZT0iMTEwMCIgdGV4dGhlaWdodD0iMTEwMCIgYmFzZWxpbmU9IjkzNSIgc3BhY2luZz0iNjYwIiBob3J6cG9zPSIwIiBob3J6c2l6ZT0iOTQ3MiIgZmxhZ3M9IjM5MzIxNiIvPjwvaHA6bGluZXNlZ2FycmF5PjwvaHA6cD48L2hwOnN1Ykxpc3Q+PGhwOmNlbGxBZGRyIGNvbEFkZHI9IjQiIHJvd0FkZHI9IjEiLz48aHA6Y2VsbFNwYW4gY29sU3Bhbj0iMSIgcm93U3Bhbj0iMSIvPjxocDpjZWxsU3ogd2lkdGg9IjEwNDkyIiBoZWlnaHQ9IjI2OTciLz48aHA6Y2VsbE1hcmdpbiBsZWZ0PSI1MTAiIHJpZ2h0PSI1MTAiIHRvcD0iMTQxIiBib3R0b209IjE0MSIvPjwvaHA6dGM+PC9ocDp0cj48aHA6dHI+PGhwOnRjIG5hbWU9IiIgaGVhZGVyPSIwIiBoYXNNYXJnaW49IjAiIHByb3RlY3Q9IjAiIGVkaXRhYmxlPSIwIiBkaXJ0eT0iMCIgYm9yZGVyRmlsbElEUmVmPSI1Ij48aHA6c3ViTGlzdCBpZD0iIiB0ZXh0RGlyZWN0aW9uPSJIT1JJWk9OVEFMIiBsaW5lV3JhcD0iQlJFQUsiIHZlcnRBbGlnbj0iQ0VOVEVSIiBsaW5rTGlzdElEUmVmPSIwIiBsaW5rTGlzdE5leHRJRFJlZj0iMCIgdGV4dFdpZHRoPSIwIiB0ZXh0SGVpZ2h0PSIwIiBoYXNUZXh0UmVmPSIwIiBoYXNOdW1SZWY9IjAiPjxocDpwIGlkPSIyMTQ3NDgzNjQ4IiBwYXJhUHJJRFJlZj0iMTMiIHN0eWxlSURSZWY9IjAiIHBhZ2VCcmVhaz0iMCIgY29sdW1uQnJlYWs9IjAiIG1lcmdlZD0iMCI+PGhwOnJ1biBjaGFyUHJJRFJlZj0iMTIiPjxocDp0Pu2ajOqzhOyymOumrCDri7Tri7k8L2hwOnQ+PC9ocDpydW4+PGhwOmxpbmVzZWdhcnJheT48aHA6bGluZXNlZyB0ZXh0cG9zPSIwIiB2ZXJ0cG9zPSIwIiB2ZXJ0c2l6ZT0iMTEwMCIgdGV4dGhlaWdodD0iMTEwMCIgYmFzZWxpbmU9IjkzNSIgc3BhY2luZz0iNjYwIiBob3J6cG9zPSIwIiBob3J6c2l6ZT0iOTQ3MiIgZmxhZ3M9IjM5MzIxNiIvPjwvaHA6bGluZXNlZ2FycmF5PjwvaHA6cD48L2hwOnN1Ykxpc3Q+PGhwOmNlbGxBZGRyIGNvbEFkZHI9IjAiIHJvd0FkZHI9IjIiLz48aHA6Y2VsbFNwYW4gY29sU3Bhbj0iMSIgcm93U3Bhbj0iMiIvPjxocDpjZWxsU3ogd2lkdGg9IjEwNDkyIiBoZWlnaHQ9IjUzOTQiLz48aHA6Y2VsbE1hcmdpbiBsZWZ0PSI1MTAiIHJpZ2h0PSI1MTAiIHRvcD0iMTQxIiBib3R0b209IjE0MSIvPjwvaHA6dGM+PGhwOnRjIG5hbWU9IiIgaGVhZGVyPSIwIiBoYXNNYXJnaW49IjAiIHByb3RlY3Q9IjAiIGVkaXRhYmxlPSIwIiBkaXJ0eT0iMCIgYm9yZGVyRmlsbElEUmVmPSI1Ij48aHA6c3ViTGlzdCBpZD0iIiB0ZXh0RGlyZWN0aW9uPSJIT1JJWk9OVEFMIiBsaW5lV3JhcD0iQlJFQUsiIHZlcnRBbGlnbj0iQ0VOVEVSIiBsaW5rTGlzdElEUmVmPSIwIiBsaW5rTGlzdE5leHRJRFJlZj0iMCIgdGV4dFdpZHRoPSIwIiB0ZXh0SGVpZ2h0PSIwIiBoYXNUZXh0UmVmPSIwIiBoYXNOdW1SZWY9IjAiPjxocDpwIGlkPSIyMTQ3NDgzNjQ4IiBwYXJhUHJJRFJlZj0iMTMiIHN0eWxlSURSZWY9IjAiIHBhZ2VCcmVhaz0iMCIgY29sdW1uQnJlYWs9IjAiIG1lcmdlZD0iMCI+PGhwOnJ1biBjaGFyUHJJRFJlZj0iMTIiPjxocDp0PuyEseuqhTwvaHA6dD48L2hwOnJ1bj48aHA6bGluZXNlZ2FycmF5PjxocDpsaW5lc2VnIHRleHRwb3M9IjAiIHZlcnRwb3M9IjAiIHZlcnRzaXplPSIxMTAwIiB0ZXh0aGVpZ2h0PSIxMTAwIiBiYXNlbGluZT0iOTM1IiBzcGFjaW5nPSI2NjAiIGhvcnpwb3M9IjAiIGhvcnpzaXplPSI5NDcyIiBmbGFncz0iMzkzMjE2Ii8+PC9ocDpsaW5lc2VnYXJyYXk+PC9ocDpwPjwvaHA6c3ViTGlzdD48aHA6Y2VsbEFkZHIgY29sQWRkcj0iMSIgcm93QWRkcj0iMiIvPjxocDpjZWxsU3BhbiBjb2xTcGFuPSIxIiByb3dTcGFuPSIxIi8+PGhwOmNlbGxTeiB3aWR0aD0iMTA0OTIiIGhlaWdodD0iMjY5NyIvPjxocDpjZWxsTWFyZ2luIGxlZnQ9IjUxMCIgcmlnaHQ9IjUxMCIgdG9wPSIxNDEiIGJvdHRvbT0iMTQxIi8+PC9ocDp0Yz48aHA6dGMgbmFtZT0iIiBoZWFkZXI9IjAiIGhhc01hcmdpbj0iMCIgcHJvdGVjdD0iMCIgZWRpdGFibGU9IjAiIGRpcnR5PSIwIiBib3JkZXJGaWxsSURSZWY9IjUiPjxocDpzdWJMaXN0IGlkPSIiIHRleHREaXJlY3Rpb249IkhPUklaT05UQUwiIGxpbmVXcmFwPSJCUkVBSyIgdmVydEFsaWduPSJDRU5URVIiIGxpbmtMaXN0SURSZWY9IjAiIGxpbmtMaXN0TmV4dElEUmVmPSIwIiB0ZXh0V2lkdGg9IjAiIHRleHRIZWlnaHQ9IjAiIGhhc1RleHRSZWY9IjAiIGhhc051bVJlZj0iMCI+PGhwOnAgaWQ9IjIxNDc0ODM2NDgiIHBhcmFQcklEUmVmPSIxMyIgc3R5bGVJRFJlZj0iMCIgcGFnZUJyZWFrPSIwIiBjb2x1bW5CcmVhaz0iMCIgbWVyZ2VkPSIwIj48aHA6cnVuIGNoYXJQcklEUmVmPSIxMiI+PGhwOnQ+7KCE7ZmU67KI7Zi4PC9ocDp0PjwvaHA6cnVuPjxocDpsaW5lc2VnYXJyYXk+PGhwOmxpbmVzZWcgdGV4dHBvcz0iMCIgdmVydHBvcz0iMCIgdmVydHNpemU9IjExMDAiIHRleHRoZWlnaHQ9IjExMDAiIGJhc2VsaW5lPSI5MzUiIHNwYWNpbmc9IjY2MCIgaG9yenBvcz0iMCIgaG9yenNpemU9Ijk0NzIiIGZsYWdzPSIzOTMyMTYiLz48L2hwOmxpbmVzZWdhcnJheT48L2hwOnA+PC9ocDpzdWJMaXN0PjxocDpjZWxsQWRkciBjb2xBZGRyPSIyIiByb3dBZGRyPSIyIi8+PGhwOmNlbGxTcGFuIGNvbFNwYW49IjEiIHJvd1NwYW49IjEiLz48aHA6Y2VsbFN6IHdpZHRoPSIxMDQ5MiIgaGVpZ2h0PSIyNjk3Ii8+PGhwOmNlbGxNYXJnaW4gbGVmdD0iNTEwIiByaWdodD0iNTEwIiB0b3A9IjE0MSIgYm90dG9tPSIxNDEiLz48L2hwOnRjPjxocDp0YyBuYW1lPSIiIGhlYWRlcj0iMCIgaGFzTWFyZ2luPSIwIiBwcm90ZWN0PSIwIiBlZGl0YWJsZT0iMCIgZGlydHk9IjAiIGJvcmRlckZpbGxJRFJlZj0iNSI+PGhwOnN1Ykxpc3QgaWQ9IiIgdGV4dERpcmVjdGlvbj0iSE9SSVpPTlRBTCIgbGluZVdyYXA9IkJSRUFLIiB2ZXJ0QWxpZ249IkNFTlRFUiIgbGlua0xpc3RJRFJlZj0iMCIgbGlua0xpc3ROZXh0SURSZWY9IjAiIHRleHRXaWR0aD0iMCIgdGV4dEhlaWdodD0iMCIgaGFzVGV4dFJlZj0iMCIgaGFzTnVtUmVmPSIwIj48aHA6cCBpZD0iMjE0NzQ4MzY0OCIgcGFyYVBySURSZWY9IjEzIiBzdHlsZUlEUmVmPSIwIiBwYWdlQnJlYWs9IjAiIGNvbHVtbkJyZWFrPSIwIiBtZXJnZWQ9IjAiPjxocDpydW4gY2hhclBySURSZWY9IjEyIj48aHA6dD7snbTrqZTsnbw8L2hwOnQ+PC9ocDpydW4+PGhwOmxpbmVzZWdhcnJheT48aHA6bGluZXNlZyB0ZXh0cG9zPSIwIiB2ZXJ0cG9zPSIwIiB2ZXJ0c2l6ZT0iMTEwMCIgdGV4dGhlaWdodD0iMTEwMCIgYmFzZWxpbmU9IjkzNSIgc3BhY2luZz0iNjYwIiBob3J6cG9zPSIwIiBob3J6c2l6ZT0iOTQ3MiIgZmxhZ3M9IjM5MzIxNiIvPjwvaHA6bGluZXNlZ2FycmF5PjwvaHA6cD48L2hwOnN1Ykxpc3Q+PGhwOmNlbGxBZGRyIGNvbEFkZHI9IjMiIHJvd0FkZHI9IjIiLz48aHA6Y2VsbFNwYW4gY29sU3Bhbj0iMSIgcm93U3Bhbj0iMSIvPjxocDpjZWxsU3ogd2lkdGg9IjEwNDkyIiBoZWlnaHQ9IjI2OTciLz48aHA6Y2VsbE1hcmdpbiBsZWZ0PSI1MTAiIHJpZ2h0PSI1MTAiIHRvcD0iMTQxIiBib3R0b209IjE0MSIvPjwvaHA6dGM+PGhwOnRjIG5hbWU9IiIgaGVhZGVyPSIwIiBoYXNNYXJnaW49IjAiIHByb3RlY3Q9IjAiIGVkaXRhYmxlPSIwIiBkaXJ0eT0iMCIgYm9yZGVyRmlsbElEUmVmPSI1Ij48aHA6c3ViTGlzdCBpZD0iIiB0ZXh0RGlyZWN0aW9uPSJIT1JJWk9OVEFMIiBsaW5lV3JhcD0iQlJFQUsiIHZlcnRBbGlnbj0iQ0VOVEVSIiBsaW5rTGlzdElEUmVmPSIwIiBsaW5rTGlzdE5leHRJRFJlZj0iMCIgdGV4dFdpZHRoPSIwIiB0ZXh0SGVpZ2h0PSIwIiBoYXNUZXh0UmVmPSIwIiBoYXNOdW1SZWY9IjAiPjxocDpwIGlkPSIyMTQ3NDgzNjQ4IiBwYXJhUHJJRFJlZj0iMTMiIHN0eWxlSURSZWY9IjAiIHBhZ2VCcmVhaz0iMCIgY29sdW1uQnJlYWs9IjAiIG1lcmdlZD0iMCI+PGhwOnJ1biBjaGFyUHJJRFJlZj0iMTIiPjxocDp0PuqxtOusvC/tmLjsi6Q8L2hwOnQ+PC9ocDpydW4+PGhwOmxpbmVzZWdhcnJheT48aHA6bGluZXNlZyB0ZXh0cG9zPSIwIiB2ZXJ0cG9zPSIwIiB2ZXJ0c2l6ZT0iMTEwMCIgdGV4dGhlaWdodD0iMTEwMCIgYmFzZWxpbmU9IjkzNSIgc3BhY2luZz0iNjYwIiBob3J6cG9zPSIwIiBob3J6c2l6ZT0iOTQ3MiIgZmxhZ3M9IjM5MzIxNiIvPjwvaHA6bGluZXNlZ2FycmF5PjwvaHA6cD48L2hwOnN1Ykxpc3Q+PGhwOmNlbGxBZGRyIGNvbEFkZHI9IjQiIHJvd0FkZHI9IjIiLz48aHA6Y2VsbFNwYW4gY29sU3Bhbj0iMSIgcm93U3Bhbj0iMSIvPjxocDpjZWxsU3ogd2lkdGg9IjEwNDkyIiBoZWlnaHQ9IjI2OTciLz48aHA6Y2VsbE1hcmdpbiBsZWZ0PSI1MTAiIHJpZ2h0PSI1MTAiIHRvcD0iMTQxIiBib3R0b209IjE0MSIvPjwvaHA6dGM+PC9ocDp0cj48aHA6dHI+PGhwOnRjIG5hbWU9IiIgaGVhZGVyPSIwIiBoYXNNYXJnaW49IjAiIHByb3RlY3Q9IjAiIGVkaXRhYmxlPSIwIiBkaXJ0eT0iMCIgYm9yZGVyRmlsbElEUmVmPSI1Ij48aHA6c3ViTGlzdCBpZD0iIiB0ZXh0RGlyZWN0aW9uPSJIT1JJWk9OVEFMIiBsaW5lV3JhcD0iQlJFQUsiIHZlcnRBbGlnbj0iQ0VOVEVSIiBsaW5rTGlzdElEUmVmPSIwIiBsaW5rTGlzdE5leHRJRFJlZj0iMCIgdGV4dFdpZHRoPSIwIiB0ZXh0SGVpZ2h0PSIwIiBoYXNUZXh0UmVmPSIwIiBoYXNOdW1SZWY9IjAiPjxocDpwIGlkPSIyMTQ3NDgzNjQ4IiBwYXJhUHJJRFJlZj0iMTMiIHN0eWxlSURSZWY9IjAiIHBhZ2VCcmVhaz0iMCIgY29sdW1uQnJlYWs9IjAiIG1lcmdlZD0iMCI+PGhwOnJ1biBjaGFyUHJJRFJlZj0iMTIiLz48aHA6bGluZXNlZ2FycmF5PjxocDpsaW5lc2VnIHRleHRwb3M9IjAiIHZlcnRwb3M9IjAiIHZlcnRzaXplPSIxMTAwIiB0ZXh0aGVpZ2h0PSIxMTAwIiBiYXNlbGluZT0iOTM1IiBzcGFjaW5nPSI2NjAiIGhvcnpwb3M9IjAiIGhvcnpzaXplPSI5NDcyIiBmbGFncz0iMzkzMjE2Ii8+PC9ocDpsaW5lc2VnYXJyYXk+PC9ocDpwPjwvaHA6c3ViTGlzdD48aHA6Y2VsbEFkZHIgY29sQWRkcj0iMSIgcm93QWRkcj0iMyIvPjxocDpjZWxsU3BhbiBjb2xTcGFuPSIxIiByb3dTcGFuPSIxIi8+PGhwOmNlbGxTeiB3aWR0aD0iMTA0OTIiIGhlaWdodD0iMjY5NyIvPjxocDpjZWxsTWFyZ2luIGxlZnQ9IjUxMCIgcmlnaHQ9IjUxMCIgdG9wPSIxNDEiIGJvdHRvbT0iMTQxIi8+PC9ocDp0Yz48aHA6dGMgbmFtZT0iIiBoZWFkZXI9IjAiIGhhc01hcmdpbj0iMCIgcHJvdGVjdD0iMCIgZWRpdGFibGU9IjAiIGRpcnR5PSIwIiBib3JkZXJGaWxsSURSZWY9IjUiPjxocDpzdWJMaXN0IGlkPSIiIHRleHREaXJlY3Rpb249IkhPUklaT05UQUwiIGxpbmVXcmFwPSJCUkVBSyIgdmVydEFsaWduPSJDRU5URVIiIGxpbmtMaXN0SURSZWY9IjAiIGxpbmtMaXN0TmV4dElEUmVmPSIwIiB0ZXh0V2lkdGg9IjAiIHRleHRIZWlnaHQ9IjAiIGhhc1RleHRSZWY9IjAiIGhhc051bVJlZj0iMCI+PGhwOnAgaWQ9IjIxNDc0ODM2NDgiIHBhcmFQcklEUmVmPSIxMyIgc3R5bGVJRFJlZj0iMCIgcGFnZUJyZWFrPSIwIiBjb2x1bW5CcmVhaz0iMCIgbWVyZ2VkPSIwIj48aHA6cnVuIGNoYXJQcklEUmVmPSIxMiIvPjxocDpsaW5lc2VnYXJyYXk+PGhwOmxpbmVzZWcgdGV4dHBvcz0iMCIgdmVydHBvcz0iMCIgdmVydHNpemU9IjExMDAiIHRleHRoZWlnaHQ9IjExMDAiIGJhc2VsaW5lPSI5MzUiIHNwYWNpbmc9IjY2MCIgaG9yenBvcz0iMCIgaG9yenNpemU9Ijk0NzIiIGZsYWdzPSIzOTMyMTYiLz48L2hwOmxpbmVzZWdhcnJheT48L2hwOnA+PC9ocDpzdWJMaXN0PjxocDpjZWxsQWRkciBjb2xBZGRyPSIyIiByb3dBZGRyPSIzIi8+PGhwOmNlbGxTcGFuIGNvbFNwYW49IjEiIHJvd1NwYW49IjEiLz48aHA6Y2VsbFN6IHdpZHRoPSIxMDQ5MiIgaGVpZ2h0PSIyNjk3Ii8+PGhwOmNlbGxNYXJnaW4gbGVmdD0iNTEwIiByaWdodD0iNTEwIiB0b3A9IjE0MSIgYm90dG9tPSIxNDEiLz48L2hwOnRjPjxocDp0YyBuYW1lPSIiIGhlYWRlcj0iMCIgaGFzTWFyZ2luPSIwIiBwcm90ZWN0PSIwIiBlZGl0YWJsZT0iMCIgZGlydHk9IjAiIGJvcmRlckZpbGxJRFJlZj0iNSI+PGhwOnN1Ykxpc3QgaWQ9IiIgdGV4dERpcmVjdGlvbj0iSE9SSVpPTlRBTCIgbGluZVdyYXA9IkJSRUFLIiB2ZXJ0QWxpZ249IkNFTlRFUiIgbGlua0xpc3RJRFJlZj0iMCIgbGlua0xpc3ROZXh0SURSZWY9IjAiIHRleHRXaWR0aD0iMCIgdGV4dEhlaWdodD0iMCIgaGFzVGV4dFJlZj0iMCIgaGFzTnVtUmVmPSIwIj48aHA6cCBpZD0iMjE0NzQ4MzY0OCIgcGFyYVBySURSZWY9IjEzIiBzdHlsZUlEUmVmPSIwIiBwYWdlQnJlYWs9IjAiIGNvbHVtbkJyZWFrPSIwIiBtZXJnZWQ9IjAiPjxocDpydW4gY2hhclBySURSZWY9IjEyIi8+PGhwOmxpbmVzZWdhcnJheT48aHA6bGluZXNlZyB0ZXh0cG9zPSIwIiB2ZXJ0cG9zPSIwIiB2ZXJ0c2l6ZT0iMTEwMCIgdGV4dGhlaWdodD0iMTEwMCIgYmFzZWxpbmU9IjkzNSIgc3BhY2luZz0iNjYwIiBob3J6cG9zPSIwIiBob3J6c2l6ZT0iOTQ3MiIgZmxhZ3M9IjM5MzIxNiIvPjwvaHA6bGluZXNlZ2FycmF5PjwvaHA6cD48L2hwOnN1Ykxpc3Q+PGhwOmNlbGxBZGRyIGNvbEFkZHI9IjMiIHJvd0FkZHI9IjMiLz48aHA6Y2VsbFNwYW4gY29sU3Bhbj0iMSIgcm93U3Bhbj0iMSIvPjxocDpjZWxsU3ogd2lkdGg9IjEwNDkyIiBoZWlnaHQ9IjI2OTciLz48aHA6Y2VsbE1hcmdpbiBsZWZ0PSI1MTAiIHJpZ2h0PSI1MTAiIHRvcD0iMTQxIiBib3R0b209IjE0MSIvPjwvaHA6dGM+PGhwOnRjIG5hbWU9IiIgaGVhZGVyPSIwIiBoYXNNYXJnaW49IjAiIHByb3RlY3Q9IjAiIGVkaXRhYmxlPSIwIiBkaXJ0eT0iMCIgYm9yZGVyRmlsbElEUmVmPSI1Ij48aHA6c3ViTGlzdCBpZD0iIiB0ZXh0RGlyZWN0aW9uPSJIT1JJWk9OVEFMIiBsaW5lV3JhcD0iQlJFQUsiIHZlcnRBbGlnbj0iQ0VOVEVSIiBsaW5rTGlzdElEUmVmPSIwIiBsaW5rTGlzdE5leHRJRFJlZj0iMCIgdGV4dFdpZHRoPSIwIiB0ZXh0SGVpZ2h0PSIwIiBoYXNUZXh0UmVmPSIwIiBoYXNOdW1SZWY9IjAiPjxocDpwIGlkPSIyMTQ3NDgzNjQ4IiBwYXJhUHJJRFJlZj0iMTMiIHN0eWxlSURSZWY9IjAiIHBhZ2VCcmVhaz0iMCIgY29sdW1uQnJlYWs9IjAiIG1lcmdlZD0iMCI+PGhwOnJ1biBjaGFyUHJJRFJlZj0iMTIiLz48aHA6bGluZXNlZ2FycmF5PjxocDpsaW5lc2VnIHRleHRwb3M9IjAiIHZlcnRwb3M9IjAiIHZlcnRzaXplPSIxMTAwIiB0ZXh0aGVpZ2h0PSIxMTAwIiBiYXNlbGluZT0iOTM1IiBzcGFjaW5nPSI2NjAiIGhvcnpwb3M9IjAiIGhvcnpzaXplPSI5NDcyIiBmbGFncz0iMzkzMjE2Ii8+PC9ocDpsaW5lc2VnYXJyYXk+PC9ocDpwPjwvaHA6c3ViTGlzdD48aHA6Y2VsbEFkZHIgY29sQWRkcj0iNCIgcm93QWRkcj0iMyIvPjxocDpjZWxsU3BhbiBjb2xTcGFuPSIxIiByb3dTcGFuPSIxIi8+PGhwOmNlbGxTeiB3aWR0aD0iMTA0OTIiIGhlaWdodD0iMjY5NyIvPjxocDpjZWxsTWFyZ2luIGxlZnQ9IjUxMCIgcmlnaHQ9IjUxMCIgdG9wPSIxNDEiIGJvdHRvbT0iMTQxIi8+PC9ocDp0Yz48L2hwOnRyPjwvaHA6dGJsPjxocDp0Lz48L2hwOnJ1bj48aHA6bGluZXNlZ2FycmF5PjxocDpsaW5lc2VnIHRleHRwb3M9IjAiIHZlcnRwb3M9IjE2ODI0IiB2ZXJ0c2l6ZT0iMTAwMCIgdGV4dGhlaWdodD0iMTAwMCIgYmFzZWxpbmU9Ijg1MCIgc3BhY2luZz0iNjAwIiBob3J6cG9zPSIwIiBob3J6c2l6ZT0iMCIgZmxhZ3M9IjM5MzIxNiIvPjwvaHA6bGluZXNlZ2FycmF5PjwvaHA6cD48aHA6cCBpZD0iMjE0NzQ4MzY0OCIgcGFyYVBySURSZWY9IjAiIHN0eWxlSURSZWY9IjAiIHBhZ2VCcmVhaz0iMCIgY29sdW1uQnJlYWs9IjAiIG1lcmdlZD0iMCI+PGhwOnJ1biBjaGFyUHJJRFJlZj0iNCIvPjxocDpsaW5lc2VnYXJyYXk+PGhwOmxpbmVzZWcgdGV4dHBvcz0iMCIgdmVydHBvcz0iMjg0NDYiIHZlcnRzaXplPSIxMDAwIiB0ZXh0aGVpZ2h0PSIxMDAwIiBiYXNlbGluZT0iODUwIiBzcGFjaW5nPSI2MDAiIGhvcnpwb3M9IjAiIGhvcnpzaXplPSI2NzE4MCIgZmxhZ3M9IjM5MzIxNiIvPjwvaHA6bGluZXNlZ2FycmF5PjwvaHA6cD48aHA6cCBpZD0iMjE0NzQ4MzY0OCIgcGFyYVBySURSZWY9IjAiIHN0eWxlSURSZWY9IjAiIHBhZ2VCcmVhaz0iMCIgY29sdW1uQnJlYWs9IjAiIG1lcmdlZD0iMCI+PGhwOnJ1biBjaGFyUHJJRFJlZj0iNCI+PGhwOnQ+ICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICA8L2hwOnQ+PC9ocDpydW4+PGhwOmxpbmVzZWdhcnJheT48aHA6bGluZXNlZyB0ZXh0cG9zPSIwIiB2ZXJ0cG9zPSIzMDA0NiIgdmVydHNpemU9IjEwMDAiIHRleHRoZWlnaHQ9IjEwMDAiIGJhc2VsaW5lPSI4NTAiIHNwYWNpbmc9IjYwMCIgaG9yenBvcz0iMCIgaG9yenNpemU9IjY3MTgwIiBmbGFncz0iMzkzMjE2Ii8+PC9ocDpsaW5lc2VnYXJyYXk+PC9ocDpwPjxocDpwIGlkPSIyMTQ3NDgzNjQ4IiBwYXJhUHJJRFJlZj0iMCIgc3R5bGVJRFJlZj0iMCIgcGFnZUJyZWFrPSIwIiBjb2x1bW5CcmVhaz0iMCIgbWVyZ2VkPSIwIj48aHA6cnVuIGNoYXJQcklEUmVmPSI0Ij48aHA6dD4gICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICA8L2hwOnQ+PC9ocDpydW4+PGhwOnJ1biBjaGFyUHJJRFJlZj0iMTMiPjxocDp0PiAgPC9ocDp0PjwvaHA6cnVuPjxocDpydW4gY2hhclBySURSZWY9IjE0Ij48aHA6dD7quLDqtIDsnqUgPC9ocDp0PjwvaHA6cnVuPjxocDpydW4gY2hhclBySURSZWY9IjE1Ij48aHA6dD4gICAgICAgICAgICAgICA8L2hwOnQ+PC9ocDpydW4+PGhwOnJ1biBjaGFyUHJJRFJlZj0iMTQiPjxocDp0PijsnbgpPC9ocDp0PjwvaHA6cnVuPjxocDpsaW5lc2VnYXJyYXk+PGhwOmxpbmVzZWcgdGV4dHBvcz0iMCIgdmVydHBvcz0iMzE2NDYiIHZlcnRzaXplPSIxNjAwIiB0ZXh0aGVpZ2h0PSIxNjAwIiBiYXNlbGluZT0iMTM2MCIgc3BhY2luZz0iOTYwIiBob3J6cG9zPSIwIiBob3J6c2l6ZT0iNjcxODAiIGZsYWdzPSIzOTMyMTYiLz48L2hwOmxpbmVzZWdhcnJheT48L2hwOnA+PGhwOnAgaWQ9IjIxNDc0ODM2NDgiIHBhcmFQcklEUmVmPSIwIiBzdHlsZUlEUmVmPSIwIiBwYWdlQnJlYWs9IjAiIGNvbHVtbkJyZWFrPSIwIiBtZXJnZWQ9IjAiPjxocDpydW4gY2hhclBySURSZWY9IjE2Ii8+PGhwOmxpbmVzZWdhcnJheT48aHA6bGluZXNlZyB0ZXh0cG9zPSIwIiB2ZXJ0cG9zPSIzNDIwNiIgdmVydHNpemU9IjExMDAiIHRleHRoZWlnaHQ9IjExMDAiIGJhc2VsaW5lPSI5MzUiIHNwYWNpbmc9IjY2MCIgaG9yenBvcz0iMCIgaG9yenNpemU9IjY3MTgwIiBmbGFncz0iMzkzMjE2Ii8+PC9ocDpsaW5lc2VnYXJyYXk+PC9ocDpwPjxocDpwIGlkPSIyMTQ3NDgzNjQ4IiBwYXJhUHJJRFJlZj0iMCIgc3R5bGVJRFJlZj0iMCIgcGFnZUJyZWFrPSIwIiBjb2x1bW5CcmVhaz0iMCIgbWVyZ2VkPSIwIj48aHA6cnVuIGNoYXJQcklEUmVmPSIxNiI+PGhwOnQ+W+uztOq0gOyalOuguV08L2hwOnQ+PC9ocDpydW4+PGhwOmxpbmVzZWdhcnJheT48aHA6bGluZXNlZyB0ZXh0cG9zPSIwIiB2ZXJ0cG9zPSIzNTk2NiIgdmVydHNpemU9IjExMDAiIHRleHRoZWlnaHQ9IjExMDAiIGJhc2VsaW5lPSI5MzUiIHNwYWNpbmc9IjY2MCIgaG9yenBvcz0iMCIgaG9yenNpemU9IjY3MTgwIiBmbGFncz0iMzkzMjE2Ii8+PC9ocDpsaW5lc2VnYXJyYXk+PC9ocDpwPjxocDpwIGlkPSIyMTQ3NDgzNjQ4IiBwYXJhUHJJRFJlZj0iMCIgc3R5bGVJRFJlZj0iMCIgcGFnZUJyZWFrPSIwIiBjb2x1bW5CcmVhaz0iMCIgbWVyZ2VkPSIwIj48aHA6cnVuIGNoYXJQcklEUmVmPSIxNiI+PGhwOnQ+MS4g6rCA66GcIOyynOqztSDtm4Qg7LKg64GI7Jy866GcIOyijOy4oSDrrLbsnYw8L2hwOnQ+PC9ocDpydW4+PGhwOmxpbmVzZWdhcnJheT48aHA6bGluZXNlZyB0ZXh0cG9zPSIwIiB2ZXJ0cG9zPSIzNzcyNiIgdmVydHNpemU9IjExMDAiIHRleHRoZWlnaHQ9IjExMDAiIGJhc2VsaW5lPSI5MzUiIHNwYWNpbmc9IjY2MCIgaG9yenBvcz0iMCIgaG9yenNpemU9IjY3MTgwIiBmbGFncz0iMzkzMjE2Ii8+PC9ocDpsaW5lc2VnYXJyYXk+PC9ocDpwPjxocDpwIGlkPSIyMTQ3NDgzNjQ4IiBwYXJhUHJJRFJlZj0iMCIgc3R5bGVJRFJlZj0iMCIgcGFnZUJyZWFrPSIwIiBjb2x1bW5CcmVhaz0iMCIgbWVyZ2VkPSIwIj48aHA6cnVuIGNoYXJQcklEUmVmPSIxNiI+PGhwOnQ+Mi4g7KCE7ZGc7Jyg7ZiVL+yghO2RnOuyiO2YuOyInOycvOuhnCDsoJXroKw8L2hwOnQ+PC9ocDpydW4+PGhwOmxpbmVzZWdhcnJheT48aHA6bGluZXNlZyB0ZXh0cG9zPSIwIiB2ZXJ0cG9zPSIzOTQ4NiIgdmVydHNpemU9IjExMDAiIHRleHRoZWlnaHQ9IjExMDAiIGJhc2VsaW5lPSI5MzUiIHNwYWNpbmc9IjY2MCIgaG9yenBvcz0iMCIgaG9yenNpemU9IjY3MTgwIiBmbGFncz0iMzkzMjE2Ii8+PC9ocDpsaW5lc2VnYXJyYXk+PC9ocDpwPjwvaHM6c2VjPg=="], ["Preview/PrvText.txt", "X19fX1/tmozqs4Tsl7Drj4Qg7ZWY67CY6riwDQoNCu2ajCDqs4Qg7KCEIO2RnCDrpqwg7IqkIO2KuA0KW+yghO2RnOycoO2YlSA6IEtSIFJFIOuMgOyytOyghO2RnCDrp6TstpzsoITtkZwg67KV7J247Lm065OcXQ0KDQrrjIDsg4HquLDqsIQgOiBfX19fXy4gOS4gMS4gfiBfX19fXy4gMi4gMjguDQoNCjzsoJzstpzrtoDshJw+POu2gOyEnOuqhT4867aA7ISc7L2U65OcPjw+PD4NCjztmozqs4Tsspjrpqwg64u064u5PjzshLHrqoU+POyghO2ZlOuyiO2YuD487J2066mU7J28PjzqsbTrrLwv7Zi47IukPjw+PD48Pjw+DQoNCiAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgDQogICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgIOq4sOq0gOyepSAgICAgICAgICAgICAgICAo7J24KQ0KDQpb67O06rSA7JqU66C5XQ0KMS4g6rCA66GcIOyynOqztSDtm4Qg7LKg64GI7Jy866GcIOyijOy4oSDrrLbsnYwNCjIuIOyghO2RnOycoO2YlS/soITtkZzrsojtmLjsiJzsnLzroZwg7KCV66CsDQo="], ["settings.xml", "PD94bWwgdmVyc2lvbj0iMS4wIiBlbmNvZGluZz0iVVRGLTgiIHN0YW5kYWxvbmU9InllcyIgPz48aGE6SFdQQXBwbGljYXRpb25TZXR0aW5nIHhtbG5zOmhhPSJodHRwOi8vd3d3LmhhbmNvbS5jby5rci9od3BtbC8yMDExL2FwcCIgeG1sbnM6Y29uZmlnPSJ1cm46b2FzaXM6bmFtZXM6dGM6b3BlbmRvY3VtZW50OnhtbG5zOmNvbmZpZzoxLjAiPjxoYTpDYXJldFBvc2l0aW9uIGxpc3RJRFJlZj0iMCIgcGFyYUlEUmVmPSI1IiBwb3M9IjM1Ii8+PC9oYTpIV1BBcHBsaWNhdGlvblNldHRpbmc+"], ["Preview/PrvImage.png", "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"], ["META-INF/container.rdf", "PD94bWwgdmVyc2lvbj0iMS4wIiBlbmNvZGluZz0iVVRGLTgiIHN0YW5kYWxvbmU9InllcyIgPz48cmRmOlJERiB4bWxuczpyZGY9Imh0dHA6Ly93d3cudzMub3JnLzE5OTkvMDIvMjItcmRmLXN5bnRheC1ucyMiPjxyZGY6RGVzY3JpcHRpb24gcmRmOmFib3V0PSIiPjxuczA6aGFzUGFydCB4bWxuczpuczA9Imh0dHA6Ly93d3cuaGFuY29tLmNvLmtyL2h3cG1sLzIwMTYvbWV0YS9wa2cjIiByZGY6cmVzb3VyY2U9IkNvbnRlbnRzL2hlYWRlci54bWwiLz48L3JkZjpEZXNjcmlwdGlvbj48cmRmOkRlc2NyaXB0aW9uIHJkZjphYm91dD0iQ29udGVudHMvaGVhZGVyLnhtbCI+PHJkZjp0eXBlIHJkZjpyZXNvdXJjZT0iaHR0cDovL3d3dy5oYW5jb20uY28ua3IvaHdwbWwvMjAxNi9tZXRhL3BrZyNIZWFkZXJGaWxlIi8+PC9yZGY6RGVzY3JpcHRpb24+PHJkZjpEZXNjcmlwdGlvbiByZGY6YWJvdXQ9IiI+PG5zMDpoYXNQYXJ0IHhtbG5zOm5zMD0iaHR0cDovL3d3dy5oYW5jb20uY28ua3IvaHdwbWwvMjAxNi9tZXRhL3BrZyMiIHJkZjpyZXNvdXJjZT0iQ29udGVudHMvc2VjdGlvbjAueG1sIi8+PC9yZGY6RGVzY3JpcHRpb24+PHJkZjpEZXNjcmlwdGlvbiByZGY6YWJvdXQ9IkNvbnRlbnRzL3NlY3Rpb24wLnhtbCI+PHJkZjp0eXBlIHJkZjpyZXNvdXJjZT0iaHR0cDovL3d3dy5oYW5jb20uY28ua3IvaHdwbWwvMjAxNi9tZXRhL3BrZyNTZWN0aW9uRmlsZSIvPjwvcmRmOkRlc2NyaXB0aW9uPjxyZGY6RGVzY3JpcHRpb24gcmRmOmFib3V0PSIiPjxyZGY6dHlwZSByZGY6cmVzb3VyY2U9Imh0dHA6Ly93d3cuaGFuY29tLmNvLmtyL2h3cG1sLzIwMTYvbWV0YS9wa2cjRG9jdW1lbnQiLz48L3JkZjpEZXNjcmlwdGlvbj48L3JkZjpSREY+"], ["Contents/content.hpf", "PD94bWwgdmVyc2lvbj0iMS4wIiBlbmNvZGluZz0iVVRGLTgiIHN0YW5kYWxvbmU9InllcyIgPz48b3BmOnBhY2thZ2UgeG1sbnM6aGE9Imh0dHA6Ly93d3cuaGFuY29tLmNvLmtyL2h3cG1sLzIwMTEvYXBwIiB4bWxuczpocD0iaHR0cDovL3d3dy5oYW5jb20uY28ua3IvaHdwbWwvMjAxMS9wYXJhZ3JhcGgiIHhtbG5zOmhwMTA9Imh0dHA6Ly93d3cuaGFuY29tLmNvLmtyL2h3cG1sLzIwMTYvcGFyYWdyYXBoIiB4bWxuczpocz0iaHR0cDovL3d3dy5oYW5jb20uY28ua3IvaHdwbWwvMjAxMS9zZWN0aW9uIiB4bWxuczpoYz0iaHR0cDovL3d3dy5oYW5jb20uY28ua3IvaHdwbWwvMjAxMS9jb3JlIiB4bWxuczpoaD0iaHR0cDovL3d3dy5oYW5jb20uY28ua3IvaHdwbWwvMjAxMS9oZWFkIiB4bWxuczpoaHM9Imh0dHA6Ly93d3cuaGFuY29tLmNvLmtyL2h3cG1sLzIwMTEvaGlzdG9yeSIgeG1sbnM6aG09Imh0dHA6Ly93d3cuaGFuY29tLmNvLmtyL2h3cG1sLzIwMTEvbWFzdGVyLXBhZ2UiIHhtbG5zOmhwZj0iaHR0cDovL3d3dy5oYW5jb20uY28ua3Ivc2NoZW1hLzIwMTEvaHBmIiB4bWxuczpkYz0iaHR0cDovL3B1cmwub3JnL2RjL2VsZW1lbnRzLzEuMS8iIHhtbG5zOm9wZj0iaHR0cDovL3d3dy5pZHBmLm9yZy8yMDA3L29wZi8iIHhtbG5zOm9veG1sY2hhcnQ9Imh0dHA6Ly93d3cuaGFuY29tLmNvLmtyL2h3cG1sLzIwMTYvb294bWxjaGFydCIgeG1sbnM6aHdwdW5pdGNoYXI9Imh0dHA6Ly93d3cuaGFuY29tLmNvLmtyL2h3cG1sLzIwMTYvSHdwVW5pdENoYXIiIHhtbG5zOmVwdWI9Imh0dHA6Ly93d3cuaWRwZi5vcmcvMjAwNy9vcHMiIHhtbG5zOmNvbmZpZz0idXJuOm9hc2lzOm5hbWVzOnRjOm9wZW5kb2N1bWVudDp4bWxuczpjb25maWc6MS4wIiB2ZXJzaW9uPSIiIHVuaXF1ZS1pZGVudGlmaWVyPSIiIGlkPSIiPjxvcGY6bWV0YWRhdGE+PG9wZjp0aXRsZT7igLsg7ZqM6rOE7KCE7ZGcIOygnOy2nOyViOuCtDwvb3BmOnRpdGxlPjxvcGY6bGFuZ3VhZ2U+a288L29wZjpsYW5ndWFnZT48b3BmOm1ldGEgbmFtZT0iY3JlYXRvciIgY29udGVudD0idGV4dCI+7ZqM6rOEPC9vcGY6bWV0YT48b3BmOm1ldGEgbmFtZT0ic3ViamVjdCIgY29udGVudD0idGV4dCIvPjxvcGY6bWV0YSBuYW1lPSJkZXNjcmlwdGlvbiIgY29udGVudD0idGV4dCIvPjxvcGY6bWV0YSBuYW1lPSJsYXN0c2F2ZWJ5IiBjb250ZW50PSJ0ZXh0Ij5IRUxMTzwvb3BmOm1ldGE+PG9wZjptZXRhIG5hbWU9IkNyZWF0ZWREYXRlIiBjb250ZW50PSJ0ZXh0Ij4yMDEyLTAzLTA1VDA2OjI5OjQ5Wjwvb3BmOm1ldGE+PG9wZjptZXRhIG5hbWU9Ik1vZGlmaWVkRGF0ZSIgY29udGVudD0idGV4dCI+MjAyNi0xMi0xNVQxMjo0NDo0NVo8L29wZjptZXRhPjxvcGY6bWV0YSBuYW1lPSJkYXRlIiBjb250ZW50PSJ0ZXh0Ij4yMDEy64WEIDPsm5QgNeydvCDsm5TsmpTsnbwg7Jik7ZuEIDM6Mjk6NDk8L29wZjptZXRhPjxvcGY6bWV0YSBuYW1lPSJrZXl3b3JkIiBjb250ZW50PSJ0ZXh0Ii8+PC9vcGY6bWV0YWRhdGE+PG9wZjptYW5pZmVzdD48b3BmOml0ZW0gaWQ9ImhlYWRlciIgaHJlZj0iQ29udGVudHMvaGVhZGVyLnhtbCIgbWVkaWEtdHlwZT0iYXBwbGljYXRpb24veG1sIi8+PG9wZjppdGVtIGlkPSJzZWN0aW9uMCIgaHJlZj0iQ29udGVudHMvc2VjdGlvbjAueG1sIiBtZWRpYS10eXBlPSJhcHBsaWNhdGlvbi94bWwiLz48b3BmOml0ZW0gaWQ9InNldHRpbmdzIiBocmVmPSJzZXR0aW5ncy54bWwiIG1lZGlhLXR5cGU9ImFwcGxpY2F0aW9uL3htbCIvPjwvb3BmOm1hbmlmZXN0PjxvcGY6c3BpbmU+PG9wZjppdGVtcmVmIGlkcmVmPSJoZWFkZXIiIGxpbmVhcj0ieWVzIi8+PG9wZjppdGVtcmVmIGlkcmVmPSJzZWN0aW9uMCIgbGluZWFyPSJ5ZXMiLz48L29wZjpzcGluZT48L29wZjpwYWNrYWdlPg=="], ["META-INF/container.xml", "PD94bWwgdmVyc2lvbj0iMS4wIiBlbmNvZGluZz0iVVRGLTgiIHN0YW5kYWxvbmU9InllcyIgPz48b2NmOmNvbnRhaW5lciB4bWxuczpvY2Y9InVybjpvYXNpczpuYW1lczp0YzpvcGVuZG9jdW1lbnQ6eG1sbnM6Y29udGFpbmVyIiB4bWxuczpocGY9Imh0dHA6Ly93d3cuaGFuY29tLmNvLmtyL3NjaGVtYS8yMDExL2hwZiI+PG9jZjpyb290ZmlsZXM+PG9jZjpyb290ZmlsZSBmdWxsLXBhdGg9IkNvbnRlbnRzL2NvbnRlbnQuaHBmIiBtZWRpYS10eXBlPSJhcHBsaWNhdGlvbi9od3BtbC1wYWNrYWdlK3htbCIvPjxvY2Y6cm9vdGZpbGUgZnVsbC1wYXRoPSJQcmV2aWV3L1BydlRleHQudHh0IiBtZWRpYS10eXBlPSJ0ZXh0L3BsYWluIi8+PG9jZjpyb290ZmlsZSBmdWxsLXBhdGg9Ik1FVEEtSU5GL2NvbnRhaW5lci5yZGYiIG1lZGlhLXR5cGU9ImFwcGxpY2F0aW9uL3JkZit4bWwiLz48L29jZjpyb290ZmlsZXM+PC9vY2Y6Y29udGFpbmVyPg=="], ["META-INF/manifest.xml", "PD94bWwgdmVyc2lvbj0iMS4wIiBlbmNvZGluZz0iVVRGLTgiIHN0YW5kYWxvbmU9InllcyIgPz48b2RmOm1hbmlmZXN0IHhtbG5zOm9kZj0idXJuOm9hc2lzOm5hbWVzOnRjOm9wZW5kb2N1bWVudDp4bWxuczptYW5pZmVzdDoxLjAiLz4="]];
  const esc = (s) => String(s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
  const b64ToBytes = (b) => Uint8Array.from(atob(b), (c) => c.charCodeAt(0));
  const utf8 = (t) => new TextEncoder().encode(t);
  const CRC_T = (() => { const t = new Uint32Array(256); for (let n = 0; n < 256; n++) { let c = n; for (let k = 0; k < 8; k++) c = c & 1 ? 0xEDB88320 ^ (c >>> 1) : c >>> 1; t[n] = c >>> 0; } return t; })();
  const crc32 = (u8) => { let c = 0xFFFFFFFF; for (let i = 0; i < u8.length; i++) c = CRC_T[(c ^ u8[i]) & 0xFF] ^ (c >>> 8); return (c ^ 0xFFFFFFFF) >>> 0; };
  function zipStore(files, mime) { // [[name, Uint8Array]] → 무압축 zip Blob
    const parts = []; const central = []; let off = 0;
    for (const [name, data] of files) {
      const nm = utf8(name); const crc = crc32(data);
      const lh = new DataView(new ArrayBuffer(30));
      lh.setUint32(0, 0x04034b50, true); lh.setUint16(4, 20, true); lh.setUint16(6, 0x0800, true); lh.setUint16(8, 0, true);
      lh.setUint16(10, 0, true); lh.setUint16(12, 0x21, true); lh.setUint32(14, crc, true);
      lh.setUint32(18, data.length, true); lh.setUint32(22, data.length, true); lh.setUint16(26, nm.length, true); lh.setUint16(28, 0, true);
      parts.push(new Uint8Array(lh.buffer), nm, data);
      const ch = new DataView(new ArrayBuffer(46));
      ch.setUint32(0, 0x02014b50, true); ch.setUint16(4, 20, true); ch.setUint16(6, 20, true); ch.setUint16(8, 0x0800, true);
      ch.setUint16(10, 0, true); ch.setUint16(12, 0, true); ch.setUint16(14, 0x21, true); ch.setUint32(16, crc, true);
      ch.setUint32(20, data.length, true); ch.setUint32(24, data.length, true); ch.setUint16(28, nm.length, true);
      ch.setUint32(42, off, true);
      central.push(new Uint8Array(ch.buffer), nm);
      off += 30 + nm.length + data.length;
    }
    const csize = central.reduce((a, x) => a + x.length, 0);
    const end = new DataView(new ArrayBuffer(22));
    end.setUint32(0, 0x06054b50, true); end.setUint16(8, files.length, true); end.setUint16(10, files.length, true);
    end.setUint32(12, csize, true); end.setUint32(16, off, true);
    return new Blob([...parts, ...central, new Uint8Array(end.buffer)], { type: mime || 'application/hwp+zip' });
  }
  function fillCell(xml, col, row, text) {
    if (!text) return xml;
    return xml.replace(/<hp:tc [\s\S]*?<\/hp:tc>/g, (tc) => {
      if (!tc.includes(`colAddr="${col}" rowAddr="${row}"`)) return tc;
      return tc.replace(/<hp:run charPrIDRef="(\d+)"\/>/, `<hp:run charPrIDRef="$1"><hp:t>${esc(text)}</hp:t></hp:run>`)
               .replace(/<hp:linesegarray>[\s\S]*?<\/hp:linesegarray>/, '');
    });
  }
  // 법인카드 표지: 같은 양식에서 빨간 타원만 [전표유형] 줄의 '법인카드' 위로 옮김 (표지 예시와 동일한 위치·크기)
  const CARD_ELLIPSE = [
    ['<hp:curSz width="3120" height="2100"/>', '<hp:curSz width="6304" height="2100"/>'],
    ['centerX="1560" centerY="1050"', 'centerX="3152" centerY="1050"'],
    ['<hc:scaMatrix e1="1.209302"', '<hc:scaMatrix e1="2.443411"'],
    ['<hp:sz width="3120" widthRelTo="ABSOLUTE" height="2100"', '<hp:sz width="6304" widthRelTo="ABSOLUTE" height="2100"'],
    ['vertOffset="18780" horzOffset="33716"', 'vertOffset="18780" horzOffset="51656"'],
  ];
  function makeHwpx(cfg, card) {
    const y = +cfg.year;
    const title = `${y}회계연도 ${cfg.half === 'H2' ? '하반기' : '상반기'}`;
    const range = cfg.half === 'H2'
      ? `대상기간 : ${y}. 9. 1. ~ ${y + 1}. 2. ${new Date(y + 1, 2, 0).getDate()}.`
      : `대상기간 : ${y}. 3. 1. ~ ${y}. 8. 31.`;
    const dec = new TextDecoder();
    const out = COVER_FILES.map(([name, b64]) => {
      let data = b64ToBytes(b64);
      if (name === 'Contents/section0.xml' || name === 'Preview/PrvText.txt') {
        let t = dec.decode(data);
        const xml = name.endsWith('.xml');
        t = t.replace('_____회계연도 하반기', xml ? esc(title) : title)
             .replace(/대상기간 : _____\. 9\. 1\. ~ _____\. 2\. 28\./, xml ? esc(range) : range);
        if (xml && card) for (const [a, b] of CARD_ELLIPSE) t = t.split(a).join(b);
        if (xml) {
          t = fillCell(t, 1, 1, cfg.deptName); t = fillCell(t, 4, 1, cfg.dept);
          t = fillCell(t, 1, 3, cfg.mgrName); t = fillCell(t, 2, 3, cfg.mgrTel);
          t = fillCell(t, 3, 3, cfg.mgrMail); t = fillCell(t, 4, 3, cfg.mgrRoom);
        }
        data = utf8(t);
      }
      return [name, data];
    });
    return zipStore(out); // mimetype이 첫 항목(양식 순서 유지)
  }

  /* ================================================================
   *  법인카드 결산 — [법인카드 사용내역] EXCEL 다운로드 파일 → 정리
   * ================================================================ */
  const CARD_COLS = {
    use: ['사용일자', '승인일자', '거래일자', '이용일자'], card: ['카드번호'],
    dept: ['카드부서', '부서코드', '부서'], dname: ['카드부서명', '부서명'],
    amt: ['결제금액', '결재금액', '승인금액', '이용금액', '사용금액'], pay: ['결제일', '결제일자', '결재일'],
    post: ['전기일', '전기일자'], no: ['비용전표번호', '전표번호', '회계전표번호'],
    gw: ['GW문서번호', 'G/W문서번호', '결재문서번호', '그룹웨어문서번호', 'GW번호'],
    text: ['텍스트', '전표적요', '적요'], proc: ['처리부서', '처리부서코드'], pname: ['처리부서명'],
    rej: ['재무회계팀반려사유', '반려사유', '반려내역'], st: ['정산상태', '정산여부', '상태'],
  };
  const hnorm = (h) => String(h == null ? '' : h).replace(/[\s:]/g, '').toUpperCase();
  const digits = (v) => String(v == null ? '' : v).replace(/\D/g, '');
  const normDate = (v) => {
    if (v instanceof Date && !isNaN(v)) return fmt(v);
    if (typeof v === 'number' && v > 20000 && v < 80000) return fmt(new Date(Math.round((v - 25569) * 86400000) + new Date().getTimezoneOffset() * 60000));
    const m = String(v == null ? '' : v).match(/(\d{4})\D*(\d{1,2})\D*(\d{1,2})/);
    return m ? `${m[1]}.${pad(+m[2])}.${pad(+m[3])}` : '';
  };
  const fyOf = (d) => { const m = d.match(/^(\d{4})\.(\d{2})/); return m ? (+m[2] >= 3 ? +m[1] : +m[1] - 1) : 0; };
  const cardFmt = (v) => { const s = String(v == null ? '' : v).trim(); const d = digits(s); return d.length === 16 && !/\*/.test(s) ? d.replace(/(\d{4})(?=\d)/g, '$1-') : s; };
  const gwKey = (g) => { const m = String(g || '').match(/^(.*?)-?(\d+)\s*$/); return m ? [m[1], +m[2]] : [String(g || ''), 0]; };

  // ---------- 법인카드 사용내역 화면(zwfi0306) 조회표 직접 읽기 ----------
  // 이 표는 열 34개·행 15줄만 보이고 나머지는 스크롤해야 그려지므로, 스크롤바를 움직이며 칸을 모아 읽음
  const cardTable = () => [...document.querySelectorAll('table[ct=ST]')].find((t) => t.textContent.includes('사용일자') && t.textContent.includes('카드번호'));
  const sbEl = (dir) => { const t = cardTable(); return t ? document.getElementById(t.id + '-scroll' + dir) : null; };
  const sbInfo = (el) => { const s = (el && el.getAttribute('lsdata')) || ''; const g = (k) => { const m = s.match(new RegExp('[{,]' + k + ':(\\d+)')); return m ? +m[1] : 0; }; return { pos: g(0), max: g(1), page: g(3) }; };
  const fire = (el, type, x, y, btns) => el.dispatchEvent(new (type.startsWith('pointer') ? PointerEvent : MouseEvent)(type,
    { bubbles: true, cancelable: true, clientX: x, clientY: y, button: 0, buttons: btns, pointerId: 1, pointerType: 'mouse', isPrimary: true }));
  const press = (el) => { const r = el.getBoundingClientRect(); const x = r.x + r.width / 2, y = r.y + r.height / 2;
    ['pointerdown', 'mousedown', 'pointerup', 'mouseup', 'click'].forEach((t) => fire(el, t, x, y, /down/.test(t) ? 1 : 0)); };
  async function dragTo(el, dir, fx) {
    const h = document.getElementById(el.id + '-hdl'), bar = document.getElementById(el.id + '-bar'); if (!h || !bar) return;
    const b = bar.getBoundingClientRect(), r = h.getBoundingClientRect();
    const x0 = r.x + r.width / 2, y0 = r.y + r.height / 2;
    const x1 = dir === 'H' ? b.x + b.width * fx : x0, y1 = dir === 'H' ? y0 : b.y + b.height * fx;
    fire(h, 'pointerdown', x0, y0, 1); fire(h, 'mousedown', x0, y0, 1);
    for (let i = 1; i <= 10; i++) { const x = x0 + (x1 - x0) * i / 10, y = y0 + (y1 - y0) * i / 10; fire(document, 'pointermove', x, y, 1); fire(document, 'mousemove', x, y, 1); await sleep(25); }
    fire(document, 'pointerup', x1, y1, 0); fire(document, 'mouseup', x1, y1, 0);
  }
  async function waitPos(dir, old) { const t0 = Date.now(); while (Date.now() - t0 < 4000) { await sleep(150); const p = sbInfo(sbEl(dir)).pos; if (p !== old) return p; } return old; }
  async function setScroll(dir, target) {
    let dragOk = true, stuck = 0;
    for (let guard = 0; guard < 30; guard++) {
      const el = sbEl(dir); if (!el) return false;
      const { pos, max } = sbInfo(el); const tg = Math.max(1, Math.min(max || 1, target));
      if (pos === tg) { await sleep(150); return true; }
      let now;
      if (dragOk && Math.abs(pos - tg) > 2 && max > 1) { await dragTo(el, dir, (tg - 1) / (max - 1)); now = await waitPos(dir, pos); if (now === pos) dragOk = false; }
      else { const b = document.getElementById(el.id + (tg > pos ? '-Nxt' : '-Prev')); if (!b) return false; press(b); now = await waitPos(dir, pos); }
      if (now === pos) { if (++stuck >= 3) return false; } else stuck = 0; // 움직이지 않으면 반복하지 않고 멈춤
    }
    return false;
  }
  const GROUPED = ['사용일자', '카드부서', '카드부서명']; // 같은 값이 이어지면 비워서(또는 합쳐서) 보여주는 열
  function alignCells(cells, H) {
    if (cells.length === H.length) return cells;
    if (cells.length > H.length) return cells.slice(cells.length - H.length);
    let miss = H.length - cells.length; const skip = new Set();
    H.forEach((h, i) => { if (miss > 0 && GROUPED.includes(h)) { skip.add(i); miss--; } });
    if (miss) return null;
    const out = []; let k = 0; H.forEach((h, i) => out.push(skip.has(i) ? null : cells[k++])); return out;
  }
  const rowAbs = (rows, vpos) => { // tr[rr]가 화면 안 순번인지 전체 순번인지 자동 판별
    const rr = rows.map((tr) => +tr.getAttribute('rr')); const absolute = vpos > 1 && Math.min(...rr) === vpos - 1;
    return (tr) => (absolute ? +tr.getAttribute('rr') : vpos - 1 + (+tr.getAttribute('rr')));
  };
  const CLICKABLE = '[ct=B],[ct=LN],[ct=LNC],a,[role=button],[role=link],img';
  const cardSig = () => { const t = cardTable(); return t ? (t.getAttribute('lsdata') || '') + '|' + [...t.querySelectorAll('tr[rr]')].map((r) => r.textContent).join('§') : ''; };

  async function runCardQuery(cfg, qFrom, qTo) {
    let ok = popupOk(); if (ok) { ok.click(); await sleep(500); }
    const p = period(cfg.year, cfg.half);
    const f = byLabel('사용일자'); if (!f) throw new Error('[사용일자] 입력칸을 찾지 못했습니다');
    const all = [...document.querySelectorAll('input')]; const t = all[all.indexOf(f) + 1];
    setVal(f, qFrom || fmt(p.from)); setVal(t, qTo || fmt(p.to)); await sleep(400);
    const rb = [...document.querySelectorAll('[ct=RB],[role=radio]')].find((r) => r.textContent.trim() === '정산');
    if (rb && rb.getAttribute('aria-checked') !== 'true') { rb.click(); await sleep(1200); }
    const before = cardSig();
    const btn = wdButton('조회'); if (!btn) throw new Error('[조회] 버튼을 찾지 못했습니다');
    btn.click();
    let empty = false; const t0 = Date.now();
    while (Date.now() - t0 < 7000) { await sleep(250); if (popupOk()) { empty = /없/.test(popupText()); break; } if (cardSig() !== before) break; }
    let s1 = cardSig(); for (let i = 0; i < 10; i++) { await sleep(300); const s2 = cardSig(); if (s2 === s1) break; s1 = s2; }
    ok = popupOk(); if (ok) { empty = empty || /없/.test(popupText()); ok.click(); await sleep(600); }
    const shownNow = () => +digits(((byLabel('총건수/총금액') || {}).value || ''));
    let shown = shownNow(); for (let i = 0; i < 6; i++) { await sleep(250); const n = shownNow(); if (n === shown) break; shown = n; }
    const tb = cardTable();
    const total = empty ? 0 : Math.max(shown, (tb && lsKey(tb, 2)) || 0);
    if (!empty && !total && tb && ![...tb.querySelectorAll('tr[rr]')].some((tr) => ![...tr.children].every((c) => /EMPTYROW/.test(c.getAttribute('lsdata') || '')))) empty = true;
    return { empty, total, visible: (tb && lsKey(tb, 5)) || 15 };
  }

  const CARD_NEED = ['결제금액', '결제일', '처리부서', '전기일', '비용전표번호']; // GW 위치 외에 더 읽어야 할 열
  async function readCardGrid(log, cap, total) {
    const t0 = cardTable(); if (!t0) throw new Error('조회 리스트 표를 찾지 못했습니다');
    const vi = sbInfo(sbEl('V')), hi = sbInfo(sbEl('H'));
    const vs = []; if (sbEl('V') && vi.max > 1) { for (let p = 1; p < vi.max; p += (vi.page || 15)) vs.push(p); vs.push(vi.max); } else vs.push(vi.pos || 1);
    const hMax = sbEl('H') && hi.max > 1 ? hi.max : 0;
    const hRest = []; if (hMax) for (let p = 1; p < hMax; p += (hi.page || 8)) hRest.push(p);
    const data = []; const bad = new Set();
    const readWindow = () => {
      const t = cardTable(); const vpos = sbInfo(sbEl('V')).pos || 1;
      const H = [...t.querySelectorAll('[role=columnheader]')].map((x) => x.textContent.trim());
      const rows = [...t.querySelectorAll('tr[rr]')]; if (!rows.length) return { H, vpos };
      const absOf = rowAbs(rows, vpos);
      for (const tr of rows) {
        if ([...tr.children].every((c) => /EMPTYROW/.test(c.getAttribute('lsdata') || ''))) continue;
        const abs = absOf(tr);
        let cells = alignCells([...tr.children], H);
        if (!cells) { const cs = [...tr.children]; cells = H.map((h, i) => cs[i - (H.length - cs.length)] || null); bad.add(abs); } // 칸 수가 달라도 오른쪽 기준으로 맞춰 읽음
        const o = data[abs] || (data[abs] = {});
        H.forEach((hd, i) => { if (!hd) return; const tx = cells[i] ? cells[i].textContent.trim() : ''; if (tx || !(hd in o)) o[hd] = tx; });
      }
      return { H, vpos };
    };
    for (const v of [...new Set(vs)]) {
      if (stopFlag) throw new Error('중지했습니다');
      if (vs.length > 1) await setScroll('V', v);
      // ① 결재문서번호·G/W가 보이는 맨 오른쪽부터
      if (hMax) await setScroll('H', hMax);
      const w = readWindow();
      const hasGw = data.some((o) => o && hnorm(o['GW문서번호'] || '') !== '');
      if (!hasGw) continue; // 이 구간엔 결재문서번호 있는 건이 없음 → 나머지 열은 읽지 않음
      if (cap && w.H.includes('G/W')) await captureVisible(cap, w.vpos, total, log, data);
      // ② 나머지 필요한 열만
      const seen = new Set(w.H);
      for (const h of hRest) {
        if (CARD_NEED.every((n) => seen.has(n))) break;
        await setScroll('H', h);
        readWindow().H.forEach((x) => seen.add(x));
      }
    }
    return { data, odd: bad.size };
  }

  // 일반 결산처럼 월 단위로 조회하고, 한 화면(15건)을 넘으면 기간을 반씩 나눠 다시 조회 → 세로 스크롤 없이 읽음
  async function walkCard(c, log, cap) {
    const { from, to } = period(c.year, c.half);
    const all = []; let q = 0, total = 0, read = 0; const warn = [];
    const walk = async (a, b) => {
      if (stopFlag) throw new Error('중지했습니다');
      q++; log(`조회 ${q}: 사용일자 ${fmt(a)} ~ ${fmt(b)}`);
      const r = await runCardQuery(c, fmt(a), fmt(b));
      if (r.empty || !r.total) return;
      const days = Math.round((b - a) / 86400000);
      if (r.total > r.visible && days >= 1) {
        const mid = new Date(a.getFullYear(), a.getMonth(), a.getDate() + Math.floor(days / 2));
        await walk(a, mid); await walk(new Date(mid.getFullYear(), mid.getMonth(), mid.getDate() + 1), b); return;
      }
      let g = await readCardGrid((m) => log(`조회 ${q} (${fmt(a)} ~ ${fmt(b)}) · ${m}`), cap, r.total);
      let got = g.data.filter(Boolean);
      if (got.length < r.total || g.odd) { // 덜 읽혔거나 칸이 어긋난 행이 있으면 같은 기간을 다시 조회해서 다시 읽음
        log(`조회 ${q} (${fmt(a)} ~ ${fmt(b)}) · ${r.total}건 중 ${got.length}건 — 다시 읽는 중…`);
        const r2 = await runCardQuery(c, fmt(a), fmt(b));
        const g2 = await readCardGrid((m) => log(`조회 ${q} 재확인 · ${m}`), cap, r2.total);
        const got2 = g2.data.filter(Boolean);
        if (got2.length > got.length || (got2.length === got.length && g2.odd < g.odd)) { g = g2; got = got2; }
      }
      total += r.total; read += got.length; all.push(...got);
      if (got.length < r.total) warn.push(`${fmt(a)}~${fmt(b)}: ${r.total}건 중 ${got.length}건만 읽음`);
      if (g.odd) warn.push(`${fmt(a)}~${fmt(b)}: 칸 배열이 다른 행 ${g.odd}건 — 엑셀에서 해당 기간을 확인해 주세요`);
    };
    for (const [a, b] of months(from, to)) await walk(a, b);
    return { data: all, queries: q, total, read, warn };
  }

  // 결재문서번호 순서로 정렬하되, 그룹웨어 번호는 새해에 1번부터 다시 시작하므로
  // 문서들을 전기일·전표번호(시간 순서) 순으로 훑어 번호가 크게 줄어드는 지점을 '새 해'로 보고 구간을 나눈 뒤
  // [구간 → 결재문서번호 → 전표번호] 순으로 정렬
  function sortByGwOrder(rows) {
    const docs = new Map();
    for (const r of rows) {
      if (!r.docNo) continue;
      const d = docs.get(r.docNo) || { key: r.docNo, prefix: gwKey(r.docNo)[0], num: gwKey(r.docNo)[1], t: '~', era: 0 };
      const t = (r.post || r.use || '9999.99.99') + ':' + String(r.no || '').padStart(12, '0'); // 전기일 → 전표번호 순(시간 순서)
      if (t < d.t) d.t = t; docs.set(r.docNo, d);
    }
    const byPrefix = {};
    docs.forEach((d) => (byPrefix[d.prefix] = byPrefix[d.prefix] || []).push(d));
    for (const list of Object.values(byPrefix)) {
      list.sort((a, b) => (a.t < b.t ? -1 : a.t > b.t ? 1 : 0));
      let era = 0, eraMax = 0;
      for (const d of list) {
        if (eraMax && d.num < eraMax * 0.5 && d.num < eraMax - 20) { era++; eraMax = d.num; } else eraMax = Math.max(eraMax, d.num);
        d.era = era;
      }
      // 연말에 기안해 연초에 전기된 문서처럼 새 구간 안에서 혼자 튀는 큰 번호는 앞 구간으로 돌려놓음
      for (const d of list) {
        if (!d.era) continue;
        const same = list.filter((x) => x !== d && x.era === d.era).map((x) => x.num);
        const prev = list.filter((x) => x.era === d.era - 1).map((x) => x.num);
        if (same.length && prev.length && d.num > Math.max(...same) * 1.5 + 20 && d.num >= Math.min(...prev)) d.era--;
      }
    }
    rows.sort((a, b) => {
      if (!a.docNo !== !b.docNo) return a.docNo ? -1 : 1;
      if (!a.docNo) return (+a.no) - (+b.no);
      const da = docs.get(a.docNo), db = docs.get(b.docNo);
      return da.prefix.localeCompare(db.prefix) || da.era - db.era || da.num - db.num || (+a.no) - (+b.no);
    });
    return rows;
  }

  function cardRowsFromGrid(data, cfg) {
    const get = (o, k) => { for (const n of CARD_COLS[k]) { const key = Object.keys(o).find((h) => hnorm(h) === hnorm(n)); if (key !== undefined) return o[key]; } return ''; };
    const { from, to } = period(cfg.year, cfg.half); const pf = fmt(from), pt = fmt(to);
    const out = []; let rejected = 0, otherDept = 0, outPeriod = 0, unsettled = 0; let last = {};
    data.forEach((o, abs) => {
      if (!o) return;
      const use = normDate(get(o, 'use')) || last.use || '';
      const dept = cfg.dept, dname = cfg.deptName || ''; // 부서·부서명은 도우미에서 선택한 값으로 일괄 적용
      last = { use };
      const no = digits(get(o, 'no')); const gwNo = String(get(o, 'gw') || '').trim();
      if (!gwNo) { unsettled++; return; } // 결재문서번호 없는 건은 결산 대상 아님
      if (String(get(o, 'rej')).trim() || /반려/.test(String(get(o, 'st')))) { rejected++; return; }
      const proc = digits(get(o, 'proc'));
      if (proc && String(+proc) !== String(+digits(cfg.dept))) { otherDept++; return; }
      const pname = String(get(o, 'pname') || '').trim(); if (!proc && cfg.deptName && pname && pname !== cfg.deptName) { otherDept++; return; }
      if (use && (use < pf || use > pt)) { outPeriod++; return; }
      out.push({ use, dept, dname, amount: num(get(o, 'amt')), pay: normDate(get(o, 'pay')),
        post: normDate(get(o, 'post')), no, docNo: String(get(o, 'gw') || '').trim(), memo: String(get(o, 'text') || '').trim(), type: '법인카드', url: null, abs });
    });
    // 그룹웨어 결재문서 순서(문서번호 오름차순) → 같은 문서 안에서는 전표번호순, 문서번호 없는 건은 맨 뒤
    sortByGwOrder(out);
    return { rows: out, rejected, otherDept, outPeriod, unsettled };
  }

  // 지금 보이는 행들의 G/W 버튼을 눌러 결재문서 주소만 확보(창은 열지 않음) — 같은 행의 GW문서번호로 짝지음
  async function captureVisible(cap, vpos, total, log, data) {
    const look = () => {
      const t = cardTable(); if (!t) return null;
      const H = [...t.querySelectorAll('[role=columnheader]')].map((x) => x.textContent.trim());
      const rows = [...t.querySelectorAll('tr[rr]')]; return { H, rows, absOf: rows.length ? rowAbs(rows, sbInfo(sbEl('V')).pos || vpos) : null };
    };
    const first = look(); if (!first) return;
    for (let i = 0; i < first.rows.length; i++) {
      if (stopFlag) return;
      const cur = look(); if (!cur || !cur.rows[i]) continue;
      const { H, rows } = cur; const gi = H.indexOf('G/W'), ni = H.findIndex((h) => hnorm(h) === 'GW문서번호');
      const cells = alignCells([...rows[i].children], H); if (!cells || gi < 0) continue;
      const gw = ni >= 0 && cells[ni] ? cells[ni].textContent.trim() : '';
      if (!gw || cap.urls[gw] || !cap.need(gw)) continue;
      const o = (cur.absOf && data[cur.absOf(rows[i])]) || {}; // 다른 처리부서·미정산 행은 건너뜀
      const proc = digits(o['처리부서'] || ''); if (proc && String(+proc) !== String(+digits(cap.dept || ''))) continue;
      const pname = String(o['처리부서명'] || '').trim(); if (cap.deptName && pname && pname !== cap.deptName) continue;
      if (o['비용전표번호'] !== undefined && !digits(o['비용전표번호'])) continue;
      const btn = cells[gi] && cells[gi].querySelector(CLICKABLE); if (!btn) continue;
      log(`G/W 링크 확보 중… ${gw}`);
      for (let attempt = 1; attempt <= 3 && !cap.urls[gw]; attempt++) {
        if (stopFlag) return;
        // (a) 표가 다 그려질 때까지 기다리고, 앞 문서의 늦은 응답은 버림
        let s1 = cardSig(); for (let k = 0; k < 10; k++) { await sleep(300); const s2 = cardSig(); if (s2 === s1) break; s1 = s2; }
        const stray = await drainOpens(attempt === 1 ? 800 : 2500);
        if (stray.length) log(`G/W 링크 확보 중… ${gw} (앞 문서의 늦은 응답 ${stray.length}건 버림)`);
        // (b) 누르기 직전에 같은 줄의 결재문서번호를 다시 확인
        const c2 = look(); const row = c2 && c2.rows[i]; const cc = row && alignCells([...row.children], c2.H);
        const gi2 = c2 ? c2.H.indexOf('G/W') : -1, ni2 = c2 ? c2.H.findIndex((h) => hnorm(h) === 'GW문서번호') : -1;
        if (!cc || gi2 < 0 || ni2 < 0 || !cc[ni2] || cc[ni2].textContent.trim() !== gw) break; // 줄이 바뀌었으면 누르지 않음
        const b2 = cc[gi2] && cc[gi2].querySelector(CLICKABLE); if (!b2) break;
        const p = new Promise((res) => { capturing = res; setTimeout(() => { if (capturing === res) { capturing = null; res(null); } }, 12000); });
        b2.click();
        const url = await p;
        // (c) 받은 뒤 잠시 더 들어오는 요청이 있으면 어느 문서 것인지 불확실 → 버리고 다시
        const extra = await drainOpens(1500);
        const ok = popupOk(); if (ok) { ok.click(); await sleep(600); }
        if (!url) continue;
        if (extra.length) { log(`G/W 링크 확보 중… ${gw} (응답이 겹쳐 다시 시도)`); continue; }
        const full = new URL(url, location.href).href;
        const other = Object.keys(cap.urls).find((k) => cap.urls[k] === full);
        if (other) { delete cap.urls[other]; log(`G/W 링크 확보 중… ${gw} (${other}와 링크가 같아 둘 다 다시 확인)`); continue; }
        cap.urls[gw] = full;
      }
    }
  }

  // 표 머리글 회색·테두리·금액 서식, A4 가로·폭 1페이지 맞춤·제목행 반복 인쇄가 기본 설정된 xlsx를 직접 작성
  function makeCardXlsx(rows, cfg) { // 카드번호·거래시간은 넣지 않음, 부서·부서명은 선택한 값으로 일괄
    const H = ['사용일자', '부서', '부서명', '결재금액', '결제일', '전기일', '비용전표번호', 'GW문서번호', '텍스트'];
    const W = [10.5, 6.5, 11, 11, 10.5, 10.5, 12, 16, 62]; // 가로폭은 인쇄 시 A4 한 장 너비에 자동 맞춤
    const dept = (cfg && cfg.dept) || '', dname = (cfg && cfg.deptName) || '';
    return makeTableXlsx(H, W, rows.map((r) => [['c', r.use], ['id', dept || r.dept], ['c', dname || r.dname], ['amt', r.amount],
      ['c', r.pay], ['c', r.post], ['id', r.no], ['t', r.docNo], ['t', r.memo]]));
  }
  // 공통 표 엑셀: 회색 머리글·테두리·금액 서식, A4 가로·가로폭 1페이지 맞춤·제목행 반복·쪽번호
  // cell 종류: t=왼쪽 글자(줄바꿈), c=가운데 글자, amt=금액(#,##0), id=숫자면 숫자(가운데)
  function makeTableXlsx(H, W, data) {
    const col = (i) => String.fromCharCode(65 + i);
    const xs = (t) => esc(t).replace(/"/g, '&quot;');
    const str = (ref, t, s) => `<c r="${ref}" s="${s}" t="inlineStr"><is><t xml:space="preserve">${xs(t == null ? '' : t)}</t></is></c>`;
    const nmb = (ref, n, s) => `<c r="${ref}" s="${s}"><v>${n}</v></c>`;
    const sheetRows = [`<row r="1" ht="20" customHeight="1">${H.map((h, i) => str(col(i) + 1, h, 1)).join('')}</row>`];
    data.forEach((cells, k) => {
      const n = k + 2;
      sheetRows.push(`<row r="${n}">` + cells.map(([kind, v], i) => {
        const ref = col(i) + n;
        if (kind === 'amt') return nmb(ref, +v || 0, 3);
        if (kind === 'id') return /^\d+$/.test(String(v == null ? '' : v)) ? nmb(ref, +v, 4) : str(ref, v, 5);
        return str(ref, v, kind === 't' ? 2 : 5);
      }).join('') + '</row>');
    });
    const LC = col(H.length - 1); const last = LC + (data.length + 1);
    const sheet = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
<sheetPr><pageSetUpPr fitToPage="1"/></sheetPr><dimension ref="A1:${last}"/>
<sheetViews><sheetView workbookViewId="0"><pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/><selection pane="bottomLeft" activeCell="A2" sqref="A2"/></sheetView></sheetViews>
<sheetFormatPr defaultRowHeight="16.5"/>
<cols>${W.map((w, i) => `<col min="${i + 1}" max="${i + 1}" width="${w}" customWidth="1"/>`).join('')}</cols>
<sheetData>${sheetRows.join('')}</sheetData>
<autoFilter ref="A1:${last}"/>
<printOptions horizontalCentered="1"/>
<pageMargins left="0.4" right="0.4" top="0.6" bottom="0.6" header="0.3" footer="0.3"/>
<pageSetup paperSize="9" orientation="landscape" fitToWidth="1" fitToHeight="0"/>
<headerFooter><oddFooter>&amp;C&amp;P / &amp;N</oddFooter></headerFooter>
</worksheet>`;
    const styles = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
<fonts count="1"><font><sz val="10"/><name val="맑은 고딕"/><family val="3"/><charset val="129"/></font></fonts>
<fills count="3"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill><fill><patternFill patternType="solid"><fgColor rgb="FFCCCCCC"/><bgColor indexed="64"/></patternFill></fill></fills>
<borders count="2"><border><left/><right/><top/><bottom/><diagonal/></border><border><left style="thin"><color rgb="FF808080"/></left><right style="thin"><color rgb="FF808080"/></right><top style="thin"><color rgb="FF808080"/></top><bottom style="thin"><color rgb="FF808080"/></bottom><diagonal/></border></borders>
<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>
<cellXfs count="6">
<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>
<xf numFmtId="0" fontId="0" fillId="2" borderId="1" xfId="0" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>
<xf numFmtId="0" fontId="0" fillId="0" borderId="1" xfId="0" applyBorder="1" applyAlignment="1"><alignment vertical="center" wrapText="1"/></xf>
<xf numFmtId="3" fontId="0" fillId="0" borderId="1" xfId="0" applyNumberFormat="1" applyBorder="1" applyAlignment="1"><alignment vertical="center"/></xf>
<xf numFmtId="1" fontId="0" fillId="0" borderId="1" xfId="0" applyNumberFormat="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>
<xf numFmtId="49" fontId="0" fillId="0" borderId="1" xfId="0" applyNumberFormat="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>
</cellXfs>
<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>
</styleSheet>`;
    const files = [
      ['[Content_Types].xml', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/><Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/></Types>`],
      ['_rels/.rels', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>`],
      ['xl/workbook.xml', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><bookViews><workbookView/></bookViews><sheets><sheet name="EXPORT" sheetId="1" r:id="rId1"/></sheets><definedNames><definedName name="_xlnm._FilterDatabase" localSheetId="0" hidden="1">EXPORT!$A$1:$${LC}$${data.length + 1}</definedName><definedName name="_xlnm.Print_Titles" localSheetId="0">EXPORT!$1:$1</definedName></definedNames></workbook>`],
      ['xl/_rels/workbook.xml.rels', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>`],
      ['xl/styles.xml', styles],
      ['xl/worksheets/sheet1.xml', sheet],
    ].map(([n, t]) => [n, utf8(t)]);
    return zipStore(files, 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
  }

  const download = (blob, name) => {
    const a = document.createElement('a');
    a.href = URL.createObjectURL(blob); a.download = name;
    document.body.appendChild(a); a.click(); a.remove();
    setTimeout(() => URL.revokeObjectURL(a.href), 30000);
  };

  /* ================================================================
   *  패널 UI
   * ================================================================ */
  const CSS = `
  #ysk,#ysk-fab{--c:#003876;--c2:#1e5fb8;--ink:#1d2735;--mut:#6b7789;--line:#e4e9f0;--soft:#f4f7fb;--ok:#1f8a5b;--warn:#c2410c;font-family:Pretendard,'Apple SD Gothic Neo','Malgun Gothic',sans-serif;letter-spacing:-.1px}
  #ysk *,#ysk-fab *{box-sizing:border-box;font-family:inherit}
  #ysk-fab{position:fixed;right:18px;bottom:18px;z-index:100000;display:inline-flex;align-items:center;gap:7px;background:#fff;color:#0b2e5c;border:1px solid #c9d6e8;border-radius:999px;padding:0 14px 0 11px;height:40px;cursor:grab;
    box-shadow:0 8px 22px rgba(10,40,80,.22),0 1px 3px rgba(10,40,80,.12);font-weight:700;font-size:13px;user-select:none;touch-action:none;transition:box-shadow .15s,transform .15s,border-color .15s}
  #ysk-fab:hover{border-color:#7aa7e6;box-shadow:0 10px 26px rgba(10,40,80,.28),0 1px 3px rgba(10,40,80,.12);transform:translateY(-1px)}
  #ysk-fab.drag{cursor:grabbing;transform:scale(1.03);box-shadow:0 14px 32px rgba(10,40,80,.32)}
  #ysk-fab.on{border-color:#1e5fb8;box-shadow:0 0 0 3px rgba(30,95,184,.15),0 8px 22px rgba(10,40,80,.22)}
  #ysk-fab .em{font-size:18px;line-height:1}
  #ysk-fab .bdg{display:none;min-width:18px;height:18px;padding:0 6px;border-radius:999px;background:#f59e0b;color:#fff;font-size:11px;font-weight:800;line-height:18px;text-align:center}
  #ysk-fab .bdg.ok{background:#1f8a5b}
  #ysk{position:fixed;z-index:99999;line-height:1.5;width:470px;max-height:86vh;display:none;flex-direction:column;background:#fff;border-radius:14px;overflow:hidden;color:var(--ink);font-size:12.5px;
    box-shadow:0 18px 48px rgba(10,30,60,.22),0 2px 8px rgba(10,30,60,.10);border:1px solid rgba(0,56,118,.12);opacity:0;transform:translateY(-6px);transition:opacity .16s ease,transform .16s ease}
  #ysk.open{display:flex}#ysk.show{opacity:1;transform:none}
  #ysk .hd{background:linear-gradient(135deg,#0a4aa0 0%,#003876 100%);color:#fff;padding:12px 14px;display:flex;align-items:center;gap:8px;cursor:move;user-select:none}
  #ysk .logo{width:34px;height:34px;border-radius:9px;background:#fff;display:flex;align-items:center;justify-content:center;font-size:19px;line-height:1;flex:none}
  #ysk .ttl{font-size:15px;font-weight:700;letter-spacing:-.3px;line-height:1.35}#ysk .sub{font-size:11.5px;opacity:.85;margin-top:1px;line-height:1.35}
  #ysk .x{margin-left:auto;background:rgba(255,255,255,.16);border:0;color:#fff;width:26px;height:26px;border-radius:7px;cursor:pointer;font-size:13px;font-weight:700;line-height:1}
  #ysk .x:hover{background:rgba(255,255,255,.28)}
  #ysk .bd{padding:12px 14px 14px;overflow:auto;background:#fff}
  #ysk .card{background:#fff;border:1px solid var(--line);border-radius:10px;padding:10px 12px;margin-bottom:10px}
  #ysk .ct{font-size:11.5px;font-weight:700;color:var(--c);margin-bottom:8px;display:flex;align-items:center;gap:6px}
  #ysk .ct .n{width:18px;height:18px;border-radius:6px;background:var(--c);color:#fff;font-size:11px;display:inline-flex;align-items:center;justify-content:center}
  #ysk .row{display:flex;gap:6px;align-items:center;margin-bottom:7px;flex-wrap:wrap}#ysk .row:last-child{margin-bottom:0}
  #ysk label{color:var(--mut);font-size:12px}
  #ysk input[type=text]{border:1px solid #cfd8e3;border-radius:7px;padding:5px 8px;font-size:12.5px;color:var(--ink);background:#fff;outline:none;transition:border-color .12s,box-shadow .12s}
  #ysk input[type=text]:focus{border-color:var(--c2);box-shadow:0 0 0 3px rgba(30,95,184,.14)}
  #ysk .seg{display:inline-flex;background:var(--soft);border:1px solid var(--line);border-radius:8px;padding:2px}
  #ysk .seg label{padding:4px 10px;border-radius:6px;cursor:pointer;color:var(--mut);font-weight:600}
  #ysk .seg input{display:none}#ysk .seg label:has(input:checked){background:#0b3a75;color:#fff}
  #ysk .period{font-size:11.5px;color:var(--c2);font-weight:600}
  #ysk .btn{border:0;background:#0b3a75;color:#fff;border-radius:8px;padding:7px 13px;cursor:pointer;font-size:12.5px;font-weight:700;line-height:1.4;transition:background .12s}
  #ysk .btn:hover{background:#003876}
  #ysk .btn.sub{background:#fff;color:#0b2e5c;border:1px solid #d5dde8}
  #ysk .btn.sub:hover{background:var(--soft);border-color:#b9c7da}
  #ysk .btn:disabled{opacity:.4;cursor:default}
  #ysk .log{background:#fff;border:1px solid var(--line);border-left:3px solid var(--c2);border-radius:8px;padding:7px 9px;color:#3b4a5e;min-height:18px;margin:0 0 10px;white-space:pre-wrap;font-size:12px}
  #ysk table{width:100%;border-collapse:collapse;margin-top:8px;font-size:12px;table-layout:fixed}
  #ysk-list{overflow-x:hidden}
  #ysk th,#ysk td{border-bottom:1px solid var(--line);padding:5px 4px;text-align:left;white-space:nowrap;overflow:hidden;text-overflow:ellipsis}
  #ysk td.out,#ysk th.out{text-align:right;padding-right:2px}
  #ysk th{background:var(--soft);color:var(--mut);font-weight:600;position:sticky;top:0}
  #ysk td.memo{max-width:120px;overflow:hidden;text-overflow:ellipsis}
  #ysk tr.done td{color:#9aa5b4}#ysk tr.cur td{background:#fff7e0}
  #ysk .bar{height:18px;background:#e6ebf2;border-radius:9px;overflow:hidden;margin-top:8px;position:relative}
  #ysk .bar i{display:block;height:100%;background:#0b3a75;width:0;transition:width .3s}
  #ysk .bar span{position:absolute;inset:0;text-align:center;font-size:11px;line-height:18px;color:#0b2e5c;font-weight:700}
  #ysk .ok{color:var(--ok);font-weight:700}#ysk .warn{color:var(--warn)}
  #ysk details{margin-top:4px}#ysk summary{cursor:pointer;color:var(--c2);font-size:12px;font-weight:600}
  #ysk details .row{margin-top:7px}
  #ysk .mini{border:1px solid #c9d6e8;background:#fff;color:var(--c);border-radius:6px;padding:2px 8px;cursor:pointer;font-size:11px;font-weight:600}
  #ysk .mini:hover{border-color:#7aa7e6}
  #ysk .hint{display:block;background:#fff8e6;border:1px solid #f3dfae;border-radius:7px;padding:6px 8px;color:#6b4e00;font-size:11.5px;line-height:1.5}
  #ysk.dragover{outline:3px dashed #1e5fb8;outline-offset:-6px}`;

  const cfgKey = CARD_PAGE ? 'ysk_cfg_card' : 'ysk_cfg';
  // 결산 건별(부서_연도_전기/후기)로 따로 저장 → 다른 결산 결과가 섞이지 않음
  let state = null; // {key, cfg, rows, docs, rejected, warn}
  try { GM_setValue('ysk_state', null); } catch (e) {} // 1.0 버전의 단일 저장값 정리
  let running = false; let stopFlag = false;

  // 법인카드 화면: 부서코드·부서명은 SAP 화면(부서 입력칸과 그 옆 부서명 칸)을 그대로 따름
  function screenDept() {
    const el = byLabel('부서'); if (!el) return {};
    const all = [...document.querySelectorAll('input')]; const nm = all[all.indexOf(el) + 1];
    const o = {}; if (el.value.trim()) o.dept = el.value.trim();
    if (nm && nm.value.trim() && !/^\d+$/.test(nm.value.trim())) o.deptName = nm.value.trim();
    return o;
  }
  // SAP 화면 [부서] 돋보기 창: 선택 가능한 부서 목록 읽기·부서 바꾸기
  const nearBtnRight = (el) => {
    const r = el.getBoundingClientRect(); const cy = (r.top + r.bottom) / 2;
    return [...document.querySelectorAll('[ct=B],[role=button],button')].filter((b) => {
      const q = b.getBoundingClientRect(); return q.width && Math.abs((q.top + q.bottom) / 2 - cy) < 12 && q.left >= r.right - 2 && q.left - r.right < 60 && !b.closest('#ysk');
    }).sort((a, b) => a.getBoundingClientRect().left - b.getBoundingClientRect().left)[0];
  };
  const deptEntries = (t) => [...t.querySelectorAll('tr')].map((tr) => {
    const cells = [...tr.children]; if (cells.length < 2 || cells.length > 6) return null;
    const cs = cells.map((c) => c.textContent.trim()); const code = cs.find((x) => /^\d{3,6}$/.test(x));
    return code ? { code, name: cs.find((x) => x && x !== code && !/^\d+$/.test(x)) || '', tr } : null;
  }).filter(Boolean);
  // 부서 검색창의 목록 표: 화면에 보이고 '부서명'이 있으며 조회표(카드번호)가 아닌 것 중 가장 안쪽 표
  const deptPopupTable = () => [...document.querySelectorAll('table')]
    .filter((t) => t.offsetParent !== null && !t.closest('#ysk') && t.textContent.includes('부서명') && !t.textContent.includes('카드번호') && deptEntries(t).length)
    .sort((a, b) => a.textContent.length - b.textContent.length)[0];
  async function openDeptPopup() {
    const el = byLabel('부서'); const b = el && nearBtnRight(el); if (!b) throw new Error('부서 돋보기 버튼을 찾지 못했습니다');
    b.click();
    for (let i = 0; i < 40; i++) { await sleep(200); const t = deptPopupTable(); if (t && deptEntries(t).length) return t; }
    throw new Error('부서 검색창이 열리지 않았습니다');
  }
  async function closeDeptPopup() {
    const x = [...document.querySelectorAll('[title="닫기"],[aria-label="닫기"],[title="Close"],[aria-label="Close"]')].find((e) => e.offsetParent !== null && !e.closest('#ysk'));
    if (x) x.click(); else document.dispatchEvent(new KeyboardEvent('keydown', { key: 'Escape', keyCode: 27, bubbles: true }));
    for (let i = 0; i < 15 && deptPopupTable(); i++) await sleep(200);
  }
  async function loadDeptList(announce) {
    if (running) return;
    try {
      const t = await openDeptPopup(); const list = deptEntries(t).map(({ code, name }) => ({ code, name }));
      await closeDeptPopup();
      GM_setValue('ysk_dept_list', list); fillDeptSelect();
      if (announce) log(`선택할 수 있는 부서 ${list.length}개를 불러왔습니다. 위 부서코드에서 고르세요.`, 'ok');
    } catch (e) { try { await closeDeptPopup(); } catch (x) {} log('부서 목록 오류: ' + e.message, 'warn'); }
  }
  function fillDeptSelect() {
    const sel = $('ysk-dsel'); if (!sel) return;
    const list = GM_getValue('ysk_dept_list', []).slice(); const cur = $('ysk-dept').value.trim();
    if (cur && !list.some((x) => x.code === cur)) list.unshift({ code: cur, name: $('ysk-dname').value.trim() });
    sel.innerHTML = list.map((x) => `<option value="${esc(x.code)}" data-name="${esc(x.name)}" ${x.code === cur ? 'selected' : ''}>${esc(x.code)} ${esc(x.name)}</option>`).join('');
  }
  async function selectScreenDept(code) {
    if ((screenDept().dept || '') === code) return true;
    const t = await openDeptPopup();
    const en = deptEntries(t).find((x) => x.code === code);
    if (!en) { await closeDeptPopup(); throw new Error(`부서 검색창에 ${code}가 없습니다`); }
    const cell = [...en.tr.children].find((c) => c.textContent.trim() === code);
    const link = (cell && cell.querySelector('[ct=LN],[ct=LNC],a,[role=link]')) || cell;
    link.click();
    for (let i = 0; i < 30; i++) { await sleep(200); if ((screenDept().dept || '') === code && !deptPopupTable()) return true; }
    if ((screenDept().dept || '') === code) { await closeDeptPopup(); return true; }
    throw new Error('SAP 화면의 부서가 바뀌지 않았습니다');
  }
  function syncScreenDept() {
    if (!CARD_PAGE) return;
    const d = screenDept();
    if (d.dept && $('ysk-dept')) $('ysk-dept').value = d.dept;
    if (d.deptName && $('ysk-dname')) $('ysk-dname').value = d.deptName;
  }
  function guessDefaults() {
    const now = new Date(); const m = now.getMonth() + 1;
    const c = GM_getValue(cfgKey, {});
    const deptEl = byLabel('부서');
    return Object.assign({
      dept: (deptEl && deptEl.value) || '',
      year: m <= 2 ? now.getFullYear() - 1 : now.getFullYear(),
      half: m >= 3 && m <= 8 ? 'H1' : 'H2',
      deptName: '', gwDept: '', mgrName: '', mgrTel: '', mgrMail: '', mgrRoom: '',
    }, CARD_PAGE ? screenDept() : {}, c, { mode: CARD_PAGE ? 'CARD' : 'GEN' });
  }

  function buildDocs(rows) {
    const docs = []; const seen = new Map();
    for (const r of rows) {
      const k = r.docNo || ('전표:' + r.no);
      if (seen.has(k)) { seen.get(k).vouchers.push(r.no); continue; }
      const d = { key: k, docNo: r.docNo, type: r.type, url: r.url, vouchers: [r.no], memo: r.memo, printed: false };
      seen.set(k, d); docs.push(d);
    }
    return docs;
  }

  function mountPanel() {
    if (document.getElementById('ysk')) return;
    const st = document.createElement('style'); st.textContent = CSS; document.head.appendChild(st);
    const cfg = guessDefaults();
    const box = document.createElement('div'); box.id = 'ysk';
    box.innerHTML = `
      <div class="hd" id="ysk-hd" title="끌어서 이동 · 더블클릭하면 버튼 옆으로">
        <div class="logo">📒</div>
        <div><div class="ttl">결산도우미</div><div class="sub">회계전표 리스트 · 한글 표지 · 결재문서 출력</div></div>
        <button class="x" data-a="min" title="닫기">✕</button>
      </div>
      <div class="bd">
        <div class="card">
          <div class="ct">결산 대상</div>
          <div class="row"><label>부서코드</label><input type="text" id="ysk-dept" size="6" value="${esc(cfg.dept)}"${CARD_PAGE ? ' style="display:none"' : ''}>${CARD_PAGE ? `<select id="ysk-dsel" style="border:1px solid #cfd8e3;border-radius:7px;padding:4px 6px;font-size:12.5px;max-width:190px"></select><button class="mini" data-a="dlist" title="SAP 부서 검색창에서 선택 가능한 부서 목록을 다시 불러옵니다">목록</button>` : ''}
            <label>부서명</label><input type="text" id="ysk-dname" size="13" value="${esc(cfg.deptName)}" placeholder="수집 후 자동"></div>
          <div class="row"><label>회계연도</label><input type="text" id="ysk-year" size="5" value="${cfg.year}">
            <span class="seg"><label><input type="radio" name="ysk-h" value="H1" ${cfg.half === 'H1' ? 'checked' : ''}>전기 결산</label><label><input type="radio" name="ysk-h" value="H2" ${cfg.half === 'H2' ? 'checked' : ''}>후기 결산</label></span></div>

          <div class="row period" id="ysk-period"></div>
          <details><summary>표지 담당자 정보 · 그룹웨어 부서(선택)</summary>
            <div class="row"><label>성명</label><input type="text" id="ysk-mn" size="7" value="${esc(cfg.mgrName)}">
              <label>전화</label><input type="text" id="ysk-mt" size="10" value="${esc(cfg.mgrTel)}"></div>
            <div class="row"><label>이메일</label><input type="text" id="ysk-mm" size="17" value="${esc(cfg.mgrMail)}">
              <label>호실</label><input type="text" id="ysk-mr" size="8" value="${esc(cfg.mgrRoom)}"></div>
            <div class="row"><label>G/W 부서선택창에서 고를 부서</label><input type="text" id="ysk-gw" size="13" value="${esc(cfg.gwDept)}" placeholder="비우면 부서명"></div>
          </details>
        </div>
        <div class="card">
          <div class="ct">전표 리스트 · 표지</div>
          <div class="row">
            <button class="btn" data-a="collect">① 전표 조회·수집</button>
            <button class="btn sub" data-a="relink" style="display:none" title="G/W 링크가 없는 문서만 다시 찾기">링크 재확보</button>
            <button class="btn sub" data-a="xlsx" disabled>② 엑셀</button>
            <button class="btn sub" data-a="hwpx" disabled>③ 한글 표지</button>
          </div>
        </div>
        <div class="log" id="ysk-log">부서·회계연도·결산 구분을 확인하고 ①을 누르세요.</div>
        <div class="card">
          <div class="ct">결재문서 출력</div>
          <div class="row">
            <button class="btn" data-a="print" disabled>④ 순서대로 출력</button>
            <button class="btn sub" data-a="stop" disabled>중지</button>
            <button class="btn sub" data-a="reset" title="출력 표시 초기화">초기화</button>
          </div>
          <div class="bar"><i id="ysk-bar"></i><span id="ysk-pct">0%</span></div>
          <div id="ysk-list"></div>
        </div>
      </div>`;
    document.body.appendChild(box);

    // ---- 떠 있는 버튼 (끌어서 이동, 위치 기억) ----
    const fab = document.createElement('button');
    fab.id = 'ysk-fab'; fab.type = 'button'; fab.title = '끌어서 이동 · 눌러서 열기';
    fab.innerHTML = '<span class="em">📒</span><span>결산도우미</span><span class="bdg" id="ysk-fab-pct"></span>';
    document.body.appendChild(fab);
    const POS = CARD_PAGE ? '_card' : '';
    let fabPos = GM_getValue('ysk_fab_pos' + POS, null);
    let panelPos = GM_getValue('ysk_panel_pos' + POS, null);
    const vw = () => document.documentElement.clientWidth, vh = () => window.innerHeight;
    const isOpen = () => box.classList.contains('open');
    function placeFab() {
      if (!fabPos) { Object.assign(fab.style, { left: 'auto', top: 'auto', right: '18px', bottom: CARD_PAGE ? '70px' : '18px' }); return; }
      const w = fab.offsetWidth || 130, h = fab.offsetHeight || 40;
      const x = Math.min(Math.max(4, fabPos.x), vw() - w - 4), y = Math.min(Math.max(4, fabPos.y), vh() - h - 4);
      Object.assign(fab.style, { left: x + 'px', top: y + 'px', right: 'auto', bottom: 'auto' });
    }
    function placePanelAt(x, y) {
      const w = box.offsetWidth || 470, h = Math.min(box.offsetHeight || 400, vh() - 8);
      x = Math.min(Math.max(4, x), vw() - w - 4); y = Math.min(Math.max(4, y), vh() - Math.min(h, 60) - 4);
      Object.assign(box.style, { left: x + 'px', top: y + 'px', right: 'auto', bottom: 'auto', maxHeight: (vh() - y - 8) + 'px' });
      return { x, y };
    }
    // 버튼 옆(위/아래 공간 큰 쪽)에 패널 열기
    function anchorPanel() {
      const fr = fab.getBoundingClientRect(); const pw = Math.min(box.offsetWidth || 470, vw() - 8);
      const x = Math.min(Math.max(4, fr.right - pw), vw() - pw - 4);
      box.style.left = x + 'px'; box.style.right = 'auto';
      if (fr.top > vh() / 2) { box.style.top = 'auto'; box.style.bottom = Math.round(vh() - fr.top + 8) + 'px'; box.style.maxHeight = Math.round(fr.top - 16) + 'px'; }
      else { box.style.bottom = 'auto'; box.style.top = Math.round(fr.bottom + 8) + 'px'; box.style.maxHeight = Math.round(vh() - fr.bottom - 16) + 'px'; }
    }
    function layout() { placeFab(); fab.classList.toggle('on', isOpen()); if (panelPos) panelPos = placePanelAt(panelPos.x, panelPos.y); else anchorPanel(); }
    const setOpen = (open) => {
      GM_setValue('ysk_open' + POS, open);
      if (open) { box.classList.add('open'); layout(); requestAnimationFrame(() => box.classList.add('show')); }
      else { box.classList.remove('show'); setTimeout(() => { box.classList.remove('open'); fab.classList.remove('on'); }, 160); }
      fab.classList.toggle('on', open);
    };
    (function fabDrag() {
      let st = null;
      fab.addEventListener('pointerdown', (e) => {
        if (e.button !== 0) return;
        const r = fab.getBoundingClientRect(); st = { dx: e.clientX - r.left, dy: e.clientY - r.top, x0: e.clientX, y0: e.clientY, moved: false };
        fab.setPointerCapture(e.pointerId); e.preventDefault();
      });
      fab.addEventListener('pointermove', (e) => {
        if (!st) return;
        if (!st.moved && Math.hypot(e.clientX - st.x0, e.clientY - st.y0) < 5) return;
        st.moved = true; fab.classList.add('drag');
        fabPos = { x: e.clientX - st.dx, y: e.clientY - st.dy }; placeFab(); if (isOpen() && !panelPos) anchorPanel();
      });
      fab.addEventListener('pointerup', () => {
        if (!st) return; const moved = st.moved; st = null; fab.classList.remove('drag');
        if (moved) { const r = fab.getBoundingClientRect(); fabPos = { x: Math.round(r.left), y: Math.round(r.top) }; GM_setValue('ysk_fab_pos' + POS, fabPos); }
        else setOpen(!isOpen());
      });
      fab.addEventListener('pointercancel', () => { st = null; fab.classList.remove('drag'); });
    })();
    // 패널 제목줄: 끌어서 따로 이동(위치 기억), 더블클릭하면 버튼 옆으로
    (function panelDrag() {
      const hd = box.querySelector('#ysk-hd'); let st = null;
      hd.addEventListener('pointerdown', (e) => {
        if (e.button !== 0 || e.target.closest('button')) return;
        const r = box.getBoundingClientRect(); st = { dx: e.clientX - r.left, dy: e.clientY - r.top };
        hd.setPointerCapture(e.pointerId); e.preventDefault();
      });
      hd.addEventListener('pointermove', (e) => { if (st) panelPos = placePanelAt(e.clientX - st.dx, e.clientY - st.dy); });
      hd.addEventListener('pointerup', () => { if (!st) return; st = null; if (panelPos) GM_setValue('ysk_panel_pos' + POS, panelPos); });
      hd.addEventListener('dblclick', (e) => { if (e.target.closest('button')) return; panelPos = null; GM_setValue('ysk_panel_pos' + POS, null); box.style.top = box.style.bottom = 'auto'; anchorPanel(); });
    })();
    window.addEventListener('resize', layout);
    placeFab();
    if (GM_getValue('ysk_open' + POS, false)) { setOpen(true); setTimeout(layout, 600); setTimeout(layout, 2000); }

    box.addEventListener('click', (e) => {
      const a = e.target.closest('[data-a]'); if (!a) return;
      const act = a.dataset.a;
      if (act === 'min') setOpen(false);
      if (act === 'collect') { if (CARD_PAGE) doCardCollect(); else doCollect(); }
      if (act === 'relink') doRelink();
      if (act === 'dlist') loadDeptList(true);
      if (act === 'xlsx') doXlsx();
      if (act === 'hwpx') doHwpx();
      if (act === 'print') doPrintAll();
      if (act === 'stop') { stopFlag = true; log('중지 요청 — 현재 문서 이후 멈춥니다.'); }
      if (act === 'reset' && state) { if (confirm('출력 완료 표시를 모두 지울까요?')) { state.docs.forEach((d) => (d.printed = false)); save(); render(); } }
      if (act === 'one') printQueue([+a.dataset.i]);
      if (act === 'toggle' && state && !running) { const d = state.docs[+a.dataset.i]; d.printed = !d.printed; save(); render(); }
    });
    if (CARD_PAGE) {
      $('ysk-dname').readOnly = true; $('ysk-dname').style.background = '#f4f7fb';
      fillDeptSelect();
      $('ysk-dsel').addEventListener('change', async (e) => {
        e.stopPropagation(); if (running) return;
        const o = e.target.selectedOptions[0]; $('ysk-dept').value = o.value; $('ysk-dname').value = o.dataset.name || '';
        readCfg(); showPeriod(); loadState(true);
        try { log(`SAP 화면의 부서를 ${o.value} ${o.dataset.name || ''}(으)로 바꾸는 중…`); await selectScreenDept(o.value); log(`부서를 ${o.value} ${o.dataset.name || ''}(으)로 바꿨습니다. ①을 누르세요.`, 'ok'); }
        catch (err) { log('부서 변경 오류: ' + err.message + ' — SAP 화면의 돋보기로 직접 골라 주세요.', 'warn'); }
      });
    }
    box.addEventListener('input', () => { if (running) return; readCfg(); showPeriod(); loadState(true); });
    showPeriod();
    loadState(true);
  }

  const $ = (id) => document.getElementById(id);
  const log = (m, cls) => { const l = $('ysk-log'); if (l) { l.innerHTML = cls ? `<span class="${cls}">${esc(m)}</span>` : esc(m); } };
  function readCfg() {
    const c = {
      dept: $('ysk-dept').value.trim(), deptName: $('ysk-dname').value.trim(), year: +$('ysk-year').value.trim(),
      half: (document.querySelector('input[name=ysk-h]:checked') || {}).value || 'H2',
      mgrName: $('ysk-mn').value.trim(), mgrTel: $('ysk-mt').value.trim(), mgrMail: $('ysk-mm').value.trim(),
      mgrRoom: $('ysk-mr').value.trim(), gwDept: $('ysk-gw').value.trim(),
      mode: CARD_PAGE ? 'CARD' : 'GEN',
    };
    GM_setValue(cfgKey, c);
    return c;
  }
  function showPeriod() {
    const c = readCfg(); if (!c.year) return;
    const p = period(c.year, c.half);
    const card = c.mode === 'CARD';
    $('ysk-period').textContent = `${card ? '사용일자' : '전기일'} ${fmt(p.from)} ~ ${fmt(p.to)}`;
    document.querySelector('#ysk [data-a=collect]').textContent = card ? '① 법인카드 내역 조회·수집' : '① 전표 조회·수집';
    document.querySelector('#ysk [data-a=relink]').style.display = card ? '' : 'none';
  }
  const stateKey = (c) => `${c.dept}_${c.year}_${c.half}` + (c.mode === 'CARD' ? '_CARD' : '');
  const allStates = () => GM_getValue('ysk_states', {});
  const save = () => { if (!state) return; const m = allStates(); m[state.key] = state; GM_setValue('ysk_states', m); };
  const halfName = (h) => (h === 'H2' ? '후기' : '전기');
  // 현재 입력(부서·연도·전기/후기)에 해당하는 결과만 화면에 표시
  function loadState(announce) {
    const c = readCfg();
    state = allStates()[stateKey(c)] || null;
    render();
    if (!announce) return;
    const kind = c.mode === 'CARD' ? ' 법인카드' : '';
    if (state) log(`저장된 ${c.year} ${halfName(c.half)}${kind} 결산 결과를 불러왔습니다 (전표 ${state.rows.length}건). 새로 하려면 ①을 누르세요.`);
    else log(`${c.year} ${halfName(c.half)}${kind} 결산은 아직 수집하지 않았습니다. ①을 누르세요.`);
  }

  function render() {
    const box = $('ysk-list'); if (!box) return;
    if (!state) {
      box.innerHTML = ''; $('ysk-bar').style.width = '0%'; $('ysk-pct').textContent = '0%';
      const fp = $('ysk-fab-pct'); if (fp) fp.style.display = 'none';
      ['xlsx', 'print', 'stop', 'relink'].forEach((a) => (document.querySelector(`#ysk [data-a=${a}]`).disabled = true));
      document.querySelector('#ysk [data-a=hwpx]').disabled = false;
      return;
    }
    const docs = state.docs; const n = docs.filter((d) => d.url).length; const done = docs.filter((d) => d.url && d.printed).length;
    const pct = n ? Math.round((done / n) * 100) : 0;
    $('ysk-bar').style.width = pct + '%';
    $('ysk-pct').textContent = pct === 100 && n ? '100% · 결산 완료 🎉' : `${pct}% (${done}/${n})`;
    const fp = $('ysk-fab-pct'); if (fp) { fp.style.display = n ? 'inline-block' : 'none'; fp.textContent = pct === 100 && n ? '완료' : pct + '%'; fp.classList.toggle('ok', pct === 100 && !!n); }
    document.querySelector('#ysk [data-a=xlsx]').disabled = !state.rows.length;
    document.querySelector('#ysk [data-a=hwpx]').disabled = false;
    document.querySelector('#ysk [data-a=print]').disabled = running || !n || done === n;
    document.querySelector('#ysk [data-a=stop]').disabled = !running;
    document.querySelector('#ysk [data-a=relink]').disabled = running || !docs.some((d) => !d.url);
    const showType = !CARD_PAGE; // 법인카드 화면은 유형이 모두 같아 열을 생략
    const vtxt = (d) => (d.vouchers.length > 1 ? d.vouchers[0] + ' 외 ' + (d.vouchers.length - 1) : d.vouchers[0]);
    box.innerHTML = `<table><colgroup><col style="width:26px">${showType ? '<col style="width:38px">' : ''}<col style="width:${showType ? 92 : 96}px"><col style="width:${showType ? 88 : 100}px"><col><col style="width:68px"></colgroup>
      <thead><tr><th>#</th>${showType ? '<th>유형</th>' : ''}<th>결재문서번호</th><th>전표</th><th>적요</th><th class="out">출력</th></tr></thead><tbody>${
      docs.map((d, i) => `<tr class="${d.printed ? 'done' : ''}" id="ysk-r${i}"><td><span data-a="toggle" data-i="${i}" title="눌러서 출력 완료 표시/해제" style="cursor:pointer;text-decoration:underline dotted">${i + 1}</span></td>${showType ? `<td>${esc(d.type)}</td>` : ''}<td title="${esc(d.docNo || '')}">${esc(d.docNo || '-')}</td>
        <td title="${esc(d.vouchers.join(', '))}">${vtxt(d)}</td><td class="memo" title="${esc(d.memo)}">${esc(d.memo)}</td>
        <td class="out">${d.url ? `${d.printed ? '✅' : ''}<button class="mini" data-a="one" data-i="${i}">${d.printed ? '재출력' : '출력'}</button>` : '<span class="warn">링크없음</span>'}</td></tr>`).join('')
    }</tbody></table>`;
    if (pct === 100 && n) log(`결산 출력이 모두 끝났습니다. (${n}건 / 100%)`, 'ok');
  }

  async function doCollect() {
    if (running) return;
    const c = readCfg();
    if (!/^\d+$/.test(c.dept) || !(c.year > 2000)) { log('부서코드와 회계연도를 확인해 주세요.', 'warn'); return; }
    const prevSaved = allStates()[stateKey(c)] || null;
    state = null; running = true; render(); // 이전 결과 화면 비우고 시작
    const btn = document.querySelector('#ysk [data-a=collect]'); btn.disabled = true;
    try {
      const res = await collect(c, (m) => log(m));
      // 부서명 자동(결재문서번호 접두어 최빈값)
      if (!c.deptName) {
        const cnt = {}; res.rows.forEach((r) => { const m = (r.docNo || '').match(/^(.+?)-\d+$/); if (m) cnt[m[1]] = (cnt[m[1]] || 0) + 1; });
        const best = Object.entries(cnt).sort((a, b) => b[1] - a[1])[0];
        if (best) { c.deptName = best[0]; $('ysk-dname').value = best[0]; readCfg(); }
      }
      if (!c.gwDept) c.gwDept = c.deptName;
      const prev = prevSaved;
      const docs = buildDocs(res.rows);
      if (prev) docs.forEach((d) => { const o = prev.docs.find((x) => x.key === d.key); if (o && o.printed) d.printed = true; });
      state = { key: stateKey(c), cfg: c, rows: res.rows, docs, rejected: res.rejected, warn: res.warn };
      save();
      const noLink = docs.filter((d) => !d.url).length;
      log(`수집 완료: 전표 ${res.rows.length}건 · 결재문서 ${docs.length}건 (반려사유 제외 ${res.rejected}건, 조회 ${res.queries}회)` +
          (noLink ? `\n⚠ G/W 링크 없는 문서 ${noLink}건` : '') + (res.warn.length ? '\n⚠ ' + res.warn.join('\n⚠ ') : ''), noLink || res.warn.length ? 'warn' : 'ok');
    } catch (e) {
      state = prevSaved;
      log('오류: ' + e.message, 'warn');
    } finally {
      running = false; btn.disabled = false; render();
    }
  }

  const fileBase = (c) => `${c.year}회계연도_${c.half === 'H2' ? '후기' : '전기'}결산_${c.deptName || c.dept}` + (c.mode === 'CARD' ? '_법인카드' : '');
  function doXlsx() {
    if (!state) return;
    try {
      const c = Object.assign({}, readCfg(), { dept: state.cfg.dept, year: state.cfg.year, half: state.cfg.half, mode: state.cfg.mode });
      download(c.mode === 'CARD' ? makeCardXlsx(state.rows, { dept: state.cfg.dept, deptName: c.deptName || state.cfg.deptName }) : makeXlsx(state.rows), `${fileBase(c)}_회계전표리스트.xlsx`);
      log('엑셀을 내려받았습니다.', 'ok');
    } catch (e) { log('엑셀 생성 오류: ' + e.message, 'warn'); }
  }
  function doHwpx() {
    try {
      const c = readCfg();
      if (!c.deptName) { log('부서명을 입력하거나 먼저 ①을 실행해 주세요.', 'warn'); return; }
      download(makeHwpx(c, c.mode === 'CARD'), `${fileBase(c)}_표지.hwpx`);
      log('한글 표지를 내려받았습니다.', 'ok');
    } catch (e) { log('표지 생성 오류: ' + e.message, 'warn'); }
  }

  async function doCardCollect() {
    if (running) return;
    const c = readCfg();
    if ((screenDept().dept || '') !== c.dept) {
      try { log(`SAP 화면의 부서를 ${c.dept}(으)로 맞추는 중…`); await selectScreenDept(c.dept); }
      catch (e) { log('부서 변경 오류: ' + e.message + ' — SAP 화면의 돋보기로 직접 골라 주세요.', 'warn'); return; }
    }
    { const nm = screenDept().deptName; if (nm) { c.deptName = nm; $('ysk-dname').value = nm; readCfg(); } }
    if (!/^\d+$/.test(c.dept) || !(c.year > 2000)) { log('부서코드와 회계연도를 확인해 주세요.', 'warn'); return; }
    const prevSaved = allStates()[stateKey(c)] || null;
    const p = period(c.year, c.half);
    state = null; running = true; stopFlag = false; render();
    const btn = document.querySelector('#ysk [data-a=collect]'); btn.disabled = true;
    let info = '';
    try {
      const cap = { urls: {}, need: () => true, dept: c.dept, deptName: c.deptName }; // 링크는 매번 새로 확보(예전 링크를 이어받지 않음)
      const g = await walkCard(c, (m) => log(m), cap);
      if (!g.read) throw new Error('해당 기간의 정산 내역이 없습니다.');
      const res = cardRowsFromGrid(g.data, c);
      const read = g.read;
      res.rows.forEach((r) => { if (r.docNo && cap.urls[r.docNo]) r.url = cap.urls[r.docNo]; });
      if (!res.rows.length) throw new Error(`부서 ${c.dept}의 결재문서번호가 있는 정산 건이 없습니다. (조회 ${read}건 중 다른 처리부서 ${res.otherDept} · 결재문서번호 없음 ${res.unsettled})`);
      if (!c.deptName) {
        const cnt = {}; res.rows.forEach((r) => { const m = (r.docNo || '').match(/^(.+?)-\d+$/); if (m) cnt[m[1]] = (cnt[m[1]] || 0) + 1; });
        const best = Object.entries(cnt).sort((a, b) => b[1] - a[1])[0];
        if (best) { c.deptName = best[0]; $('ysk-dname').value = best[0]; readCfg(); }
      }
      if (!c.gwDept) c.gwDept = c.deptName;
      const docs = buildDocs(res.rows);
      if (prevSaved) docs.forEach((d) => { const o = prevSaved.docs.find((x) => x.key === d.key); if (o && o.printed) d.printed = true; });
      dedupeLinks(docs);
      state = { key: stateKey(c), cfg: c, rows: res.rows, docs, rejected: res.rejected, warn: [] };
      save(); render();
      const sum = res.rows.reduce((a, r) => a + (+r.amount || 0), 0);
      info = `수집 완료: 법인카드 전표 ${res.rows.length}건 · 결재문서 ${docs.length}건 · 합계 ${sum.toLocaleString()}원` +
        ` (조회 ${g.queries}회·${read}건 중 다른 처리부서 ${res.otherDept} · 결재문서번호 없음 ${res.unsettled} 제외)` +
        (g.warn.length ? '\n⚠ ' + g.warn.join('\n⚠ ') : '');
      const noLink = state.docs.filter((d) => !d.url).length;
      log(info + (noLink ? `\n⚠ G/W 링크 없는 문서 ${noLink}건 — [링크 재확보]로 다시 시도하세요.` : '\n출력 준비 완료 — ④를 누르세요.'),
        noLink || /⚠/.test(info) ? 'warn' : 'ok');
    } catch (e) {
      if (!state) state = prevSaved;
      log((info ? info + '\n' : '') + '오류: ' + e.message, 'warn');
    } finally {
      running = false; btn.disabled = false; render();
    }
  }
  // 서로 다른 결재문서에 같은 링크가 붙어 있으면 둘 다 지워서 [링크 재확보]로 다시 받게 함
  function dedupeLinks(docs) {
    const by = {}; docs.forEach((d) => { if (d.url) (by[d.url] = by[d.url] || []).push(d); });
    let n = 0; Object.values(by).forEach((list) => { if (new Set(list.map((d) => d.docNo)).size > 1) list.forEach((d) => { d.url = null; n++; }); });
    return n;
  }
  async function doRelink() {
    if (running || !state || !CARD_PAGE) return;
    const missing = new Set(state.docs.filter((d) => !d.url && d.docNo).map((d) => d.docNo));
    if (!missing.size) { log('G/W 링크가 없는 문서가 없습니다.', 'ok'); return; }
    running = true; stopFlag = false; render();
    try {
      log(`링크 없는 문서 ${missing.size}건을 다시 찾습니다…`);
      const cap = { urls: {}, need: (gw) => missing.has(gw), dept: state.cfg.dept, deptName: state.cfg.deptName };
      await walkCard(state.cfg, (m) => log(m), cap);
      state.docs.forEach((d) => { if (!d.url && cap.urls[d.docNo]) d.url = cap.urls[d.docNo]; });
      dedupeLinks(state.docs);
      state.rows.forEach((r) => { const d = state.docs.find((x) => x.docNo === r.docNo); if (d) r.url = d.url; });
      save();
      const noLink = state.docs.filter((d) => !d.url).length;
      log(noLink ? `G/W 링크를 찾지 못한 문서 ${noLink}건이 남았습니다. (조회표에 G/W 버튼이 없는 문서일 수 있습니다)` : 'G/W 링크를 모두 확보했습니다. ④를 누르세요.', noLink ? 'warn' : 'ok');
    } catch (e) { log('오류: ' + e.message, 'warn'); } finally { running = false; render(); }
  }

  // ---------- 순서대로 출력 ----------
  function doPrintAll() {
    if (!state) return;
    const q = state.docs.map((d, i) => (d.url && !d.printed ? i : -1)).filter((i) => i >= 0);
    printQueue(q);
  }
  async function printQueue(queue) {
    if (running || !queue.length) return;
    running = true; stopFlag = false; render();
    const c = Object.assign({}, state.cfg, readCfg());
    for (const i of queue) {
      if (stopFlag) break;
      const d = state.docs[i];
      document.querySelectorAll('#ysk tr.cur').forEach((x) => x.classList.remove('cur'));
      const tr = $('ysk-r' + i); if (tr) { tr.classList.add('cur'); tr.scrollIntoView({ block: 'nearest' }); }
      const token = Math.random().toString(36).slice(2);
      const approkey = new URL(d.url).searchParams.get('approkey');
      GM_setValue('ysk_job', { state: 'print', token, idx: i, approkey, gwDept: c.gwDept || c.deptName || '', ts: Date.now() });
      log(`출력 중 (${queue.indexOf(i) + 1}/${queue.length}): ${d.docNo || d.vouchers[0]}\n공문 탭에서 인쇄한 뒤 그 탭을 닫으면(Ctrl+W) 완료로 표시되고 다음 문서가 열립니다.`);
      // 완료 판정은 SAP 화면 쪽에서만 한다: 도우미가 연 공문 탭이 닫히면 = 출력 완료
      // (그룹웨어 쪽 자동 인쇄 신호가 오면 탭을 대신 닫아 줌 — 와도 그만, 안 와도 그만)
      const tab = GM_openInTab(d.url, { active: true, insert: true, setParent: true });
      const result = await new Promise((res) => {
        let done = false;
        const finish = (v) => { if (done) return; done = true; clearInterval(timer); try { GM_removeValueChangeListener(id); } catch (e) {} res(v); };
        const id = GM_addValueChangeListener('ysk_done', (k, o, v) => { if (v && v.token === token) { try { tab.close(); } catch (e) {} } });
        try { tab.onclose = () => finish('closed'); } catch (e) {}
        const timer = setInterval(() => {
          if (tab && tab.closed) finish('closed');
          else if (stopFlag) finish('stopped');
        }, 400);
      });
      if (result === 'closed') { d.printed = true; save(); render(); }
      else { try { tab.close(); } catch (e) {} }
      await sleep(800);
    }
    GM_setValue('ysk_job', null);
    running = false; render();
    document.querySelectorAll('#ysk tr.cur').forEach((x) => x.classList.remove('cur'));
    const rest = state.docs.filter((d) => d.url && !d.printed).length;
    if (rest && !stopFlag) log(`출력되지 않은 문서 ${rest}건이 남았습니다. [출력] 버튼으로 다시 시도하세요.`, 'warn');
    if (stopFlag) log('중지했습니다. ④를 다시 누르면 남은 문서부터 이어서 출력합니다.');
  }


  // WebDynpro 화면이 그려지면 패널 장착
  const boot = setInterval(() => {
    if (document.body && byLabel('부서') && (CARD_PAGE ? byLabel('사용일자') : table())) { clearInterval(boot); mountPanel(); }
  }, 500);
})();
