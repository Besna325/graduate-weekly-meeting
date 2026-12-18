/**
 * 조선대학교 대학원 교학팀 주간회의 자료 도구 — 화면 제어
 * 모든 처리는 브라우저 메모리 안에서만 이루어집니다.
 */
import * as pdfjsLib from '../vendor/pdfjs/pdf.min.mjs';
import {
  PART_ORDER, NATIONAL_KINDS, NATIONAL_ORDER, NATIONAL_GROUPS, STATUS_OPTIONS, MONTHS,
} from './config.js?v=20261218c';
import { parsePdfDocument } from './pdf-parser.js?v=20261218c';
import {
  buildRows, sortGeneral, sortNational, summarize, generalCounts, rate, carryOver, validate,
  computeIndicators, indicatorText, indicatorSummary, compareWithPrev, newUid, toNumber, groupOf,
} from './model.js?v=20261218c';
import { readPrevWorkbook } from './prev-excel.js?v=20261218c';
import { buildWorkbook, exportFileName, meetingDateTime } from './export.js?v=20261218c';
import { DEFAULT_INDICATORS, INDICATOR_LINKS, INDICATOR_SOURCE } from './indicator-data.js?v=20261218c';

/* 성과지표·월별 실적: PDF와 별도로 관리하고, 고친 값은 이 PC 브라우저에만 저장(업무 PDF·엑셀 데이터는 저장하지 않음) */
const IND_KEY = 'gs-weekly-meeting.indicators.v1';
function loadIndicators() {
  try {
    const saved = JSON.parse(localStorage.getItem(IND_KEY) || 'null');
    if (Array.isArray(saved) && saved.length) return { list: saved, saved: true };
  } catch (e) { /* 저장값이 깨졌으면 기본값 사용 */ }
  return { list: structuredClone(DEFAULT_INDICATORS), saved: false };
}
function saveIndicators() {
  try {
    const slim = state.indicators.map(({ actual, rate: r, state: st, monthlyState, ...rest }) => rest);
    localStorage.setItem(IND_KEY, JSON.stringify(slim));
    state.indicatorsSaved = true;
  } catch (e) { toast('성과지표를 브라우저에 저장하지 못했습니다.'); }
}

pdfjsLib.GlobalWorkerOptions.workerSrc = new URL('../vendor/pdfjs/pdf.worker.min.mjs', import.meta.url).href;
const PDF_OPTS = { cMapUrl: new URL('../vendor/pdfjs/cmaps/', import.meta.url).href, cMapPacked: true, isEvalSupported: false };

/* ---------------- 상태 ---------------- */
const today = () => { const d = new Date(); return `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, '0')}-${String(d.getDate()).padStart(2, '0')}`; };
const initialState = () => ({
  settings: { week: '', date: '', time: '10:30', place: '', written: today() },
  files: [],            // { id, name, size, status, progress, doc, parsed, error }
  general: [], national: [], parseIssues: [],
  manualGeneral: [], manualNational: [],
  edits: {}, deleted: new Set(),
  prev: null, prevFile: null, indicators: loadIndicators().list, indicatorsSaved: loadIndicators().saved,
  issues: [], confirmed: false, mode: 'edit', tab: 'general', issueLevel: 'all', fontSize: 14,
  confirmArmed: false,
});
let state = initialState();

const $ = (s) => document.querySelector(s);
const esc = (v) => String(v ?? '').replace(/[&<>"']/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
const won = (n) => (n === null || n === undefined || n === '' ? '' : Number(n).toLocaleString('ko-KR'));
const pct = (r, d = 1) => (r === null || r === undefined ? '' : `${(r * 100).toFixed(d)}%`);
const editable = () => state.mode === 'edit' && !state.confirmed;

function toast(msg) {
  const t = document.createElement('div');
  t.className = 'toast'; t.textContent = msg;
  document.body.appendChild(t);
  setTimeout(() => t.remove(), 3200);
}

/* ---------------- 설정 ---------------- */
const settingInputs = { week: '#setWeek', date: '#setDate', time: '#setTime', place: '#setPlace', written: '#setWritten' };
function bindSettings() {
  for (const [k, sel] of Object.entries(settingInputs)) {
    const el = $(sel);
    el.value = state.settings[k] || '';
    el.addEventListener('input', () => { state.settings[k] = el.value; refresh(false); });
  }
}
function syncSettingInputs() {
  for (const [k, sel] of Object.entries(settingInputs)) $(sel).value = state.settings[k] || '';
}

/* ---------------- 파일 업로드 ---------------- */
function setupDrop(zoneSel, inputSel, handler) {
  const zone = $(zoneSel); const input = $(inputSel);
  zone.addEventListener('click', () => input.click());
  zone.addEventListener('keydown', (e) => { if (e.key === 'Enter' || e.key === ' ') { e.preventDefault(); input.click(); } });
  zone.addEventListener('dragover', (e) => { e.preventDefault(); zone.classList.add('drag'); });
  zone.addEventListener('dragleave', () => zone.classList.remove('drag'));
  zone.addEventListener('drop', (e) => { e.preventDefault(); zone.classList.remove('drag'); handler([...e.dataTransfer.files]); });
  input.addEventListener('change', () => { handler([...input.files]); input.value = ''; });
}

async function addPdfs(files, replaceId = null) {
  for (const f of files) {
    if (!/\.pdf$/i.test(f.name) && f.type !== 'application/pdf') { toast(`PDF 파일이 아닙니다: ${f.name}`); continue; }
    if (state.files.some((x) => x.name === f.name && x.size === f.size && x.id !== replaceId)) { toast(`이미 올린 파일입니다: ${f.name}`); continue; }
    let entry;
    if (replaceId) {
      entry = state.files.find((x) => x.id === replaceId);
      if (entry.doc) entry.doc.destroy();
      Object.assign(entry, { name: f.name, size: f.size, status: '분석 중', progress: 0, doc: null, parsed: null, error: null });
      replaceId = null;
    } else {
      entry = { id: newUid('f'), name: f.name, size: f.size, status: '분석 중', progress: 0 };
      state.files.push(entry);
    }
    renderFiles();
    try {
      const data = new Uint8Array(await f.arrayBuffer());
      entry.doc = await pdfjsLib.getDocument({ data, ...PDF_OPTS }).promise;
      entry.parsed = await parsePdfDocument(entry.doc, { fileId: entry.id, fileName: f.name }, (p, n) => { entry.progress = p / n; entry.status = `분석 중 ${p}/${n}쪽`; renderFiles(); });
      entry.status = entry.parsed.items.length ? `완료 · ${entry.doc.numPages}쪽 · 업무 ${entry.parsed.items.length}건` : '업무를 찾지 못함';
      entry.error = entry.parsed.items.length ? null : '업무 항목을 하나도 인식하지 못했습니다. 주간업무 PDF가 맞는지, 스캔본이 아닌지 확인하세요.';
    } catch (err) {
      entry.status = '오류'; entry.error = `PDF를 읽지 못했습니다: ${err.message}`;
    }
    entry.progress = 1;
    rebuild();
  }
}

function removePdf(id) {
  const i = state.files.findIndex((x) => x.id === id);
  if (i < 0) return;
  if (state.files[i].doc) state.files[i].doc.destroy();
  state.files.splice(i, 1);
  rebuild();
}

async function loadPrevExcel(files) {
  const f = files[0];
  if (!f) return;
  if (!/\.xlsx$/i.test(f.name)) { toast('엑셀(.xlsx) 파일만 올릴 수 있습니다.'); return; }
  state.prevFile = { name: f.name, status: '읽는 중' };
  renderFiles();
  try {
    const wb = new window.ExcelJS.Workbook();
    await wb.xlsx.load(await f.arrayBuffer());
    state.prev = readPrevWorkbook(wb, f.name);
    state.prevFile.status = `완료 · 일반 업무 ${state.prev.general.length}건 · 국책 ${Object.keys(state.prev.national).length}건`;
    if (!state.settings.place && state.prev.settings.place) state.settings.place = state.prev.settings.place;
    syncSettingInputs();
  } catch (err) {
    state.prev = null;
    state.prevFile.status = '오류'; state.prevFile.error = err.message;
  }
  rebuild();
}

function renderFiles() {
  $('#pdfList').innerHTML = state.files.map((f) => `
    <li>
      <span class="name" title="${esc(f.name)}">${esc(f.name)}</span>
      ${f.progress < 1 ? `<span class="progress"><span style="width:${Math.round((f.progress || 0) * 100)}%"></span></span>` : ''}
      <span class="badge ${f.error ? 'err' : f.progress < 1 ? 'info' : 'ok'}">${esc(f.status)}</span>
      <button class="btn small" data-act="replace" data-id="${f.id}">교체</button>
      <button class="btn small danger" data-act="remove" data-id="${f.id}">삭제</button>
    </li>${f.error ? `<li class="hint" style="color:var(--red)">${esc(f.error)}</li>` : ''}`).join('');
  $('#xlsxList').innerHTML = state.prevFile ? `
    <li><span class="name">${esc(state.prevFile.name)}</span>
      <span class="badge ${state.prevFile.error ? 'err' : 'ok'}">${esc(state.prevFile.status)}</span>
      <button class="btn small danger" data-act="removePrev">삭제</button></li>
    ${state.prevFile.error ? `<li class="hint" style="color:var(--red)">${esc(state.prevFile.error)}</li>` : ''}` : '';
}

/* ---------------- 데이터 재구성 ---------------- */
function rebuild() {
  const items = state.files.filter((f) => f.parsed).flatMap((f) => f.parsed.items);
  const fileWarnings = state.files.filter((f) => f.parsed).flatMap((f) => f.parsed.warnings.map((w) => ({ ...w, msg: `[${f.name}] ${w.msg}` })));
  const fileErrors = state.files.filter((f) => f.error).map((f) => ({ level: 'error', msg: `[${f.name}] ${f.error}` }));
  const b = buildRows(items);
  state.general = [...b.general, ...state.manualGeneral].filter((r) => !state.deleted.has(r.key));
  state.national = [...b.national, ...state.manualNational].filter((r) => !state.deleted.has(r.key));
  state.parseIssues = [...fileErrors, ...fileWarnings, ...b.issues];
  if (state.prev) state.parseIssues.push(...state.prev.warnings.map((m) => ({ level: 'info', msg: `[전주 엑셀] ${m}` })));
  carryOver(state);
  for (const n of state.national) n.indicatorIds = INDICATOR_LINKS[n.code] || [];
  for (const r of [...state.general, ...state.national]) {
    const e = state.edits[r.key];
    if (e) Object.assign(r, e);
    if (r.kind) r.group = (e && e.group) || r.group || groupOf(r.kind, r.code);
  }
  refresh();
}

function refresh(full = true) {
  computeIndicators(state.indicators, state.national);
  state.issues = validate(state);
  renderHeader();
  renderStats();
  renderIssues();
  if (full) { renderTabs(); renderPanels(); }
  renderFiles();
  renderConfirm();
}

/* ---------------- 헤더·검증 ---------------- */
function renderHeader() {
  const s = state.settings;
  const parts = [s.week, meetingDateTime(s), s.place].filter(Boolean);
  $('#headerSub').textContent = parts.length ? `· ${parts.join(' · ')}` : '';
  $('#modeEdit').classList.toggle('on', state.mode === 'edit');
  $('#modeMeeting').classList.toggle('on', state.mode === 'meeting');
  document.body.classList.toggle('meeting', state.mode === 'meeting');
  document.documentElement.style.setProperty('--fs', `${state.fontSize}px`);
}

function renderStats() {
  const n = state.issues;
  const errs = n.filter((i) => i.level === 'error').length;
  const warns = n.filter((i) => i.level === 'warn').length;
  const c = generalCounts(state.general);
  const s = summarize(state.national);
  const pages = state.files.reduce((a, f) => a + (f.doc ? f.doc.numPages : 0), 0);
  $('#stats').innerHTML = `
    <div class="stat"><div class="k">PDF</div><div class="v">${state.files.length}<small style="font-size:.9rem;font-weight:400"> 개 · ${pages}쪽</small></div></div>
    <div class="stat"><div class="k">인식 업무</div><div class="v">${c.total + s.total.count}<small style="font-size:.9rem;font-weight:400"> 건</small></div></div>
    <div class="stat"><div class="k">일반 업무 (신규/진행)</div><div class="v">${c.total}<small style="font-size:.9rem;font-weight:400"> (${c.new}/${c.ongoing})</small></div></div>
    <div class="stat"><div class="k">국책사업</div><div class="v">${s.total.count}<small style="font-size:.9rem;font-weight:400"> 건</small></div></div>
    <div class="stat err"><div class="k">오류</div><div class="v">${errs}</div></div>
    <div class="stat warn"><div class="k">확인 필요</div><div class="v">${warns}</div></div>
    <div class="stat"><div class="k">전주 자료</div><div class="v" style="font-size:1rem;padding-top:6px">${state.prev ? '불러옴' : '없음'}</div></div>`;
}

function renderIssues() {
  const lvl = state.issueLevel;
  document.querySelectorAll('#issueFilter button').forEach((b) => b.classList.toggle('primary', b.dataset.level === lvl));
  const list = state.issues.map((i, idx) => ({ ...i, idx })).filter((i) => lvl === 'all' || i.level === lvl);
  const label = { error: ['err', '오류'], warn: ['warn', '확인 필요'], info: ['info', '참고'] };
  $('#issueList').innerHTML = list.length ? list.map((i) => `
    <li class="${i.uid ? 'clickable' : ''}" data-idx="${i.idx}">
      <span class="badge ${label[i.level][0]}">${label[i.level][1]}</span>
      <span class="msg">${esc(i.msg)}</span>
      ${i.src ? `<button class="src-link" data-src-idx="${i.idx}">원본 ${i.src.spans[0].page}쪽</button>` : ''}
    </li>`).join('') : `<li class="empty">${state.files.length ? '표시할 항목이 없습니다.' : 'PDF를 올리면 검증 결과가 여기에 표시됩니다.'}</li>`;
}

/* ---------------- 탭 ---------------- */
const TABS = [
  { id: 'general', label: '① 교학팀 주간업무' },
  ...NATIONAL_ORDER.map((k) => ({ id: k, label: NATIONAL_KINDS[k].tab })),
  { id: 'summary', label: '② 국책사업 종합요약' },
  { id: 'indicators', label: '③ 성과지표' },
  { id: 'monthly', label: '④ 월별 실적' },
  { id: 'sep' },
  { id: 'compare', label: '전주 대비 비교 (별도)' },
];
function renderTabs() {
  const cnt = (id) => {
    if (id === 'general') return state.general.length;
    if (NATIONAL_KINDS[id]) return state.national.filter((r) => r.kind === id).length;
    return '';
  };
  $('#tabs').innerHTML = TABS.map((t) => (t.id === 'sep' ? '<span class="sep"></span>'
    : `<button data-tab="${t.id}" class="${state.tab === t.id ? 'active' : ''}">${esc(t.label)}${cnt(t.id) !== '' ? `<span class="cnt">${cnt(t.id)}</span>` : ''}</button>`)).join('');
}

function renderPanels() {
  const scroll = document.querySelector('.tab-panel:not(.hidden) .table-wrap')?.scrollTop || 0;
  $('#panels').innerHTML = TABS.filter((t) => t.id !== 'sep').map((t) => `
    <div class="tab-panel ${state.tab === t.id ? '' : 'hidden'} ${t.id === 'compare' && !state.prev ? 'no-print' : ''}" data-panel="${t.id}">${panelHtml(t.id)}</div>`).join('');
  const w = document.querySelector('.tab-panel:not(.hidden) .table-wrap');
  if (w) w.scrollTop = scroll;
}

function panelHtml(id) {
  if (!state.files.length && !state.manualGeneral.length && !['indicators', 'monthly'].includes(id)) {
    return '<div class="empty">금주 주간업무 PDF를 올리면 회의자료가 자동으로 만들어집니다.</div>';
  }
  switch (id) {
    case 'general': return generalHtml();
    case 'summary': return summaryHtml();
    case 'indicators': return indicatorsHtml();
    case 'monthly': return monthlyHtml();
    case 'compare': return compareHtml();
    default: return nationalHtml(id);
  }
}

const subLine = () => {
  const s = state.settings;
  return `조선대학교 대학원 교학팀 · ${esc(s.week || '주차 미입력')} · 일시 ${esc(meetingDateTime(s) || '미입력')} · 장소 ${esc(s.place || '미입력')}${s.written ? ` · 작성일 ${esc(s.written)}` : ''}`;
};

/* 편집 셀 */
function ce(row, field, value, cls = '', kind = 'g') {
  const missing = !value && ['owner', 'method', 'status', 'part'].includes(field);
  const carried = row.carried && row.carried[field] ? ' carried' : '';
  if (!editable()) return `<td class="${cls}${carried}">${missing ? '<span class="missing">입력 필요</span>' : esc(value)}</td>`;
  return `<td class="${cls}${carried}" contenteditable="true" data-k="${kind}" data-uid="${row.uid}" data-f="${field}" title="${row.carried && row.carried[field] ? '전주 엑셀에서 이어받은 값' : ''}">${esc(value)}</td>`;
}
function sel(row, field, value, options, kind = 'g', cls = '') {
  if (!editable()) return `<td class="${cls}">${value ? esc(value) : '<span class="missing">입력 필요</span>'}</td>`;
  const opts = [...new Set(['', ...options, value].filter((x) => x !== undefined))];
  return `<td class="${cls}"><select class="cell" data-k="${kind}" data-uid="${row.uid}" data-f="${field}">${opts.map((o) => `<option ${o === value ? 'selected' : ''}>${esc(o)}</option>`).join('')}</select></td>`;
}
function numCell(row, field, value, kind = 'n') {
  if (!editable()) return `<td class="num">${value === null ? '<span class="missing">미인식</span>' : won(value)}</td>`;
  return `<td class="num"><input class="cell" inputmode="numeric" data-k="${kind}" data-uid="${row.uid}" data-f="${field}" value="${value === null ? '' : won(value)}" placeholder="미인식"></td>`;
}
const srcBtn = (r) => (r.src ? `<button class="src-link" data-src-uid="${r.uid}">원본 ${r.src.spans[0].page}쪽</button>` : '<span class="hint">수기</span>');
const issueCls = (uid) => {
  const l = state.issues.filter((i) => i.uid === uid);
  return l.some((i) => i.level === 'error') ? 'has-error' : l.length ? 'has-issue' : '';
};

/* ① */
function generalHtml() {
  const rows = sortGeneral(state.general);
  const c = generalCounts(rows);
  let body = '';
  if (editable()) {
    body = rows.map((r) => `
      <tr data-uid="${r.uid}">
        ${sel(r, 'part', r.part, [...PART_ORDER, '미분류'], 'g', `part ${issueCls(r.uid)}`)}
        ${ce(r, 'owner', r.owner).replace('<td', '<td style="white-space:pre-line"')}
        ${sel(r, 'gubun', r.gubun, ['신규', '진행'])}
        ${sel(r, 'target', r.target, ['공통', '일반대학원', '미래인재융합대학원'])}
        ${ce(r, 'title', r.title, 'left')}
        ${ce(r, 'detail', r.detail, 'detail')}
        <td class="row-actions"><div class="hint">${esc(r.mid)}<br>${esc(r.due)}</div></td>
        <td class="row-actions">${srcBtn(r)}<br><button class="btn small danger" data-act="delRow" data-uid="${r.uid}">삭제</button></td>
      </tr>`).join('');
  } else {
    // 회의 모드·확정 상태: 엑셀처럼 같은 파트/담당/업무명을 세로 병합
    const span = (i, key) => { if (i > 0 && key(rows[i - 1]) === key(rows[i])) return 0; let n = 1; while (i + n < rows.length && key(rows[i + n]) === key(rows[i])) n++; return n; };
    body = rows.map((r, i) => {
      const sp = span(i, (x) => x.part); const so = span(i, (x) => `${x.part}|${x.owner}`); const st = span(i, (x) => `${x.part}|${x.title}`);
      return `<tr data-uid="${r.uid}">
        ${sp ? `<td class="part" rowspan="${sp}">${esc(r.part) || '<span class="missing">미분류</span>'}</td>` : ''}
        ${so ? `<td rowspan="${so}" style="white-space:pre-line">${r.owner ? esc(r.owner) : '<span class="missing">입력 필요</span>'}</td>` : ''}
        <td>${r.gubun === '신규' ? '<span class="badge new">신규</span>' : esc(r.gubun)}</td>
        <td>${esc(r.target)}</td>
        ${st ? `<td class="left" rowspan="${st}"><strong>${esc(r.title)}</strong></td>` : ''}
        <td class="detail">${esc(r.detail)}</td>
      </tr>`;
    }).join('');
  }
  return `
    <div class="sheet-title"><h3>대학원 교학팀 주간 회의자료</h3><span class="badge info">총 ${c.total}건 (신규 ${c.new}건 / 진행 ${c.ongoing}건)</span></div>
    <div class="sheet-sub">${subLine()}</div>
    <div class="table-wrap"><table class="sheet">
      <thead><tr><th style="width:130px">파트</th><th style="width:120px">담당</th><th style="width:84px">구분</th><th style="width:160px">대상</th><th style="width:260px">업무명</th><th>상세 내용</th>${editable() ? '<th class="row-actions">보고일<br>완료예정</th><th class="row-actions">원본</th>' : ''}</tr></thead>
      <tbody>${body || '<tr><td colspan="8" class="empty">일반 업무가 없습니다.</td></tr>'}</tbody>
    </table></div>
    ${editable() ? '<div style="margin-top:8px"><button class="btn edit-only" data-act="addGeneral">+ 업무 직접 추가</button> <span class="hint">밑줄 점선 = 전주 엑셀에서 이어받은 값. 칸을 눌러 바로 고칠 수 있습니다.</span></div>' : ''}`;
}

/* ② */
function summaryHtml() {
  const s = summarize(state.national);
  const isum = indicatorSummary(state.indicators);
  const rateCell = (r) => `<td class="num rate ${r < 0.3 ? 'low' : r >= 1 ? 'full' : ''}">${pct(r)}<div class="bar"><span style="width:${Math.min(100, r * 100)}%"></span></div></td>`;
  return `
    <div class="sheet-title"><h3>대학원 국책사업 운영 현황 — 종합 요약</h3><span class="badge info">전체 프로그램 ${s.total.count}건</span></div>
    <div class="sheet-sub">${subLine()}</div>
    <div class="stats">
      <div class="stat"><div class="k">총 편성예산</div><div class="v">${won(s.total.budget)}<small style="font-size:.9rem"> 원</small></div></div>
      <div class="stat"><div class="k">총 집행(예정)액</div><div class="v">${won(s.total.spent)}<small style="font-size:.9rem"> 원</small></div></div>
      <div class="stat"><div class="k">전체 집행률</div><div class="v">${pct(s.total.rate)}</div></div>
    </div>
    <div class="table-wrap"><table class="sheet">
      <thead><tr><th>구분</th><th>프로그램 수</th><th>편성예산 (원)</th><th>집행(예정)액 (원)</th><th>집행률</th><th>성과지표 (달성/진행)</th></tr></thead>
      <tbody>
        ${NATIONAL_ORDER.map((k) => { const b = s.byKind[k]; const is = isum[k]; return `<tr>
          <td class="left"><a href="#" data-goto="${k}">${esc(NATIONAL_KINDS[k].summaryLabel)}</a></td><td>${b.count}</td>
          <td class="num">${won(b.budget)}</td><td class="num">${won(b.spent)}</td>${rateCell(b.rate)}
          <td>${is && is.count ? `달성 ${is.achieved} · 진행 ${is.ongoing} · 평균 달성률 ${pct(is.avgRate)}` : '<span class="hint">-</span>'}</td></tr>`; }).join('')}
        <tr class="total"><td>합 계</td><td>${s.total.count}</td><td class="num">${won(s.total.budget)}</td><td class="num">${won(s.total.spent)}</td>${rateCell(s.total.rate)}<td></td></tr>
      </tbody></table></div>
    <p class="hint">합계는 각 사업 시트의 모든 행을 더합니다. (기존 엑셀은 대학혁신 합계에서 171 학위복 행이 빠져 있었습니다.)</p>`;
}

/* ⑤~⑧ */
function nationalHtml(kind) {
  const kk = NATIONAL_KINDS[kind];
  const rows = sortNational(state.national.filter((r) => r.kind === kind));
  const s = summarize(state.national).byKind[kind];
  const groups = NATIONAL_GROUPS[kind].map((g) => g.name);
  let body = ''; let last = null;
  const cols = editable() ? 12 : 10;
  for (const r of rows) {
    if (r.group !== last) { body += `<tr class="group"><td colspan="${cols}">${esc(r.group)}</td></tr>`; last = r.group; }
    const rt = rate(r.spent, r.budget);
    const it = indicatorText(r, state.indicators);
    const prev = r.prev;
    const delta = prev && prev.spent !== null && r.spent !== null ? r.spent - prev.spent : null;
    const detail = editable()
      ? `<td class="detail ${issueCls(r.uid)}"><div contenteditable="true" data-k="n" data-uid="${r.uid}" data-f="detail">${esc(r.detail)}</div>${it ? `<div class="hint" style="white-space:pre-wrap;margin-top:6px">${esc(it)}</div>` : ''}</td>`
      : `<td class="detail">${esc(r.detail)}${it ? `\n\n${esc(it)}` : ''}</td>`;
    body += `<tr data-uid="${r.uid}">
      ${ce(r, 'owner', r.owner, '', 'n').replace('<td', '<td style="white-space:pre-line"')}
      ${ce(r, 'method', r.method, '', 'n').replace('<td', '<td style="white-space:pre-line"')}
      ${editable() ? ce(r, 'code', r.code, '', 'n') : `<td>${esc(r.code)}</td>`}
      ${ce(r, 'name', r.name, 'left', 'n').replace('<td', '<td style="white-space:pre-line"')}
      ${ce(r, 'title', r.title, 'left', 'n')}
      ${detail}
      ${numCell(r, 'budget', r.budget)}
      ${editable() ? numCell(r, 'spent', r.spent) : `<td class="num">${r.spent === null ? '<span class="missing">미인식</span>' : won(r.spent)}${delta !== null ? `<span class="delta ${delta > 0 ? 'up' : delta < 0 ? 'down' : ''}">전주 대비 ${delta > 0 ? '+' : ''}${won(delta)}</span>` : ''}</td>`}
      <td class="num rate ${rt < 0.3 ? 'low' : rt >= 1 ? 'full' : ''}">${pct(rt)}<div class="bar"><span style="width:${Math.min(100, rt * 100)}%"></span></div>${r.statedRate !== null && r.statedRate !== undefined ? `<span class="delta">PDF ${r.statedRate}%</span>` : ''}</td>
      ${sel(r, 'status', r.status, STATUS_OPTIONS, 'n')}
      ${editable() ? `${sel(r, 'group', r.group, groups, 'n')}<td class="row-actions">${srcBtn(r)}<br><button class="btn small danger" data-act="delRow" data-uid="${r.uid}">삭제</button></td>` : ''}
    </tr>`;
  }
  return `
    <div class="sheet-title"><h3>${kk.roman}. ${esc(kk.title)}</h3><span class="badge info">편성 ${won(s.budget)}원 · 집행 ${pct(s.rate)} · ${s.count}건</span></div>
    <div class="sheet-sub">${subLine()}</div>
    <div class="table-wrap"><table class="sheet">
      <thead><tr><th style="min-width:96px">담당</th><th style="min-width:76px">운영방법</th><th style="min-width:80px">과제번호</th><th style="width:200px">사업명</th><th style="width:200px">업무명</th><th>상세 내용</th><th style="min-width:110px">편성예산(원)</th><th style="min-width:110px">집행(예정)액(원)</th><th>집행률</th><th style="min-width:100px">진행상태</th>${editable() ? '<th style="min-width:220px">▷ 그룹</th><th>원본</th>' : ''}</tr></thead>
      <tbody>${body || `<tr><td colspan="${cols}" class="empty">해당 사업이 없습니다.</td></tr>`}
        <tr class="total"><td colspan="6">합 계</td><td class="num">${won(s.budget)}</td><td class="num">${won(s.spent)}</td><td class="num">${pct(s.rate)}</td><td colspan="${cols - 9}"></td></tr>
      </tbody></table></div>
    ${editable() ? `<div style="margin-top:8px"><button class="btn" data-act="addNational" data-kind="${kind}">+ 사업 직접 추가</button></div>` : ''}`;
}

/* ③ */
function indicatorsHtml() {
  if (!state.indicators.length) return '<div class="empty">성과지표 데이터가 없습니다.</div>';
  const secTitle = { innov: '▷ 대학혁신지원사업 성과지표', glocal: '▷ 글로컬사업 성과지표', anchor: '▷ 앵커사업 (Ⅰ-②) 전체 성과지표 · 지수 = 세부지표 × 가중치의 합' };
  const isum = indicatorSummary(state.indicators);
  let html = `<div class="sheet-title"><h3>대학원 국책사업 성과지표 현황 — 종합</h3></div><div class="sheet-sub">${subLine()}</div>${indicatorToolbar('목표·지표명·단위·가중치는 이 화면에서, 월별 실적은 ④ 월별 실적 탭에서 고칩니다.')}
    <div class="table-wrap" style="margin-bottom:16px"><table class="sheet"><thead><tr><th>구분</th><th>지표 수</th><th>달성·초과달성</th><th>진행중</th><th>착수전</th><th>평균 달성률</th></tr></thead><tbody>
    ${['innov', 'glocal', 'anchor'].map((k) => `<tr><td class="left">${NATIONAL_KINDS[k].summaryLabel}</td><td>${isum[k].count}</td><td>${isum[k].achieved}</td><td>${isum[k].ongoing}</td><td>${isum[k].notStarted}</td><td>${pct(isum[k].avgRate)}</td></tr>`).join('')}
    </tbody></table></div>`;
  for (const sec of ['innov', 'glocal', 'anchor']) {
    const list = state.indicators.filter((i) => i.section === sec);
    if (!list.length) continue;
    html += `<h4 style="color:var(--navy);margin:16px 0 6px">${secTitle[sec]}</h4><div class="table-wrap"><table class="sheet"><thead><tr>
      <th>${sec === 'anchor' ? '지표 묶음 (지수)' : '사업명'}</th><th>성과지표</th><th>실적(④ 자동)</th><th>목표</th><th>단위</th><th>달성률</th><th>지표 상태</th>${sec === 'anchor' ? '<th>가중치</th><th>연계 과제</th>' : ''}</tr></thead><tbody>
      ${list.map((i) => `<tr class="${i.type === '지수' ? 'index-row' : ''}">
        <td class="left">${i.type === '지수' ? esc(i.name) : esc(sec === 'anchor' ? '' : i.group)}</td>
        ${i.type === '지수' || !editable() ? `<td class="left">${esc(i.type === '지수' ? i.formulaDesc : i.name)}</td>` : `<td class="left" contenteditable="true" data-k="i" data-uid="${i.id}" data-f="name">${esc(i.name)}</td>`}
        <td class="num">${fmtNum(i.actual)}</td>
        ${i.type === '지수' || !editable() ? `<td class="num">${fmtNum(i.target)}</td>` : `<td class="num"><input class="cell" data-k="i" data-uid="${i.id}" data-f="target" value="${i.target ?? ''}"></td>`}
        ${i.type === '지수' || !editable() ? `<td>${esc(i.unit)}</td>` : `<td><input class="cell" style="width:48px" data-k="i" data-uid="${i.id}" data-f="unit" value="${esc(i.unit)}"></td>`}<td class="num">${pct(i.rate)}</td><td>${stateBadge(i.state)}</td>
        ${sec === 'anchor' ? `<td>${i.type !== '지수' && editable() ? `<input class="cell" style="width:56px" data-k="i" data-uid="${i.id}" data-f="weight" value="${i.weight ?? ''}">` : (i.weight ?? '')}${i.factor !== 1 && i.factor !== null && i.type !== '지수' ? ` (환산 ${i.factor})` : ''}</td><td class="left">${esc(i.links || '')}</td>` : ''}
      </tr>`).join('')}</tbody></table></div>`;
  }
  return html;
}
function indicatorToolbar(note) {
  return `<div class="hint" style="margin-bottom:10px;display:flex;gap:10px;align-items:center;flex-wrap:wrap">
    <span class="badge info">PDF 업로드와 별도로 관리</span>
    <span>${esc(note)} 고친 값은 이 PC 브라우저에 자동 저장되어 PDF를 새로 올리거나 "데이터 초기화"를 해도 유지됩니다.
    (기본값: ${esc(INDICATOR_SOURCE)}${state.indicatorsSaved ? ' · 이 PC에서 고친 값 사용 중' : ''})</span>
    ${editable() ? '<button class="btn small edit-only" data-act="resetIndicators">엑셀 원본 값으로 되돌리기</button>' : ''}
  </div>`;
}
const fmtNum = (v) => (v === null || v === undefined ? '' : Number.isInteger(v) ? v.toLocaleString('ko-KR') : Number(v.toFixed(2)).toLocaleString('ko-KR'));
const stateBadge = (s) => `<span class="badge ${s === '달성' || s === '초과달성' ? 'ok' : s === '진행중' ? 'info' : 'warn'}">${esc(s || '')}</span>`;

/* ④ */
function monthlyHtml() {
  if (!state.indicators.length) return '<div class="empty">성과지표 데이터가 없습니다.</div>';
  const list = state.indicators.filter((i) => i.type !== '지수');
  return `<div class="sheet-title"><h3>대학원 국책사업 성과지표 — 월별 달성 현황</h3></div>
    <div class="sheet-sub">${subLine()} · 2026학년도(2026.3~2027.2) · 노란 칸에 월별 실적을 입력하면 누적 실적과 달성률이 자동 계산됩니다.</div>
    ${indicatorToolbar('월별 숫자는 매주 지우지 않고 계속 쌓입니다.')}
    <div class="table-wrap"><table class="sheet"><thead><tr><th>사업</th><th>사업명 / 지표 묶음</th><th>성과지표</th><th>단위</th><th>집계방식</th><th>연간 목표</th><th>누적 실적</th><th>달성률</th>${MONTHS.map((m) => `<th>${m}</th>`).join('')}<th>상태</th></tr></thead><tbody>
    ${list.map((i) => { const parent = i.parent ? state.indicators.find((p) => p.id === i.parent) : null; return `<tr>
      <td>${esc(NATIONAL_KINDS[i.section].summaryLabel)}</td><td class="left">${esc(parent ? parent.name : i.group)}</td><td class="left">${esc(i.name)}</td><td>${esc(i.unit)}</td>
      ${editable() ? `<td><select class="cell" data-k="i" data-uid="${i.id}" data-f="agg">${['합계', '평균', '최종월'].map((a) => `<option ${a === i.agg ? 'selected' : ''}>${a}</option>`).join('')}</select></td>` : `<td>${esc(i.agg)}</td>`}
      <td class="num">${fmtNum(i.target)}</td><td class="num"><strong>${fmtNum(i.actual)}</strong></td><td class="num">${pct(i.rate)}</td>
      ${i.months.map((v, mi) => (editable() ? `<td class="month-cell"><input class="cell month" data-k="i" data-uid="${i.id}" data-f="m${mi}" value="${v ?? ''}"></td>` : `<td class="num month-cell">${v ?? ''}</td>`)).join('')}
      <td>${stateBadge(i.state)}</td></tr>`; }).join('')}
    </tbody></table></div>`;
}

/* 전주 대비 */
function compareHtml() {
  const cmp = compareWithPrev(state);
  if (!cmp) return '<div class="empty">전주 회의자료 엑셀을 올리면 전주 대비 증감을 자동 계산합니다. 이 화면은 기존 회의자료 양식과 별도인 참고용입니다.</div>';
  const cls = (d) => (d === null ? '' : d > 0 ? 'cmp-up' : d < 0 ? 'cmp-down' : 'cmp-same');
  const dir = (n) => (n.isNew ? '<span class="badge info">신규</span>' : n.diffSpent > 0 ? '<span class="cmp-up">▲ 증가</span>' : n.diffSpent < 0 ? '<span class="cmp-down">▼ 감소</span>' : '<span class="cmp-same">― 변동 없음</span>');
  const tp = cmp.totals.prev; const tc = cmp.totals.curr;
  return `<div class="sheet-title"><h3>전주 대비 현황 비교</h3><span class="badge warn">기존 양식에 없는 별도 영역</span></div>
    <div class="sheet-sub">전주 자료: ${esc(state.prev.fileName)} (${esc(state.prev.settings.week || '')})</div>
    <div class="stats">
      <div class="stat"><div class="k">총 편성예산 (전주 → 금주)</div><div class="v" style="font-size:1.1rem">${won(tp.budget)} → ${won(tc.budget)}</div><div class="${cls(tc.budget - tp.budget)}">${tc.budget - tp.budget >= 0 ? '+' : ''}${won(tc.budget - tp.budget)}원</div></div>
      <div class="stat"><div class="k">총 집행액 (전주 → 금주)</div><div class="v" style="font-size:1.1rem">${won(tp.spent)} → ${won(tc.spent)}</div><div class="${cls(tc.spent - tp.spent)}">${tc.spent - tp.spent >= 0 ? '+' : ''}${won(tc.spent - tp.spent)}원</div></div>
      <div class="stat"><div class="k">전체 집행률</div><div class="v" style="font-size:1.1rem">${pct(tp.rate)} → ${pct(tc.rate)}</div><div class="${cls(tc.rate - tp.rate)}">${((tc.rate - tp.rate) * 100).toFixed(1)}%p</div></div>
    </div>
    <div class="table-wrap"><table class="sheet"><thead><tr><th>사업</th><th>과제번호</th><th>사업명 / 업무명</th><th>전주 편성</th><th>금주 편성</th><th>전주 집행</th><th>금주 집행</th><th>집행액 증감</th><th>증감률</th><th>집행률 (전주→금주)</th><th>구분</th></tr></thead><tbody>
    ${cmp.nat.map((n) => `<tr><td>${esc(NATIONAL_KINDS[n.kind].tab)}</td><td>${esc(n.code)}</td><td class="left">${esc(n.name.replace(/\n\s*/g, ' '))}<br><span class="hint">${esc(n.title)}${n.prevTitle && n.prevTitle !== n.title ? ` (전주: ${esc(n.prevTitle)})` : ''}</span></td>
      <td class="num">${won(n.prevBudget)}</td><td class="num ${n.prevBudget !== null && n.prevBudget !== n.budget ? 'cmp-up' : ''}">${won(n.budget)}</td>
      <td class="num">${won(n.prevSpent)}</td><td class="num">${won(n.spent)}</td>
      <td class="num ${cls(n.diffSpent)}">${n.diffSpent === null ? '' : `${n.diffSpent > 0 ? '+' : ''}${won(n.diffSpent)}`}</td>
      <td class="num ${cls(n.diffSpent)}">${n.diffSpentPct === null ? '' : `${n.diffSpentPct > 0 ? '+' : ''}${(n.diffSpentPct * 100).toFixed(1)}%`}</td>
      <td class="num">${n.prevRate === null ? '' : pct(n.prevRate)} → ${pct(n.currRate)} <span class="${cls(n.diffRate)}">${n.diffRate === null ? '' : `(${n.diffRate >= 0 ? '+' : ''}${(n.diffRate * 100).toFixed(1)}%p)`}</span></td>
      <td>${dir(n)}</td></tr>`).join('')}
    ${cmp.removedNat.map((p) => `<tr><td>${esc(NATIONAL_KINDS[p.kind].tab)}</td><td>${esc(p.code)}</td><td class="left">${esc(p.name.replace(/\n\s*/g, ' '))}</td><td class="num">${won(p.budget)}</td><td></td><td class="num">${won(p.spent)}</td><td colspan="4"></td><td><span class="badge warn">금주 PDF에 없음</span></td></tr>`).join('')}
    </tbody></table></div>
    <h4 style="color:var(--navy);margin:16px 0 6px">일반 업무 변동</h4>
    <div class="table-wrap"><table class="sheet"><thead><tr><th>구분</th><th>파트</th><th>업무명</th><th>내용</th></tr></thead><tbody>
      ${cmp.generalNew.map((x) => `<tr><td><span class="badge info">금주 추가</span></td><td>${esc(x.part)}</td><td class="left">${esc(x.title)}</td><td>${esc(x.gubun)} 업무</td></tr>`).join('')}
      ${cmp.generalChanged.map((x) => `<tr><td><span class="badge warn">구분 변경</span></td><td>${esc(x.curr.part)}</td><td class="left">${esc(x.curr.title)}</td><td>${esc(x.prev.gubun)} → ${esc(x.curr.gubun)}</td></tr>`).join('')}
      ${cmp.generalRemoved.map((x) => `<tr><td><span class="badge">금주 없음</span></td><td>${esc(x.part)}</td><td class="left">${esc(x.title)}</td><td>전주에만 있음 (완료 또는 제외)</td></tr>`).join('')}
      ${!cmp.generalNew.length && !cmp.generalChanged.length && !cmp.generalRemoved.length ? '<tr><td colspan="4" class="empty">변동 없음</td></tr>' : ''}
    </tbody></table></div>`;
}

/* ---------------- 편집 ---------------- */
function findRow(kind, uid) {
  if (kind === 'g') return state.general.find((r) => r.uid === uid);
  if (kind === 'n') return state.national.find((r) => r.uid === uid);
  if (kind === 'i') return state.indicators.find((r) => r.id === uid);
  return null;
}
function applyEdit(el) {
  const { k, uid, f } = el.dataset;
  const row = findRow(k, uid);
  if (!row) return;
  let v = el.isContentEditable ? el.innerText.replace(/\n$/, '') : el.value;
  if (k === 'i') {
    if (f === 'agg') row.agg = v;
    else if (f === 'target') row.target = toNumber(v);
    else if (f === 'weight') row.weight = toNumber(v);
    else if (f === 'name' || f === 'unit') row[f] = v.trim();
    else if (/^m\d+$/.test(f)) { const n = v.trim() === '' ? null : Number(v.replace(/,/g, '')); row.months[Number(f.slice(1))] = Number.isFinite(n) ? n : null; }
  } else {
    if (['budget', 'spent'].includes(f)) v = toNumber(v);
    if (f === 'code') v = v.trim().toUpperCase();
    row[f] = v;
    if (row.carried) delete row.carried[f];
    if (f === 'code' && row.kind) row.group = groupOf(row.kind, v);
    state.edits[row.key] = { ...(state.edits[row.key] || {}), [f]: v };
  }
  if (k === 'i') { computeIndicators(state.indicators, state.national); saveIndicators(); }
  state.confirmed = false;
  refresh();
}

function addGeneral() {
  const r = { uid: newUid('g'), key: `manual-${Date.now()}`, gubun: '신규', num: 0, target: '공통', part: '', owner: '', title: '새 업무', detail: '• ', mid: '', due: '', src: null, flags: [], carried: {} };
  state.manualGeneral.push(r);
  rebuild();
}
function addNational(kind) {
  const r = { uid: newUid('n'), key: `manual-${Date.now()}`, kind, code: '', name: '새 사업', title: '', detail: '• ', budget: null, spent: null, statedRate: null, owner: '', method: '', status: '진행중', group: groupOf(kind, ''), gubun: '진행', num: 0, src: null, flags: ['직접 추가한 행'], carried: {} };
  state.manualNational.push(r);
  rebuild();
}
function deleteRow(uid) {
  const r = state.general.find((x) => x.uid === uid) || state.national.find((x) => x.uid === uid);
  if (!r) return;
  state.deleted.add(r.key);
  state.manualGeneral = state.manualGeneral.filter((x) => x.uid !== uid);
  state.manualNational = state.manualNational.filter((x) => x.uid !== uid);
  toast('행을 삭제했습니다. PDF를 다시 올리면 원래대로 돌아옵니다.');
  rebuild();
}

/* ---------------- 원본 보기 ---------------- */
let srcView = null;
async function openSource(row) {
  if (!row || !row.src) return;
  const file = state.files.find((f) => f.id === row.src.fileId);
  if (!file || !file.doc) { toast('원본 PDF가 없습니다.'); return; }
  srcView = { file, row, spanIdx: 0, page: row.src.spans[0].page };
  $('#srcModal').classList.remove('hidden');
  $('#srcRaw').textContent = row.src.pdfText.join('\n');
  $('#srcMapped').textContent = row.kind
    ? `과제번호: ${row.code}\n사업명: ${row.name}\n업무명: ${row.title}\n편성예산: ${won(row.budget)}원\n집행(예정)액: ${won(row.spent)}원\nPDF 표기 집행률: ${row.statedRate ?? '-'}% / 계산 ${pct(rate(row.spent, row.budget), 2)}\n\n${row.detail}`
    : `구분: ${row.gubun}\n대상: ${row.target}\n파트: ${row.part}\n업무명: ${row.title}\n중간보고일: ${row.mid} / 완료예정일: ${row.due}\n\n${row.detail}`;
  await drawSource();
}
async function drawSource() {
  const { file, row, page } = srcView;
  $('#srcTitle').textContent = `${file.name} · ${page}쪽 / ${file.doc.numPages}쪽`;
  const p = await file.doc.getPage(page);
  const vp = p.getViewport({ scale: 1.6 });
  const canvas = $('#srcCanvas');
  canvas.width = vp.width; canvas.height = vp.height;
  const ctx = canvas.getContext('2d');
  await p.render({ canvasContext: ctx, viewport: vp }).promise;
  for (const s of row.src.spans.filter((x) => x.page === page)) {
    const [x1, y1] = vp.convertToViewportPoint(22, s.yTop);
    const [x2, y2] = vp.convertToViewportPoint(p.view[2] - 18, s.yBottom - 4);
    ctx.fillStyle = 'rgba(47,111,209,.12)'; ctx.strokeStyle = 'rgba(47,111,209,.9)'; ctx.lineWidth = 2;
    ctx.fillRect(x1, y1, x2 - x1, y2 - y1); ctx.strokeRect(x1, y1, x2 - x1, y2 - y1);
  }
}

/* ---------------- 확정·내보내기 ---------------- */
function renderConfirm() {
  const errs = state.issues.filter((i) => i.level === 'error').length;
  $('#confirmBadge').innerHTML = state.confirmed ? '<span class="badge ok">확정됨</span>' : '<span class="badge warn">검토 중</span>';
  $('#confirmBtn').disabled = state.confirmed || (!state.general.length && !state.national.length);
  $('#unconfirmBtn').disabled = !state.confirmed;
  $('#confirmHint').textContent = state.confirmed ? '확정된 자료는 수정할 수 없습니다. 고치려면 "확정 취소"를 누르세요.'
    : state.confirmArmed ? `오류 ${errs}건이 남아 있습니다. 그래도 확정하려면 한 번 더 누르세요.` : errs ? `남은 오류 ${errs}건` : '';
  $('#fileNamePreview').textContent = `내보낼 파일명: ${exportFileName(state)}`;
}
function confirmMeeting() {
  if (!$('#reviewCheck').checked) { toast('검토 확인란에 먼저 표시해 주세요.'); return; }
  const errs = state.issues.filter((i) => i.level === 'error').length;
  if (errs && !state.confirmArmed) { state.confirmArmed = true; renderConfirm(); return; }
  state.confirmed = true; state.confirmArmed = false;
  refresh();
  toast('회의자료를 확정했습니다.');
}
async function exportXlsx() {
  try {
    const blob = await buildWorkbook(window.ExcelJS, state);
    const a = document.createElement('a');
    a.href = URL.createObjectURL(blob);
    a.download = exportFileName(state);
    document.body.appendChild(a); a.click(); a.remove();
    setTimeout(() => URL.revokeObjectURL(a.href), 5000);
  } catch (err) {
    toast(`엑셀을 만들지 못했습니다: ${err.message}`);
    console.error(err);
  }
}
function printDoc() {
  const prevTitle = document.title;
  const prevMode = state.mode;
  state.mode = 'meeting'; refresh();
  document.title = exportFileName(state, 'pdf').replace(/\.pdf$/, '');
  setTimeout(() => {
    window.print();
    document.title = prevTitle;
    state.mode = prevMode; refresh();
  }, 50);
}

function resetAll() {
  for (const f of state.files) if (f.doc) f.doc.destroy();
  const keep = { mode: state.mode, indicators: state.indicators, indicatorsSaved: state.indicatorsSaved };
  state = initialState(); Object.assign(state, keep);
  $('#reviewCheck').checked = false;
  syncSettingInputs();
  rebuild();
  toast('모든 데이터를 지웠습니다.');
}

/* ---------------- 이벤트 ---------------- */
function bindEvents() {
  setupDrop('#pdfDrop', '#pdfInput', (fs) => addPdfs(fs));
  setupDrop('#xlsxDrop', '#xlsxInput', loadPrevExcel);
  let replaceTarget = null;
  $('#pdfReplaceInput').addEventListener('change', (e) => { if (e.target.files[0]) addPdfs([e.target.files[0]], replaceTarget); e.target.value = ''; });
  document.body.addEventListener('click', (e) => {
    const t = e.target.closest('[data-act],[data-tab],[data-goto],[data-src-uid],[data-src-idx],#issueList li.clickable,#issueFilter button');
    if (!t) return;
    if (t.dataset.tab) { state.tab = t.dataset.tab; renderTabs(); document.querySelectorAll('.tab-panel').forEach((p) => p.classList.toggle('hidden', p.dataset.panel !== state.tab)); return; }
    if (t.dataset.goto) { e.preventDefault(); state.tab = t.dataset.goto; refresh(); return; }
    if (t.dataset.srcUid) { const r = state.general.find((x) => x.uid === t.dataset.srcUid) || state.national.find((x) => x.uid === t.dataset.srcUid); openSource(r); return; }
    if (t.dataset.srcIdx) { e.stopPropagation(); const i = state.issues[Number(t.dataset.srcIdx)]; const r = state.general.find((x) => x.uid === i.uid) || state.national.find((x) => x.uid === i.uid) || { src: i.src, detail: '', title: '' }; openSource(r); return; }
    if (t.matches('#issueFilter button')) { state.issueLevel = t.dataset.level; renderIssues(); return; }
    if (t.matches('#issueList li.clickable')) {
      const i = state.issues[Number(t.dataset.idx)];
      state.tab = i.tab; refresh();
      const tr = document.querySelector(`.tab-panel[data-panel="${i.tab}"] tr[data-uid="${i.uid}"]`);
      if (tr) { tr.scrollIntoView({ block: 'center', behavior: 'smooth' }); tr.classList.add('flash'); }
      $('#sheetCard').scrollIntoView({ block: 'start' });
      return;
    }
    const act = t.dataset.act;
    if (act === 'remove') removePdf(t.dataset.id);
    if (act === 'replace') { replaceTarget = t.dataset.id; $('#pdfReplaceInput').click(); }
    if (act === 'removePrev') { state.prev = null; state.prevFile = null; rebuild(); }
    if (act === 'resetIndicators') {
      if (!t.dataset.armed) { t.dataset.armed = '1'; t.textContent = '이 PC에서 고친 값이 사라집니다. 한 번 더 누르기'; setTimeout(() => { delete t.dataset.armed; t.textContent = '엑셀 원본 값으로 되돌리기'; }, 4000); return; }
      localStorage.removeItem(IND_KEY);
      state.indicators = structuredClone(DEFAULT_INDICATORS); state.indicatorsSaved = false;
      refresh(); toast('성과지표·월별 실적을 엑셀 원본 값으로 되돌렸습니다.');
    }
    if (act === 'addGeneral') addGeneral();
    if (act === 'addNational') addNational(t.dataset.kind);
    if (act === 'delRow') deleteRow(t.dataset.uid);
  });
  document.body.addEventListener('change', (e) => { if (e.target.matches('select.cell, input.cell')) applyEdit(e.target); });
  document.body.addEventListener('focusout', (e) => {
    const el = e.target;
    if (el.isContentEditable && el.dataset && el.dataset.f) {
      const row = findRow(el.dataset.k, el.dataset.uid);
      if (row && (row[el.dataset.f] ?? '') !== el.innerText.replace(/\n$/, '')) applyEdit(el);
    }
  });
  $('#modeEdit').addEventListener('click', () => { state.mode = 'edit'; refresh(); });
  $('#modeMeeting').addEventListener('click', () => { state.mode = 'meeting'; refresh(); window.scrollTo(0, 0); });
  $('#fontUp').addEventListener('click', () => { state.fontSize = Math.min(26, state.fontSize + 1); renderHeader(); });
  $('#fontDown').addEventListener('click', () => { state.fontSize = Math.max(11, state.fontSize - 1); renderHeader(); });
  $('#fullscreenBtn').addEventListener('click', () => { if (document.fullscreenElement) document.exitFullscreen(); else document.documentElement.requestFullscreen?.(); });
  $('#resetBtn').addEventListener('click', () => {
    const b = $('#resetBtn');
    if (b.dataset.armed) { delete b.dataset.armed; b.textContent = '데이터 초기화'; resetAll(); return; }
    b.dataset.armed = '1'; b.textContent = '정말 지울까요? 한 번 더 누르기';
    setTimeout(() => { delete b.dataset.armed; b.textContent = '데이터 초기화'; }, 4000);
  });
  $('#confirmBtn').addEventListener('click', confirmMeeting);
  $('#unconfirmBtn').addEventListener('click', () => { state.confirmed = false; refresh(); });
  $('#exportXlsx').addEventListener('click', exportXlsx);
  $('#printBtn').addEventListener('click', printDoc);
  $('#srcClose').addEventListener('click', () => $('#srcModal').classList.add('hidden'));
  $('#srcModal').addEventListener('click', (e) => { if (e.target.id === 'srcModal') $('#srcModal').classList.add('hidden'); });
  $('#srcPrev').addEventListener('click', () => { if (srcView && srcView.page > 1) { srcView.page--; drawSource(); } });
  $('#srcNext').addEventListener('click', () => { if (srcView && srcView.page < srcView.file.doc.numPages) { srcView.page++; drawSource(); } });
  document.addEventListener('keydown', (e) => { if (e.key === 'Escape') $('#srcModal').classList.add('hidden'); });
  window.addEventListener('beforeunload', (e) => { if (state.files.length) { e.preventDefault(); e.returnValue = ''; } });
}

bindSettings();
bindEvents();
rebuild();
