/**
 * 엑셀(.xlsx) 내보내기
 * ------------------------------------------------------------
 * 기존 회의자료와 같은 시트 이름·열 순서·수식 연결(⑨ 연동 보조 → ⑤~⑧ → ②)을 유지해 새로 만듭니다.
 * 수식에는 계산 결과도 함께 넣어, 엑셀이 아닌 미리보기에서도 숫자가 보이게 합니다.
 * 다음 주에 이 파일을 "전주 엑셀"로 다시 올리면 그대로 이어받을 수 있습니다.
 */
import { NATIONAL_KINDS, NATIONAL_ORDER, MONTHS } from './config.js?v=20261218c';
import {
  sortGeneral, sortNational, summarize, rate, generalCounts, indicatorText, indicatorSummary, compareWithPrev,
} from './model.js?v=20261218c';

const NAVY = 'FF1F3864';
const BLUE_LIGHT = 'FFDCE6F1';
const GRAY = 'FFF2F2F2';
const BORDER = { style: 'thin', color: { argb: 'FFB4BCC8' } };
const ALL_BORDERS = { top: BORDER, left: BORDER, bottom: BORDER, right: BORDER };
const LINK = '⑨연동 보조(본문 편집)';
const IND = '③성과지표 종합';
const MON = '④월별 실적';
const q = (name) => `'${name}'`;

function F(cell, formula, result) {
  cell.value = { formula, result: result === undefined ? null : result };
}
function styleHeader(row, from, to) {
  for (let c = from; c <= to; c++) {
    const cell = row.getCell(c);
    cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: NAVY } };
    cell.font = { bold: true, color: { argb: 'FFFFFFFF' }, size: 11 };
    cell.alignment = { vertical: 'middle', horizontal: 'center', wrapText: true };
    cell.border = ALL_BORDERS;
  }
  row.height = 30;
}
function styleBody(row, from, to, opts = {}) {
  for (let c = from; c <= to; c++) {
    const cell = row.getCell(c);
    cell.border = ALL_BORDERS;
    cell.alignment = { vertical: 'middle', wrapText: true, horizontal: opts.left?.includes(c) ? 'left' : 'center' };
    if (opts.fill) cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: opts.fill } };
    if (opts.bold) cell.font = { bold: true };
  }
}
function titleRows(ws, from, to, title, sub2, sub3) {
  const col = (n) => ws.getColumn(n).letter;
  ws.mergeCells(`${col(from)}1:${col(to)}1`);
  ws.mergeCells(`${col(from)}2:${col(to)}2`);
  ws.mergeCells(`${col(from)}3:${col(to)}3`);
  const c1 = ws.getCell(1, from);
  if (typeof title === 'object') F(c1, title.f, title.r); else c1.value = title;
  c1.font = { bold: true, size: 16, color: { argb: NAVY } };
  c1.alignment = { vertical: 'middle' };
  ws.getRow(1).height = 30;
  const c2 = ws.getCell(2, from); F(c2, sub2.f, sub2.r); c2.font = { color: { argb: 'FF44546A' } };
  const c3 = ws.getCell(3, from); F(c3, sub3.f, sub3.r); c3.font = { color: { argb: 'FF44546A' } };
}
const estHeight = (text, charsPerLine = 60) => {
  const lines = String(text || '').split('\n').reduce((n, l) => n + Math.max(1, Math.ceil(l.length / charsPerLine)), 0);
  return Math.min(409, Math.max(30, lines * 15 + 6));
};

export function meetingDateTime(settings) {
  if (!settings.date) return '';
  const d = new Date(`${settings.date}T00:00:00`);
  const wd = '일월화수목금토'[d.getDay()];
  return `${d.getFullYear()}. ${d.getMonth() + 1}. ${d.getDate()}.(${wd})${settings.time ? ` ${settings.time}` : ''}`;
}

export function exportFileName(state, ext = 'xlsx') {
  const week = state.settings.week || '주차미입력';
  const date = state.settings.date || '';
  const suffix = state.confirmed ? '' : ' (검토중)';
  return `대학원 ${week} 주간회의 자료${date ? ` (${date})` : ''}${suffix}.${ext}`.replace(/[\\/:*?"<>|]/g, '_');
}

/** @returns {Promise<Blob>} */
export async function buildWorkbook(ExcelJS, state) {
  const wb = new ExcelJS.Workbook();
  wb.creator = '대학원 교학팀 주간회의 자료 도구';
  wb.calcProperties.fullCalcOnLoad = true;
  const s = state.settings;
  const dt = meetingDateTime(s);
  const sub2 = (extraF = '', extraR = '') => ({ f: `"조선대학교 대학원 교학팀   ·   "&${q(LINK)}!$N$2${extraF}`, r: `조선대학교 대학원 교학팀   ·   ${s.week}${extraR}` });
  const sub3 = { f: `"일시  "&${q(LINK)}!$N$3&"      장소  "&${q(LINK)}!$N$4`, r: `일시  ${dt}      장소  ${s.place || ''}` };

  const general = sortGeneral(state.general);
  const national = sortNational(state.national);
  const indicators = state.indicators || [];
  const sum = summarize(national);

  /* ---------- ⑨ 연동 보조 (먼저 행 번호를 정해 둡니다) ---------- */
  const linkRowOf = new Map();
  national.forEach((n, i) => linkRowOf.set(n.uid, 5 + i));

  /* ---------- ③ 행 번호 계획 ---------- */
  const indRowOf = new Map();
  const monRowOf = new Map();
  const indLayout = planIndicatorRows(indicators, indRowOf, monRowOf);

  /* ---------- ① 교학팀 주간업무 ---------- */
  {
    const ws = wb.addWorksheet('①교학팀 주간업무', { views: [{ state: 'frozen', ySplit: 4 }] });
    [3, 12.9, 12.4, 7.1, 24.9, 43.3, 110].forEach((w, i) => { ws.getColumn(i + 1).width = w; });
    const cnt = generalCounts(general);
    const last = 4 + Math.max(general.length, 1);
    titleRows(ws, 2, 7, '대학원 교학팀 주간 회의자료',
      sub2(`&"   ·   총 "&COUNTA(D5:D${last})&"건 (신규 "&COUNTIF(D5:D${last},"신규")&"건 / 진행 "&COUNTIF(D5:D${last},"진행")&"건)"`,
        `   ·   총 ${cnt.total}건 (신규 ${cnt.new}건 / 진행 ${cnt.ongoing}건)`), sub3);
    const h = ws.getRow(4);
    ['파트', '담당', '구분', '대상', '업무명', '상세 내용'].forEach((t, i) => { h.getCell(i + 2).value = t; });
    styleHeader(h, 2, 7);
    general.forEach((g, i) => {
      const row = ws.getRow(5 + i);
      row.getCell(2).value = g.part; row.getCell(3).value = g.owner; row.getCell(4).value = g.gubun;
      row.getCell(5).value = g.target; row.getCell(6).value = g.title; row.getCell(7).value = g.detail;
      styleBody(row, 2, 7, { left: [7] });
      if (g.gubun === '신규') row.getCell(4).font = { bold: true, color: { argb: 'FFC00000' } };
      row.height = estHeight(g.detail, 95);
    });
    mergeRuns(ws, general, 5, [[2, (g) => g.part], [3, (g) => `${g.part}|${g.owner}`], [6, (g) => `${g.part}|${g.title}`]]);
  }

  /* ---------- ② 국책사업 종합요약 ---------- */
  const totalRowOf = {};
  const kindDataRange = {};
  {
    // ⑤~⑧ 시트 행 배치를 미리 계산 (합계 행 번호 필요)
    for (const k of NATIONAL_ORDER) {
      const rows = national.filter((n) => n.kind === k);
      const groups = [...new Set(rows.map((r) => r.group))];
      const start = 5;
      const end = start + groups.length + rows.length - 1;
      kindDataRange[k] = { start, end: Math.max(end, start) };
      totalRowOf[k] = Math.max(end, start) + 1;
    }
    const ws = wb.addWorksheet('②국책사업 종합요약');
    [3, 37, 13.6, 25.6, 22, 15.6, 45].forEach((w, i) => { ws.getColumn(i + 1).width = w; });
    titleRows(ws, 2, 7, '대학원 국책사업 운영 현황 — 종합 요약', sub2('&"   ·   전체 프로그램 "&C13&"건"', `   ·   전체 프로그램 ${sum.total.count}건`), sub3);
    ws.mergeCells('B4:C4'); ws.mergeCells('D4:E4'); ws.mergeCells('F4:G4');
    ws.mergeCells('B5:C5'); ws.mergeCells('D5:E5'); ws.mergeCells('F5:G5');
    ws.getCell('B4').value = '총 편성예산'; ws.getCell('D4').value = '총 집행(예정)액'; ws.getCell('F4').value = '전체 집행률';
    styleHeader(ws.getRow(4), 2, 7);
    F(ws.getCell('B5'), 'D13', sum.total.budget); F(ws.getCell('D5'), 'E13', sum.total.spent); F(ws.getCell('F5'), 'F13', sum.total.rate);
    styleBody(ws.getRow(5), 2, 7, { bold: true });
    ws.getCell('B5').numFmt = '#,##0"원"'; ws.getCell('D5').numFmt = '#,##0"원"'; ws.getCell('F5').numFmt = '0.0%';
    ws.getRow(5).height = 32;
    ws.mergeCells('B6:G6'); ws.getCell('B6').value = '※ 성과지표 달성 현황: ③성과지표 종합 시트 참고';
    ws.mergeCells('B7:G7');
    F(ws.getCell('B7'), '"전체 프로그램 "&C13&"건  ·  KOICA "&C9&"건, 대학혁신지원사업 "&C10&"건, 글로컬사업 "&C11&"건, 앵커사업 "&C12&"건"',
      `전체 프로그램 ${sum.total.count}건  ·  KOICA ${sum.byKind.koica.count}건, 대학혁신지원사업 ${sum.byKind.innov.count}건, 글로컬사업 ${sum.byKind.glocal.count}건, 앵커사업 ${sum.byKind.anchor.count}건`);
    const h = ws.getRow(8);
    ['구분', '프로그램 수', '편성예산 (원)', '집행(예정)액 (원)', '집행률', '성과지표 (달성/진행)'].forEach((t, i) => { h.getCell(i + 2).value = t; });
    styleHeader(h, 2, 7);
    const isum = indicatorSummary(indicators);
    NATIONAL_ORDER.forEach((k, i) => {
      const r = 9 + i; const row = ws.getRow(r); const kk = NATIONAL_KINDS[k]; const sk = sum.byKind[k];
      const sh = q(kk.sheet);
      const { start, end } = kindDataRange[k]; const tr = totalRowOf[k];
      const [bc, sc] = k === 'anchor' ? ['F', 'G'] : k === 'koica' ? ['G', 'H'] : ['H', 'I'];
      row.getCell(2).value = kk.summaryLabel;
      F(row.getCell(3), `COUNT(${sh}!${bc}${start}:${bc}${end})`, sk.count);
      F(row.getCell(4), `${sh}!${bc}${tr}`, sk.budget);
      F(row.getCell(5), `${sh}!${sc}${tr}`, sk.spent);
      F(row.getCell(6), `IF(D${r}=0,0,E${r}/D${r})`, sk.rate);
      const is = isum[k];
      row.getCell(7).value = is && is.count ? `달성 ${is.achieved} · 진행 ${is.ongoing} · 평균 달성률 ${(is.avgRate * 100).toFixed(1)}%` : '';
      styleBody(row, 2, 7);
    });
    const tr = ws.getRow(13);
    tr.getCell(2).value = '합 계';
    F(tr.getCell(3), 'SUM(C9:C12)', sum.total.count); F(tr.getCell(4), 'SUM(D9:D12)', sum.total.budget);
    F(tr.getCell(5), 'SUM(E9:E12)', sum.total.spent); F(tr.getCell(6), 'IF(D13=0,0,E13/D13)', sum.total.rate);
    styleBody(tr, 2, 7, { fill: GRAY, bold: true });
    for (let r = 9; r <= 13; r++) { ws.getCell(`D${r}`).numFmt = '#,##0'; ws.getCell(`E${r}`).numFmt = '#,##0'; ws.getCell(`F${r}`).numFmt = '0.0%'; }
  }

  /* ---------- ⑤~⑧ 국책사업 시트 ---------- */
  for (const k of NATIONAL_ORDER) {
    const kk = NATIONAL_KINDS[k];
    const ws = wb.addWorksheet(kk.sheet, { views: [{ state: 'frozen', ySplit: 4 }] });
    const rows = national.filter((n) => n.kind === k);
    // 열 구성: 기존 시트와 동일
    const cols = k === 'koica'
      ? ['담당', '운영방법', '사업명', '업무명', '상세 내용', '편성예산(원)', '집행(예정)액(원)', '집행률', '진행상태']
      : k === 'anchor'
        ? ['담당', '운영방법', '사업명', '업무명', '상세 내용', '편성예산(원)', '집행(예정)액(원)', '집행률', '진행상태']
        : ['담당', '운영방법', '과제번호', '사업명', '업무명', '상세 내용', '편성예산(원)', '집행(예정)액(원)', '집행률', '진행상태'];
    const c0 = k === 'anchor' ? 1 : 2; // 앵커 시트는 A열부터 (기존 양식)
    const widths = kk.codeColumn ? [10.5, 10.5, 10.5, 36, 38, 78, 19.6, 18.9, 14.5, 10.5] : [10.5, 10.9, 39.6, 31.6, 70, 19.8, 16.3, 10.9, 10.9];
    if (c0 === 2) ws.getColumn(1).width = 3;
    widths.forEach((w, i) => { ws.getColumn(c0 + i).width = w; });
    const cEnd = c0 + cols.length - 1;
    const colL = (i) => ws.getColumn(c0 + i).letter;
    const bIdx = cols.indexOf('편성예산(원)'); const sIdx = bIdx + 1; const rIdx = bIdx + 2;
    const { start, end } = kindDataRange[k]; const tr = totalRowOf[k];
    const sk = sum.byKind[k];
    titleRows(ws, c0, cEnd,
      { f: `"${kk.roman}. ${kk.title}   편성 "&TEXT(${colL(bIdx)}${tr},"#,##0")&"원 · 집행 "&TEXT(${colL(rIdx)}${tr},"0.0%")&" · "&COUNT(${colL(bIdx)}${start}:${colL(bIdx)}${end})&"건"`,
        r: `${kk.roman}. ${kk.title}   편성 ${sk.budget.toLocaleString('ko-KR')}원 · 집행 ${(sk.rate * 100).toFixed(1)}% · ${sk.count}건` },
      sub2(), sub3);
    const h = ws.getRow(4);
    cols.forEach((t, i) => { h.getCell(c0 + i).value = t; });
    styleHeader(h, c0, cEnd);
    let r = 5; let lastGroup = null;
    for (const n of rows) {
      if (n.group !== lastGroup) {
        ws.mergeCells(r, c0, r, cEnd);
        const gc = ws.getCell(r, c0); gc.value = n.group;
        gc.font = { bold: true, color: { argb: NAVY } };
        gc.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: BLUE_LIGHT } };
        gc.border = ALL_BORDERS;
        lastGroup = n.group; r++;
      }
      const lr = linkRowOf.get(n.uid);
      const row = ws.getRow(r);
      const L = (col) => `${q(LINK)}!$${col}$${lr}`;
      const it = indicatorText(n, indicators);
      const vals = {
        담당: [L('H'), n.owner], 운영방법: [L('I'), n.method], 과제번호: [null, isNaN(Number(n.code)) ? n.code : Number(n.code)],
        사업명: [L('D'), excelName(n)], 업무명: [L('E'), n.title],
        '상세 내용': [`${L('F')}&IF(${L('G')}="","",CHAR(10)&CHAR(10)&${L('G')})`, n.detail + (it ? `\n\n${it}` : '')],
        '편성예산(원)': [L('J'), n.budget ?? 0], '집행(예정)액(원)': [L('K'), n.spent ?? 0],
        집행률: [`IF(${colL(bIdx)}${r}=0,0,${colL(sIdx)}${r}/${colL(bIdx)}${r})`, rate(n.spent, n.budget)],
        진행상태: [L('L'), n.status],
      };
      cols.forEach((t, i) => {
        const [f, v] = vals[t]; const cell = row.getCell(c0 + i);
        if (f) F(cell, f, v); else cell.value = v;
      });
      styleBody(row, c0, cEnd, { left: [c0 + cols.indexOf('상세 내용')] });
      row.getCell(c0 + bIdx).numFmt = '#,##0'; row.getCell(c0 + sIdx).numFmt = '#,##0'; row.getCell(c0 + rIdx).numFmt = '0.0%';
      row.height = estHeight(vals['상세 내용'][1], 85);
      r++;
    }
    const t = ws.getRow(tr);
    ws.mergeCells(tr, c0, tr, c0 + bIdx - 1);
    t.getCell(c0).value = '합 계';
    F(t.getCell(c0 + bIdx), `SUM(${colL(bIdx)}${start}:${colL(bIdx)}${end})`, sk.budget);
    F(t.getCell(c0 + sIdx), `SUM(${colL(sIdx)}${start}:${colL(sIdx)}${end})`, sk.spent);
    F(t.getCell(c0 + rIdx), `IF(${colL(bIdx)}${tr}=0,0,${colL(sIdx)}${tr}/${colL(bIdx)}${tr})`, sk.rate);
    styleBody(t, c0, cEnd, { fill: GRAY, bold: true });
    t.getCell(c0 + bIdx).numFmt = '#,##0'; t.getCell(c0 + sIdx).numFmt = '#,##0'; t.getCell(c0 + rIdx).numFmt = '0.0%';
  }

  /* ---------- ⑨ 연동 보조 ---------- */
  {
    const ws = wb.addWorksheet(LINK);
    [5.9, 25.9, 4.5, 35, 26.9, 84.6, 52.5, 12.4, 12.6, 16.4, 21.1, 18.3, 4.6, 24.9, 12].forEach((w, i) => { ws.getColumn(i + 1).width = w; });
    ws.mergeCells('M1:N1'); ws.getCell('M1').value = '◈ 주차·일시 설정 (여기만 고치면 전 시트 자동 반영)';
    ws.getCell('M2').value = '주차'; ws.getCell('N2').value = s.week || '';
    ws.getCell('M3').value = '일시'; ws.getCell('N3').value = dt;
    ws.getCell('M4').value = '장소'; ws.getCell('N4').value = s.place || '';
    ws.mergeCells('B2:L2');
    ws.getCell('B2').value = '연동 보조 시트 — 이 시트의 값이 ⑤⑥⑦⑧ 시트에 자동 반영됩니다. (O열 과제번호는 다음 주 불러오기용)';
    const h = ws.getRow(4);
    ['연번', '국책사업분류', '행', '사업명', '업무명', '상세 내용 본문 (편집용)', '성과지표 문구 (자동 생성)', '담당', '운영방법', '편성예산(원)', '집행(예정)액(원)', '진행상태'].forEach((t, i) => { h.getCell(i + 1).value = t; });
    h.getCell(15).value = '과제번호';
    styleHeader(h, 1, 12); styleHeader(h, 15, 15);
    national.forEach((n, i) => {
      const r = 5 + i; const row = ws.getRow(r);
      row.getCell(1).value = i + 1; row.getCell(2).value = NATIONAL_KINDS[n.kind].sheet;
      row.getCell(4).value = excelName(n); row.getCell(5).value = n.title; row.getCell(6).value = n.detail;
      const ids = (n.indicatorIds || []).filter((id) => indRowOf.has(id));
      const txt = indicatorText(n, indicators);
      if (ids.length) F(row.getCell(7), `"· 성과지표 (실적 / 목표, 달성률)"&_xlfn.TEXTJOIN("",TRUE,${ids.map((id) => `${q(IND)}!$K$${indRowOf.get(id)}`).join(',')})`, txt);
      row.getCell(8).value = n.owner; row.getCell(9).value = n.method;
      row.getCell(10).value = n.budget ?? null; row.getCell(11).value = n.spent ?? null; row.getCell(12).value = n.status;
      row.getCell(15).value = n.code;
      styleBody(row, 1, 12, { left: [4, 5, 6, 7] });
      row.getCell(10).numFmt = '#,##0'; row.getCell(11).numFmt = '#,##0';
      row.height = estHeight(n.detail, 80);
    });
  }

  /* ---------- ③ 성과지표 종합 / ④ 월별 실적 ---------- */
  if (indicators.length) writeIndicatorSheets(wb, indicators, indLayout, indRowOf, monRowOf, national, sub2, sub3);

  /* ---------- 전주 대비 비교 (기존 양식에 없는 별도 시트) ---------- */
  const cmp = compareWithPrev(state);
  if (cmp) writeCompareSheet(wb, cmp, state);

  const buf = await wb.xlsx.writeBuffer();
  return new Blob([buf], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
}

function excelName(n) {
  if (n.carried && n.carried.name) return n.name;
  if (n.kind === 'anchor') return `■ ${n.code}.\n   ${n.name}`;
  return n.name;
}

/** 같은 값이 이어지는 행을 세로 병합 */
function mergeRuns(ws, rows, startRow, specs) {
  for (const [col, keyFn] of specs) {
    let i = 0;
    while (i < rows.length) {
      let j = i;
      while (j + 1 < rows.length && keyFn(rows[j + 1]) === keyFn(rows[i]) && keyFn(rows[i]) !== '' ) j++;
      if (j > i) ws.mergeCells(startRow + i, col, startRow + j, col);
      i = j + 1;
    }
  }
}

function planIndicatorRows(indicators, indRowOf, monRowOf) {
  const sections = [['innov', '▷ 대학혁신지원사업 성과지표'], ['glocal', '▷ 글로컬사업 성과지표'], ['anchor', "▷ 앵커사업 (Ⅰ-②) 전체 성과지표  ·  '지수'는 세부지표마다 가중치를 곱해 하나의 점수로 합친 것입니다"]];
  let r = 15; let m = 7;
  const layout = [];
  for (const [sec, title] of sections) {
    const list = indicators.filter((i) => i.section === sec);
    if (!list.length) continue;
    const titleRow = r; r += 2; // 제목 + 머리글
    for (const it of list) {
      indRowOf.set(it.id, r); r++;
      if (it.type !== '지수') { monRowOf.set(it.id, m); m++; }
    }
    layout.push({ sec, title, titleRow, list });
    r += 1;
    m += 1; // 소계 행
  }
  return layout;
}

function writeIndicatorSheets(wb, indicators, layout, indRowOf, monRowOf, national, sub2, sub3) {
  const secLabel = { innov: '대학혁신지원사업', glocal: '글로컬사업', anchor: '앵커 사업 (Ⅰ-②)' };
  const isum = indicatorSummary(indicators);
  // ③
  const ws = wb.addWorksheet(IND);
  [2, 46, 61, 13, 13, 8, 16, 13.6, 39, 8, 50].forEach((w, i) => { ws.getColumn(i + 1).width = w; });
  ws.getColumn(15).width = 12; ws.getColumn(17).width = 8;
  titleRows(ws, 2, 9, '대학원 국책사업 성과지표 현황 — 종합', sub2(), sub3);
  const h9 = ws.getRow(9);
  ['구분', '지표 수', '달성·초과달성', '진행중', '착수전', '측정전', '평균 달성률'].forEach((t, i) => { h9.getCell(i + 2).value = t; });
  styleHeader(h9, 2, 8);
  ['innov', 'glocal', 'anchor'].forEach((sec, i) => {
    const row = ws.getRow(10 + i); const s = isum[sec];
    row.getCell(2).value = secLabel[sec]; row.getCell(3).value = s.count; row.getCell(4).value = s.achieved;
    row.getCell(5).value = s.ongoing; row.getCell(6).value = s.notStarted; row.getCell(7).value = 0; row.getCell(8).value = s.avgRate;
    row.getCell(8).numFmt = '0.0%';
    styleBody(row, 2, 8);
  });
  const t13 = ws.getRow(13); t13.getCell(2).value = '합 계';
  for (let c = 3; c <= 7; c++) { const L = ws.getColumn(c).letter; F(t13.getCell(c), `SUM(${L}10:${L}12)`, [10, 11, 12].reduce((a, rr) => a + (ws.getRow(rr).getCell(c).value || 0), 0)); }
  styleBody(t13, 2, 8, { fill: GRAY, bold: true });

  for (const { sec, title, titleRow, list } of layout) {
    ws.mergeCells(titleRow, 2, titleRow, 9);
    const tc = ws.getCell(titleRow, 2); tc.value = title; tc.font = { bold: true, size: 13, color: { argb: NAVY } };
    const h = ws.getRow(titleRow + 1);
    const heads = sec === 'anchor'
      ? ['지표 묶음 (지수) · 계산법', '세부지표', '실적\n(④월별 자동)', '2026년 목표', '단위', '달성률', '지표 상태', '연계 과제', '가중치', '지표 문구(자동)']
      : ['사업명', '성과지표', '실적\n(④월별 자동)', '목표', '단위', '달성률', '지표 상태', '사업 진행상태', '', '지표 문구(자동)'];
    heads.forEach((t, i) => { h.getCell(i + 2).value = t; });
    h.getCell(15).value = '실적 환산계수'; h.getCell(17).value = '행 유형';
    styleHeader(h, 2, 9);
    for (const it of list) {
      const r = indRowOf.get(it.id); const row = ws.getRow(r);
      if (it.type === '지수') {
        const kids = list.filter((k) => k.parent === it.id).map((k) => indRowOf.get(k.id));
        const a = Math.min(...kids); const b = Math.max(...kids);
        row.getCell(2).value = it.name; row.getCell(3).value = it.formulaDesc || '';
        F(row.getCell(4), `SUMPRODUCT($D${a}:$D${b},$J${a}:$J${b},$O${a}:$O${b})`, it.actual);
        F(row.getCell(5), `SUMPRODUCT($E${a}:$E${b},$J${a}:$J${b})`, it.target);
        row.getCell(17).value = '지수';
        styleBody(row, 2, 9, { fill: BLUE_LIGHT, bold: true, left: [2, 3] });
      } else {
        const proj = national.find((n) => (n.indicatorIds || []).includes(it.id));
        row.getCell(2).value = sec === 'anchor' ? '' : (it.group || (proj ? proj.name : ''));
        row.getCell(3).value = it.name;
        F(row.getCell(4), `${q(MON)}!H${monRowOf.get(it.id)}`, it.actual);
        row.getCell(5).value = it.target;
        row.getCell(9).value = sec === 'anchor' ? it.links || '' : (proj ? proj.status : '');
        if (sec === 'anchor') { row.getCell(10).value = it.weight; row.getCell(15).value = it.factor ?? 1; }
        row.getCell(17).value = '지표';
        styleBody(row, 2, 9, { left: [2, 3] });
      }
      row.getCell(6).value = it.unit;
      F(row.getCell(7), `IF($E${r}=0,1,$D${r}/$E${r})`, it.rate);
      const fallback = sec === 'anchor' || it.type === '지수' ? '"착수전"' : `IF($I${r}="","착수전",$I${r})`;
      F(row.getCell(8), `IF($G${r}>1,"초과달성",IF($G${r}>=1,"달성",IF($D${r}>0,"진행중",${fallback})))`, it.state);
      row.getCell(7).numFmt = '0.0%';
      const num = (c) => `TEXT($${c}${r},IF($${c}${r}=INT($${c}${r}),"#,##0","#,##0.##"))`;
      const kText = `\n   - ${it.name}: ${fmt(it.actual)}${it.unit} / ${fmt(it.target)}${it.unit} (${((it.rate || 0) * 100).toFixed(1)}%) ${it.state}`;
      F(row.getCell(11), `CHAR(10)&"   - "&$${it.type === '지수' ? 'B' : 'C'}${r}&": "&${num('D')}&$F${r}&" / "&${num('E')}&$F${r}&" ("&TEXT($G${r},"0.0%")&") "&$H${r}`, kText);
    }
  }

  // ④
  const wm = wb.addWorksheet(MON, { views: [{ state: 'frozen', ySplit: 6, xSplit: 4 }] });
  [2.4, 20, 39, 44, 7.4, 11, 11.6, 13, 11].forEach((w, i) => { wm.getColumn(i + 1).width = w; });
  for (let c = 10; c <= 21; c++) wm.getColumn(c).width = 8;
  wm.getColumn(22).width = 13;
  wm.mergeCells('B1:U1'); wm.getCell('B1').value = '대학원 국책사업 성과지표 — 월별 달성 현황';
  wm.getCell('B1').font = { bold: true, size: 16, color: { argb: NAVY } };
  wm.mergeCells('B2:U2'); F(wm.getCell('B2'), sub2().f, sub2().r);
  wm.mergeCells('B3:U3'); wm.getCell('B3').value = '실적은 월별 칸에만 적습니다. 누적 실적과 달성률은 자동 계산됩니다. 이 시트의 월별 숫자는 매주 지우지 마세요.';
  const h5 = wm.getRow(5);
  ['사업구분', '사업명 / 지표 묶음', '성과지표', '단위', '집계방식', '① 연간 목표', '② 누적 실적', '③ 달성률'].forEach((t, i) => { h5.getCell(i + 2).value = t; });
  h5.getCell(10).value = '2026학년도 월별 실적'; h5.getCell(22).value = '지표 상태';
  styleHeader(h5, 2, 22);
  const h6 = wm.getRow(6); MONTHS.forEach((mm, i) => { h6.getCell(10 + i).value = mm; }); styleHeader(h6, 10, 21);
  for (const { sec, list } of layout) {
    const kids = list.filter((i) => i.type !== '지수');
    let lastR = 0;
    for (const it of kids) {
      const r = monRowOf.get(it.id); const row = wm.getRow(r); lastR = r;
      const parent = it.parent ? list.find((p) => p.id === it.parent) : null;
      row.getCell(2).value = secLabel[sec];
      row.getCell(3).value = parent ? parent.name : it.group;
      row.getCell(4).value = it.name; row.getCell(5).value = it.unit; row.getCell(6).value = it.agg;
      F(row.getCell(7), `${q(IND)}!E${indRowOf.get(it.id)}`, it.target);
      F(row.getCell(8), `IF($F${r}="합계",SUM($J${r}:$U${r}),IF($F${r}="평균",IFERROR(AVERAGE($J${r}:$U${r}),0),IFERROR(LOOKUP(9.99E+307,$J${r}:$U${r}),0)))`, it.actual);
      F(row.getCell(9), `IF($G${r}=0,1,$H${r}/$G${r})`, it.rate); row.getCell(9).numFmt = '0.0%';
      (it.months || []).forEach((v, i) => { if (v !== null && v !== undefined && v !== '') row.getCell(10 + i).value = Number(v); });
      for (let c = 10; c <= 21; c++) row.getCell(c).fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFFFF9DB' } };
      F(row.getCell(22), `IF($I${r}>1,"초과달성",IF($I${r}>=1,"달성",IF($H${r}>0,"진행중","착수전")))`, it.monthlyState || it.state);
      styleBody(row, 2, 22, { left: [3, 4] });
    }
    if (lastR) {
      const sr = wm.getRow(lastR + 1);
      wm.mergeCells(lastR + 1, 2, lastR + 1, 8);
      sr.getCell(2).value = `${secLabel[sec]} 소계 (평균 달성률)`;
      const first = monRowOf.get(kids[0].id);
      F(sr.getCell(9), `IFERROR(AVERAGE($I$${first}:$I$${lastR}),0)`, kids.reduce((a, k) => a + (k.rate || 0), 0) / kids.length);
      sr.getCell(9).numFmt = '0.0%';
      styleBody(sr, 2, 22, { fill: GRAY, bold: true });
    }
  }
}

const fmt = (v) => { v = v || 0; return Number.isInteger(v) ? v.toLocaleString('ko-KR') : Number(v.toFixed(2)).toLocaleString('ko-KR'); };

function writeCompareSheet(wb, cmp, state) {
  const ws = wb.addWorksheet('※전주 대비 비교');
  [3, 14, 10, 36, 16, 16, 16, 16, 14, 10, 10, 10, 10, 10].forEach((w, i) => { ws.getColumn(i + 1).width = w; });
  ws.mergeCells('B1:N1');
  ws.getCell('B1').value = `전주 대비 현황 비교 (기존 회의자료 양식에 없는 참고용 시트) · 전주 자료: ${state.prev.fileName || ''}`;
  ws.getCell('B1').font = { bold: true, size: 14, color: { argb: NAVY } };
  const h = ws.getRow(3);
  ['사업', '과제번호', '사업명 / 업무명', '전주 편성예산', '금주 편성예산', '전주 집행액', '금주 집행액', '집행액 증감', '증감률', '전주 집행률', '금주 집행률', '집행률 증감(%p)', '구분']
    .forEach((t, i) => { h.getCell(i + 2).value = t; });
  styleHeader(h, 2, 14);
  let r = 4;
  for (const n of cmp.nat) {
    const row = ws.getRow(r);
    const dir = n.isNew ? '신규' : n.diffSpent > 0 ? '증가' : n.diffSpent < 0 ? '감소' : '변동 없음';
    [NATIONAL_KINDS[n.kind].tab, n.code, `${n.name.replace(/\n\s*/g, ' ')}\n${n.title}`, n.prevBudget, n.budget, n.prevSpent, n.spent, n.diffSpent, n.diffSpentPct, n.prevRate, n.currRate, n.diffRate === null ? null : n.diffRate * 100, dir]
      .forEach((v, i) => { row.getCell(i + 2).value = v; });
    [5, 6, 7, 8, 9].forEach((c) => { row.getCell(c).numFmt = '#,##0'; });
    row.getCell(10).numFmt = '0.0%'; row.getCell(11).numFmt = '0.0%'; row.getCell(12).numFmt = '0.0%'; row.getCell(13).numFmt = '+0.0;-0.0;0.0';
    styleBody(row, 2, 14, { left: [4] });
    if (dir === '증가') row.getCell(14).font = { color: { argb: 'FF1F4E9E' }, bold: true };
    if (dir === '감소') row.getCell(14).font = { color: { argb: 'FFC00000' }, bold: true };
    row.height = 32; r++;
  }
  for (const p of cmp.removedNat) {
    const row = ws.getRow(r);
    [NATIONAL_KINDS[p.kind].tab, p.code, `${p.name.replace(/\n\s*/g, ' ')}\n${p.title}`, p.budget, null, p.spent, null, null, null, null, null, null, '금주 PDF에 없음']
      .forEach((v, i) => { row.getCell(i + 2).value = v; });
    styleBody(row, 2, 14, { left: [4] }); r++;
  }
  r += 1;
  ws.getCell(r, 2).value = '일반 업무 변동'; ws.getCell(r, 2).font = { bold: true, color: { argb: NAVY } }; r++;
  const g = ws.getRow(r); ['구분', '파트', '업무명', '내용'].forEach((t, i) => { g.getCell(i + 2).value = t; }); styleHeader(g, 2, 5); r++;
  const addG = (a, b, c, d) => { const row = ws.getRow(r); [a, b, c, d].forEach((v, i) => { row.getCell(i + 2).value = v; }); styleBody(row, 2, 5, { left: [4, 5] }); r++; };
  cmp.generalNew.forEach((x) => addG('금주 추가', x.part, x.title, `${x.gubun} 업무`));
  cmp.generalChanged.forEach((x) => addG('구분 변경', x.curr.part, x.curr.title, `${x.prev.gubun} → ${x.curr.gubun}`));
  cmp.generalRemoved.forEach((x) => addG('금주 없음', x.part, x.title, '전주에만 있음(완료 또는 제외)'));
}
