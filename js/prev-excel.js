/**
 * 전주 회의자료 엑셀(.xlsx) 읽기
 * ------------------------------------------------------------
 * 기존 담당자 작성 엑셀과, 이 사이트에서 내보낸 엑셀을 모두 읽습니다.
 * PDF에 없는 값(담당·운영방법·진행상태·사업명·성과지표 목표·월별 실적)을 이어받고,
 * 전주 대비 비교의 기준값으로 씁니다. 파일은 브라우저 메모리에서만 읽습니다.
 */
import { summarize } from './model.js?v=20261218c';

const findSheet = (wb, key) => wb.worksheets.find((ws) => ws.name.replace(/\s/g, '').includes(key.replace(/\s/g, '')));

/** 셀 값(수식이면 계산 결과)을 꺼냅니다 */
export function cellVal(cell) {
  let v = cell ? cell.value : null;
  if (v && typeof v === 'object') {
    if (v instanceof Date) return v;
    if ('result' in v) v = v.result;
    else if (v.richText) v = v.richText.map((t) => t.text).join('');
    else if ('text' in v) v = v.text;
    else if ('formula' in v || 'sharedFormula' in v) v = null;
    if (v && typeof v === 'object' && 'error' in v) v = null;
  }
  return v === undefined ? null : v;
}
const str = (c) => { const v = cellVal(c); return v === null ? '' : String(v).trim(); };
const num = (c) => { const v = cellVal(c); if (v === null || v === '') return null; const n = Number(String(v).replace(/[,\s]/g, '')); return Number.isFinite(n) ? n : null; };
const formulaOf = (c) => (c && c.formula) || (c && c.value && c.value.formula) || '';

function kindFromSheetName(name) {
  if (/KOICA/i.test(name)) return 'koica';
  if (/대학혁신/.test(name)) return 'innov';
  if (/글로컬/.test(name)) return 'glocal';
  if (/앵커/.test(name)) return 'anchor';
  return null;
}

/**
 * @param {object} wb ExcelJS.Workbook (load 완료 상태)
 * @returns {object} prev
 */
export function readPrevWorkbook(wb, fileName = '') {
  const warnings = [];
  const link = findSheet(wb, '연동 보조');
  const weekly = findSheet(wb, '교학팀 주간업무');
  if (!link && !weekly) throw new Error('주간회의 자료 양식이 아닙니다. "①교학팀 주간업무" 또는 "⑨연동 보조" 시트를 찾지 못했습니다.');

  const settings = {};
  if (link) {
    settings.week = str(link.getCell('N2'));
    settings.datetime = str(link.getCell('N3'));
    settings.place = str(link.getCell('N4'));
  }

  // ① 일반 업무
  const general = [];
  if (weekly) {
    let empty = 0;
    for (let r = 5; r <= Math.max(weekly.rowCount, 5) && empty < 5; r++) {
      const row = weekly.getRow(r);
      const title = str(row.getCell(6));
      const gubun = str(row.getCell(4));
      if (!title && !gubun) { empty++; continue; }
      empty = 0;
      general.push({
        row: r, part: str(row.getCell(2)).replace(/\n/g, ''), owner: str(row.getCell(3)),
        gubun, target: str(row.getCell(5)), title: title.replace(/\s*\n\s*/g, ' '), detail: str(row.getCell(7)),
      });
    }
  }

  // ⑨ 국책 원본 → 과제번호별
  const national = {};
  let externalRefs = false;
  if (link) {
    // ⑥⑦ 시트의 과제번호(D열)는 ⑨ 행을 수식으로 참조 → ⑨행 번호 → 과제번호 표
    const codeByLinkRow = {};
    for (const ws of wb.worksheets) {
      const kind = kindFromSheetName(ws.name);
      if (!kind || ws === link) continue;
      ws.eachRow((row) => {
        let linkRow = null;
        row.eachCell((c) => {
          const m = /연동 보조[^!]*'?!\$?[A-Z]+\$?(\d+)/.exec(formulaOf(c));
          if (m && !linkRow) linkRow = Number(m[1]);
        });
        if (linkRow) {
          const codeCell = str(row.getCell(4));
          if (/^[A-Z]?\d/.test(codeCell)) codeByLinkRow[linkRow] = codeCell.toUpperCase();
        }
      });
    }
    let empty = 0;
    for (let r = 5; r <= Math.max(link.rowCount, 5) && empty < 5; r++) {
      const row = link.getRow(r);
      const sheetName = str(row.getCell(2));
      const name = str(row.getCell(4));
      if (!sheetName && !name) { empty++; continue; }
      empty = 0;
      const kind = kindFromSheetName(sheetName);
      if (!kind) continue;
      let code = str(row.getCell(15)).toUpperCase(); // 이 사이트가 내보낸 파일: O열 과제번호
      if (!code) {
        if (kind === 'koica') code = 'KOICA';
        else if (kind === 'anchor') code = ((/A2-\d+/i.exec(name) || [])[0] || '').toUpperCase();
        else code = codeByLinkRow[r] || '';
      }
      if (!code) { warnings.push(`전주 엑셀 ⑨ ${r}행(${name.replace(/\n/g, ' ')})의 과제번호를 찾지 못했습니다.`); continue; }
      const g = formulaOf(row.getCell(7));
      if (/\[\d+\]/.test(g)) externalRefs = true;
      const indicatorIds = [];
      const re = /(\[\d+\])?'?③성과지표 종합'?!\$?K\$?(\d+)/g;
      let m;
      while ((m = re.exec(g))) if (!m[1]) indicatorIds.push(`ind${m[2]}`);
      national[code] = {
        code, kind, name, title: str(row.getCell(5)).replace(/\s*\n\s*/g, ' '), detail: str(row.getCell(6)),
        owner: str(row.getCell(8)), method: str(row.getCell(9)),
        budget: num(row.getCell(10)), spent: num(row.getCell(11)), status: str(row.getCell(12)),
        indicatorIds,
      };
    }
  }

  // ③ 성과지표 + ④ 월별 실적
  const indicators = [];
  const ind = findSheet(wb, '성과지표 종합');
  const monthly = findSheet(wb, '월별 실적');
  if (ind) {
    let section = null;
    let lastIndex = null;
    for (let r = 1; r <= ind.rowCount; r++) {
      const row = ind.getRow(r);
      const b = str(row.getCell(2));
      if (/^▷/.test(b)) {
        section = /대학혁신/.test(b) ? 'innov' : /글로컬/.test(b) ? 'glocal' : /앵커/.test(b) ? 'anchor' : null;
        lastIndex = null; continue;
      }
      if (!section) continue;
      if (/^◈/.test(b)) { lastIndex = null; continue; }
      const c = str(row.getCell(3));
      if (!c || /^(성과지표|세부지표)$/.test(c)) continue;
      const q = str(row.getCell(17)) || '지표';
      const item = {
        id: `ind${r}`, section, type: q === '지수' ? '지수' : '지표',
        group: b, name: q === '지수' ? b : c, formulaDesc: q === '지수' ? c : '',
        unit: str(row.getCell(6)), target: num(row.getCell(5)),
        weight: num(row.getCell(10)), factor: num(row.getCell(15)) ?? 1,
        links: str(row.getCell(9)), parent: null, agg: '최종월', months: Array(12).fill(null),
      };
      if (item.type === '지수') lastIndex = item.id;
      else if (section === 'anchor' && lastIndex) item.parent = lastIndex;
      const mLink = /월별 실적'?!\$?H\$?(\d+)/.exec(formulaOf(row.getCell(4)));
      if (mLink && monthly) {
        const mr = monthly.getRow(Number(mLink[1]));
        item.agg = str(mr.getCell(6)) || '최종월';
        item.months = Array.from({ length: 12 }, (_, i) => num(mr.getCell(10 + i)));
      } else if (item.type !== '지수') {
        const d = num(row.getCell(4));
        if (d !== null) { item.months[item.months.length - 1] = d; item.agg = '최종월'; }
      }
      indicators.push(item);
    }
    // 대학혁신·글로컬 B열(사업명)이 병합돼 비어 있으면 위 행 값 사용
    let lastGroup = '';
    for (const it of indicators) { if (it.section !== 'anchor') { if (it.group) lastGroup = it.group; else it.group = lastGroup; } }
  }

  const prevNationalList = Object.values(national);
  return {
    fileName, settings, general, national, indicators, externalRefs, warnings,
    summary: summarize(prevNationalList.map((n) => ({ ...n }))).total,
  };
}
