/**
 * 데이터 모델: PDF 업무 → 회의자료 행 변환, 계산, 검증, 전주 비교
 * DOM에 의존하지 않는 순수 함수만 둡니다(테스트하기 쉽도록).
 */
import {
  PART_ORDER, PART_RULES, TARGET_MAP, NATIONAL_KINDS, NATIONAL_ORDER, NATIONAL_GROUPS,
} from './config.js';

let uidSeq = 0;
export const newUid = (p = 'r') => `${p}${++uidSeq}`;

/* ---------------- 서식 변환 ---------------- */

/** 금액 문자열 → 숫자 */
export const toNumber = (s) => {
  if (s === null || s === undefined || s === '') return null;
  if (typeof s === 'number') return s;
  const n = Number(String(s).replace(/[,\s원]/g, ''));
  return Number.isFinite(n) ? n : null;
};

const BUDGET_RE = /([\d,]+)\s*원\s*\/\s*([\d,]+)\s*원\s*\(\s*([\d.]+)\s*%\s*\)/;
const NATIONAL_BUDGET_LINE = /사업예산\s*\/\s*집행금액/;

/** PDF 세부 줄 → 엑셀 상세 내용 문구. "- " → "• ", 항목 사이 빈 줄, 하위 항목은 들여쓰기 */
export function formatDetail(lines) {
  const out = [];
  for (const l of lines) {
    if (l.kind === 'bullet') {
      if (out.length) out.push('');
      out.push(`• ${l.text}`);
    } else if (l.kind === 'sub') {
      out.push(`    ${l.text}`);
    } else if (l.kind === 'note') {
      out.push(`      ${l.text}`);
    } else {
      out.push(l.text);
    }
  }
  return out.join('\n');
}

/* ---------------- 분류 ---------------- */

export function detectNationalKind(bracket) {
  for (const k of NATIONAL_ORDER) if (NATIONAL_KINDS[k].detect.test(bracket)) return k;
  return null;
}

/** "[대학혁신/113. Triangle 연구 활성화]" → { code:'113', name:'Triangle 연구 활성화' } */
export function parseNationalBracket(kind, bracket) {
  if (kind === 'koica') {
    return { code: 'KOICA', name: `[KOICA] ${bracket.replace(/^KOICA\s*/i, '').trim()}` };
  }
  const after = bracket.split('/').slice(1).join('/').trim();
  const m = /^([A-Z]?\d[\dA-Z-]*)\s*\.\s*(.*)$/i.exec(after);
  if (!m) return { code: '', name: after };
  return { code: m[1].toUpperCase(), name: m[2].trim() };
}

export function groupOf(kind, code) {
  const g = (NATIONAL_GROUPS[kind] || []).find((x) => x.codes.includes(code));
  return g ? g.name : '▷ 그룹 미지정 (확인 필요)';
}

function mapPart(category, title) {
  for (const [re, part] of PART_RULES) if (category && re.test(category)) return part;
  for (const [re, part] of PART_RULES) if (re.test(title)) return part;
  return '';
}

/**
 * 파싱된 PDF 업무 목록 → { general, national, issues }
 * 여러 파일이 들어와도 같은 업무(구분+번호+업무명)는 중복으로 표시하고 처음 것만 사용합니다.
 */
export function buildRows(parsedItems) {
  const general = [];
  const national = [];
  const issues = [];
  const seen = new Map();

  for (const it of parsedItems) {
    const key = `${it.gubun}|${it.bracket}|${it.title}`.replace(/\s/g, '');
    const src = { fileId: it.fileId, fileName: it.fileName, spans: it.spans, pdfText: it.pdfText };
    const label = `${it.gubun} ${it.num}. ${it.title}`;
    if (seen.has(key)) {
      issues.push({ level: 'warn', type: 'dup', msg: `중복 업무 제외: "${label}" (${it.fileName} ${it.spans[0].page}쪽). 처음 나온 것만 사용합니다.`, src });
      continue;
    }
    seen.set(key, true);

    const flags = [];
    if (it.bracketMissing) flags.push('업무명 앞 [대상/분류]를 찾지 못함');
    if (it.glued) flags.push('줄바꿈된 단어를 붙여 읽음(띄어쓰기 확인)');
    if (!it.mid || !it.due) flags.push('중간보고일/완료예정일 일부 미인식');

    const kind = detectNationalKind(it.bracket);
    if (kind) {
      const { code, name } = parseNationalBracket(kind, it.bracket);
      const budgetLine = it.lines.find((l) => NATIONAL_BUDGET_LINE.test(l.text));
      const bm = budgetLine ? BUDGET_RE.exec(budgetLine.text) : null;
      if (!code) flags.push('과제번호를 찾지 못함');
      if (!bm) flags.push('사업예산/집행금액 줄을 찾지 못함');
      national.push({
        uid: newUid('n'), key, kind, code, name, title: it.title,
        detail: formatDetail(it.lines.filter((l) => l !== budgetLine)),
        budget: bm ? toNumber(bm[1]) : null,
        spent: bm ? toNumber(bm[2]) : null,
        statedRate: bm ? Number(bm[3]) : null,
        owner: '', method: '', status: '',
        group: groupOf(kind, code),
        gubun: it.gubun, num: it.num, mid: it.mid, due: it.due,
        src, flags, carried: {},
      });
    } else {
      const [tgt, cat] = it.bracket.split('/').map((s) => (s || '').trim());
      const target = TARGET_MAP[tgt] || tgt || '';
      const part = mapPart(cat, it.title);
      if (!TARGET_MAP[tgt]) flags.push(`대상 표기 "${tgt}"를 변환표에서 찾지 못함`);
      if (!part) flags.push('파트를 자동 분류하지 못함');
      const bm = it.lines.map((l) => BUDGET_RE.exec(l.text)).find(Boolean);
      general.push({
        uid: newUid('g'), key, gubun: it.gubun, num: it.num, target, category: cat || '',
        part, owner: '', title: it.title, detail: formatDetail(it.lines),
        mid: it.mid, due: it.due, src, flags, carried: {},
        inlineBudget: bm ? { budget: toNumber(bm[1]), spent: toNumber(bm[2]), stated: Number(bm[3]) } : null,
      });
    }
  }
  return { general, national, issues };
}

/** ① 시트 정렬: 파트 순서 → 신규 먼저 → PDF 번호 */
export function sortGeneral(rows) {
  const idx = (p) => { const i = PART_ORDER.indexOf(p); return i < 0 ? 999 : i; };
  return [...rows].sort((a, b) => idx(a.part) - idx(b.part)
    || (a.gubun === b.gubun ? 0 : a.gubun === '신규' ? -1 : 1)
    || a.num - b.num);
}

/** 국책 정렬: 종류 → 그룹 순서 → 과제번호 */
export function sortNational(rows) {
  const gi = (r) => {
    const gs = NATIONAL_GROUPS[r.kind] || [];
    const i = gs.findIndex((g) => g.name === r.group);
    return i < 0 ? 999 : i;
  };
  return [...rows].sort((a, b) => NATIONAL_ORDER.indexOf(a.kind) - NATIONAL_ORDER.indexOf(b.kind)
    || gi(a) - gi(b) || String(a.code).localeCompare(String(b.code), 'ko', { numeric: true }));
}

/* ---------------- 계산 ---------------- */

export const rate = (spent, budget) => (!budget ? 0 : (spent || 0) / budget);

export function summarize(national) {
  const byKind = {};
  for (const k of NATIONAL_ORDER) byKind[k] = { count: 0, budget: 0, spent: 0 };
  for (const r of national) {
    const s = byKind[r.kind];
    s.count++;
    s.budget += r.budget || 0;
    s.spent += r.spent || 0;
  }
  const total = { count: 0, budget: 0, spent: 0 };
  for (const k of NATIONAL_ORDER) {
    byKind[k].rate = rate(byKind[k].spent, byKind[k].budget);
    total.count += byKind[k].count; total.budget += byKind[k].budget; total.spent += byKind[k].spent;
  }
  total.rate = rate(total.spent, total.budget);
  return { byKind, total };
}

export function generalCounts(general) {
  return {
    total: general.length,
    new: general.filter((r) => r.gubun === '신규').length,
    ongoing: general.filter((r) => r.gubun === '진행').length,
  };
}

/* ---------------- 성과지표 ---------------- */

/** 월별 값 → 누적 실적 (집계방식: 합계/평균/최종월) */
export function cumulative(months, agg) {
  const vals = months.filter((v) => v !== null && v !== '' && v !== undefined).map(Number).filter(Number.isFinite);
  if (!vals.length) return 0;
  if (agg === '합계') return vals.reduce((a, b) => a + b, 0);
  if (agg === '평균') return vals.reduce((a, b) => a + b, 0) / vals.length;
  for (let i = months.length - 1; i >= 0; i--) {
    const v = months[i];
    if (v !== null && v !== '' && v !== undefined && Number.isFinite(Number(v))) return Number(v);
  }
  return 0;
}

export function indicatorStatus(actual, target) {
  const r = !target ? 1 : actual / target;
  if (r > 1) return '초과달성';
  if (r >= 1) return '달성';
  if (actual > 0) return '진행중';
  return '착수전';
}

/** 지표 목록에 실적·달성률·상태를 계산해 붙입니다. 지수 행은 하위 지표의 가중합. */
export function computeIndicators(indicators, national = []) {
  for (const ind of indicators) {
    if (ind.type === '지수') continue;
    ind.actual = cumulative(ind.months || [], ind.agg);
    ind.rate = !ind.target ? 1 : ind.actual / ind.target;
    ind.monthlyState = indicatorStatus(ind.actual, ind.target);
    ind.state = ind.monthlyState;
    // 기존 엑셀 규칙: 대학혁신·글로컬 지표는 실적이 0이면 "사업 진행상태"를 표시
    if (ind.section !== 'anchor' && ind.state === '착수전') {
      const proj = national.find((n) => (n.indicatorIds || []).includes(ind.id));
      if (proj && proj.status) ind.state = proj.status;
    }
  }
  for (const ind of indicators) {
    if (ind.type !== '지수') continue;
    const kids = indicators.filter((k) => k.parent === ind.id);
    ind.actual = kids.reduce((s, k) => s + (k.actual || 0) * (k.weight || 0) * (k.factor ?? 1), 0);
    ind.target = kids.reduce((s, k) => s + (k.target || 0) * (k.weight || 0), 0);
    ind.rate = !ind.target ? 1 : ind.actual / ind.target;
    ind.state = indicatorStatus(ind.actual, ind.target);
  }
  return indicators;
}

const fmtNum = (v) => (Number.isInteger(v) ? v.toLocaleString('ko-KR') : Number(v.toFixed(2)).toLocaleString('ko-KR'));

/** 사업 상세 내용 아래 붙는 "성과지표 (실적 / 목표, 달성률)" 문구 (엑셀 K열 수식과 같은 형식) */
export function indicatorText(project, indicators) {
  const ids = project.indicatorIds || [];
  const list = ids.map((id) => indicators.find((i) => i.id === id)).filter(Boolean);
  if (!list.length) return '';
  return '· 성과지표 (실적 / 목표, 달성률)' + list.map((i) => `\n   - ${i.name}: ${fmtNum(i.actual || 0)}${i.unit} / ${fmtNum(i.target || 0)}${i.unit} (${((i.rate || 0) * 100).toFixed(1)}%) ${i.state}`).join('');
}

export function indicatorSummary(indicators) {
  const out = {};
  for (const sec of ['innov', 'glocal', 'anchor']) {
    const list = indicators.filter((i) => i.section === sec && i.type !== '지수');
    const counted = list.filter((i) => i.target !== null && i.target !== undefined);
    out[sec] = {
      count: list.length,
      achieved: list.filter((i) => i.state === '달성' || i.state === '초과달성').length,
      ongoing: list.filter((i) => i.state === '진행중').length,
      notStarted: list.filter((i) => i.state === '착수전').length,
      avgRate: counted.length ? counted.reduce((s, i) => s + (i.rate || 0), 0) / counted.length : 0,
    };
  }
  return out;
}

/* ---------------- 전주 자료 매칭 ---------------- */

const norm = (s) => String(s || '').replace(/[\s「」『』"'·.,()\[\]]/g, '').toLowerCase();

function bigramDice(a, b) {
  a = norm(a); b = norm(b);
  if (!a || !b) return 0;
  if (a === b) return 1;
  const grams = (s) => { const m = new Map(); for (let i = 0; i < s.length - 1; i++) { const g = s.slice(i, i + 2); m.set(g, (m.get(g) || 0) + 1); } return m; };
  const A = grams(a); const B = grams(b);
  let inter = 0;
  for (const [g, n] of A) inter += Math.min(n, B.get(g) || 0);
  return (2 * inter) / (Math.max(a.length - 1, 1) + Math.max(b.length - 1, 1));
}

/** 전주 ① 행과 금주 업무를 업무명·대상으로 짝지음 */
export function matchGeneral(curr, prevRows) {
  const used = new Set();
  const pairs = [];
  for (const c of curr) {
    let best = null; let bestScore = 0;
    prevRows.forEach((p, i) => {
      if (used.has(i)) return;
      let s = bigramDice(c.title, p.title);
      if (p.target && c.target && p.target === c.target) s += 0.05;
      if (s > bestScore) { bestScore = s; best = i; }
    });
    if (best !== null && bestScore >= 0.55) { used.add(best); pairs.push({ curr: c, prev: prevRows[best], score: bestScore }); } else pairs.push({ curr: c, prev: null, score: 0 });
  }
  // 전주에 대상별로 나눠 적은 행(예: 일반/미래 두 행)은 같은 업무명이 이미 짝지어졌으면 "없어짐"으로 보지 않음
  const matchedTitles = new Set([...used].map((i) => norm(prevRows[i].title)));
  const removed = prevRows.filter((p, i) => !used.has(i) && !matchedTitles.has(norm(p.title)));
  return { pairs, removed };
}

/** 전주 값 이어받기: 담당(①), 담당·운영방법·진행상태·사업명·성과지표 연결(국책) */
export function carryOver(state) {
  const prev = state.prev;
  if (!prev) return;
  const { pairs } = matchGeneral(state.general, prev.general);
  for (const { curr, prev: p } of pairs) {
    curr.prevMatch = p ? p.title : null;
    if (!p) continue;
    if (!curr.owner && p.owner) { curr.owner = p.owner; curr.carried.owner = true; }
    if (p.part && p.part !== curr.part) { curr.partSuggested = curr.part; curr.part = p.part; curr.carried.part = true; }
  }
  for (const n of state.national) {
    const p = prev.national[n.code];
    n.prev = p || null;
    if (!p) continue;
    for (const f of ['owner', 'method', 'status']) if (!n[f] && p[f]) { n[f] = p[f]; n.carried[f] = true; }
    if (p.name) { n.pdfName = n.name; n.name = p.name; n.carried.name = true; }
    if (p.indicatorIds) n.indicatorIds = p.indicatorIds;
  }
}

/* ---------------- 검증 ---------------- */

export function validate(state) {
  const issues = [...(state.parseIssues || [])];
  const add = (level, msg, extra = {}) => issues.push({ level, msg, ...extra });

  if (!state.general.length && !state.national.length) return issues;

  // 번호 연속성: 신규 1..n, 진행 1..m 중 빠진 번호 → 누락 의심
  const all = [...state.general, ...state.national];
  for (const g of ['신규', '진행']) {
    const nums = all.filter((r) => r.gubun === g).map((r) => r.num).sort((a, b) => a - b);
    if (!nums.length) continue;
    const max = nums[nums.length - 1];
    const missing = [];
    for (let i = 1; i <= max; i++) if (!nums.includes(i)) missing.push(i);
    if (missing.length) add('error', `${g} 업무 번호 ${missing.join(', ')}번이 없습니다. PDF 일부가 빠졌거나 인식되지 않았을 수 있습니다.`);
  }

  for (const r of state.general) {
    const ref = { tab: 'general', uid: r.uid, src: r.src };
    for (const f of r.flags) add('warn', `[① ${r.title}] ${f}`, ref);
    if (!r.part) add('error', `[① ${r.title}] 파트가 비어 있습니다.`, ref);
    if (!r.owner) add('warn', `[① ${r.title}] 담당이 비어 있습니다(PDF에 없는 항목).`, ref);
    if (r.inlineBudget) checkRate(r.inlineBudget.spent, r.inlineBudget.budget, r.inlineBudget.stated, `[① ${r.title}]`, ref, add);
  }
  for (const r of state.national) {
    const ref = { tab: r.kind, uid: r.uid, src: r.src };
    const label = `[${NATIONAL_KINDS[r.kind].tab} ${r.code} ${r.title}]`;
    for (const f of r.flags) add(f.includes('찾지 못함') ? 'error' : 'warn', `${label} ${f}`, ref);
    if (r.budget === null) add('error', `${label} 편성예산이 비어 있습니다.`, ref);
    if (r.spent === null) add('error', `${label} 집행(예정)액이 비어 있습니다.`, ref);
    if (r.budget !== null && r.spent !== null) {
      checkRate(r.spent, r.budget, r.statedRate, label, ref, add);
      if (r.spent > r.budget) add('warn', `${label} 집행액이 편성예산보다 큽니다.`, ref);
    }
    if (r.group.includes('미지정')) add('warn', `${label} 시트 안 ▷ 그룹이 정해지지 않았습니다(설정 파일 NATIONAL_GROUPS).`, ref);
    for (const f of ['owner', 'method', 'status']) {
      if (!r[f]) add('warn', `${label} ${{ owner: '담당', method: '운영방법', status: '진행상태' }[f]}이(가) 비어 있습니다(PDF에 없는 항목).`, ref);
    }
  }
  // 과제번호 중복
  const codes = state.national.map((r) => r.code).filter(Boolean);
  for (const c of new Set(codes)) if (codes.filter((x) => x === c).length > 1) add('warn', `과제번호 ${c}가 두 번 이상 나옵니다.`);

  // 합계 검증: 사업별 합계의 합 = 전체 합계 (편집 후 불일치 방지용 교차 확인)
  const s = summarize(state.national);
  const sumB = Object.values(s.byKind).reduce((a, k) => a + k.budget, 0);
  const rowsB = state.national.reduce((a, r) => a + (r.budget || 0), 0);
  if (sumB !== rowsB) add('error', `편성예산 합계 불일치: 사업별 합 ${sumB.toLocaleString()}원, 행 합 ${rowsB.toLocaleString()}원`);

  if (state.prev && state.prev.externalRefs) add('info', '전주 엑셀의 성과지표 문구 일부가 다른 파일(외부 링크)을 참조하고 있어 연결하지 못했습니다. 해당 사업은 성과지표 문구가 빠질 수 있습니다.');
  if (!state.settings.week) add('warn', '회의 주차가 비어 있습니다.');
  if (!state.settings.date) add('warn', '회의 기준일이 비어 있습니다.');
  return issues;
}

function checkRate(spent, budget, stated, label, ref, add) {
  if (stated === null || stated === undefined || !budget) return;
  const calc = (spent / budget) * 100;
  const decimals = (String(stated).split('.')[1] || '').length;
  const f = 10 ** decimals;
  // PDF는 반올림 또는 버림으로 표기하므로 둘 중 하나와 맞으면 정상
  const ok = Math.abs(Math.round(calc * f) / f - stated) < 1e-9 || Math.abs(Math.floor(calc * f + 1e-9) / f - stated) < 1e-9;
  if (!ok) {
    add('warn', `${label} PDF 표기 집행률 ${stated}%와 계산값 ${calc.toFixed(2)}%가 다릅니다.`, ref);
  }
}

/* ---------------- 전주 대비 비교 ---------------- */

export function compareWithPrev(state) {
  if (!state.prev) return null;
  const nat = state.national.map((r) => {
    const p = state.prev.national[r.code];
    const prevRate = p ? rate(p.spent, p.budget) : null;
    const currRate = rate(r.spent, r.budget);
    return {
      kind: r.kind, code: r.code, name: r.name, title: r.title, prevTitle: p ? p.title : null,
      prevBudget: p ? p.budget : null, budget: r.budget,
      prevSpent: p ? p.spent : null, spent: r.spent,
      diffSpent: p ? (r.spent || 0) - (p.spent || 0) : null,
      diffSpentPct: p && p.spent ? ((r.spent || 0) - p.spent) / p.spent : null,
      prevRate, currRate, diffRate: p ? currRate - prevRate : null,
      isNew: !p,
    };
  });
  const currCodes = new Set(state.national.map((r) => r.code));
  const removedNat = Object.values(state.prev.national).filter((p) => !currCodes.has(p.code));
  const { pairs, removed } = matchGeneral(state.general, state.prev.general);
  const s = summarize(state.national);
  const ps = state.prev.summary;
  return {
    nat, removedNat,
    generalNew: pairs.filter((p) => !p.prev).map((p) => p.curr),
    generalChanged: pairs.filter((p) => p.prev && p.prev.gubun !== p.curr.gubun),
    generalRemoved: removed,
    totals: {
      prev: ps, curr: s.total,
    },
  };
}

export const trend = (d) => (d === null || d === undefined ? '' : d > 0 ? 'up' : d < 0 ? 'down' : 'same');
