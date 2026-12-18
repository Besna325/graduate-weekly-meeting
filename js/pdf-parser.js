/**
 * 종합정보시스템 "주간업무" PDF 파서
 * ------------------------------------------------------------
 * PDF.js로 글자와 좌표를 읽어 줄을 다시 만들고, 업무 단위로 묶습니다.
 * 이 PDF는 글자가 한 자씩 따로 배치되어 있어서 글자 사이 간격으로 띄어쓰기를 복원합니다.
 * 브라우저 안에서만 동작하며 외부로 아무것도 보내지 않습니다.
 */
import { PDF_LAYOUT } from './config.js?v=20261218c';

const DATE_RE = /^\d{4}\.\d{1,2}\.\d{1,2}\.?$/;
const SUB_RE = /^([가-힣]\.|\d+\)|[①-⑳]|※|\*)/;

/** 페이지의 글자들을 줄 단위로 묶고, 열(구분/내용/날짜)별 텍스트를 만듭니다. */
export function buildLines(textItems, layout = PDF_LAYOUT) {
  const chars = textItems
    .filter((i) => i.str && i.str.trim() !== '')
    .map((i) => ({
      s: i.str,
      x: i.transform[4],
      y: i.transform[5],
      w: i.width,
      fs: Math.hypot(i.transform[2], i.transform[3]) || 10,
    }));
  chars.sort((a, b) => b.y - a.y || a.x - b.x);
  const lines = [];
  for (const c of chars) {
    let line = lines.find((l) => Math.abs(l.y - c.y) < layout.lineTolerance);
    if (!line) { line = { y: c.y, chars: [] }; lines.push(line); }
    line.chars.push(c);
  }
  lines.sort((a, b) => b.y - a.y);
  for (const l of lines) {
    l.chars.sort((a, b) => a.x - b.x);
    const cols = { gubun: [], content: [], date: [] };
    for (const c of l.chars) {
      if (c.x < layout.gubunMaxX) cols.gubun.push(c);
      else if (c.x >= layout.dateMinX) cols.date.push(c);
      else cols.content.push(c);
    }
    l.gubun = joinChars(cols.gubun, layout);
    l.content = joinChars(cols.content, layout);
    l.dateText = joinChars(cols.date, layout);
    l.dates = l.dateText.split(/\s+/).filter((t) => DATE_RE.test(t));
    l.all = joinChars(l.chars, layout);
    l.x0 = l.chars[0].x;
    l.fs = Math.max(...l.chars.map((c) => c.fs));
  }
  return lines;
}

function joinChars(chars, layout) {
  let out = '';
  let prev = null;
  for (const c of chars) {
    if (prev) {
      const gap = c.x - (prev.x + prev.w);
      if (gap > prev.fs * layout.spaceRatio) out += ' ';
    }
    out += c.s;
    prev = c;
  }
  return out.replace(/\s+/g, ' ').trim();
}

/** 줄바꿈으로 끊긴 두 줄을 잇습니다. 다음 줄 첫 단어가 한 글자면 단어 중간 줄바꿈으로 보고 붙입니다. */
export function joinWrapped(a, b) {
  const firstWord = b.split(' ')[0];
  const glue = /^[가-힣]$/.test(firstWord) && /[가-힣]$/.test(a) ? '' : ' ';
  return { text: (a + glue + b).trim(), glued: glue === '' };
}

/**
 * PDF 문서 전체를 파싱합니다.
 * @param {object} pdfDoc PDF.js PDFDocumentProxy
 * @param {object} meta { fileId, fileName }
 * @param {function} onProgress (page, total) => void
 */
export async function parsePdfDocument(pdfDoc, meta, onProgress = () => {}) {
  const items = [];
  const warnings = [];
  let current = null;
  let titleOpen = false;

  for (let p = 1; p <= pdfDoc.numPages; p++) {
    const page = await pdfDoc.getPage(p);
    const tc = await page.getTextContent();
    const lines = buildLines(tc.items);
    onProgress(p, pdfDoc.numPages);

    // 머리글: "보고일/예정일" 줄까지, 바닥글: 쪽번호 줄 근처
    const headerLine = lines.find((l) => /보고일/.test(l.all.replace(/\s/g, '')) || /예정일/.test(l.all.replace(/\s/g, '')));
    const headerY = headerLine ? headerLine.y : Infinity;
    const pageNoLine = lines.find((l) => /(^|\s)\d+\/\d+(\s|$)/.test(l.all) && l.y < 80);
    const footerY = pageNoLine ? pageNoLine.y + 12 : -Infinity;
    if (!headerLine) warnings.push({ level: 'warn', page: p, msg: `${p}쪽: 표 머리글(구분·업무 내용·보고일)을 찾지 못했습니다. 양식이 바뀌었는지 확인하세요.` });

    for (const l of lines) {
      if (l.y >= headerY - 1 || l.y <= footerY) continue;
      const startMatch = /(신규|진행|완료|보고)/.exec(l.gubun);
      const numMatch = /^(\d+)\s*\.\s*(.*)$/.exec(l.content);
      if (startMatch && numMatch) {
        current = {
          fileId: meta.fileId,
          fileName: meta.fileName,
          gubun: startMatch[1],
          num: Number(numMatch[1]),
          headLine: numMatch[2],
          mid: l.dates[0] || '',
          due: l.dates[1] || '',
          lines: [],
          glued: 0,
          spans: [{ page: p, yTop: l.y + l.fs, yBottom: l.y - 2 }],
          pdfText: [l.all],
        };
        items.push(current);
        titleOpen = true;
        continue;
      }
      if (!l.content) continue; // "업무" 같은 구분 열 단독 줄
      if (!current) {
        warnings.push({ level: 'warn', page: p, msg: `${p}쪽: 업무 번호 앞에 있는 줄을 인식하지 못했습니다: "${l.content.slice(0, 40)}"` });
        continue;
      }
      // 쪽이 넘어가면 범위 추가
      let span = current.spans[current.spans.length - 1];
      if (span.page !== p) { span = { page: p, yTop: l.y + l.fs, yBottom: l.y - 2 }; current.spans.push(span); }
      span.yBottom = Math.min(span.yBottom, l.y - 2);
      current.pdfText.push(l.all);
      if (l.dates.length && !current.mid) { current.mid = l.dates[0]; current.due = l.dates[1] || ''; }

      const text = l.content;
      if (/^-\s*/.test(text)) {
        titleOpen = false;
        current.lines.push({ kind: 'bullet', text: text.replace(/^-\s*/, '') });
      } else if (SUB_RE.test(text)) {
        titleOpen = false;
        current.lines.push({ kind: /^(※|\*)/.test(text) ? 'note' : 'sub', text });
      } else if (titleOpen) {
        const j = joinWrapped(current.headLine, text);
        current.headLine = j.text;
        if (j.glued) current.glued++;
        current.titleWrapped = true;
      } else if (current.lines.length) {
        const last = current.lines[current.lines.length - 1];
        const j = joinWrapped(last.text, text);
        last.text = j.text;
        if (j.glued) current.glued++;
        last.wrapped = true;
      } else {
        current.lines.push({ kind: 'text', text });
      }
    }
  }

  for (const it of items) Object.assign(it, splitHead(it.headLine));
  return { items, warnings, numPages: pdfDoc.numPages };
}

/** "[대상/분류] 업무명" 분리 */
export function splitHead(head) {
  const m = /^\[([^\]]*)\]\s*(.*)$/.exec(head.trim());
  if (!m) return { bracket: '', title: head.trim(), bracketMissing: true };
  return { bracket: m[1].trim(), title: m[2].trim(), bracketMissing: false };
}
