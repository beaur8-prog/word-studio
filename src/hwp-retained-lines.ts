import { parseColumnLines, type ParagraphLines } from './hwp-column-lines';
import { parseFlowLine } from './hwp-flow-line';
import { parseFlowGrid } from './hwp-flow-grid';
import { hwpWrapFingerprint, normalizeHwpWrapText, parseHwpSourceWrap } from './hwp-text-advances';
import { lineOpportunities, sourceLineBoundaries } from './hwp-source-cell-lines';
import { applyHwpCellTerminal, hwpCellTerminalLayout, unwrapHwpCellPrefixes } from './hwp-cell-terminal';
import { matchesStoredWrap } from './hwp-text-advance-layout';
import { paragraphLineOffsets } from './paragraph-fragments';
import type { LayoutCheckpoint } from './editor-layout-task';

// Page splitting duplicates headings and partitions a table's rows. A
// position in the DOM is therefore not a stable index into FlowGrid.
// Use only an unambiguous text/line/width combination for each fragment.
function cellMeasures(table: HTMLTableElement) {
  const grid = parseFlowGrid(table.dataset.hwpFlowGrid);
  const values = grid?.[5].map((item) => item[0]) ?? parseColumnLines(table.dataset.hwpColumnLines)?.[2] ?? [];
  const measures = new Map<string, ParagraphLines | null>();
  for (const item of values) {
    const [key, tabs, lines] = item;
    const prev = measures.get(key);
    if (prev === null) continue;
    if (
      tabs.length ||
      lines.length < 2 ||
      lines.length > 80 ||
      (prev &&
        (prev[2].length !== lines.length ||
          prev[2].some((line, i) => line[0] !== lines[i][0] || line[7] !== lines[i][7] || line[3] !== lines[i][3])))
    ) {
      measures.set(key, null);
    } else measures.set(key, item);
  }
  return measures;
}

type Plan = {
  p: HTMLParagraphElement;
  cell: HTMLTableCellElement | null;
  body: HTMLElement;
  text: string;
  ends: number[];
  extra: boolean;
  terminal?: { advance: number; end: number; size: number; placement?: ReturnType<typeof hwpCellTerminalLayout> };
  content: DocumentFragment;
  previous: Node[];
  style: string;
  rects: [Element, DOMRect][];
};

const excluded =
  '[id],[data-docx-bookmark],[data-equation],[data-comment-ids],[data-docx-tab],' +
  '[data-note-reference],[data-document-field],[data-word-overlap],[data-flow-widget],[data-word-insertion],[data-word-deletion],' +
  ':not(span,strong,b,em,i,u)';

function prepare(
  p: HTMLParagraphElement,
  range: Range,
  grids: Map<string, ReturnType<typeof cellMeasures>>,
): Plan | undefined {
  const body = p.closest<HTMLElement>('.print-content');
  const cell = p.closest<HTMLTableCellElement>('td,th');
  if (
    !body ||
    p.matches('[data-print-paragraph-fragment],[data-print-soft-end],[data-word-paragraph-bottom-border]') ||
    p.closest('[data-document-textbox],[data-document-note],li') ||
    p.querySelector(excluded)
  )
    return;
  const text = p.textContent ?? '';
  if (text.length < 2 || text.length > 4000 || /[\u0000-\u001f\ufffc]/.test(text)) return;
  const key = hwpWrapFingerprint(text);
  // The HWP inline reader emits both ordinary and nonbreaking variants
  // of a fixed space. Both have one UTF-16 unit. Keep the live character
  // and verify the literal Word wrap separately if it is present.
  const nativeKey = hwpWrapFingerprint(text.replace(/[\u00a0\u2007]/g, ' '));
  const prior = parseHwpSourceWrap(p.dataset.hwpSourceWrap);
  if (prior && prior.fingerprint !== key) return;
  let frame: ParagraphLines | null | undefined, width: number | undefined;
  const table = cell?.closest('table');
  if (cell && table) {
    const code = table.dataset.hwpFlowGrid ?? table.dataset.hwpColumnLines;
    if (code) {
      let measures = grids.get(code);
      if (!measures) {
        measures = cellMeasures(table);
        grids.set(code, measures);
      }
      frame = measures.get(measures.has(key) ? key : nativeKey);
    }
    if (!frame && !(prior?.fixedCell || prior?.cellWidth || prior?.cellInk)) return;
  } else {
    const columns = parseColumnLines(p.dataset.hwpColumnLines);
    const flow = parseFlowLine(p.dataset.hwpFlowLine);
    frame = columns?.[2][0] ?? flow?.[7];
    width = columns ? columns[1] / 75 : flow ? flow[0] / 75 : undefined;
    if (!frame || (columns && !p.closest('[data-column-count]')) || (flow && p.closest('[data-column-count]'))) return;
  }
  if (
    frame &&
    ((frame[0] !== key && frame[0] !== nativeKey) ||
      frame[1].length ||
      frame[2].length < 2 ||
      frame[2].length > 80 ||
      frame[2].some((l) => l[0] >= text.length))
  )
    return;
  // HWP starts count literal UTF-16 units. The text in a painted Word
  // line can also contain hanging white space. Compare visible glyphs,
  // but always build the fragments out of the untouched literal text.
  const ends = frame
    ? [
        ...frame[2].slice(1).map((l) => normalizeHwpWrapText(text.slice(0, l[0])).length),
        normalizeHwpWrapText(text).length,
      ]
    : prior?.ends;
  if (
    !ends ||
    ends.length < 2 ||
    ends.at(-1) !== normalizeHwpWrapText(text).length ||
    !ends.every((end, i) => end > (ends[i - 1] ?? 0)) ||
    (prior && (prior.ends.length !== ends.length || ends.some((end, i) => end !== prior.ends[i])))
  )
    return;
  const offsets = paragraphLineOffsets(p);
  const difference = ends.length - offsets.length - 1;
  if (
    difference < 0 ||
    difference > 1 ||
    (difference && !cell) ||
    (!difference && offsets.every((at, i) => normalizeHwpWrapText(text.slice(0, at)).length === ends[i]))
  )
    return;
  const style = getComputedStyle(p),
    size = parseFloat(style.fontSize);
  const box = p.getBoundingClientRect();
  if (
    style.direction !== 'ltr' ||
    style.writingMode !== 'horizontal-tb' ||
    !(size > 0) ||
    !['left', 'start', 'justify', 'center'].includes(style.textAlign) ||
    p.getClientRects().length !== 1 ||
    (frame && Math.abs(size - frame[2][0][3] / 75) > 0.35)
  )
    return;
  const measure = box.width + (parseFloat(style.marginLeft) || 0) + (parseFloat(style.marginRight) || 0);
  if (cell) {
    const outer = (prior?.fixedCell ?? prior?.cellWidth ?? prior?.cellInk)?.outer;
    const source = prior?.fixedCell?.text ?? prior?.cellWidth?.text ?? prior?.cellInk?.textWidth;
    const column = (cell.getAttribute('colwidth') ?? '').split(',').reduce((s, v) => s + Number(v), 0);
    const actual = cell.getBoundingClientRect().width;
    if (
      !(column > 0) ||
      Math.abs(column - actual) > 2.5 ||
      (outer !== undefined && Math.abs(column - outer) > 0.51 * cell.colSpan + 0.1)
    )
      return;
    const indent = Math.min(0, parseFloat(style.textIndent) || 0);
    const natural = source ?? (frame && frame[2][0][7] / 75);
    if (!natural || Math.min(Math.abs(box.width - indent - natural), Math.abs(measure - natural)) > 3) return;
    if (style.transform !== 'none') {
      const m = new DOMMatrixReadOnly(style.transform);
      if (
        !(
          m.is2D &&
          m.a >= 0.75 &&
          m.a <= 1.25 &&
          m.d === 1 &&
          !m.b &&
          !m.c &&
          !m.e &&
          !m.f &&
          Math.abs(parseFloat(style.transformOrigin)) < 0.1 &&
          p.style.transform.startsWith('scaleX(')
        )
      )
        return;
    }
    if (difference && cell.querySelector('img,svg,table,[data-document-textbox]')) return;
  } else {
    const boxed = p.hasAttribute('data-paragraph-border-box');
    if (!width || Math.abs((boxed ? box.width : measure) - width) > 0.3 || style.transform !== 'none') return;
  }

  const advance = Number(p.dataset.hwpCellAdvance),
    end = Number(p.dataset.hwpCellEnd);
  const terminal = cell && p.dataset.hwpCellTerminal === 'true' ? { advance, end, size } : undefined;
  if (terminal && (!(advance > end && end > 0) || p.dataset.hwpCellContinuation)) return;
  const input = terminal ? (p.cloneNode(true) as HTMLParagraphElement) : p;
  if (terminal) unwrapHwpCellPrefixes(input);
  const boundaries = sourceLineBoundaries(input, ends.slice(0, -1));
  if (!boundaries) return;
  const content = lineOpportunities(input, boundaries, range);
  // A narrower fallback face may fit both source lines on one row.
  // Put a CSS line separator between them only on the disposable print
  // surface. The editor, copied text and Word document have no added BRs.
  for (const wbr of content.querySelectorAll('wbr')) {
    const gap = document.createElement('span');
    gap.className = 'hwp-print-line-end';
    wbr.replaceWith(gap);
  }
  const check: Element[] =
    cell && table
      ? [p, cell, cell.parentElement!, table]
      : [p, p.previousElementSibling, p.nextElementSibling].filter((node): node is Element => !!node);
  return {
    p,
    body,
    cell,
    text,
    ends,
    extra: !!difference,
    terminal,
    content,
    previous: [...p.childNodes],
    style: p.style.cssText,
    rects: check.map((el) => [el, el.getBoundingClientRect()]),
  };
}

function unchanged(plan: Plan, local: boolean) {
  const { p, extra, cell } = plan;
  const owner = cell ?? plan.body;
  const frame = owner.getBoundingClientRect();

  if (
    cell &&
    (cell.querySelector('table,img,svg,[data-document-textbox]') ||
      !Array.from(cell.children).every((v) => {
        const b = v.getBoundingClientRect();
        return b.top >= frame.top - 0.1 && b.bottom <= frame.bottom + 0.1;
      }))
  )
    return false;
  for (const [node, before] of plan.rects) {
    const now = node.getBoundingClientRect();
    if (now.width !== before.width || now.left !== before.left) return false;
    if (cell && node === p && (extra || now.height === before.height)) {
      if (now.top < frame.top - 0.1 || now.bottom > frame.bottom + 0.1) return false;
      continue;
    }
    if (local && (node.tagName === 'TABLE' || node === p.nextElementSibling || node === p.previousElementSibling))
      continue;
    if (now.height !== before.height || (!local && Math.abs(now.top - before.top) > 0.01)) return false;
  }
  return true;
}

function contained(plan: Plan, range: Range) {
  const { p, cell, body } = plan;
  const bounds = body.getBoundingClientRect(),
    area = cell?.getBoundingClientRect() ?? p.getBoundingClientRect();
  const left = Math.max(
    bounds.left,
    cell ? area.left : area.left + Math.min(0, parseFloat(getComputedStyle(p).textIndent) || 0),
  );
  const right = Math.min(bounds.right, area.right);
  const top = cell ? Math.max(bounds.top, area.top) : bounds.top,
    bottom = cell ? Math.min(bounds.bottom, area.bottom) : bounds.bottom;
  const walker = document.createTreeWalker(p, NodeFilter.SHOW_TEXT);
  while (walker.nextNode()) {
    const leaf = walker.currentNode as Text,
      text = leaf.data;
    if (!text.trim()) continue;
    range.setStart(leaf, text.length - text.trimStart().length);
    range.setEnd(leaf, text.trimEnd().length);
    for (const b of range.getClientRects()) {
      if (
        b.width > 0 &&
        b.height > 0 &&
        (b.left < left - 0.1 || b.right > right + 0.1 || b.top < top - 0.1 || b.bottom > bottom + 0.1)
      )
        return false;
    }
  }
  return true;
}

function rollback(plan: Plan) {
  plan.p.replaceChildren(...plan.previous);
  if (plan.terminal) plan.p.style.cssText = plan.style;
}
// Browser substitutes for Korean fonts can be a fraction of a pixel
// wider per character. Measure only the overrun at the end of the line, and
// bound any correction to the temporary print runs, never the model.
function fitLineWidths(plan: Plan, range: Range, fits: (() => void)[]) {
  const { p, body, cell, ends } = plan;
  const box = p.getBoundingClientRect(),
    paper = body.getBoundingClientRect(),
    style = getComputedStyle(p);
  if (!['start', 'left', 'justify'].includes(style.textAlign)) return;
  const scale = style.transform === 'none' ? 1 : new DOMMatrixReadOnly(style.transform).a;
  const right = Math.min(box.right, paper.right, cell?.getBoundingClientRect().right ?? Infinity);
  let i = 0;
  for (const line of p.children) {
    if (!(line instanceof HTMLSpanElement) || line.classList.contains('hwp-print-line-end')) continue;
    const length = ends[i] - (ends[i - 1] ?? 0);
    i++;
    if (length < 5 || line.getBoundingClientRect().right <= right + 0.05) continue;
    const leaves = new Set<HTMLElement>(),
      walker = document.createTreeWalker(line, NodeFilter.SHOW_TEXT);
    let over = 0;
    while (walker.nextNode()) {
      const node = walker.currentNode as Text;
      const end = node.data.trimEnd().length;
      if (!end) continue;
      range.setStart(node, 0);
      range.setEnd(node, end);
      over = Math.max(over, range.getBoundingClientRect().right - right);
      leaves.add(node.parentElement!);
    }
    if (over <= 0.05) continue;
    const correction = (over + 0.3) / (scale * (length - 1));
    const values = [...leaves].map((span) => {
      const css = getComputedStyle(span);
      return { span, em: parseFloat(css.fontSize), spacing: parseFloat(css.letterSpacing) || 0 };
    });
    if (values.every((v) => correction <= v.em * 0.05 && v.spacing - correction >= -v.em * 0.15)) {
      fits.push(() => {
        for (const v of values) v.span.style.letterSpacing = v.spacing - correction + 'px';
      });
    }
  }
}

function applyBatch(plans: Plan[], range: Range) {
  for (const plan of plans) plan.p.replaceChildren(plan.content);
  const fits: (() => void)[] = [];
  for (const q of plans) fitLineWidths(q, range, fits);
  for (const fit of fits) fit();
  for (const { p, terminal: t } of plans)
    if (t) t.placement = hwpCellTerminalLayout(p, t.size, t.advance, t.end, range);
  for (const { p, terminal: t } of plans)
    if (t?.placement)
      applyHwpCellTerminal(
        p,
        p.querySelector('.hwp-print-line-end')
          ? { node: p, offset: p.childNodes.length - 2, shift: t.placement.shift }
          : t.placement,
        t.advance,
        t.end,
        range,
      );
  const rejected = plans.filter(
    (q) =>
      (q.terminal && !q.terminal.placement) ||
      q.p.textContent !== q.text ||
      !unchanged(q, true) ||
      !matchesStoredWrap(q.p, q.text, q.ends) ||
      !contained(q, range),
  );
  const bad = new Set(rejected);
  rejected.forEach(rollback);
  // Undo a trial if it displaced any unrelated fragment. Batched reads
  // avoid laying out an entire long form after every little text change.
  const moved = plans.filter((q) => !bad.has(q) && !unchanged(q, false));
  for (const q of moved) {
    rollback(q);
    bad.add(q);
  }
  if (bad.size && plans.some((q) => !bad.has(q) && (!unchanged(q, false) || !contained(q, range))))
    for (const q of plans) if (!bad.has(q)) rollback(q);
}
export async function layoutRetainedHwpLines(root: HTMLElement, checkpoint?: LayoutCheckpoint) {
  const range = document.createRange();
  for (const body of root.querySelectorAll<HTMLElement>('.print-content')) {
    const plans: Plan[] = [],
      grids = new Map<string, ReturnType<typeof cellMeasures>>();
    const targets =
      'p[data-hwp-flow-line],p[data-hwp-column-lines],p[data-hwp-source-wrap],table:is([data-hwp-flow-grid],[data-hwp-column-lines]) p';
    for (const p of body.querySelectorAll<HTMLParagraphElement>(targets)) {
      const plan = prepare(p, range, grids);
      if (plan) plans.push(plan);
    }
    if (plans.length) applyBatch(plans, range);
    if (checkpoint) {
      const pause = checkpoint();
      if (pause) await pause;
    }
  }
}
