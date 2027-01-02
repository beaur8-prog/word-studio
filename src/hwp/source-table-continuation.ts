import { hwpFixedSpaceLiteral } from './fixed-spaces';
import { sourceSplitNestedTable } from './source-split-nested-table';
import { parseHwpSplitRowMinimum } from '../hwp-split-row-minimum';
import type { HwpDocument } from '@rhwp/core';
import { hwpOverhangCellFingerprint, type HwpTableContinuation } from '../hwp-table-continuation';
import type { HwpIntactRow } from '../hwp-intact-row';
import { sourceCellBoundsTolerance, type HwpPaintedLine } from './paragraph-layout';
import { hwpWrapFingerprint, normalizeHwpWrapText } from '../hwp-text-advances';

type Cell = { index: number; row: number; col: number; rowSpan: number; colSpan: number; isHeader?: boolean };
type CellBox = { cellIdx: number; pageIndex: number; row: number; y: number; h: number };

// A floating grid may be fitted as a whole to the end of the page.
// A single short row is insufficient evidence. Check every physical edge,
// including vertical merges, against the physical envelope of the grid.
// The result is still a row minimum: later edits can increase the height.
export function sourceFittedPageRows(cells: readonly Cell[], boxes: readonly CellBox[],
  minimum: readonly number[], body: (page: number) => BodyBounds, frameHeight?: number) {
  const first = boxes[0];
  if (!first || minimum.length < 3 || cells.length !== boxes.length ||
      !minimum.every(h => Number.isFinite(h) && h > 0 && h <= 2000)) return;
  const bounds = body(first.pageIndex);
  if (bounds.columns !== 1 || !boxes.every(b => b.pageIndex === first.pageIndex &&
      b.y >= bounds.top - .1 && b.h > 0 && b.y + b.h <= bounds.bottom + .1)) return;
  const byId = new Map(boxes.map(b => [b.cellIdx, b]));
  if (byId.size !== boxes.length) return;
  const edges = new Map<number, number>();
  for (const c of cells) {
    const b = byId.get(c.index);
    if (!b || b.row !== c.row || c.row < 0 || !(c.rowSpan > 0) || c.row + c.rowSpan > minimum.length) return;
    if (c.rowSpan === 1) {
      edges.set(c.row, b.y);
      if (c.row === minimum.length - 1) edges.set(minimum.length, b.y + b.h);
    }
  }
  if (edges.size !== minimum.length + 1) return;
  const full = minimum.reduce((a, b) => a + b, 0);
  const top = edges.get(0)!, bottom = edges.get(minimum.length)!;
  const ratio = (bottom - top) / full;
  if (!(top + full > bounds.bottom && ratio >= .9 && ratio < .995)) return;
  for (const c of cells) {
    const b = byId.get(c.index)!;
    if (Math.abs(b.y - edges.get(c.row)!) > .11 ||
        Math.abs(b.y + b.h - edges.get(c.row + c.rowSpan)!) > .2) return;
  }
  const heights = minimum.map((_, row) => Math.round(100 * (edges.get(row + 1)! - edges.get(row)!)) / 100);
  if (heights.every((h, row) => h >= 1 && h < minimum[row] && Math.abs(h - minimum[row] * ratio) <= .16))
    return heights;
  // An anchored table can instead end exactly at its declared frame.
  // Only the header has grown and the last row absorbs the remainder.
  // Require the frame, every intervening edge and independent terminal
  // cells to agree. Do not shrink an arbitrary tall or split row.
  const last = heights.length - 1;
  if (frameHeight && Math.abs(bottom - top - frameHeight) <= .2 &&
      heights[0] > minimum[0] && heights[last] >= 1 && heights[last] < minimum[last] &&
      heights.slice(1, last).every((h, i) => Math.abs(h - minimum[i + 1]) <= .16) &&
      cells.filter(c => c.row === last && c.rowSpan === 1).length >= 2 &&
      edges.get(last)! + minimum[last] > bounds.bottom)
    return heights;
}

// In a form the first full-width clause can span the page edge.
// Use the height of each preceding row only when the complete grid,
// including every vertical merge, reaches that same split cell.
export function sourceCoverRowHeights(cells: readonly Cell[], boxes: readonly TableBox[], minimum: readonly number[],
  columns: number, body: (page: number) => BodyBounds) {
  const tail = boxes.find(b => b.pageIndex === 1);
  if (!tail || tail.row < 1 || tail.row >= minimum.length || columns < 2 || cells.some(c => c.isHeader)) return;
  const parts = boxes.filter(b => b.row === tail.row);
  const owner = cells.find(c => c.index === tail.cellIdx), first = parts[0];
  if (!owner || owner.colSpan !== columns || owner.rowSpan !== 1 || parts.length !== 2 ||
      first.pageIndex !== 0 || first.cellIdx !== owner.index || !(first.h > 0 && tail.h > 0 && first.w > 0) ||
      Math.abs(first.w - tail.w) > .1 || first.h + tail.h <= minimum[tail.row]) return;
  const page = body(0), next = body(1);
  if (page.columns !== 1 || next.columns !== 1 || Math.abs(next.top - tail.y) > .2 ||
      !(tail.y + tail.h <= next.bottom && first.y + first.h <= page.bottom + .2 && first.y + 2 * first.h > page.bottom)) return;
  const prior = boxes.filter(b => b.row < tail.row), byId = new Map(prior.map(b => [b.cellIdx, b]));
  const lead = cells.filter(c => c.row < tail.row);
  if (lead.length !== prior.length || byId.size !== prior.length) return;
  const edges = new Map<number, CellBox>();
  for (const c of lead) {
    const b = byId.get(c.index);
    if (!b || b.pageIndex !== 0 || b.row !== c.row || !(b.h > 0 && b.y >= page.top - .1)) return;
    if (c.rowSpan === 1) edges.set(c.row, b);
  }
  if (edges.size !== tail.row) return;
  edges.set(tail.row, first);
  for (const c of lead) {
    const b = byId.get(c.index)!, end = edges.get(c.row + c.rowSpan);
    if (!end || Math.abs(b.y - edges.get(c.row)!.y) > .1 || Math.abs(b.y + b.h - end.y) > .2) return;
  }
  const heights = minimum.slice(0, tail.row).map((_, row) => edges.get(row)!.h);
  if (heights.every((height, row) => height >= minimum[row] - .1)) return heights;
}

// A spanning cell alone cannot establish either edge. Verify the
// stored height of every row using all the native single-row cells.
// Only header cells can repeat on another page without splitting.
export function sourceMatchesRowHeights(cells: readonly Cell[], boxes: readonly CellBox[], heights: readonly number[]) {
  const single = new Map(cells.filter(c => c.rowSpan === 1).map(c => [c.index, c]));
  if (!heights.length || new Set([...single.values()].map(c => c.row)).size !== heights.length) return false;
  const seen = new Set<number>();
  for (const b of boxes) {
    const cell = single.get(b.cellIdx);
    if (!cell) continue;
    if (b.row !== cell.row || !(b.h > 0 && Math.abs(b.h - heights[cell.row]) <= sourceCellBoundsTolerance) ||
        !cell.isHeader && seen.has(cell.index)) return false;
    seen.add(cell.index);
  }
  return seen.size === single.size;
}

// A column-anchored continuation can also have matching row edges
// interspersed with splits. Check just the intact rows, including each
// ordinary cell beside a vertical merge.
export function sourceMatchesIntactRow(cells: readonly Cell[], boxes: readonly CellBox[], height: number) {
  if (!(height > 0) || !boxes.length || cells.length !== boxes.length || cells.some(c => c.isHeader)) return false;
  const first = boxes[0], byCell = new Map(boxes.map(b => [b.cellIdx, b]));
  return cells.some(c => c.rowSpan === 1) && cells.every(c => {
    const b = byCell.get(c.index);
    return b && b.row === c.row && b.pageIndex === first.pageIndex && b.h > 0 &&
      Math.abs(b.y - first.y) <= sourceCellBoundsTolerance &&
      (c.rowSpan > 1 || Math.abs(b.h - height) <= sourceCellBoundsTolerance);
  });
}

// Some HWPX forms give compact rows a minimum smaller than the
// lines of ink and their margins. Even a multi-paragraph cell gives
// a reliable lower bound when its ordered lines meet both insets.
export function sourceCenteredRowMinimum(
    cells: readonly (Cell & { paddingTop: number; paddingBottom: number; verticalAlign: number })[],
    boxes: readonly CellBox[], minimum: number, body: (page: number) => BodyBounds,
    lines: (cell: number) => readonly HwpPaintedLine[]) {
  const first = boxes[0], tolerance = sourceCellBoundsTolerance;
  if (!first || first.h <= minimum + tolerance || first.h > 2000 ||
      !sourceMatchesIntactRow(cells, boxes, first.h)) return;
  const page = body(first.pageIndex), bottom = first.y + first.h;
  if (page.columns !== 1 || first.y < page.top - tolerance || bottom > page.bottom + tolerance) return;
  let touchesBoth = false;
  for (const cell of cells) {
    if (cell.rowSpan !== 1 || cell.verticalAlign !== 1) return;
    const ink = lines(cell.index);
    if (!ink.length || ink.some((line, i) => line.page !== first.pageIndex || !(line.h > 0) ||
      !(line.y >= first.y - tolerance && line.y + line.h <= bottom + tolerance) ||
      i > 0 && line.y < ink[i - 1].y + ink[i - 1].h - tolerance)) return;
    const last = ink[ink.length - 1];
    const above = ink[0].y - first.y, below = bottom - last.y - last.h;
    if (Math.abs(above - below) > 2 * tolerance) return;
    if (Math.abs(above - cell.paddingTop / 75) <= tolerance &&
        Math.abs(below - cell.paddingBottom / 75) <= tolerance) touchesBoth = true;
  }
  if (touchesBoth) return first.h;
}

// Repeated header and all grid edges must agree. A divided owner, a
// missing peer or a second span makes an intact merge ambiguous.
export function sourceMergeAfterHeader(cells: ReadonlyMap<number, Cell[]>, boxes: ReadonlyMap<number, CellBox[]>,
  row: number, page: number, paper: BodyBounds, start: number | undefined) {
  const owner = cells.get(row)?.[0];
  if (!owner || owner.col !== 0 || owner.rowSpan < 2 || owner.rowSpan > cells.size || paper.columns !== 1 ||
      start === undefined || !(start >= paper.top - .1 && start < paper.bottom)) return;
  let y = start, foot = 0;
  for (let i = row; i < row + owner.rowSpan; i++) {
    const own = cells.get(i), shown = boxes.get(i);
    if (!own || !shown || shown.length !== own.length || shown.length < 2) return;
    const ids = new Map(shown.map(b => [b.cellIdx, b]));
    const h = shown.find(b => b.cellIdx !== owner.index)?.h;
    if (!(h && h > 0 && y + h <= paper.bottom + .1)) return;
    for (const cell of own) {
      const b = ids.get(cell.index);
      if (!b || b.pageIndex !== page || Math.abs(b.y - y) > .2 || cell.isHeader || cell.colSpan !== 1) return;
      if (cell === owner) foot = b.y + b.h;
      else if (cell.rowSpan !== 1 || Math.abs(b.h - h) > .1) return;
    }
    y += h;
  }
  if (Math.abs(foot - y) <= .2) return owner.rowSpan;
}

// A paragraph-anchored grid can expand beyond its stored minimum before
// the next vertical merge starts under a repeated header. The compact
// fallback then pulls that merge onto the previous sheet. Reuse intact
// heights only when every cell proves the same physical edges.
export function sourceExpandedFirstRows(cells: ReadonlyMap<number, Cell[]>, boxes: ReadonlyMap<number, CellBox[]>,
  minimum: readonly number[], body: (page: number) => BodyBounds, headersAt: ReadonlyMap<number, number>) {
  const head = cells.get(0), headers = boxes.get(0);
  if (!head?.length || !headers?.length || !head.every(c => c.isHeader && c.rowSpan === 1)) return;
  const page = headers[0].pageIndex, paper = body(page);
  if (paper.columns !== 1) return;
  const common = (row: number, page: number) => {
    const own = cells.get(row), all = boxes.get(row);
    if (!own?.length || !all || own.some(c => c.rowSpan !== 1)) return;
    const shown = row ? all : all.filter(box => box.pageIndex === page);
    const edge = shown[0];
    if (shown.length !== own.length || !edge || !(edge.h > 0 && edge.h <= 2000) ||
        !shown.every(box => box.pageIndex === page && Math.abs(box.y - edge.y) <= .1 && Math.abs(box.h - edge.h) <= .1)) return;
    const ids = new Set(shown.map(b => b.cellIdx));
    if (own.every(c => ids.has(c.index))) return edge;
  };
  const nextTop = headersAt.get(page + 1);
  if (nextTop === undefined) return;
  const heights: number[] = [];
  let end = 0, expanded = false;
  for (let row = 0; row < minimum.length; row++) {
    if (row > 1 && cells.get(row)?.some(c => c.rowSpan > 1)) {
      if (!expanded) return;
      const span = sourceMergeAfterHeader(cells, boxes, row, page + 1, body(page + 1), nextTop);
      return span && row + span <= minimum.length ? { heights, span } : undefined;
    }
    const edge = common(row, page);
    if (!edge || !(minimum[row] > 0 && edge.h >= minimum[row] - .1) ||
        !(edge.y >= paper.top - .1 && edge.y + edge.h <= paper.bottom + .1) ||
        (row > 0 && Math.abs(edge.y - end) > .2)) return;
    if (row && edge.h > minimum[row] + 1) expanded = true;
    heights.push(edge.h);
    end = edge.y + edge.h;
  }
}

// In that same grid a horizontal span can have a shorter total extent
// across two sheets than the stored height for an unsplit row. Requiring
// identical bounds for every cell avoids treating a partial merge as a row.
export function sourceSplitGridHeight(cells: readonly Cell[], boxes: readonly TableBox[], height: number,
  body: (page: number) => BodyBounds, headersAt: ReadonlyMap<number, number>) {
  if (cells.length < 2 || boxes.length !== 2 * cells.length || !(height > 0 && height <= 2000) ||
      !cells.some(c => c.colSpan > 1) || cells.some(c => c.rowSpan !== 1 || c.isHeader)) return;
  const first = boxes[0].pageIndex, second = first + 1, start = headersAt.get(second);
  if (start === undefined) return;
  const segment = (page: number) => {
    const parts = boxes.filter(b => b.pageIndex === page), edge = parts[0], frame = body(page);
    if (!edge || parts.length !== cells.length || frame.columns !== 1 ||
        !(edge.h > 0 && edge.y >= frame.top - .1 && edge.y + edge.h <= frame.bottom + .1)) return;
    const byId = new Map(parts.map(b => [b.cellIdx, b]));
    if (cells.every(c => {
      const b = byId.get(c.index);
      return b && b.w > 0 && Math.abs(b.y - edge.y) <= .1 && Math.abs(b.h - edge.h) <= .1;
    })) return { byId, edge };
  };
  const head = segment(first), tail = segment(second);
  if (!head || !tail || Math.abs(tail.edge.y - start) > .15 ||
      cells.some(c => Math.abs(head.byId.get(c.index)!.w - tail.byId.get(c.index)!.w) > .1)) return;
  const total = Math.round((head.edge.h + tail.edge.h) * 100) / 100;
  if (total < height - 1) return total;
}

/** Word applies a row minimum even when only one source fragment is on a
 * sheet. Record the smallest box shared by every unmerged cell on a
 * consecutive set of pages, and keep the original editable row height. */
export function sourceSplitRowMinimum(doc: HwpDocument, section: number, paragraph: number, control: number,
  cells: readonly Cell[], boxes: readonly (CellBox & { w: number })[], height: number,
  fixedSpaces?: (cell: number, p: number) => readonly number[] | undefined, recordParts = false) {
  if (!cells.length || cells.length > 12 || !(height > 0 && height <= 2000) ||
      cells.some((c, i) => c.isHeader || c.col !== i || c.colSpan !== 1 || c.rowSpan !== 1)) return;
  const pages = [...new Set(boxes.map(b => b.pageIndex))].sort((a, b) => a - b);
  if (pages.length < 2 || boxes.length !== cells.length * pages.length ||
      pages.some((p, i) => p !== pages[0] + i)) return;
  const widths: number[] = [], literals: string[][] = [];
  let fragment = height;
  for (const page of pages) {
    const parts = boxes.filter(b => b.pageIndex === page), first = parts[0];
    if (parts.length !== cells.length || !first || !(first.h > 0) ||
        parts.some(b => !(Math.abs(b.h - first.h) <= .12 && Math.abs(b.y - first.y) <= .12))) return;
    fragment = Math.min(fragment, first.h);
  }
  if (fragment >= height) return;
  try {
    for (const c of cells) {
      const parts = boxes.filter(b => b.cellIdx === c.index), width = parts[0]?.w;
      if (new Set(parts.map(b => b.pageIndex)).size !== pages.length || !(width > 0 && width <= 10000) ||
          parts.some(b => !(Math.abs(b.w - width) <= .12))) return;
      widths.push(width);
      const count = doc.getCellParagraphCount(section, paragraph, control, c.index), texts: string[] = [];
      if (!Number.isSafeInteger(count) || count < 1) return;
      for (let i = 0; i < count; i++) {
        const path = JSON.stringify([{ controlIndex: control, cellIndex: c.index, cellParaIndex: i }]);
        const text = doc.getTextInCellByPath(section, paragraph, path, 0, 0xffffffff);
        const positions = text.includes('\u2007') ? fixedSpaces?.(c.index, i) : undefined;
        texts.push(positions?.length ? hwpFixedSpaceLiteral(text, new Set(positions)) : text);
      }
      literals.push(texts);
    }
    const proof = { height, fragment, widths, fingerprint: hwpWrapFingerprint(JSON.stringify(literals)) };
    const nested = sourceSplitNestedTable(doc, section, paragraph, control, cells.map(c => c.index), literals);
    // A removed multirow table would otherwise look like its empty source
    // host paragraph and re-enable the discarded minimum after an edit.
    if (nested === null) return;
    if (nested) return parseHwpSplitRowMinimum(JSON.stringify({ ...proof, nested })) ?? proof;
    if (recordParts && cells.length === 2 && pages.length === 2) {
      const parts = pages.map(page => boxes.find(b => b.pageIndex === page)!.h);
      return parseHwpSplitRowMinimum(JSON.stringify({ ...proof, parts })) ?? proof;
    }
    return proof;
  } catch { return; }
}

/** A content-sized row can move the following vertical merge to another
 * sheet. Recover only paragraph gaps confirmed by stored and painted lines. */
export function sourceCellAfterGaps(doc: HwpDocument, address: [number, number, number, number],
  box: CellBox, top: number, bottom: number, paint: ReadonlyMap<string, HwpPaintedLine[]>) {
  const [section, paragraph, controlIndex, cellIndex] = address;
  const count = doc.getCellParagraphCount(...address);
  if (count < 2) return;
  const before: number[] = [];
  let lastEnd = 0, previousAfter = 0, previousControl = false, inkEnd = 0;
  const close = (a: number, b: number) => Math.abs(a - b) <= .15;
  for (let i = 0; i < count; i++) {
    const props = JSON.parse(doc.getCellParaPropertiesAt(...address, i));
    if (props.headType !== 'None' || props.lineSpacingType !== 'Percent' ||
        props.spacingBefore !== 0 || !(Number.isFinite(props.spacingAfter) && props.spacingAfter >= 0)) return;
    const path = JSON.stringify([{controlIndex,cellIndex,cellParaIndex:i}]);
    const metrics = JSON.parse(doc.getParagraphLineMetrics(section, paragraph, path));
    const actual = paint.get(address.join(':') + ':' + i);
    if (!metrics.stored || !actual?.length || actual.length !== metrics.lines.length ||
        !close(metrics.lines[0].verticalPosition - lastEnd, previousAfter / 2)) return;
    for (const [j, ink] of actual.entries()) {
      const line = metrics.lines[j];
      if (ink.page !== box.pageIndex || !close(ink.y, box.y + top + line.verticalPosition) ||
          !close(ink.h, line.textHeight) || !(line.height >= line.textHeight && line.textHeight > 0 && line.spacing >= 0)) return;
    }
    // An inline control can supply its own clearance. Never add spacing to
    // either side of it based on the text-only measurements.
    before.push(metrics.controlCount || previousControl ? 0 : previousAfter / 2);
    const last = metrics.lines.at(-1);
    lastEnd = last.verticalPosition + last.height + last.spacing;
    inkEnd = last.verticalPosition + last.textHeight;
    previousAfter = props.spacingAfter;
    previousControl = !!metrics.controlCount;
  }
  if (before.some(gap => gap > 0) && close(top + inkEnd + bottom, box.h)) return before;
}

/** A centered table can allow cell breaks without using any. Confirm each
 * physical row and the authored clearance above every repeated header. */
export function sourceUnsplitHeaderStarts(
  cells: readonly (Cell & { height: number; verticalAlign: number; textDirection: number })[],
  boxesByRow: ReadonlyMap<number, readonly CellBox[]>, columns: number, outerTop: number,
  body: (page: number) => { columns: number | undefined; top: number },
): Set<number> | undefined {
  if (!(outerTop > 0 && Number.isFinite(outerTop)) || columns < 2 || cells.length % columns || cells.some(cell =>
    cell.rowSpan !== 1 || cell.colSpan !== 1 || cell.verticalAlign !== 1 || cell.textDirection ||
    Boolean(cell.isHeader) !== (cell.row === 0))) return;
  const byIndex = new Map(cells.map(cell => [cell.index, cell]));
  const headers = boxesByRow.get(0);
  if (!headers || headers.length <= columns) return;
  const headerByPage = new Map(headers.filter(box => byIndex.get(box.cellIdx)?.col === 0).map(box => [box.pageIndex, box]));
  if (headers.length !== headerByPage.size * columns || headerByPage.size < 2) return;
  const seenHeaders = new Set<string>();
  const initial = Math.min(...headerByPage.keys());
  for (const box of headers) {
    const first = headerByPage.get(box.pageIndex), page = body(box.pageIndex);
    const key = `${box.pageIndex}:${box.cellIdx}`;
    if (!byIndex.get(box.cellIdx)?.isHeader || seenHeaders.has(key)) return;
    seenHeaders.add(key);
    if (!first || page.columns !== 1 || Math.abs(box.y - first.y) > .1 || Math.abs(box.h - first.h) > .1 ||
        (box.pageIndex !== initial && Math.abs(box.y - page.top - outerTop) > .1)) return;
  }
  const starts = new Set<number>();
  let previous = initial;
  for (let row = 1; row < cells.length / columns; row++) {
    const boxes = boxesByRow.get(row);
    if (boxes?.length !== columns || new Set(boxes.map(box => box.cellIdx)).size !== columns) return;
    const first = boxes[0], header = headerByPage.get(first.pageIndex);
    if (!header || boxes.some(box => {
      const cell = byIndex.get(box.cellIdx);
      return !cell || cell.row !== row || box.pageIndex !== first.pageIndex ||
        Math.abs(box.y - first.y) > .1 || Math.abs(box.h - first.h) > .1 || Math.abs(box.h - cell.height / 75) > .1;
    })) return;
    if (first.pageIndex !== previous) {
      if (first.pageIndex !== previous + 1 || Math.abs(first.y - header.y - header.h) > .15) return;
      starts.add(row);
    }
    previous = first.pageIndex;
  }
  return starts.size === headerByPage.size - 1 ? starts : undefined;
}

type TextRun = {
  text: string; x: number; y: number; w: number; h: number; secIdx: number; paraIdx: number; parentParaIdx: number; headerFooter?: boolean;
  cellPath?: { controlIndex: number; cellIndex: number; cellParaIndex: number }[];
};

export function sourceTableContinuation(
  doc: HwpDocument, section: number, paragraph: number, controlIndex: number,
  rows: number, cells: Cell[], boxes: CellBox[],
): HwpTableContinuation | undefined {
  if (!boxes.length || !cells.some(cell => cell.row === 0 && cell.isHeader)) return;
  try {
    let first = Infinity, last = 0;
    for (const box of boxes) { first = Math.min(first, box.pageIndex); last = Math.max(last, box.pageIndex); }
    if (!(first < last)) return;
    const page = JSON.parse(doc.getPageInfo(first));
    if (page.columns?.length !== 1) return;
    const top = Number(page.marginTop) + Number(page.marginHeader);
    const bottom = Number(page.footerArea?.y ?? (page.height - page.marginBottom - page.marginFooter));
    const width = Number(page.bodyRight) - Number(page.bodyLeft);
    const firstBoxes = boxes.filter(box => box.pageIndex === first);
    const header = firstBoxes.filter(box => box.row === 0);
    if (!header.length || !(width > 0 && bottom > top)) return;
    const tableTop = Math.min(...header.map(box => box.y));
    if (tableTop < top - .1 || tableTop >= bottom) return;
    const runs: TextRun[] = JSON.parse(doc.getPageTextLayout(first)).runs;
    const painted = runs.filter(run => run.secIdx === section && run.parentParaIdx === paragraph &&
      !run.headerFooter && run.cellPath?.length === 1 && run.cellPath[0].controlIndex === controlIndex && !!run.text);
    if (!painted.length || painted.some(run => !(run.y >= top - .1 && run.y + run.h <= bottom + .1))) return;
    const cellById = new Map(cells.map(cell => [cell.index, cell]));
    const row = Math.max(...painted.map(run => cellById.get(run.cellPath![0].cellIndex)?.row ?? -1));
    if (row < 1 || row + 1 >= rows) return;
    const boundary = cells.filter(cell => cell.row === row).sort((a, b) => a.col - b.col);
    if (boundary.length < 2 || boundary.length > 6 || boundary.some((cell, col) =>
      cell.col !== col || cell.isHeader || cell.rowSpan !== 1 || cell.colSpan !== 1 ||
      !firstBoxes.some(box => box.cellIdx === cell.index) ||
      cells.some(other => other.row < row && other.row + other.rowSpan > row))) return;
    const fingerprints: string[] = [];
    for (const cell of boundary) {
      const count = doc.getCellParagraphCount(section, paragraph, controlIndex, cell.index);
      if (count < 1 || count > 12) return;
      let cellText = '';
      for (let cellParaIndex = 0; cellParaIndex < count; cellParaIndex++) {
        const path = JSON.stringify([{ controlIndex, cellIndex: cell.index, cellParaIndex }]);
        const literal = doc.getTextInCellByPath(section, paragraph, path, 0, 0xffffffff);
        if (!literal.trim() || literal.length > 2000 || /[\t\r\n\uD800-\uDFFF\p{Bidi_Control}\ufffc]/u.test(literal)) return;
        const metric = JSON.parse(doc.getParagraphLineMetrics(section, paragraph, path));
        if (!metric.stored || metric.controlCount || !metric.lines?.length) return;
        const parts = painted.filter(run => run.cellPath![0].cellIndex === cell.index &&
          run.cellPath![0].cellParaIndex === cellParaIndex);
        if (parts.map(run => run.text).join('') !== literal) return;
        cellText += literal;
      }
      fingerprints.push(hwpWrapFingerprint(cellText));
    }
    return { row, rows, bodyWidth: width, bodyHeight: bottom - top, tableTop: Math.max(0, tableTop - top), cells: fingerprints };
  } catch { /* Skip originals without complete native layout evidence. */ }
}

/** Some HWP tables use the empty area immediately below the first body.
 * Preserve only a complete, observed first cut of two intact text cells. */
export function sourceFirstTableOverhang(doc: HwpDocument, section: number, paragraph: number, control: number,
  rows: number, cells: readonly Cell[], boxes: readonly (CellBox & { x: number; w: number })[]): HwpTableContinuation | undefined {
  try {
    const first = Math.min(...boxes.map(box => box.pageIndex));
    if (!Number.isFinite(first) || !cells.some(cell => cell.row === 0 && cell.isHeader)) return;
    const paper = JSON.parse(doc.getPageInfo(first)), tolerance = sourceCellBoundsTolerance;
    if (paper.columns?.length !== 1) return;
    const top = Number(paper.marginTop) + Number(paper.marginHeader), bottom = Number(paper.footerArea?.y);
    const width = Number(paper.bodyRight) - Number(paper.bodyLeft);
    if (!(width > 0 && bottom > top && bottom < paper.height)) return;
    const placed = boxes.filter(box => box.pageIndex === first);
    const tableTop = Math.min(...placed.map(box => box.y)), tableEnd = Math.max(...placed.map(box => box.y + box.h));
    if (tableTop < top - tolerance || tableTop >= bottom || tableEnd <= bottom + tolerance || tableEnd >= paper.height) return;
    const own = (run: TextRun) => run.secIdx === section && run.parentParaIdx === paragraph && !run.headerFooter &&
      run.cellPath?.length === 1 && run.cellPath[0].controlIndex === control;
    const runs: TextRun[] = JSON.parse(doc.getPageTextLayout(first)).runs;
    const paint = runs.filter(run => run.text.trim() && own(run));
    const footerPlaceholder = (run: TextRun) => run.paraIdx === 0xffffffff && /^[\s–—-]+$/u.test(run.text);
    if (runs.some(run => run.text.trim() && !own(run) && !footerPlaceholder(run))) return;
    const shapes = JSON.parse(doc.getPageControlLayout(first)).controls;
    if (shapes.length !== 1 || shapes[0].type !== 'table' || shapes[0].secIdx !== section ||
        shapes[0].paraIdx !== paragraph || shapes[0].controlIdx !== control) return;
    const overflow = paint.filter(run => run.y + run.h > bottom + tolerance);
    const overflowCells = new Set(overflow.map(run => run.cellPath![0].cellIndex));
    const row = Math.max(...placed.map(box => box.row));
    if (row < 1 || row + 1 >= rows || !overflow.length || overflow.some(run =>
      run.y < bottom - tolerance || run.y + run.h > tableEnd + tolerance ||
      run.x < paper.bodyLeft - tolerance || run.x + run.w > paper.bodyRight + tolerance)) return;
    const boundary = cells.filter(cell => cell.row === row).sort((a,b) => a.col - b.col);
    if (boundary.length < 2 || boundary.length > 6 || boundary.length !== overflowCells.size ||
        cells.some(cell => cell.row < row && cell.row + cell.rowSpan > row)) return;
    const fingerprints: string[] = [], heads: { end: number; fingerprint: string }[] = [];
    for (const [i, cell] of boundary.entries()) {
      if (cell.isHeader || cell.col !== i || cell.rowSpan !== 1 || cell.colSpan !== 1 || !overflowCells.has(cell.index)) return;
      const parts = boxes.filter(box => box.cellIdx === cell.index).sort((a,b) => a.pageIndex - b.pageIndex);
      if (parts.length !== 2 || parts[0].pageIndex !== first || parts[1].pageIndex !== first + 1 ||
          Math.abs(parts[0].y + parts[0].h - tableEnd) > tolerance ||
          Math.abs(parts[0].w - parts[1].w) > tolerance || parts[0].y >= bottom) return;
      const painted = overflow.filter(run => run.cellPath![0].cellIndex === cell.index);
      if (painted.some(run => run.cellPath![0].cellParaIndex !== 0 || Math.abs(run.y - painted[0].y) > tolerance)) return;
      const count = doc.getCellParagraphCount(section, paragraph, control, cell.index), literals: string[] = [];
      if (count < 1 || count > 16) return;
      for (let cellParaIndex = 0; cellParaIndex < count; cellParaIndex++) {
        const address = JSON.stringify([{ controlIndex: control, cellIndex: cell.index, cellParaIndex }]);
        const literal = doc.getTextInCellByPath(section, paragraph, address, 0, 0xffffffff);
        const saved = JSON.parse(doc.getParagraphLineMetrics(section, paragraph, address));
        if (!saved.stored || saved.controlCount || !saved.lines?.length || literal.length > 2000 ||
            /[\t\r\uD800-\uDFFF\p{Bidi_Control}\ufffc]/u.test(literal)) return;
        if (!cellParaIndex) {
          const prefix = normalizeHwpWrapText(painted.map(run => run.text).join(''));
          const full = normalizeHwpWrapText(literal.split('\n')[0]);
          if (saved.lines.length < 2 || !prefix || prefix.length >= full.length || !full.startsWith(prefix)) return;
          const first = paint.filter(run => run.cellPath![0].cellIndex === cell.index);
          if (first.length === painted.length) heads.push({ end: prefix.length, fingerprint: hwpWrapFingerprint(prefix) });
        }
        literals.push(literal);
      }
      fingerprints.push(hwpOverhangCellFingerprint(literals));
    }
    // The first physical fragment starts at the implicit object inset,
    // without an author-specified indent in its empty host.
    const style = JSON.parse(doc.getTableProperties(section, paragraph, control));
    const host = JSON.parse(doc.getParaPropertiesAt(section, paragraph));
    const defaultHostOrigin = heads.length === fingerprints.length && !style.treatAsChar && !style.hasCaption &&
      style.horzRelTo === 'Column' && style.horzAlign === 'Left' && style.horzOffset === 0 && style.outerLeft === 283 &&
      style.textWrap === 'TopAndBottom' && (style.restrictInPage || doc.getSourceFormat?.() === 'hwpx') && !style.allowOverlap &&
      Math.abs(shapes[0].x - paper.bodyLeft - style.outerLeft / 75) <= tolerance &&
      host.marginLeft === 0 && host.marginRight === 0 && host.indent === 0 &&
      doc.getParagraphLength(section, paragraph) === 0 &&
      JSON.parse(doc.getParagraphLineMetrics(section, paragraph, '[]')).controlCount === 1;
    return { row, rows, bodyWidth: width, bodyHeight: bottom - top, tableTop: Math.max(0, tableTop - top),
      cells: fingerprints, overhang: { page: first + 1, end: tableEnd - top,
        ...(defaultHostOrigin ? { defaultHostOrigin: true } : {}),
        ...(heads.length === fingerprints.length ? { heads } : {}) } };
  } catch { /* Without a complete source witness, let the table paginate normally. */ }
}

/** Repeated-header flow can carry a complete ordinary row to the next sheet.
 * Verify both the native cell edges and every authored paragraph before
 * recording the placement. The stored minimum and permission are unchanged. */
export function sourceIntactTopRow(
  doc: HwpDocument, section: number, paragraph: number, controlIndex: number,
  cells: readonly (Cell & { height: number; verticalAlign: number; textDirection: number;
    diagonalSlash: number; diagonalBackSlash: number; paddingTop?: number; paddingBottom?: number })[],
  boxes: readonly (CellBox & { w: number })[], minimum: number,
  lines: Map<string, HwpPaintedLine[]>,
  body: { columns: number | undefined; top: number; bottom: number }, centered = false, contentHeight = false, measuredOnly = false,
): HwpIntactRow | undefined {
  const first = boxes[0], tolerance = sourceCellBoundsTolerance;
  if (!first || cells.length < 2 || cells.length > 6 || cells.length !== boxes.length || body.columns !== 1 ||
      first.y < body.top - tolerance || first.y + first.h > body.bottom + tolerance ||
      !(first.h > 0 && first.h <= 2000) ||
      (contentHeight ? !(centered && minimum > 0 && minimum < first.h) :
        Math.abs(minimum - first.h) > .1 || Math.abs(first.h - Math.max(...cells.map(cell => cell.height / 75))) > .1)) return;
  const widths: number[] = [], text: string[][] = [];
  let column = 0, tallest = 0;
  for (const cell of cells) {
    if (cell.col !== column || cell.isHeader || (centered ? cell.colSpan < 1 : cell.colSpan !== 1) ||
        cell.rowSpan !== 1 || cell.verticalAlign !== (centered ? 1 : 0) ||
        cell.textDirection || cell.diagonalSlash || cell.diagonalBackSlash) return;
    column += cell.colSpan;
    const box = boxes.find(box => box.cellIdx === cell.index);
    if (!box || box.pageIndex !== first.pageIndex || Math.abs(box.y - first.y) > .1 || Math.abs(box.h - first.h) > .1 ||
        !(box.w > 0 && box.w <= 10000)) return;
    const paragraphs: string[] = [];
    try {
      const count = doc.getCellParagraphCount(section, paragraph, controlIndex, cell.index);
      if (count < 1 || count > 16) return;
      for (let p = 0; p < count; p++) {
        const path = JSON.stringify([{ controlIndex, cellIndex: cell.index, cellParaIndex: p }]);
        const literal = doc.getTextInCellByPath(section, paragraph, path, 0, 0xffffffff);
        if (literal.length > 2000 || /[\x00-\x08\x0a-\x1f\ufffc]/u.test(literal)) return;
        const metric = JSON.parse(doc.getParagraphLineMetrics(section, paragraph, path));
        if (metric.controlCount || !measuredOnly && (!metric.stored || !metric.lines?.length)) return;
        const painted = lines.get(`${section}:${paragraph}:${controlIndex}:${cell.index}:${p}`);
        // A newly saved flowing HWPX may have no stored line segments.
        // Accept only a directly painted, single-line plain cell in this path.
        if(measuredOnly && (count!==1 || !literal.trim() || painted?.length!==1 || !painted[0].h))return;
        if (literal.trim() && (!painted?.length || painted.some(line => line.page !== first.pageIndex ||
            line.y < box.y - tolerance || line.y + line.h > box.y + box.h + tolerance))) return;
        if (contentHeight) {
          if (count !== 1 || metric.lines.length !== 1 || painted?.length !== 1 ||
              cell.paddingTop !== cell.paddingBottom || !Number.isFinite(cell.paddingTop) ||
              Math.abs(painted[0].y + painted[0].h / 2 - box.y - box.h / 2) > tolerance) return;
          tallest = Math.max(tallest, painted[0].h + 2 * cell.paddingTop! / 75);
        }
        paragraphs.push(literal);
      }
    } catch { return; }
    widths.push(box.w); text.push(paragraphs);
  }
  if (contentHeight && Math.abs(tallest - first.h) > tolerance) return;
  return { height: first.h, widths, fingerprint: hwpWrapFingerprint(JSON.stringify(text)), ...(contentHeight && { minimum }),
    ...(centered && { centeredSpans: cells.map(cell => cell.colSpan) }) };
}

type PlainCell = Cell & { textDirection: number; diagonalSlash: number; diagonalBackSlash: number };
type TableBox = CellBox & { w: number };
type BodyBounds = { columns: number | undefined; top: number; bottom: number };

/** Repeated headers in this continuation model start on the body edge. */
export function sourceAlignedHeaderEnds(cells: readonly Cell[], boxes: readonly CellBox[], body: (page: number) => BodyBounds) {
  const ends = new Map<number, number>();
  const headers = cells.filter(cell => cell.isHeader);
  if (headers.length < 2 || headers.some(cell => cell.row !== 0 || cell.rowSpan !== 1)) return ends;
  const ids = new Set(headers.map(cell => cell.index));
  const byPage = new Map<number, CellBox[]>();
  for (const box of boxes) if (ids.has(box.cellIdx)) {
    const parts = byPage.get(box.pageIndex) ?? [];
    parts.push(box);
    byPage.set(box.pageIndex, parts);
  }
  for (const [page, parts] of byPage) {
    const [first] = parts, paper = body(page);
    if (paper.columns === 1 && parts.length === ids.size && new Set(parts.map(box => box.cellIdx)).size === ids.size &&
        Math.abs(first.y - paper.top) <= sourceCellBoundsTolerance && first.h > 0 && first.y + first.h < paper.bottom &&
        parts.every(box => Math.abs(box.y - first.y) <= .1 && Math.abs(box.h - first.h) <= .1))
      ends.set(page, first.y + first.h);
  }
  return ends;
}

// Some forms mark just one cell as a header, but paint its complete
// row on each following sheet. Require the same intact row, touching
// the body on every sheet, before promoting the unmarked peers.
export function sourceRepeatsFirstRow(cells: readonly Cell[], boxes: readonly (TableBox & { x: number })[],
    columns: number, body: (page: number) => BodyBounds, inset: number) {
  const row = cells.filter(c => c.row === 0).sort((a, b) => a.col - b.col);
  if (!row.some(c => c.isHeader) || row.every(c => c.isHeader) || row.length !== columns ||
      row.some((c, i) => c.col !== i || c.rowSpan !== 1 || c.colSpan !== 1)) return false;
  const headers = new Map<number, typeof boxes[number][]>(), starts = new Map<number, number>();
  for (const box of boxes) {
    if (box.row) starts.set(box.pageIndex, Math.min(box.y, starts.get(box.pageIndex) ?? Infinity));
    else {
      const band = headers.get(box.pageIndex) ?? [];
      band.push(box);
      headers.set(box.pageIndex, band);
    }
  }
  if (headers.size < 2 || headers.size !== starts.size) return false;
  const first = Math.min(...headers.keys()), original = new Map(headers.get(first)!.map(b => [b.cellIdx, b]));
  const near = (a: number, b: number) => Math.abs(a - b) <= sourceCellBoundsTolerance;
  for (let page = first; page < first + headers.size; page++) {
    const band = headers.get(page), start = starts.get(page), paper = body(page);
    if (!band || band.length !== columns || start === undefined || paper.columns !== 1 ||
        start >= paper.bottom || band[0].y < paper.top - sourceCellBoundsTolerance ||
        page !== first && !near(band[0].y, paper.top) && !near(band[0].y, paper.top + inset)) return false;
    const current = new Map(band.map(b => [b.cellIdx, b]));
    if (!row.every(c => {
      const a = original.get(c.index), b = current.get(c.index);
      return a && b && b.h > 0 && b.w > 0 && near(a.x, b.x) && near(a.w, b.w) && near(a.h, b.h) &&
        near(b.y, band[0].y) && near(b.y + b.h, start);
    })) return false;
  }
  return true;
}

// A continuation can repeat a whole band, including a blank header row.
// Check both columns of every header against the first copy before using
// the edge below it as a measurement of the next row.
export function sourceRepeatedBandEnds(cells: readonly Cell[], boxes: readonly (TableBox & { x: number })[],
    body: (page: number) => BodyBounds) {
  const headers = cells.filter(c => c.isHeader).sort((a, b) => a.row - b.row || a.col - b.col);
  const ends = new Map<number, number>(), tolerance = sourceCellBoundsTolerance;
  if (!boxes.length || !headers.length || headers.length % 2 || headers.some((c, i) =>
      c.row !== Math.floor(i / 2) || c.col !== i % 2 || c.rowSpan !== 1 || c.colSpan !== 1)) return ends;
  const ids = new Set(headers.map(c => c.index)), byPage = new Map<number, typeof boxes[number][]>();
  for (const box of boxes) if (ids.has(box.cellIdx)) {
    const parts = byPage.get(box.pageIndex) ?? [];
    parts.push(box);
    byPage.set(box.pageIndex, parts);
  }
  const first = boxes[0].pageIndex, initial = byPage.get(first);
  if (!initial || initial.length !== headers.length) return ends;
  const reference = new Map(initial.map(b => [b.cellIdx, b])), top = body(first).top;
  for (const [page, parts] of byPage) {
    const frame = body(page);
    if (frame.columns !== 1 || parts.length !== headers.length) continue;
    const current = new Map(parts.map(b => [b.cellIdx, b]));
    const start = current.get(headers[0].index);
    if (!start || start.y < frame.top - tolerance) continue;
    let end = start.y;
    const matches = headers.every((cell, i) => {
      const box = current.get(cell.index), origin = reference.get(cell.index);
      if (!box || !origin || !(box.w > 0 && box.h > 0 && box.row === cell.row &&
          Math.abs(box.x - origin.x) <= tolerance && Math.abs(box.w - origin.w) <= tolerance &&
          Math.abs(box.y - end) <= tolerance &&
          Math.abs(box.h - origin.h) <= tolerance && Math.abs(box.y - frame.top - (origin.y - top)) <= tolerance)) return false;
      if (i % 2) {
        const peer = current.get(headers[i - 1].index)!;
        if (Math.abs(box.h - peer.h) > tolerance || Math.abs(box.x - peer.x - peer.w) > tolerance) return false;
        end = box.y + box.h;
      }
      return true;
    });
    if (matches && end < frame.bottom) ends.set(page, end);
  }
  if (!ends.has(first)) ends.clear();
  return ends;
}

// A table may end with a short row alone under a repeated heading.
// Restore its observed minimum only when both cells, both headers
// and the surrounding frame agree on that last sheet.
export function sourceStandaloneTail(cells: readonly Cell[], boxes: readonly TableBox[],
    row: number, height: number, body: (page: number) => BodyBounds) {
  const pair = cells.filter(c => c.row === row);
  const final = boxes.filter(b => b.row === row);
  if (pair.length !== 2 || pair.some(c => c.isHeader || c.rowSpan !== 1 || c.colSpan !== 1) ||
      final.length !== 2 || !pair.every(c => final.some(b => b.cellIdx === c.index))) return;
  const [a, b] = final, page = body(a.pageIndex), tolerance = sourceCellBoundsTolerance;
  if (page.columns !== 1 || a.pageIndex !== b.pageIndex || a.pageIndex <= boxes[0].pageIndex + 1 ||
      !(a.h > height + tolerance && a.y >= page.top && a.y + a.h <= page.bottom + tolerance &&
        Math.abs(a.h - b.h) <= tolerance && Math.abs(a.y - b.y) <= tolerance)) return;
  const ids = new Set(cells.filter(c => c.isHeader).map(c => c.index));
  const onPage = boxes.filter(b => b.pageIndex === a.pageIndex && b.row !== row);
  if (!onPage.length || onPage.some(b => !ids.has(b.cellIdx))) return;
  const preceding = boxes.filter(b => b.pageIndex === a.pageIndex - 1 && ids.has(b.cellIdx));
  if (onPage.length === preceding.length && Math.abs(Math.max(...onPage.map(b => b.y + b.h)) - a.y) <= tolerance &&
      onPage.every(b => preceding.some(c => c.cellIdx === b.cellIdx && Math.abs(c.h - b.h) <= tolerance &&
        Math.abs(c.y - b.y) <= tolerance && Math.abs(c.w - b.w) <= tolerance))) return a.h;
}

/** Read the physical minimum only from two equal ordinary cell fragments
 * inside an already witnessed page-spanning merge. */
export function sourceContinuedRowReserve(
  cells: readonly (PlainCell & { height: number; paddingBottom: number })[],
  boxes: readonly TableBox[], height: number, body: (page: number) => BodyBounds,
  afterHeader: (page: number) => number | undefined,
) {
  const ordinary = cells.filter(cell => cell.rowSpan === 1);
  if (ordinary.length < 3 || !(height > 0 && height <= 2000) ||
      ordinary.some(cell => cell.isHeader || cell.colSpan !== 1 || cell.textDirection ||
        cell.diagonalBackSlash || cell.diagonalSlash || Math.abs(cell.height / 75 - height) > .12)) return;
  const segments = ordinary.map(cell => boxes.filter(box => box.cellIdx === cell.index)
    .sort((a, b) => a.pageIndex - b.pageIndex));
  if (segments.some(parts => parts.length !== 2)) return;
  const [head, tail] = segments[0];
  const first = body(head.pageIndex), second = body(tail.pageIndex);
  const topBelowHeader = afterHeader(tail.pageIndex);
  const pad = Math.max(...ordinary.map(cell => cell.paddingBottom / 75));
  const rightAtBottom = first.bottom - head.y - head.h;
  const tolerance = sourceCellBoundsTolerance;
  if (tail.pageIndex !== head.pageIndex + 1 || first.columns !== 1 || second.columns !== 1 ||
      !(head.h > 0 && tail.h > 0) || head.y < first.top - tolerance ||
      rightAtBottom < -tolerance || rightAtBottom > pad + tolerance ||
      topBelowHeader === undefined || Math.abs(tail.y - topBelowHeader) > tolerance ||
      tail.y + tail.h > second.bottom + tolerance) return;
  if (segments.some(parts => parts.some((box, index) => {
    const native = index ? tail : head;
    return box.pageIndex !== native.pageIndex || !Number.isFinite(box.w) || box.w <= 0 ||
      Math.abs(box.y - native.y) > tolerance || Math.abs(box.h - native.h) > tolerance ||
      Math.abs(box.w - parts[0].w) > tolerance;
  }))) return;
  const observed = Math.round((head.h + tail.h) * 100) / 100;
  if (observed < height - .5) return { observed, headHeight: head.h };
}

/** A blank vertical merge keeps the cuts established by its ordinary
 * neighbours, including a long first row that continues across sheets. */
export function sourceEmptyMergeCuts(
  doc: HwpDocument, address: [number, number, number], owner: PlainCell & { paddingBottom?: number },
  rows: readonly (readonly PlainCell[])[], boxes: readonly TableBox[],
  body: (page: number) => BodyBounds, painted: Map<string, HwpPaintedLine[]>,
): number[] {
  const [section, paragraph, controlIndex] = address;
  const tolerance = sourceCellBoundsTolerance;
  const plain = (cell: PlainCell) => !cell.isHeader && cell.colSpan === 1 && !cell.textDirection &&
    !cell.diagonalSlash && !cell.diagonalBackSlash;
  if (!plain(owner) || rows.length !== owner.rowSpan || rows.some(row =>
    row.length < 1 || row.some(cell => !plain(cell) || cell.rowSpan !== 1))) return [];
  const close = (a: number, b: number) => Math.abs(a - b) <= tolerance;
  const withinBody = ({ pageIndex, y, h, w }: TableBox) => {
    const { columns, top, bottom } = body(pageIndex);
    return columns === 1 && w > 0 && h > 0 && y >= top - tolerance && y + h <= bottom + tolerance;
  };
  const span = boxes.filter(box => box.cellIdx === owner.index).sort((a, b) => a.pageIndex - b.pageIndex);
  if (span.length < 3 || !span.every((box, i) =>
    box.pageIndex === span[0].pageIndex + i && close(box.w, span[0].w) && withinBody(box))) return [];
  const partsFor = (cell: PlainCell) => boxes.filter(box => box.cellIdx === cell.index)
    .sort((a, b) => a.pageIndex - b.pageIndex);

  const proof = (cell: PlainCell, parts: TableBox[], wholeParagraphs = false) => {
    const count = doc.getCellParagraphCount(...address, cell.index);
    const pages = new Set<number>();
    for (let p = 0; p < count; p++) {
      const path = JSON.stringify([{ controlIndex, cellIndex: cell.index, cellParaIndex: p }]);
      const literal = doc.getTextInCellByPath(section, paragraph, path, 0, 0xffffffff);
      const metric = JSON.parse(doc.getParagraphLineMetrics(section, paragraph, path));
      const unsupportedText = wholeParagraphs ? /[\x00-\x09\x0b-\x1f\ufffc]/u : /[\x00-\x1f\ufffc]/u;
      if (!metric.stored || metric.controlCount || !metric.lines?.length || unsupportedText.test(literal)) return false;
      if (!literal.trim()) continue;
      const lines = painted.get(`${section}:${paragraph}:${controlIndex}:${cell.index}:${p}`);
      if (!lines || lines.length !== metric.lines.length ||
          (wholeParagraphs && lines.some(line => line.page !== lines[0].page))) return false;
      let characters: string[] | undefined;
      for (const [i, line] of lines.entries()) {
        const box = parts.find(part => part.pageIndex === line.page);
        const storedStart = metric.lines[i].textStart;
        // Restoring a run can split leading spaces from the first ink.
        // Allow only literal spaces on this same stored line. Never skip
        // text, tabs, or the start of a following line across a page cut.
        const visibleStart = line.charStart === storedStart || (typeof line.charStart === 'number' &&
          Number.isInteger(line.charStart) && Number.isInteger(storedStart) && storedStart >= 0 &&
          line.charStart > storedStart && line.charStart < (characters ??= [...literal]).length &&
          (i + 1 === metric.lines.length || line.charStart < metric.lines[i + 1].textStart) &&
          characters.slice(storedStart, line.charStart).every(char => char === ' '));
        if (!box || !visibleStart || !(line.h > 0 &&
            line.y >= box.y - tolerance && line.y + line.h <= box.y + box.h + tolerance)) return false;
        pages.add(line.page);
      }
    }
    return pages.size === parts.length;
  };

  const twoPageCut = (head: TableBox, tail: TableBox, afterRow: number, wholeParagraphs = false) =>
    rows.find(group => group[0].row > afterRow && group.some(cell => {
      const parts = partsFor(cell);
      if (parts.length !== 2 || parts[0].pageIndex !== head.pageIndex || parts[1].pageIndex !== tail.pageIndex ||
          !parts.every(withinBody) || !close(parts[0].w, parts[1].w) ||
          parts[0].y < head.y - tolerance || !close(parts[0].y + parts[0].h, head.y + head.h) ||
          !close(parts[1].y, tail.y) || parts[1].y + parts[1].h > tail.y + tail.h + tolerance) return false;
      return proof(cell, parts, wholeParagraphs);
    }));

  try {
    const ownerPath = JSON.stringify([{ controlIndex, cellIndex: owner.index, cellParaIndex: 0 }]);
    if (doc.getCellParagraphCount(...address, owner.index) !== 1 ||
        doc.getTextInCellByPath(section, paragraph, ownerPath, 0, 0xffffffff) !== '' ||
        JSON.parse(doc.getParagraphLineMetrics(section, paragraph, ownerPath)).controlCount !== 0) return [];
    if (span.length > 3) {
      // On binary pages the blank merge can reserve its bottom
      // inset after the last neighbour ends. Require at least two
      // neighbours with identical cuts, and keep every ink check.
      const head = rows[0];
      for (const cell of head) {
        const parts = partsFor(cell);
        if (parts.length < 3 || parts.length >= span.length || !parts.every((part, i) =>
          part.pageIndex === span[i].pageIndex && close(part.w, parts[0].w) && close(part.y, span[i].y) &&
          withinBody(part) && part.h <= span[i].h + tolerance &&
          (i === parts.length - 1 || close(part.h, span[i].h) ||
            head.length > 1 && (owner.paddingBottom ?? 0) > 0 &&
            span[i].h - part.h <= (owner.paddingBottom ?? 0) / 75 + tolerance))) continue;
        if (!head.every(other => {
          const neighbours = partsFor(other);
          return neighbours.length === parts.length && neighbours.every((box, i) => box.pageIndex === parts[i].pageIndex &&
            close(box.y, parts[i].y) && close(box.h, parts[i].h) && withinBody(box));
        })) continue;
        if (!proof(cell, parts, true)) continue;
        const cuts = [cell.row];
        for (let page = parts.length - 1; page < span.length - 1; page++) {
          const row = twoPageCut(span[page], span[page + 1], cuts.at(-1)!, true);
          if (row) cuts.push(row[0].row);
        }
        return cuts;
      }
      return [];
    }
    const cuts: number[] = [];
    for (const [i, head] of span.slice(0, -1).entries()) {
      const tail = span[i + 1];
      const row = twoPageCut(head, tail, cuts.at(-1) ?? -1);
      if (!row) return [];
      cuts.push(row[0].row);
    }
    return cuts;
  } catch { return []; }
}
