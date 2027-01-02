import type { HwpDocument } from '@rhwp/core';

/** Resolve cumulative source edges before dividing merged cells. Treating each
 * colspan as equal columns destroys the narrow label grids used by HWP forms. */
export function hwpTableGrid(cells: Record<string, number>[], axis: 'col' | 'row', length: number): number[] {
  const edges: (number | undefined)[] = Array(length + 1); edges[0] = 0;
  for (let pass = 0; pass < 4; pass++) for (const cell of cells) {
    const start = cell[axis], end = start + cell[axis + 'Span'], size = cell[axis === 'col' ? 'width' : 'height'];
    if (edges[start] !== undefined && edges[end] === undefined) edges[end] = edges[start]! + size;
    else if (edges[end] !== undefined && edges[start] === undefined) edges[start] = Math.max(0, edges[end]! - size);
  }
  for (let i = 1; i <= length; i++) if (edges[i] === undefined) {
    let end = i + 1; while (end <= length && edges[end] === undefined) end++;
    const step = end <= length ? (edges[end]! - edges[i - 1]!) / (end - i + 1) : axis === 'col' ? 6000 : 1000;
    for (let j = i; j < end && j <= length; j++) edges[j] = edges[i - 1]! + step * (j - i + 1);
    i = end - 1;
  }
  return Array.from({ length }, (_, i) => Math.max(1, Math.round((edges[i + 1]! - edges[i]!) / 75 * 100) / 100));
}

type SourceCellWidth = { index: number; col: number; colSpan: number; width: number; isHeader?: boolean };

type SpanningCellHeight = { index: number; row: number; rowSpan: number; height: number; isHeader: boolean };
type RowBox = { cellIdx: number; pageIndex: number; y: number; h: number };

/** Automatic heights elsewhere in a table need not discard an intact
 * merged cell's minimum. The reader places its surplus in the final row.
 * Confirm every shared edge before assigning that row the remaining height. */
export function mergedCellFinalMinimum(owner: SpanningCellHeight, rows: readonly number[],
  cellsByRow: ReadonlyMap<number, readonly SpanningCellHeight[]>, boxesByRow: ReadonlyMap<number, readonly RowBox[]>,
  mergesByRow: ReadonlyMap<number, readonly number[]>) {
  const last = owner.row + owner.rowSpan - 1;
  if (owner.isHeader || owner.rowSpan < 2 || last >= rows.length || owner.height <= 0) return;
  const matches = boxesByRow.get(owner.row)?.filter(box => box.cellIdx === owner.index);
  if (matches?.length !== 1) return;
  const [span] = matches, close = (a: number, b: number) => Math.abs(a - b) <= .16;
  if (!close(span.h, owner.height / 75)) return;
  let used = 0;
  for (let i = owner.row; i <= last; i++) {
    const active = mergesByRow.get(i), peers = cellsByRow.get(i)?.filter(c => c.index !== owner.index);
    if (active?.length !== 1 || active[0] !== owner.index || !peers?.length ||
        peers.some(c => c.isHeader || c.rowSpan !== 1 || !(c.height > 0))) return;
    const largest = Math.max(...peers.map(c => c.height));
    if (!close(rows[i], largest / 75)) return;
    const height = i === last ? owner.height - used : largest;
    if (i === last && height / 75 <= rows[i] + .16) return;
    const boxes = boxesByRow.get(i)?.filter(b => b.cellIdx !== owner.index);
    if (!boxes || boxes.length !== peers.length || !peers.every(c => boxes.some(b => b.cellIdx === c.index &&
        b.pageIndex === span.pageIndex && close(b.y, span.y + used / 75) && close(b.h, height / 75)))) return;
    if (i === last) return height / 75;
    used += height;
  }
}

type PaintedCellBox = { cellIdx: number; pageIndex: number; x: number; w: number };

/** A merged width constrains the difference between two grid coordinates.
 * Edges that cannot be reached from the origin have no unique position. */
function mergedColumnEdges(cells: SourceCellWidth[], count: number): number[] | undefined {
  const links: { at: number; delta: number }[][] = Array.from({ length: count + 1 }, () => []);
  for (const { col, colSpan, width } of cells) {
    links[col].push({ at: col + colSpan, delta: width });
    links[col + colSpan].push({ at: col, delta: -width });
  }
  const edges = Array<number>(count + 1).fill(NaN), pending = [0];
  edges[0] = 0;
  while (pending.length) {
    const from = pending.pop()!;
    for (const { at, delta } of links[from]) {
      const end = edges[from] + delta;
      if (Number.isNaN(edges[at])) { edges[at] = end; pending.push(at); }
      else if (edges[at] !== end) return;
    }
  }
  if (edges.every((v,i) => Number.isFinite(v) && (!i || v - edges[i-1] >= 75))) return edges;
}

/** Use authored units where every cell agrees with one physical grid.
 * Round the absolute edges to twips once, including borders of merged cells. */
export function measuredHwpColumns(cells: SourceCellWidth[], count: number, width: number, boxes: PaintedCellBox[], compact = false) {
  if (!boxes.length || !(count > 0) || !Number.isInteger(width) || width <= 0 || width > 158400) return;
  const raw = new Array<number>(count).fill(0);
  const byIndex = new Map<number, SourceCellWidth>();
  for (const cell of cells) {
    if (!Number.isSafeInteger(cell.width) || cell.width < 75 || !Number.isInteger(cell.col) || !Number.isInteger(cell.colSpan) || cell.colSpan < 1 || cell.col < 0 || cell.col + cell.colSpan > count) return;
    if (cell.colSpan === 1) raw[cell.col] = cell.width;
    byIndex.set(cell.index, cell);
  }
  let edges: number[];
  if (raw.includes(0)) {
    const proven = mergedColumnEdges(cells, count);
    if (!proven) return;
    edges = proven;
  } else {
    edges = [0];
    for (const n of raw) edges.push(edges[edges.length - 1] + n);
  }
  if (!compact && edges.every(edge => edge % 75 === 0)) return;
  if (edges[count] !== width || cells.some(c => edges[c.col+c.colSpan] - edges[c.col] !== c.width)) return;
  // A reloaded single-page form can round the two stroked edges
  // independently to tenths of a pixel. Its integer column widths
  // still need an explicit measure if they reach the page margin.
  const tolerance = compact ? .21 : .11;
  const cellPages = new Map<number, number>(), origins = new Map<number, number>();
  for (const box of boxes) {
    const cell = byIndex.get(box.cellIdx);
    if (!cell || !Number.isFinite(box.x) || !Number.isFinite(box.w) || Math.abs(box.w - cell.width / 75) > tolerance) return;
    const origin = box.x - edges[cell.col] / 75;
    if (Math.abs(origin - (origins.get(box.pageIndex) ?? origin)) > .11) return;
    origins.set(box.pageIndex, origin);
    // Repeated header copies describe one complete cell. A body cell split
    // across sheets additionally depends on the live line-fitting policy.
    const firstPage = cellPages.get(cell.index);
    if (firstPage !== undefined && firstPage !== box.pageIndex && !cell.isHeader) return;
    cellPages.set(cell.index, box.pageIndex);
  }
  if (cellPages.size !== cells.length) return;
  const twips = edges.map(n => Math.round(n / 5));
  return raw.map((_,i) => (twips[i+1] - twips[i]) / 15);
}

// A heading printed on every sheet is independent evidence for an
// authored overhang. Only use this after measuredHwpColumns proved every
// cell edge (including vertical merges and all repeated copies). A single
// page's margin cannot authorize the remaining sheets.
export function repeatedGridBodyWidth(doc: Pick<HwpDocument, 'getPageInfo'>,
    boxes: readonly PaintedCellBox[], cells: readonly SourceCellWidth[], width: number) {
  const first = cells.find(c => c.isHeader && c.col === 0);
  if (!first || boxes.length <= cells.length) return;
  const papers = new Map<number, { width: number; right: number; x: number }>();
  const starts = new Set<number>();
  let body = 0;
  for (const box of boxes) {
    let paper = papers.get(box.pageIndex);
    if (!paper) {
      const info = JSON.parse(doc.getPageInfo(box.pageIndex));
      const col = info.columns?.length === 1 && info.columns[0];
      if (!col || !(col.width > 0 && col.x >= 0 && width > col.width &&
          width <= col.width + 10 && col.x + width <= info.width) ||
          (body && Math.abs(col.width - body) > .1)) return;
      body = col.width;
      paper = { width: info.width, right: col.x + width, x: col.x };
      papers.set(box.pageIndex, paper);
    }
    if (box.x < paper.x - .11 || box.x + box.w > paper.width + .11) return;
    if (box.cellIdx === first.index) {
      if (starts.has(box.pageIndex) || paper.right + box.x - paper.x > paper.width + .11) return;
      starts.add(box.pageIndex);
    }
  }
  if (papers.size >= 2 && starts.size === papers.size) return body;
}

type GridReader = Pick<HwpDocument, 'getPageInfo' | 'getCellParagraphCount' | 'getParagraphLineMetrics' |
  'getTextInCellByPath' | 'getCellParaPropertiesAt'>;
type VerticalCell = SourceCellWidth & { rowSpan: number; textDirection: number; paddingLeft: number; paddingRight: number };

/** A vertically merged table can intentionally use part of the paper margin.
 * After measuredHwpColumns has verified every painted edge, keep the rounded
 * editor columns only if the line measures independently prove the full grid.
 * Empty cells and split pages cannot supply that evidence. */
export function measuredVerticalOverhang(doc: GridReader, section: number, para: number, control: number,
  columns: number[], cells: VerticalCell[], boxes: PaintedCellBox[]) {
  if (columns.length < 2 || !boxes.length || boxes.length !== cells.length || !cells.some(c => c.rowSpan > 1) ||
      cells.some(c => c.textDirection || c.colSpan !== 1) || boxes.some(b => b.pageIndex !== boxes[0].pageIndex)) return;
  try {
    const page = JSON.parse(doc.getPageInfo(boxes[0].pageIndex));
    const body = page.columns?.length === 1 ? Number(page.columns[0].width) : 0;
    const total = columns.reduce((sum, width) => sum + Math.max(1, Math.round(width)), 0);
    const left = boxes.reduce((x, b) => Math.min(x, b.x), Infinity);
    if (!(body > 0 && total > body + 1 && total <= page.width - page.bodyLeft &&
        left >= 0 && left + total <= page.width && boxes.every(b => b.x + b.w <= page.width + .1))) return;
    for (const cell of cells) {
      const count = doc.getCellParagraphCount(section, para, control, cell.index);
      const width = (cell.width - cell.paddingLeft - cell.paddingRight) / 75;
      if (!(count > 0 && width > 0 && Math.abs(Math.round(columns[cell.col]) - cell.width / 75) <= .51)) return;
      for (let i = 0; i < count; i++) {
        const path = JSON.stringify([{ controlIndex: control, cellIndex: cell.index, cellParaIndex: i }]);
        const props = JSON.parse(doc.getCellParaPropertiesAt(section, para, control, cell.index, i));
        if (props.marginLeft || props.marginRight || props.indent || props.headType !== 'None' || props.tabStops?.length) return;
        const metrics = JSON.parse(doc.getParagraphLineMetrics(section, para, path));
        if (!metrics.stored || metrics.controlCount || !metrics.lines?.length || metrics.lines[0].textStart !== 0) return;
        const text = doc.getTextInCellByPath(section, para, path, 0, 0xffffffff);
        if (!text.trim() || /[\x00-\x1f]/.test(text)) return;
        let start = -1;
        for (const line of metrics.lines) {
          if (!(Number.isInteger(line.textStart) && line.textStart > start && line.textStart < text.length &&
              Math.abs(line.width - width) <= .11)) return;
          start = line.textStart;
        }
      }
    }
    return total * 15 + ' ' + Math.round(body * 15);
  } catch { return; }
}

type SourceLineRun = { text?: string; w: number; h: number; y: number; charStart?: number; charX?: number[] };

/** Both cell widths must fit every original line, and neither can also
 * fit the first visible character of the following line. Require the
 * complete source characters and line offsets before comparing advances. */
export function widthsPreserveSoftWrap(literal: string, lines: { textStart: number }[], runs: SourceLineRun[],
  previous: number, measured: number, tolerance: number): boolean {
  const narrow = Math.min(previous, measured), wide = Math.max(previous, measured);
  if (!(narrow > 0) || lines.length <= 1 || runs.length !== lines.length ||
      /[\t\r\n]/.test(literal) || runs.map(run => run.text).join('') !== literal) return false;
  let offset = 0;
  for (const [i, run] of runs.entries()) {
    if (!run.text || run.charStart !== offset || lines[i].textStart !== offset ||
        !(run.h > 0 && run.w > 0 && run.w + tolerance < narrow)) return false;
    const chars = Array.from(run.text), advances = run.charX;
    if (!advances || advances.length !== chars.length + 1 || advances[0] !== 0 ||
        !advances.every((v,j) => Number.isFinite(v) && (!j || v >= advances[j-1])) ||
        Math.abs(advances[chars.length] - run.w) > tolerance) return false;
    if (i && (!chars[0].trim() || runs[i-1].y >= run.y ||
        runs[i-1].w + advances[1] <= wide + tolerance)) return false;
    offset += chars.length;
  }
  return true;
}
