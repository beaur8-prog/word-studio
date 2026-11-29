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
export function measuredHwpColumns(cells: SourceCellWidth[], count: number, width: number, boxes: PaintedCellBox[]) {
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
  if (edges.every(edge => edge % 75 === 0)) return;
  if (edges[count] !== width || cells.some(c => edges[c.col+c.colSpan] - edges[c.col] !== c.width)) return;
  const cellPages = new Map<number, number>(), origins = new Map<number, number>();
  for (const box of boxes) {
    const cell = byIndex.get(box.cellIdx);
    if (!cell || !Number.isFinite(box.x) || !Number.isFinite(box.w) || Math.abs(box.w - cell.width / 75) > .11) return;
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
