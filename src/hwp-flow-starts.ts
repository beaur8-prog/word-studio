import { parseFlowGrid } from './hwp-flow-grid';
import type { HwpTableContinuation } from './hwp-table-continuation';

// The native reader sometimes measures a boundary *between* rows, e.g.
// when only a few pixels remain below a long split cell. Neither forced
// breaks in the cell text nor a fixed row height can express that reliably.
// Keep this as a relative, layout-only hint. A new body size, a changed
// table or a missing cell measurement falls back to live pagination.
export function measuredRowStarts(
  raw: unknown,
  continuation: HwpTableContinuation | undefined,
  rows: number,
  heads: number,
  width: number,
  height: number,
): ReadonlyMap<number, number> | undefined {
  if (
    !raw ||
    !continuation ||
    !heads ||
    heads + 1 >= rows ||
    rows !== continuation.rows ||
    !Number.isFinite(width) ||
    !Number.isFinite(height) ||
    Math.abs(continuation.bodyWidth - width) > 1.5 ||
    Math.abs(continuation.bodyHeight - height) > 1.5
  )
    return;
  const grid = parseFlowGrid(raw);
  if (
    !grid ||
    grid[7] ||
    grid[3][0][0] !== rows ||
    Math.abs(continuation.bodyWidth - grid[0] / 75) > 0.5 ||
    Math.abs(continuation.bodyHeight - grid[1] / 75) > 0.5
  )
    return;
  const columns = grid[3][0][1];
  if (columns !== continuation.cells.length) return;
  // Entries have already been verified as unique and in row / column order.
  const ranges = new Map<number, (typeof grid)[6]>();
  for (const cut of grid[6]) {
    const row = ranges.get(cut[0]);
    if (row) row.push(cut);
    else ranges.set(cut[0], [cut]);
  }
  const last = ranges.get(0)?.[0][3];
  if (!last) return;
  for (let row = 0; row < heads; row++) {
    const heading = ranges.get(row);
    if (heading?.length !== columns || !heading.every((cut) => cut[2] === 0 && cut[3] === last)) return;
  }
  const starts = new Map<number, number>();
  for (const [row, cells] of ranges) {
    if (row <= heads || cells.length !== columns) continue;
    const start = cells[0][2],
      previous = ranges.get(row - 1);
    if (
      start &&
      start <= last &&
      previous?.length === columns &&
      previous.every((cut) => cut[3] === start - 1) &&
      cells.every((cut) => cut[2] === start)
    )
      starts.set(row, start);
  }
  return starts.size ? starts : undefined;
}
