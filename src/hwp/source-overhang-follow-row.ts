import type { HwpDocument } from '@rhwp/core';
import type { HwpTableContinuation } from '../hwp-table-continuation';
import { sourceCellBoundsTolerance, sourcePaintedCellBefore, type HwpPaintedLine } from './paragraph-layout';

type Cell = { index: number; col: number; rowSpan: number; colSpan: number; isHeader?: boolean;
  paddingTop: number; paddingBottom: number; borderBottom?: { type: number } };
type Box = { cellIdx: number; pageIndex: number; x: number; w: number; y: number; h: number };
type PageBody = { columns: number | undefined; top: number; bottom: number };

/** The preceding HWP row placed its first line below the body. After its
 * continuation the next row fills the sheet to within one line. Its first
 * fragment is consumed space, not the minimum space needed to begin it. */
export function sourceOverhangFollowRow(doc: HwpDocument, address: [number, number, number],
  placement: HwpTableContinuation | undefined, row: number, cells: readonly Cell[],
  boxesByRow: ReadonlyMap<number, readonly Box[]>, body: (page: number) => PageBody,
  painted: ReadonlyMap<string, HwpPaintedLine[]>, pitches: ReadonlyMap<string, number>) {
  const overhang = placement?.overhang;
  if (!placement || !overhang || placement.row + 1 !== row || cells.length !== 2 ||
      overhang.heads?.length !== cells.length || placement.cells.length !== cells.length ||
      cells.some((cell, i) => cell.col !== i || cell.rowSpan !== 1 || cell.colSpan !== 1 || cell.isHeader ||
        cell.borderBottom?.type !== 0 || !Number.isFinite(cell.paddingTop) || cell.paddingTop < 0 ||
        !Number.isFinite(cell.paddingBottom) || cell.paddingBottom < 0)) return;
  const previous = boxesByRow.get(placement.row), current = boxesByRow.get(row);
  if (previous?.length !== cells.length * 2 || current?.length !== cells.length * 2) return;
  const firstPage = overhang.page, paper = body(firstPage), tailPaper = body(firstPage + 1);
  const tolerance = sourceCellBoundsTolerance;
  const close = (a: number, b: number) => Math.abs(a - b) <= tolerance;
  const leading = current.find(box => box.pageIndex === firstPage);
  const trailing = current.find(box => box.pageIndex === firstPage + 1);
  if (!leading || !trailing || paper.columns !== 1 || tailPaper.columns !== 1 ||
      !(leading.y >= paper.top - tolerance && trailing.y >= tailPaper.top - tolerance &&
        leading.h > 0 && leading.h <= trailing.h && trailing.y + trailing.h <= tailPaper.bottom + tolerance)) return;

  const room = paper.bottom - leading.y - leading.h;
  const profiles = [];
  let commonPitch: number | undefined;
  let padding = 0;
  for (const cell of cells) {
    const head = current.find(box => box.pageIndex === firstPage && box.cellIdx === cell.index);
    const tail = current.find(box => box.pageIndex === firstPage + 1 && box.cellIdx === cell.index);
    const prior = head && previous.find(box => box.pageIndex === firstPage && close(box.x, head.x) && close(box.w, head.w));
    if (!head || !tail || !prior || !close(head.x, tail.x) || !close(head.w, tail.w) || !close(prior.y + prior.h, head.y) ||
        !close(head.y, leading.y) || !close(head.h, leading.h) ||
        !close(tail.y, trailing.y) || !close(tail.h, trailing.h)) return;
    const entry = [...address, cell.index] as [number, number, number, number];
    const firstLines = painted.get(entry.join(':') + ':0');
    if (!firstLines || firstLines.length < 2 || firstLines[0].page !== firstPage || firstLines[1].page !== firstPage) return;
    const pitch = firstLines[1].y - firstLines[0].y;
    if (!(pitch > 0 && room >= -tolerance && room < pitch - tolerance) ||
        commonPitch !== undefined && !close(commonPitch, pitch)) return;
    commonPitch ??= pitch;
    padding = Math.max(padding, (cell.paddingTop + cell.paddingBottom) / 75);
    // This also checks the pitch against the stored line advance, the first
    // painted character and every authored line break in both stories.
    const profile = sourcePaintedCellBefore(doc, entry, painted, pitches, [head, tail],
      cell.paddingTop / 75, cell.paddingBottom / 75, true);
    if (!profile || profile.terminalBlank || profile.cuts.length !== 1) return;
    for (let i = 0; i < profile.before.length; i++) {
      const properties = JSON.parse(doc.getCellParaPropertiesAt(...entry, i));
      if (properties.pageBreakBefore || properties.keepWithNext || properties.keepLines) return;
    }
    profiles.push(profile);
  }
  const owner = profiles.findIndex(story => story.fillsRow && !story.cuts[0].continuedLine);
  if (owner < 0 || profiles[1 - owner].fillsRow || !profiles[1 - owner].cuts[0].continuedLine) return;
  const fragment = Math.round((commonPitch! + padding) * 100) / 100;
  if (fragment >= leading.h) return;
  // Its first paragraph starts together with the row. Only later paragraph
  // gaps accumulate to the bottom of the last fragment in the owning cell.
  return { fragment, cell: cells[owner].index, before: [0, ...profiles[owner].before.slice(1)] };
}
