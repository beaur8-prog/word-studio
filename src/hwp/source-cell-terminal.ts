import type { HwpDocument } from '@rhwp/core';
import type { HwpAuthoredCellTerminal } from '../hwp-cell-line';
import { hwpWrapFingerprint } from '../hwp-text-advances';
import type { HwpPaintedLine } from './paragraph-layout';

type CellBox = { cellIdx: number; pageIndex: number; y: number; h: number; w: number };
type CellPadding = { paddingTop: number; paddingBottom: number; paddingLeft: number; paddingRight: number };

/** Repeated headings and whole-row cuts identify the floating, continuous
 * table layout. A body cell must be witnessed as a single box. */
export function sourceTableTerminalBoxes(properties: Record<string, unknown>, boxes: readonly CellBox[]) {
  const inset = Number(properties.outerTop), offset = Number(properties.vertOffset);
  const symmetricInset = inset > 0 && offset > 0 && offset <= inset &&
    properties.outerBottom === inset && properties.outerLeft === inset && properties.outerRight === inset &&
    properties.vertAlign === 'Top' && properties.horzRelTo === 'Column' &&
    properties.horzAlign === 'Left' && properties.horzOffset === 0;
  const flushPlacement = properties.vertOffset === 0 && properties.outerTop === 0 && properties.outerBottom === 0;
  if (properties.treatAsChar || !properties.repeatHeader || properties.pageBreak !== 1 || properties.cellSpacing !== 0 ||
      properties.hasCaption || properties.allowOverlap || properties.textWrap !== 'TopAndBottom' ||
      properties.vertRelTo !== 'Para' || (!flushPlacement && !symmetricInset) ||
      new Set(boxes.map(box => box.pageIndex)).size < 2) return;
  const byCell = new Map<number, CellBox | null>();
  for (const box of boxes) byCell.set(box.cellIdx, byCell.has(box.cellIdx) ? null : box);
  return byCell;
}

/**
 * Painted bounds are rounded to tenths of a pixel. When the unrounded stored
 * line and the original cell's available height both equal the character em,
 * that distance is a stronger measure of the final line, including empty cells.
 */
export function sourceIntactCellInkHeight(readLines: () => string, cell: CellPadding & { height: number },
  fontSize: number, box: CellBox, painted: readonly HwpPaintedLine[]) {
  if (!Number.isSafeInteger(fontSize) || fontSize <= 0 || cell.height - cell.paddingTop - cell.paddingBottom !== fontSize ||
      painted.length !== 1) return;
  const [line] = painted, height = fontSize / 75;
  if (line.page !== box.pageIndex || Math.abs(box.h - cell.height / 75) > .051 ||
      Math.abs(line.h - height) > .051 || Math.abs(line.y - box.y - cell.paddingTop / 75) > .12 ||
      Math.abs(line.y + line.h - box.y - box.h + cell.paddingBottom / 75) > .12) return;
  try {
    const metrics = JSON.parse(readLines()), stored = metrics.lines?.[0];
    if (metrics.stored && metrics.controlCount === 0 && metrics.lines?.length === 1 && stored?.textStart === 0 &&
        Math.abs(stored.height - height) < .00001 && Math.abs(stored.textHeight - height) < .00001) return height;
  } catch { /* Unavailable stored metrics leave the existing painted height intact. */ }
}

export function sourceCellTerminal(doc: HwpDocument, section: number, paragraph: number, control: number, index: number,
  cell: CellPadding, box: CellBox, painted: readonly HwpPaintedLine[], middle: boolean): HwpAuthoredCellTerminal | undefined {
  // Reader boxes are reported to a tenth of a px. Compare the independently
  // stored line, its painted location and the cell's available unpadded area.
  const tolerance = .12;
  const [line] = painted;
  if (painted.length !== 1 || line.page !== box.pageIndex || line.y < box.y - tolerance ||
      line.y + line.h > box.y + box.h + tolerance || box.w > 2000 || box.h > 2000) return;
  const innerHeight = box.h - (cell.paddingTop + cell.paddingBottom) / 75;
  const innerWidth = box.w - (cell.paddingLeft + cell.paddingRight) / 75;
  if (line.h > innerHeight + tolerance || !(innerWidth > 0)) return;
  const address = JSON.stringify([{ controlIndex: control, cellIndex: index, cellParaIndex: 0 }]);
  const metrics = JSON.parse(doc.getParagraphLineMetrics(section, paragraph, address));
  const stored = metrics.lines?.[0];
  if (!metrics.stored || metrics.controlCount || metrics.lines?.length !== 1 || stored.textStart !== 0 ||
      Math.abs(stored.height - line.h) > tolerance || Math.abs(stored.width - innerWidth) > tolerance) return;
  const text = doc.getTextInCellByPath(section, paragraph, address, 0, 0xffffffff);
  if (!text.trim() || text.length > 256 || /[\u0000-\u001f\ufffc]/u.test(text)) return;
  return { text: hwpWrapFingerprint(text), width: box.w, row: box.h, ...(middle ? { middle: true } : {}) };
}
