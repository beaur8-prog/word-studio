import type { JSONContent } from '@tiptap/core';
import { activeHwpCellLine, cssPixels, hwpCellFontProfile } from './hwp-cell-line';
import { hwpWrapFingerprint, normalizeHwpWrapText, parseHwpSourceWrap, type HwpSourceWrap } from './hwp-text-advances';

type StoredLine = { textStart: number; height: number; spacing: number; verticalPosition: number; width: number };
type PaintedLine = { y: number; h: number; page: number };
type Box = { y: number; h: number; w: number; pageIndex: number };
const close = (a: number, b: number) => Math.abs(a - b) <= .16;

/** A naturally expanded, top-aligned HWP cell starts the first painted em at
 * its authored top inset. Word charges the extra exact-line leading above it. */
export function witnessHwpCellTopLeading(reference: HwpSourceWrap, literal: string, box: Box,
  painted: readonly PaintedLine[], metrics: { stored: boolean; controlCount: number; lines: StoredLine[] },
  top: number, bottom: number, row: number, pitch: number) {
  const { ends, cellWidth } = reference, lines = metrics.lines, last = painted.at(-1);
  const normalized = normalizeHwpWrapText(literal);
  if (!cellWidth || Object.keys(reference).length !== 3 || !metrics.stored || metrics.controlCount !== 0 ||
      !last || !Array.isArray(lines) || lines.length < 2 || lines.length !== ends.length || painted.length !== ends.length ||
      ends.at(-1) !== normalized.length || reference.fingerprint !== hwpWrapFingerprint(literal) ||
      !close(cellWidth.outer, box.w) || !(row > top + bottom && row < box.h && bottom > 0) ||
      !(pitch > last.h && pitch - last.h < top) || !close(last.y + last.h + bottom, box.y + box.h) ||
      !lines.every((line, index) => line.textStart >= 0 &&
        (index === 0 ? line.textStart === 0 : normalizeHwpWrapText(literal.slice(0, line.textStart)).length === ends[index - 1]) &&
        close(line.width, cellWidth.text) && close(line.height, last.h) && close(line.height + line.spacing, pitch) &&
        close(line.verticalPosition, index * pitch) && painted[index].page === box.pageIndex &&
        close(painted[index].h, line.height) && close(painted[index].y, box.y + top + line.verticalPosition))) return;
  return { top, bottom, row };
}

export type CellTopProjection = { top: number; twips: number };
export function projectedHwpCellTop(row: JSONContent, cell: JSONContent, width: number, inner: number): CellTopProjection | undefined {
  const p = cell.content?.[0], attrs = cell.attrs;
  if (row.content?.length !== 1 || row.attrs?.wordRowRule === 'exact' || cell.type !== 'tableCell' ||
      attrs?.verticalAlign !== 'top' || Number(attrs.rowspan || 1) !== 1 || Number(attrs.colspan || 1) !== 1 ||
      attrs.whiteSpace === 'nowrap' || cell.content?.length !== 1 || p?.type !== 'paragraph') return;
  const reference = parseHwpSourceWrap(p.attrs?.hwpSourceWrap), proof = reference?.cellTopLeading;
  const line = activeHwpCellLine(p.attrs);
  if (!proof || !reference?.cellWidth || !line || line.rule !== 'Percent' || !close(line.end, line.font) ||
      !close(line.base, line.advance) || !close(Number(row.attrs?.rowHeight), proof.row) ||
      !close(cssPixels(attrs.paddingTop) ?? NaN, proof.top) || !close(cssPixels(attrs.paddingBottom) ?? NaN, proof.bottom) ||
      Math.abs(width / 15 - reference.cellWidth.outer) > 1 || Math.abs(inner / 15 - reference.cellWidth.text) > 1 ||
      ['spaceBefore', 'spaceAfter', 'indent', 'firstLineIndent', 'rightIndent'].some(key => parseFloat(p.attrs?.[key] || '0') !== 0) ||
      !p.content?.every(run => run.type === 'text')) return;
  const font = hwpCellFontProfile(p, line);
  const story = p.content.map(run => run.text ?? '').join('');
  if (!font.uniform || !close(font.font, line.font) || hwpWrapFingerprint(story) !== reference.fingerprint) return;
  const twips = Math.round(proof.top * 15) - Math.round((line.advance - line.end) * 15);
  if (twips >= 0 && twips < Math.round(proof.top * 15)) return { top: proof.top, twips };
}

/** An explicit margin change in another editor wins over the authored inset. */
export function restoredHwpCellTop(value: string | null, standard: string, type: string) {
  const match = value?.match(/^(\d+(?:\.\d{1,4})?) (\d{1,5})$/);
  if (!match || type !== 'dxa' || !/^\d+$/.test(standard)) return;
  const top = Number(match[1]), twips = Number(match[2]);
  if (top > 0 && top <= 2000 && twips < Math.round(top * 15) && Number(standard) === twips) return top;
}
