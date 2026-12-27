import type { HwpDocument } from '@rhwp/core';
import { hwpWrapFingerprint, normalizeHwpWrapText, parseHwpSourceWrap } from '../hwp-text-advances';
import type { HwpPaintedLine } from './paragraph-layout';

/** A leading HWP column definition occupies eight UTF-16 units in the
 * stored line array and none in the visible text. Use the actual painted
 * offsets, and only when the two independent sets agree on every line. */
export function columnDefinitionWrap(doc: HwpDocument, section: number, para: number, address: string,
  ink: HwpPaintedLine[] | undefined, html: string, visible: string, width: number) {
  if (!ink || ink.length < 2 || ink.length > 10 || visible.length > 1000 ||
      !/^(?:<span\b[^>]*>|<(?:b|strong)>)*<!--\s*rhwp:[^>]*\bColumnDef\b[^>]*-->/.test(html) ||
      /<(?:img|svg|table|br|sup|sub|a)\b|<!--[^>]*-->[\s\S]*<!--/.test(html) ||
      /[\r\n\t\ufffc\ud800-\udfff]/.test(visible) || !/[가-힣]/.test(visible) || !visible.includes(' ')) return;
  try {
    const raw = doc.getTextInCellByPath(section, para, address, 0, 0xffffffff);
    const stored = JSON.parse(doc.getParagraphLineMetrics(section, para, address));
    if (raw !== visible || !stored.stored || stored.controlCount !== 1 || stored.tables?.length ||
        stored.lines?.length !== ink.length || !ink.every(({ page, charStart: start, y }, i) =>
          page === ink[0].page && start !== undefined && Number.isInteger(start) && start < raw.length &&
          (i ? start > ink[i - 1].charStart! && y > ink[i - 1].y : start === 0) &&
          Math.abs(stored.lines[i].width - width) < .1 && stored.lines[i].textStart === start + (i ? 8 : 0))) return;
    const ends = ink.map((_, i) => normalizeHwpWrapText(raw.slice(0, ink[i + 1]?.charStart)).length);
    const json = JSON.stringify({ fingerprint: hwpWrapFingerprint(raw), ends });
    if (parseHwpSourceWrap(json)) return json;
  } catch { /* Optional ink evidence. Keep the original paragraph if absent. */ }
}

// A floating grid anchored to a final space can be separated from the
// preceding line by a large authored gap. In the flowing Word version
// the anchor is still a line. Leave room for it within the gap.
export function finalGridGap(doc: HwpDocument, section: number, para: number, controlIndex: number, cellIndex: number,
  cellParaIndex: number, cellWidth: number) {
  try {
    const host = { controlIndex, cellIndex, cellParaIndex };
    const address = JSON.stringify([host]);
    if (!/^ {1,8}$/.test(doc.getTextInCellByPath(section, para, address, 0, 0xffffffff))) return;
    const anchor = JSON.parse(doc.getParagraphLineMetrics(section, para, address));
    const grid = anchor.tables?.[0];
    if (!anchor.stored || anchor.controlCount !== 1 || anchor.tables?.length !== 1 || !grid || grid.inline !== false || anchor.lines?.length !== 1) return;
    const previous = JSON.stringify([{ ...host, cellParaIndex: cellParaIndex - 1 }]);
    const prior = JSON.parse(doc.getParagraphLineMetrics(section, para, previous));
    if (!prior.stored || prior.controlCount || prior.lines?.length !== 1 ||
        JSON.parse(doc.getCellParaPropertiesAtByPath(section, para, previous)).spacingAfter ||
        !doc.getTextInCellByPath(section, para, previous, 0, 0xffffffff).trim()) return;
    const line = prior.lines[0], current = anchor.lines[0];
    const jump = current.verticalPosition - line.verticalPosition + grid.outerTop;
    const gap = jump - line.height - line.spacing - current.height;
    if (!(line.height > 0 && current.height > 0 && gap > current.height && gap < 1000 && line.spacing >= 0)) return;
    const path = JSON.stringify([host, { controlIndex: grid.index, cellIndex: 0, cellParaIndex: 0 }]);
    const boxes = JSON.parse(doc.getTableCellBboxesByPath(section, para, path));
    if (boxes.length !== 1) return;
    const box = boxes[0];
    const before = JSON.parse(doc.getCursorRectByPath(section, para, previous, 0));
    const at = JSON.parse(doc.getCursorRectByPath(section, para, address, 0));
    const bounds = before.cellBounds;
    if (bounds && at.cellBounds && !before.cellOverflowed && !at.cellOverflowed && at.pageIndex === box.pageIndex &&
        before.pageIndex === box.pageIndex && Math.abs(bounds.w - cellWidth) <= .12 &&
        Math.abs(at.cellBounds.y - bounds.y) <= .12 && Math.abs(at.cellBounds.x - bounds.x) <= .12 &&
        Math.abs(at.cellBounds.w - bounds.w) <= .12 && Math.abs(at.cellBounds.h - bounds.h) <= .12 &&
        Math.abs(at.y - box.y) <= .12 && Math.abs(box.y - before.y - jump) <= .2 &&
        box.x >= bounds.x && box.x + box.w <= bounds.x + bounds.w + .1 &&
        box.w > .8 * bounds.w && box.h > 0 && box.y + box.h + current.height <= bounds.y + bounds.h)
      return Math.round(gap * 15) / 15;
  } catch { /* Keep the ordinary flow when cell geometry is unavailable. */ }
}
