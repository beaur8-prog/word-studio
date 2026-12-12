import type { HwpDocument } from '@rhwp/core';
import type { DocumentTabStop } from './document-tabs';
import { hwpWrapFingerprint } from './hwp-text-advances';

export type HwpTabbedColumnTail = {
  width: number;
  left: number;
  hanging: number;
  fingerprint: string;
  stops: string;
};

export function tabStopFingerprint(stops: readonly DocumentTabStop[]) {
  return hwpWrapFingerprint(JSON.stringify(stops.map(stop =>
    [Math.round(stop.position * 15), stop.type, stop.leader || ''])));
}

/** A hanging, tab-separated line may fit above the footer by its glyph box.
 * Verify the actual two column origins and the native stored line, including
 * its available width after the first-line inset. */
export function sourceTabbedColumnTail(doc: HwpDocument, section: number, para: number,
  font: number, base: number, left: number, hanging: number, stops?: readonly DocumentTabStop[]): HwpTabbedColumnTail | undefined {
  if (!(left >= 0 && hanging >= 0 && font > 0 && base > font) || !stops?.length) return;
  try {
    const cursor = JSON.parse(doc.getCursorRect(section, para, 0));
    const next = JSON.parse(doc.getCursorRect(section, para + 1, 0));
    const page = JSON.parse(doc.getPageInfo(cursor.pageIndex));
    if (next.pageIndex !== cursor.pageIndex || page.columns?.length !== 2) return;
    const [first, second] = page.columns;
    const room = page.footerArea?.y - cursor.y;
    if (!(room >= font - .1 && room < base - .1 && Math.abs(cursor.height - font) <= .15 &&
        Math.abs(cursor.x - first.x - left) <= .15 && Math.abs(next.x - second.x) <= .15 &&
        next.y < cursor.y && second.x >= first.x + first.width - .15)) return;
    const metric = JSON.parse(doc.getParagraphLineMetrics(section, para, '[]')), line = metric.lines?.[0];
    if (!metric.stored || metric.controlCount !== 0 || metric.lines.length !== 1 || line.textStart !== 0 ||
        !(line.baseline > 0 && line.baseline <= font && Math.abs(line.height - font) <= .1 &&
        Math.abs(line.textHeight - font) <= .1 && Math.abs(line.height + line.spacing - base) <= .1 &&
        Math.abs(page.marginTop + page.marginHeader + line.verticalPosition - cursor.y) <= .15 &&
        Math.abs(first.width - left - line.width) <= .15)) return;
    const text = doc.getTextRange(section, para, 0, 0xffffffff);
    if (!text.includes('\t') || text.split('\t').some(part => !part.trim()) || /[\r\n]/.test(text)) return;
    return { width:first.width, left, hanging, fingerprint:hwpWrapFingerprint(text), stops:tabStopFingerprint(stops) };
  } catch { return; }
}
