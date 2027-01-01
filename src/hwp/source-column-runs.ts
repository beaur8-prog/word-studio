import { sourceCellBoundsTolerance } from './paragraph-layout';
import type { NativeCellInkRun } from './source-caption-cell-line';
import type { HwpDocument } from '@rhwp/core';
import { hwpWrapFingerprint, normalizeHwpWrapText, type HwpSourceWrap } from '../hwp-text-advances';
import { validHwpColumnRuns, type HwpColumnRun } from '../hwp-column-runs';

type Paint = { secIdx: number; paraIdx: number; parentParaIdx?: number; headerFooter?: boolean; cellPath?: unknown[];
  charStart: number; text: string; x: number; y: number; h: number; w: number; bold: boolean; italic: boolean;
  ratio: number; fontFamily: string; fontSize: number; letterSpacing: number };

/** Page text layout is relatively large. Keep just the most recently
 * requested two-column page while walking body paragraphs in source order. */
export function sourceColumnRuns(doc: HwpDocument) {
  let previousPage = -1;
  const paragraphs = new Map<string, Paint[]>();
  return (page: number, section: number, para: number, text: string, indent: number): HwpSourceWrap | undefined => {
    if (!text.includes('\u00a0') || /[\t\r\n]/.test(text) || text.length > 1024) return;
    if (page !== previousPage) {
      paragraphs.clear();
      previousPage = page;
      if (JSON.parse(doc.getPageInfo(page)).columns?.length === 2) {
        const runs: Paint[] = JSON.parse(doc.getPageTextLayout(page)).runs;
        for (const run of runs) {
          if (run.headerFooter || run.parentParaIdx != null || run.cellPath?.length) continue;
          const key = run.secIdx + ':' + run.paraIdx;
          const parts = paragraphs.get(key);
          if (parts) parts.push(run);
          else paragraphs.set(key, [run]);
        }
      }
    }
    const parts = paragraphs.get(section + ':' + para);
    if (!parts || parts.length < 2 || parts.length > 6 || parts.map(r => r.text).join('') !== text) return;
    // A label, body and embedded Latin digits may share a baseline,
    // but use different widths and character scales. Never guess a run
    // boundary, or combine painted text from separate source lines.
    const a = parts[0];
    if (!a.text.endsWith('\u00a0')) return;
    let start = 0, x = a.x;
    for (const r of parts) {
      if (r.charStart !== start || !r.text.trim() || r.bold || r.italic ||
          ![r.x, r.y, r.h, r.w].every(Number.isFinite) || r.h <= 0 ||
          Math.abs(r.y - a.y) > .11 || Math.abs(r.h - a.h) > .11 || Math.abs(r.x - x) > .16) return;
      start += Array.from(r.text).length;
      x = r.x + r.w;
    }
    const metrics = JSON.parse(doc.getParagraphLineMetrics(section, para, '[]'));
    if (!metrics.stored || metrics.controlCount !== 0 || metrics.lines?.length !== 1 || metrics.lines[0].textStart !== 0) return;
    const describe = (r: Paint): HwpColumnRun => ({ length: Array.from(r.text).length, width: r.w,
      ...(r.ratio === a.ratio ? {} : { scale: Math.round(r.ratio * 100) }),
      font: r.fontFamily, size: Math.round(r.fontSize * 1.5), spacing: Math.round(r.letterSpacing * 15) });
    const authoredColumnRuns = { width: metrics.lines[0].width, indent, scale: Math.round(a.ratio * 100),
      runs: parts.map(describe) };
    if (!validHwpColumnRuns(authoredColumnRuns)) return;
    return { fingerprint: hwpWrapFingerprint(text), ends: [normalizeHwpWrapText(text).length], authoredColumnRuns };
  };
}

type PaintedBox = { pageIndex: number; x: number; y: number; w: number; h: number };

/** A row can inherit its usable width from neighbours of a blank vertical
 * merge only when the source paints them beside the same interior band. */
export function rowInsidePaintedMerge(owner: PaintedBox, row: readonly PaintedBox[]) {
  const near = (a: number, b: number) => Math.abs(a - b) <= sourceCellBoundsTolerance;
  if (!row.length || !(owner.w > 0 && owner.h > 0)) return false;
  const first = row[0];
  return first.y > owner.y + sourceCellBoundsTolerance &&
    first.y + first.h < owner.y + owner.h - sourceCellBoundsTolerance &&
    row.every(box => box.pageIndex === owner.pageIndex && box.w > 0 && box.h > 0 &&
      near(box.y, first.y) && near(box.h, first.h) &&
      (box.x >= owner.x + owner.w - sourceCellBoundsTolerance ||
       box.x + box.w <= owner.x + sourceCellBoundsTolerance)) &&
    row.some(box => near(box.x, owner.x + owner.w) || near(box.x + box.w, owner.x));
}

/** A justified line can reach both authored cell insets using two different
 * typefaces. Record native advances only for a complete, unbroken line. */
export function sourceJustifiedCellRuns(doc: HwpDocument, address: [number, number, number, number, number],
  box: { x: number; y: number; w: number; h: number }, left: number, right: number,
  paint: readonly NativeCellInkRun[], indent = 0, alignedLeft = false): HwpSourceWrap | undefined {
  const [section, para, control, cell, index] = address;
  const parts = paint.filter(r => r.secIdx === section && r.parentParaIdx === para &&
    r.cellPath?.length === 1 && r.cellPath[0].controlIndex === control &&
    r.cellPath[0].cellIndex === cell && r.cellPath[0].cellParaIndex === index);
  if (parts.length !== 2) return;
  const [a,b] = parts;
  if (!a.text?.endsWith(' ') || !b.text?.trim() || a.charStart !== 0 ||
      b.charStart !== Array.from(a.text).length || a.ratio !== b.ratio ||
      !parts.every(r => r.bold === false && r.italic === false && r.h > 0 && r.w > 0 &&
        Number.isFinite(r.x) && r.y >= box.y - .16 && r.y + r.h <= box.y + box.h + .16) ||
      Math.abs(a.y - b.y) > .11 || Math.abs(a.h - b.h) > .11 ||
      Math.abs(a.x + a.w - b.x) > .16) return;
  const path = JSON.stringify([{controlIndex: control, cellIndex: cell, cellParaIndex: index}]);
  const literal = doc.getTextInCellByPath(section, para, path, 0, 0xffffffff);
  if (literal !== a.text + b.text || /[\u0000-\u001f\ufffc]/u.test(literal)) return;
  const metrics = JSON.parse(doc.getParagraphLineMetrics(section, para, path));
  if (!metrics.stored || metrics.controlCount || metrics.lines?.length !== 1 || metrics.lines[0].textStart !== 0) return;
  const width = metrics.lines[0].width;
  if (Math.abs(width - (box.w - left - right)) > .16) return;
  const leftInset = a.x - box.x, rightInset = box.x + box.w - b.x - b.w;
  const inkWidth = a.w + b.w;
  if (alignedLeft) {
    // Some left-aligned labels extend equally into both cell insets. Keep
    // the stored text width and the larger painted width independently.
    if (indent !== 0 || Math.abs(left - right) > .16 || !(leftInset > 0 && rightInset > 0) ||
        Math.abs(leftInset - rightInset) > .16 || !(leftInset < left - .16 && rightInset < right - .16) ||
        !(inkWidth > width && inkWidth < box.w)) return;
  } else if (Math.abs(leftInset - left) > .16 || Math.abs(rightInset - right) > .16 ||
      Math.abs(width - inkWidth) > .16) return;
  const describe = (r: NativeCellInkRun): HwpColumnRun => ({ length: Array.from(r.text!).length, width: r.w,
    font: r.fontFamily ?? '', size: Math.round(Number(r.fontSize) * 1.5), spacing: Math.round(Number(r.letterSpacing) * 15) });
  const authoredCellRuns = { width: alignedLeft ? inkWidth : width, ...(alignedLeft ? { leftInset } : {}), indent, scale: Math.round(Number(a.ratio) * 100),
    runs: [describe(a), describe(b)] as [HwpColumnRun,HwpColumnRun] };
  if (!validHwpColumnRuns(authoredCellRuns, true)) return;
  return { fingerprint: hwpWrapFingerprint(literal), ends: [normalizeHwpWrapText(literal).length],
    cellWidth: { outer: box.w, text: width }, authoredCellRuns };
}
