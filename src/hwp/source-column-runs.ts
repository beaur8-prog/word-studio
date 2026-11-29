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
    if (parts?.length !== 2) return;
    const [a,b] = parts;
    if (a.text + b.text !== text || !a.text.endsWith('\u00a0') || !b.text.trim() ||
        a.charStart !== 0 || b.charStart !== Array.from(a.text).length ||
        ![a.x, a.y, a.h, b.x, b.y, b.h].every(Number.isFinite) || Math.min(a.h,b.h) <= 0 ||
        Math.abs(a.y-b.y) > .11 || Math.abs(a.h-b.h) > .11 || Math.abs(a.x+a.w-b.x) > .16 ||
        a.bold || b.bold || a.italic || b.italic || a.ratio !== b.ratio) return;
    const metrics = JSON.parse(doc.getParagraphLineMetrics(section, para, '[]'));
    if (!metrics.stored || metrics.controlCount !== 0 || metrics.lines?.length !== 1 || metrics.lines[0].textStart !== 0) return;
    const describe = (r: Paint): HwpColumnRun => ({ length: Array.from(r.text).length, width: r.w,
      font: r.fontFamily, size: Math.round(r.fontSize * 1.5), spacing: Math.round(r.letterSpacing * 15) });
    const authoredColumnRuns = { width: metrics.lines[0].width, indent, scale: Math.round(a.ratio * 100),
      runs: [describe(a), describe(b)] as [HwpColumnRun, HwpColumnRun] };
    if (!validHwpColumnRuns(authoredColumnRuns)) return;
    return { fingerprint: hwpWrapFingerprint(text), ends: [normalizeHwpWrapText(text).length], authoredColumnRuns };
  };
}
