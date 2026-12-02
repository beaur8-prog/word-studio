import type { HwpBodyLine } from './hwp-body-line';
import type { HwpSourceWrap } from './hwp-text-advances';

/** First-line geometry measured by the HWP reader. Sizes are half-points,
 * spacing is in DOCX twips, and measured widths are CSS pixels. */
export type HwpColumnRun = { length: number; width: number; font: string; size: number; spacing: number };
export type HwpColumnRuns = { width: number; indent: number; scale: number; leftInset?: number; runs: [HwpColumnRun, HwpColumnRun] };

/** Cross-check the final line's source footer clearance against its separately
 * recorded glyph runs. Both measurements refer to the same text and width. */
export function columnEndRuns(line?: HwpBodyLine | null, wrap?: HwpSourceWrap | null) {
  const fit = line?.columnFit, runs = wrap?.authoredColumnRuns;
  if (line && fit?.hang && runs && wrap.fingerprint === fit.fingerprint && wrap.ends.length === 1 &&
      fit.remainder >= line.font - .16 && fit.remainder < line.base && Math.abs(runs.width - fit.width) <= .16 &&
      runs.runs.every(run => run.size === Math.round(line.font * 1.5))) return runs;
}

export function validHwpColumnRuns(value: HwpColumnRuns, cell = false): boolean {
  if (!value || !Number.isFinite(value.width) || value.width <= 0 || value.width > 10000 ||
      !Number.isFinite(value.indent) || (cell ? value.indent > 0 : value.indent >= 0) || -value.indent >= value.width ||
      !Number.isInteger(value.scale) || value.scale <= 0 || value.scale >= 100 ||
      !Array.isArray(value.runs) || value.runs.length !== 2) return false;
  if (value.leftInset !== undefined && (!cell || value.indent !== 0 || !Number.isFinite(value.leftInset) ||
      value.leftInset <= 0 || value.leftInset >= value.width / 2)) return false;
  return value.runs.every(r => r && Number.isInteger(r.length) && r.length > 0 && r.length <= 512 &&
    Number.isFinite(r.width) && r.width > 0 && Number.isInteger(r.size) && r.size > 0 && r.size <= 400 &&
    typeof r.font === 'string' && r.font.length <= 100 && /^[\p{L}\p{N} ._()-]+$/u.test(r.font) &&
    Number.isInteger(r.spacing) && Math.abs(r.spacing) <= 400) &&
    value.runs[0].font !== value.runs[1].font &&
    value.runs[0].width + value.runs[1].width <= value.width + .16;
}
