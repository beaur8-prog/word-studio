import type { HwpDocument } from '@rhwp/core';
import { quarterEmSpaceFace } from '../hwp-word-space';
import type { HwpFontRun } from './script-fonts';
import { sourceUnderlinedSpaces, type UnderlineLayer, type UnderlinedSpaces } from './source-underlined-spaces';

type Column = { x: number; width: number };
type Paper = { columns?: Column[]; marginTop: number; marginHeader: number };
type StoredLine = { textStart: number; verticalPosition: number; width: number };
type PaintedRun = {
  secIdx: number; paraIdx: number; parentParaIdx?: number; headerFooter?: unknown; cellPath?: unknown[];
  text: string; charStart: number; charShapeId: number; x: number; y: number; w: number; h: number;
  fontFamily: string; fontSize: number; ratio: number; letterSpacing: number; charX?: number[];
  bold?: boolean; italic?: boolean; underline?: boolean; strikethrough?: boolean;
};
export type HwpLatinPaintRange = { start: number; end: number; size: number; tracking: number; spaceTwips?: number };

type JoinedMetrics = { latin: HwpLatinPaintRange[]; fields: UnderlinedSpaces };
type OrdinarySpaces = { interval: HwpLatinPaintRange; em: number; offsets: number[] };

// Times New Roman's standard U+0020 advance is a quarter em. Other faces
// require their own measured glyph advance before applying this conversion.
function ordinarySpaces(part: PaintedRun, text: string, start: number, sourceEm: number,
  fontSpace: readonly boolean[], finalLine: boolean, untracked: boolean, measured: Map<number, boolean>) {
  if (part.fontFamily !== quarterEmSpaceFace || fontSpace[part.charShapeId] !== false ||
      part.bold !== false || part.italic !== false || part.underline !== false || part.strikethrough !== false) return [];
  const positions = part.charX;
  if (!positions || positions.length !== part.text.length + 1) return [];
  const offsets: number[] = [];
  for (let i = 0; i < part.text.length; i++) {
    const at = start + i;
    if (part.text[i] !== ' ' || at === 0 || at + 1 >= text.length || /\s/u.test(text[at - 1] + text[at + 1])) continue;
    const width = (positions[i + 1] - positions[i]) * .75;
    // Internal spaces on the untracked final line witness the natural HWP
    // advance. Justified line widths are never copied to editable text.
    if (finalLine && untracked && i > 0 && i + 1 < part.text.length)
      measured.set(sourceEm, measured.get(sourceEm) !== false && Math.abs(width - sourceEm / 2) <= .08);
    if (width > 0 && Number.isFinite(width)) offsets.push(at);
  }
  return offsets;
}

function applySpaceAdvances(groups: OrdinarySpaces[], measured: Map<number, boolean>) {
  const latin: HwpLatinPaintRange[] = [];
  let hasSpaces = false;
  for (const { interval, em, offsets } of groups) {
    let begin = interval.start;
    if (measured.get(em)) {
      const deltaTwips = Math.round((em / 2 - interval.size / 4) * 20);
      for (const at of offsets) {
        if (at > begin) latin.push({ ...interval, start: begin, end: at });
        latin.push({ ...interval, start: at, end: at + 1, spaceTwips: Math.round(interval.tracking * 20) + deltaTwips });
        begin = at + 1;
        hasSpaces = true;
      }
    }
    if (begin < interval.end) latin.push({ ...interval, start: begin });
  }
  return hasSpaces ? latin : undefined;
}

const near = (a: number, b: number) => Math.abs(a - b) <= .16;
const numberLabel = /^\d+[.)]\s+\S/u;
const passageCharacters = /^[\p{Script=Latin}\d\p{P}\u0020\u00a0\u2007]+$/u;

/** Match a mixed-size numbered passage to its complete native body painting.
 * Select Latin metrics only for runs that the source actually painted with
 * that face. Spaces and punctuation can have a separate Hangul paint run. */
export function sourceJoinedColumnMetrics(doc: Pick<HwpDocument, 'getPageInfo' | 'getPageTextLayout' | 'getParagraphLineMetrics'>) {
  let lastPage = -1, paper: Paper;
  const paragraphs = new Map<string, PaintedRun[]>();
  return (page: number, section: number, paragraph: number, indent: number, text: string,
    shapes: readonly HwpFontRun[], fontSpace: readonly boolean[] | undefined, readLayer: () => UnderlineLayer | undefined): JoinedMetrics | undefined => {
    if (!fontSpace || !text.includes('\u00a0\u00a0') || !numberLabel.test(text) || !passageCharacters.test(text) || !shapes.length ||
        !shapes.some(run => run.base !== shapes[0].base) || !shapes.some(run => run.sizes?.[1] || run.tracking?.[1] != null)) return;
    try {
      if (page !== lastPage) {
        paper = JSON.parse(doc.getPageInfo(page));
        paragraphs.clear();
        if (paper.columns?.length === 2) {
          const rows: PaintedRun[] = JSON.parse(doc.getPageTextLayout(page)).runs;
          for (const row of rows) {
            if (row.parentParaIdx != null || row.headerFooter || row.cellPath?.length) continue;
            const key = row.secIdx + ':' + row.paraIdx;
            const parts = paragraphs.get(key);
            if (parts) parts.push(row);
            else paragraphs.set(key, [row]);
          }
        }
        lastPage = page;
      }
      const parts = paragraphs.get(section + ':' + paragraph);
      const column = parts?.length && paper.columns?.find(col => near(parts[0].x, col.x));
      if (!parts || !column || !(indent < 0 && -indent < column.width)) return;
      const metrics = JSON.parse(doc.getParagraphLineMetrics(section, paragraph, '[]'));
      const lines = metrics.lines as StoredLine[] | undefined;
      if (!metrics.stored || metrics.controlCount !== 0 || !lines || lines.length < 2 ||
          lines[0].textStart !== 0 || !lines.every(line => near(line.width, column.width))) return;

      const bodyTop = paper.marginTop + paper.marginHeader;
      const groups: OrdinarySpaces[] = [];
      const measured = new Map<number, boolean>();
      let units = 0, scalars = 0, shapeIndex = 0, lineIndex = 0;
      for (const part of parts) {
        if (!part.text || part.charStart !== scalars || !text.startsWith(part.text, units) ||
            !(part.h > 0 && part.w > 0) || part.x < column.x - .16 || part.x > column.x + column.width) return;
        if (lineIndex + 1 < lines.length && scalars === lines[lineIndex + 1].textStart) lineIndex++;
        const line = lines[lineIndex];
        if (lineIndex + 1 < lines.length && scalars > lines[lineIndex + 1].textStart ||
            !near(part.y, bodyTop + line.verticalPosition) ||
            scalars === line.textStart && !near(part.x, column.x - (lineIndex ? indent : 0))) return;
        while (shapeIndex < shapes.length && shapes[shapeIndex].end <= units) shapeIndex++;
        const shape = shapes[shapeIndex], end = units + part.text.length;
        if (!shape || units < shape.start || end > shape.end || shape.charShapeId !== part.charShapeId) return;
        const rate = shape.tracking?.[1], size = shape.sizes?.[1] || (shape.base ?? 0) / 100;
        if (/[A-Za-z]/.test(part.text) && shape.fonts[0] !== shape.fonts[1] && part.fontFamily === shape.fonts[1] &&
            rate != null && size > 0 && size <= 120 && !shape.widths?.[1] && part.ratio === 1 &&
            near(part.fontSize, size * 4 / 3) && Math.abs(part.letterSpacing - size * 4 / 3 * rate / 100) <= .061) {
          const wordSize = Math.round(size * 2) / 2;
          const interval = { start: units, end, size: wordSize, tracking: Math.round(wordSize * rate / 5) / 20 };
          const offsets = ordinarySpaces(part, text, units, size, fontSpace, lineIndex === lines.length - 1, rate === 0, measured);
          groups.push({ interval, em: size, offsets });
        }
        scalars += Array.from(part.text).length;
        units = end;
      }
      if (units !== text.length || lineIndex !== lines.length - 1 || !groups.length) return;
      const latin = applySpaceAdvances(groups, measured);
      if (!latin) return;
      const fields = sourceUnderlinedSpaces(text, shapes, section, paragraph, readLayer);
      if (fields?.size) return { latin, fields };
    } catch { /* Incomplete source geometry leaves the ordinary column typography intact. */ }
  };
}
