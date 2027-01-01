/**
 * Numeric line layout for an editable HWP column. No source text, XML,
 * pictures or font data is embedded in the editor or a DOCX. The native
 * exporter checks the live text, paper, column width and grid before use.
 * The browser and Word lay out the visible content independently.
 */
export const hwpColumnLinesAttribute = 'data-hwp-column-lines';
export type NativeLine = [
  start: number,
  y: number,
  height: number,
  textHeight: number,
  baseline: number,
  spacing: number,
  x: number,
  width: number,
  flags: number,
];
export type ParagraphLines = [textKey: string, tabs: number[], lines: NativeLine[]];
export type ColumnGrid = [
  width: number,
  height: number,
  left: number,
  right: number,
  top: number,
  bottom: number,
  rows: number,
  cols: number,
];
export type ColumnLines = [columns: number, columnWidth: number, paragraphs: ParagraphLines[], grid?: ColumnGrid];

const numberIn = (v: unknown, lo: number, hi: number) =>
  typeof v === 'number' && Number.isSafeInteger(v) && v >= lo && v <= hi;
const unit = (v: unknown) => numberIn(v, 0, 400000);
const extent = (v: unknown) => numberIn(v, 1, 400000);
export function validParagraphLines(
  paragraph: unknown,
  grid = false,
  carrier = false,
): paragraph is ParagraphLines {
  if (!Array.isArray(paragraph) || paragraph.length !== 3) return false;
  const [key, tabs, lines] = paragraph;
  if (
    typeof key !== 'string' ||
    !/^[0-9a-f]{16}$/.test(key) ||
    !Array.isArray(tabs) ||
    !tabs.every(unit) ||
    !Array.isArray(lines) ||
    lines.length > 1024 ||
    (!lines.length && !grid)
  )
    return false;
  let prev = -1;
  for (const item of lines) {
    if (!Array.isArray(item) || item.length !== 9) return false;
    const [start, y, height, textHeight, baseline, spacing, x, w, flags] = item;
    if (
      !numberIn(start, 0, 10000000) ||
      start <= prev ||
      (prev === -1 && start !== 0) ||
      !unit(y) ||
      !extent(height) ||
      !extent(textHeight) ||
      !unit(baseline) ||
      baseline > height ||
      !numberIn(spacing, -height + 1, 400000) ||
      !numberIn(x, -400000, 400000) ||
      !(carrier ? unit(w) : extent(w)) ||
      !numberIn(flags, 0, 0x7fffffff)
    )
      return false;
    prev = start;
  }
  return true;
}
export function parseColumnLines(value: unknown): ColumnLines | undefined {
  if (typeof value !== 'string' || value.length > 65535 || !/^\[[0-9a-f",\[\]-]+\]$/.test(value)) return;
  try {
    const input = JSON.parse(value);
    if (!Array.isArray(input) || (input.length !== 3 && input.length !== 4)) return;
    const [count, width, paragraphs, grid] = input;
    if (
      !numberIn(count, 2, 12) ||
      !extent(width) ||
      !Array.isArray(paragraphs) ||
      !paragraphs.length ||
      paragraphs.length > 1024 ||
      (!grid && paragraphs.length !== 1)
    )
      return;
    if (
      grid !== undefined &&
      (!Array.isArray(grid) ||
        grid.length !== 8 ||
        !extent(grid[0]) ||
        !extent(grid[1]) ||
        grid.slice(2, 6).some((v) => !numberIn(v, 0, 32767)) ||
        !numberIn(grid[6], 1, 4096) ||
        !numberIn(grid[7], 1, 1024))
    )
      return;
    if (!paragraphs.every((paragraph) => validParagraphLines(paragraph, !!grid))) return;
    return input as ColumnLines;
  } catch {
    return;
  }
}
export const columnLinesFormat = {
  default: null,
  keepOnSplit: false,
  parseHTML: (el: HTMLElement) => {
    const raw = el.getAttribute(hwpColumnLinesAttribute);
    return parseColumnLines(raw) ? raw : null;
  },
  renderHTML: (attrs: Record<string, unknown>) =>
    parseColumnLines(attrs.hwpColumnLines) ? { [hwpColumnLinesAttribute]: String(attrs.hwpColumnLines) } : {},
};
