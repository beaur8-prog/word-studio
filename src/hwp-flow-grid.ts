import { deflateSync, inflateSync, strFromU8, strToU8 } from 'fflate';
import { validParagraphLines, type ParagraphLines } from './hwp-column-lines';

// The native writer needs the original cell line starts, not the print
// fragments with duplicated headers. Only measurements and text hashes
// travel with the table. Never store source documents, runs or markup.
export const flowGridAttribute = 'data-hwp-flow-grid';
// Existing values 0..5 are two times the split policy plus repeatHeader.
// This additional variant identifies a full-column square-wrapped grid
// that splits across cells and repeats the heading.
export const squareRepeatGrid = 13;
export type FlowTable = [
  rows: number,
  columns: number,
  width: number,
  height: number,
  outerLeft: number,
  outerRight: number,
  outerTop: number,
  outerBottom: number,
  innerLeft: number,
  innerRight: number,
  innerTop: number,
  innerBottom: number,
  x: number,
  y: number,
  // Empty host of a floating continued grid. Older measurements
  // recorded the frame but did not include these paragraph lengths.
  // A continued grid may repeat a header without marking individual
  // cells. Retain its split policy alongside each nested frame, too.
  ...host: [] | [mode: number] |
    [indent: number, left: number, right: number, before: number, after: number] |
    [indent: number, left: number, right: number, before: number, after: number, mode: number] |
    // A repeated row on a floating grid can land at a different origin
    // from the first row. Keep both measured positions in native units.
    [indent: number, left: number, right: number, before: number, after: number, mode: number,
      firstPage: number, firstY: number, nextY: number],
];
export type FlowCell = [
  row: number,
  column: number,
  rows: number,
  columns: number,
  width: number,
  height: number,
  left: number,
  right: number,
  top: number,
  bottom: number,
  custom: number,
];
export type FlowParagraph = [metrics: ParagraphLines, before: number, after: number];
// Two inline grids can share a single tall line in the original. The
// editable Word version has separate table blocks and a blank separator.
export const gridAlignment = ['JUSTIFY', 'LEFT', 'CENTER', 'RIGHT', 'DISTRIBUTE', 'DISTRIBUTE_SPACE'] as const;
export type FlowInline = [
  ordinal: number,
  spaces: number,
  columns: number,
  columnGap: number,
  indent: number,
  left: number,
  right: number,
  before: number,
  after: number,
  breakModes: number[],
  group: string,
  x: number,
  y: number,
  // A short, non-splitting table also needs its empty host's alignment.
  // Older tall and paired grids have no extra slot.
  alignment?: number,
  pictures?: [width: number, height: number][],
  // Counts only. The two blank runs have to come from the live Word paragraphs.
  surroundingSpaces?: [number, number],
];
export type FlowGrid = [
  bodyWidth: number,
  bodyHeight: number,
  carrier: ParagraphLines,
  tables: FlowTable[],
  cells: FlowCell[],
  paragraphs: FlowParagraph[],
  breaks: [row: number, column: number, from: number, to: number][],
  inline?: FlowInline,
  // A non-splitting block attached to its paragraph rather than inline.
  paragraphAnchor?: 1,
];

const maxLength = 512 * 1024;
const int = (v: unknown, low = 0, high = 32767) =>
  typeof v === 'number' && Number.isSafeInteger(v) && v >= low && v <= high;
const count = (v: unknown, limit: number) => Array.isArray(v) && v.length > 0 && v.length <= limit;
const size = (n: unknown) => int(n, 1, 400000);
function valid(input: unknown): input is FlowGrid {
  if (!Array.isArray(input) || input.length < 7 || input.length > 9) return false;
  const [width, height, host, tables, cells, paragraphs, breaks, inline] = input;
  if (
    !size(width) ||
    !size(height) ||
    !validParagraphLines(host, false, true) ||
    host[1].length ||
    !count(tables, 128) ||
    !count(cells, 8192) ||
    !count(paragraphs, 8192) ||
    !count(breaks, cells.length)
  )
    return false;
  if (input.length >= 8) {
    if (
      !Array.isArray(inline) ||
      (inline.length !== 13 &&
        ((inline.length !== 14 &&
          (inline.length === 16
            ? input.length !== 8 || host[2].length !== 1 || !Array.isArray(inline[14]) || inline[14].length ||
              !Array.isArray(inline[15]) || inline[15].length !== 2 ||
              !int(inline[15][0], 1, 256) || !int(inline[15][1], 1, 256)
            : inline.length !== 15 || !count(inline[14], 32) ||
              inline[14].some(
                (img: unknown) => !Array.isArray(img) || img.length !== 2 || !size(img[0]) || !size(img[1]),
              ))) ||
          inline[0] !== 0 ||
          inline[1] !== -1 ||
          inline[2] !== 1 ||
          !int(inline[13], 0, gridAlignment.length - 1))) ||
      !int(inline[0], 0, 1) ||
      !int(inline[1], inline[0] ? 0 : -1, 256) ||
      !int(inline[2], 1, 16) ||
      !int(inline[3], 0, width) ||
      !int(inline[4], -width, width) ||
      !int(inline[5], -width, width) ||
      !int(inline[6], -width, width) ||
      !int(inline[7], 0, height) ||
      !int(inline[8], 0, height) ||
      !Array.isArray(inline[9]) ||
      inline[9].length !== tables.length ||
      inline[9].some((item: unknown) => !int(item, 0, 5)) ||
      typeof inline[10] !== 'string' ||
      !/^[0-9a-f]{16}$/.test(inline[10]) ||
      !int(inline[11], 0, 400000) ||
      !int(inline[12], 0, 400000) ||
      (host[2].length !== 1 &&
        (inline.length !== 14 || input.length !== 8 || host[2].length > 8 ||
          host[2].slice(1).some((line, i) => line[0] < 8 || line[1] <= host[2][i][1]))) ||
      host[2].some(line => host[2].length > 1 && line[7] > width + 750)
    )
      return false;
  }
  if (
    input.length === 9 &&
    (input[8] !== 1 ||
      inline.length !== 14 ||
      tables.length !== 1 ||
      // One paragraph-anchored frame, with either no split or whole-row splitting.
      // The low bit carries repeatHeader. Cell splitting needs separate fragment data.
      inline[9][0] > 3 ||
      tables[0]?.[12] !== 0 ||
      tables[0]?.[13] !== 0)
  )
    return false;
  for (const item of tables) {
    if (
      !Array.isArray(item) ||
      ![14, 15, 19, 20, 23].includes(item.length) ||
      (item.length === 23 && (tables.length !== 1 || ![3, 5].includes(item[19]) ||
        !int(item[20], 0, 9998) || !size(item[21]) || !size(item[22]) ||
        !breaks.some((cut: unknown) => Array.isArray(cut) && cut[3] > 0))) ||
      (inline !== undefined && item.length !== 14) ||
      ((item.length === 15 || item.length === 20) && !int(item.at(-1), 0, 5) &&
        !(item.length === 20 && item.at(-1) === squareRepeatGrid && item[12] === 0 &&
          item[13] >= -750 && item[13] <= 0 && Math.abs(item[2] - width) <= 375)) ||
      (item.length >= 19 &&
        (item !== tables[0] ||
          item.slice(14, 17).some((n) => !int(n, -width, width)) ||
          item.slice(17, 19).some((n) => !int(n, 0, height)))) ||
      !int(item[0], 1, 4096) ||
      !int(item[1], 1, 512) ||
      !size(item[2]) ||
      !int(item[3], 1, 32000000) ||
      item.slice(4, 12).some((n) => !int(n)) ||
      !int(item[12], -400000, 400000) ||
      !int(item[13], -400000, 400000)
    )
      return false;
  }
  for (const item of cells) {
    if (
      !Array.isArray(item) ||
      item.length !== 11 ||
      !int(item[0], 0, 4095) ||
      !int(item[1], 0, 511) ||
      !int(item[2], 1, 4096) ||
      !int(item[3], 1, 512) ||
      !size(item[4]) ||
      !int(item[5], 0, 4000000) ||
      item.slice(6, 10).some((n) => !int(n)) ||
      !int(item[10], 0, 1)
    )
      return false;
  }
  for (const p of paragraphs)
    if (
      !Array.isArray(p) ||
      p.length !== 3 ||
      !validParagraphLines(p[0], true, true) ||
      !int(p[1], 0, 400000) ||
      !int(p[2], 0, 400000)
    )
      return false;
  // A one-page form may use a small part of the bottom margin. Its
  // leading line has to describe the exact non-splitting table including
  // both outside margins. The writer also checks the physical sheet.
  if (inline && host[2].some(line => line[2] > height + 750)) {
    const line = host[2][0], frame = tables[0];
    if (host[2].length !== 1 || inline.length !== 14 || input.length !== 8 ||
        inline[9][0] > 1 || tables.length !== 1 || line[1] !== 0 ||
        line[2] !== frame[3] + frame[6] + frame[7] || line[2] > height * 1.05) return false;
  }
  // When a single wrapper cell contains only a grid, the native painter
  // reports the child addresses. Accept these cuts only for a complete,
  // single-page child with precisely the measured cell addresses.
  const inside = inline?.[13] !== undefined && !input[8] && tables.length === 2 &&
    tables[0][0] === 1 && tables[0][1] === 1 && breaks.length > 1;
  const [rows, cols] = tables[inside ? 1 : 0];
  const addresses = new Set<number>();
  if (inside) {
    if (cells.length !== breaks.length + 1 || cells[0][0] || cells[0][1] ||
        cells[0][2] !== 1 || cells[0][3] !== 1 || tables[1][2] > tables[0][2] + 75) return false;
    for (const [row,col,h,w] of cells.slice(1)) {
      if (row + h > rows || col + w > cols) return false;
      addresses.add(row * cols + col);
    }
  }
  let last = -1;
  for (const cut of breaks) {
    if (
      !Array.isArray(cut) ||
      cut.length !== 4 ||
      !int(cut[0], 0, rows - 1) ||
      !int(cut[1], 0, cols - 1) ||
      !int(cut[2], 0, 9999) ||
      !int(cut[3], cut[2], 9999) ||
      (inline !== undefined && cut[3] !== 0) ||
      (inside && !addresses.has(cut[0] * cols + cut[1])) ||
      cut[0] * cols + cut[1] <= last
    )
      return false;
    last = cut[0] * cols + cut[1];
  }
  return true;
}

export function packFlowGrid(input: FlowGrid) {
  if (!valid(input)) return;
  const raw = strToU8(JSON.stringify(input));
  if (raw.length > maxLength) return;
  const zipped = deflateSync(raw, { level: 4 });
  if (zipped.length > 48000) return;
  return '1.' + raw.length + '.' + btoa(String.fromCharCode(...zipped));
}
export function parseFlowGrid(raw: unknown): FlowGrid | undefined {
  if (typeof raw !== 'string' || raw.length > 65000) return;
  const m = /^1\.([1-9]\d{1,5})\.([a-zA-Z0-9+/]+=*)$/.exec(raw);
  if (!m || +m[1] > maxLength) return;
  try {
    // An untrusted DOCX cannot choose an unbounded inflate buffer. Leave
    // one sentinel byte for an understated decoded length.
    const bytes = Uint8Array.from(atob(m[2]), (ch) => ch.charCodeAt(0));
    const result = inflateSync(bytes, { out: new Uint8Array(+m[1] + 1) });
    if (result.length !== +m[1]) return;
    const text = strFromU8(result);
    if (!/^\[[0-9a-f",\[\]-]+\]$/.test(text)) return;
    const grid = JSON.parse(text);
    if (valid(grid)) return grid;
  } catch {
    /* ignore optional layout hints in damaged documents */
  }
}

export const flowGridFormat = {
  default: null,
  keepOnSplit: false,
  parseHTML: (el: HTMLElement) => {
    const value = el.getAttribute(flowGridAttribute);
    return parseFlowGrid(value) ? value : null;
  },
  renderHTML: (attrs: Record<string, unknown>) =>
    parseFlowGrid(attrs.hwpFlowGrid) ? { [flowGridAttribute]: String(attrs.hwpFlowGrid) } : {},
};
