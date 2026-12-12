import type { HwpDocument } from '@rhwp/core';
import { hwpOverhangCellFingerprint, type HwpTableContinuation } from '../hwp-table-continuation';
import { hwpWrapFingerprint, normalizeHwpWrapText } from '../hwp-text-advances';
import { sourceCellBoundsTolerance as precision } from './paragraph-layout';

type Cell = { index: number; row: number; col: number; rowSpan: number; colSpan: number; isHeader?: boolean;
  textDirection: number; diagonalSlash: number; diagonalBackSlash: number };
type Box = { cellIdx: number; pageIndex: number; row: number; x: number; y: number; w: number; h: number };
type Run = { secIdx: number; parentParaIdx: number; cellPath?: { controlIndex: number; cellIndex: number; cellParaIndex: number }[];
  text: string; x: number; y: number; w: number; h: number };
const close = (a: number, b: number) => Math.abs(a - b) <= precision;

/** Recover an interior cut which the reader actually painted below the body,
 * across the second row of an empty two-row merge. Both pages must account
 * for the complete source text and the same physical cell grid. */
export function sourceMergedOverhang(doc: HwpDocument, section: number, paragraph: number, control: number,
  rows: number, columns: number, cells: readonly Cell[], boxes: readonly Box[],
  body: (page: number) => { columns: number | undefined; top: number; bottom: number }): HwpTableContinuation | undefined {
  const byCell = new Map<number, Box[]>();
  for (const box of boxes) {
    const parts = byCell.get(box.cellIdx);
    if (parts) parts.push(box); else byCell.set(box.cellIdx, [box]);
  }
  const headers = cells.filter(cell => cell.row === 0);
  if (headers.length !== columns || headers.some(cell => !cell.isHeader || cell.rowSpan !== 1 || cell.colSpan !== 1)) return;
  const firstPage = byCell.get(headers[0].index)?.[0].pageIndex;
  function examine(owner: Cell): HwpTableContinuation | undefined {
    const parts = byCell.get(owner.index);
    if (parts?.length !== 2) return;
    const [head, tail] = parts;
    if (head.pageIndex === firstPage || tail.pageIndex !== head.pageIndex + 1) return;
    const frame = body(head.pageIndex), next = body(tail.pageIndex), end = head.y + head.h;
    if (frame.columns !== 1 || next.columns !== 1 || !(head.y < frame.bottom && end > frame.bottom + precision &&
        tail.h > 0 && tail.y > next.top && tail.y + tail.h < next.bottom && close(head.w, tail.w))) return;
    const headerParts = byCell.get(headers[0].index)!;
    const header = headerParts.find(box => box.pageIndex === head.pageIndex);
    const repeat = headerParts.find(box => box.pageIndex === tail.pageIndex);
    if (!header || !repeat || !close(tail.y, repeat.y + repeat.h)) return;
    const row = owner.row + 1;
    const peers = cells.filter(cell => cell.row === owner.row).sort((a,b) => a.col - b.col);
    const cut = cells.filter(cell => cell.row === row).sort((a,b) => a.col - b.col);
    if (peers.length !== columns || cut.length !== columns - 1 ||
        peers.some((cell,i) => cell.col !== i || cell.rowSpan !== (i ? 1 : 2)) ||
        cut.some((cell,i) => cell.col !== i + 1 || cell.rowSpan !== 1) ||
        [...peers,...cut].some(cell => cell.colSpan !== 1 || cell.isHeader || cell.textDirection || cell.diagonalSlash || cell.diagonalBackSlash)) return;
    const firstCut = byCell.get(cut[0].index)?.[0];
    if (!firstCut || firstCut.pageIndex !== head.pageIndex || !(firstCut.y < frame.bottom) || !close(firstCut.y + firstCut.h, end)) return;
    const sheet = JSON.parse(doc.getPageInfo(head.pageIndex));
    if (!(end < sheet.height && sheet.bodyRight > sheet.bodyLeft && sheet.pageNumber > 0)) return;
    const runs = [head, tail].map(box => (JSON.parse(doc.getPageTextLayout(box.pageIndex)).runs as Run[]).filter(run =>
      run.text.trim() && run.secIdx === section && run.parentParaIdx === paragraph && run.cellPath?.length === 1 && run.cellPath[0].controlIndex === control));
    let insideParagraph = false;
    const full: string[] = [], prefixes: string[] = [], widths: number[] = [];
    const preceding: string[] = [];
    for (const cell of [...peers, ...cut]) {
      const geometry = byCell.get(cell.index);
      const split = cell.row === row, ownerCell = cell === owner;
      if (!geometry || geometry.length !== (split || ownerCell ? 2 : 1)) return;
      const [a,b] = geometry;
      if (a.pageIndex !== head.pageIndex || !(a.w > 0 && a.h > 0) ||
          !close(a.y, split ? firstCut.y : head.y) || !close(a.y+a.h, split || ownerCell ? end : firstCut.y) ||
          b && (b.pageIndex !== tail.pageIndex || !close(b.y, tail.y) || !close(b.h, tail.h) || !close(b.x,a.x) || !close(b.w,a.w))) return;
      const count = doc.getCellParagraphCount(section, paragraph, control, cell.index);
      if (count < 1 || count > 16) return;
      const paragraphs: string[] = [], paintedHead: string[] = [];
      for (let p = 0; p < count; p++) {
        const path = JSON.stringify([{ controlIndex: control, cellIndex: cell.index, cellParaIndex: p }]);
        const literal = doc.getTextInCellByPath(section, paragraph, path, 0, 0xffffffff);
        const metric = JSON.parse(doc.getParagraphLineMetrics(section, paragraph, path));
        if (!metric.stored || metric.controlCount || !metric.lines?.length || literal.length > 2000 || /[\x00-\x1f\ufffc\p{Bidi_Control}]/u.test(literal)) return;
        const waves = runs.map(page => page.filter(run => run.cellPath![0].cellIndex === cell.index && run.cellPath![0].cellParaIndex === p));
        for (const [i,wave] of waves.entries()) {
          const box = geometry[i];
          if (wave.some(run => !box || !(run.w > 0 && run.h > 0) || run.y < box.y - precision ||
              run.y + run.h > box.y + box.h + precision || run.x < box.x - precision || run.x + run.w > box.x + box.w + precision)) return;
        }
        const [prefix, suffix] = waves.map(wave => normalizeHwpWrapText(wave.map(run => run.text).join('')));
        if (prefix + suffix !== normalizeHwpWrapText(literal) || (ownerCell && (literal !== '' || count !== 1))) return;
        insideParagraph ||= split && !!prefix && !!suffix;
        paintedHead.push(prefix); paragraphs.push(literal);
      }
      if (split) {
        full.push(hwpOverhangCellFingerprint(paragraphs)); widths.push(a.w);
        prefixes.push(hwpWrapFingerprint(paintedHead.join('')));
      } else preceding.push(hwpOverhangCellFingerprint(paragraphs));
    }
    if (!insideParagraph) return;
    const relative = (point: number) => Math.round((point - frame.top) * 10) / 10;
    return { row, rows, bodyWidth: Math.round((sheet.bodyRight-sheet.bodyLeft)*10)/10, bodyHeight: relative(frame.bottom),
      tableTop: relative(header.y), cells: full, overhang: { page: head.pageIndex + 1, end: relative(end),
        merged: { number: sheet.pageNumber, ownerTop: relative(head.y), rowTop: relative(firstCut.y),
          widths, prefixes, preceding, left: Math.round((head.x-sheet.bodyLeft)*10)/10 } } };
  }
  try {
    const candidates = cells.filter(cell => cell.rowSpan === 2 && cell.col === 0 && cell.row > 0 && cell.row + 2 < rows)
      .map(examine).filter((value): value is HwpTableContinuation => !!value);
    if (candidates.length === 1) return candidates[0];
  } catch { /* Ordinary editable pagination handles incomplete reader geometry. */ }
}
