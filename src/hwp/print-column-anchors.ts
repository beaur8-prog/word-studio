import { tableAnchor } from '../table-anchor-data';
import { hwpWrapFingerprint } from '../hwp-text-advances';

// These measurements travel only to the local writer. Match the current
// grid and text again after paste rather than relying on old owner indices.
export type Frame = { x: number; y: number; w: number; h: number };
type Cell = { width: number; rows: number; cols: number; empty?: number; pair?: Frame[] };
export type ColumnAnchor = Frame & {
  page: number;
  key: string;
  bottom: number;
  title?: Cell[][];
  label?: { x: number; y: number; right: number; next: string };
};
export const anchorKey = (text: string) => hwpWrapFingerprint(text.replace(/\s/gu, ''));

function relative(el: Element, paper: DOMRect): Frame {
  const box = el.getBoundingClientRect();
  return { x: box.left - paper.left, y: box.top - paper.top, w: box.width, h: box.height };
}

function measuredCells(table: HTMLTableElement, paper: DOMRect) {
  const rows: Cell[][] = [];
  for (const row of table.rows) {
    const cells: Cell[] = [];
    for (const cell of row.cells) {
      const box = cell.getBoundingClientRect();
      if (box.width < 1 || box.height < 1) return;
      const item: Cell = { width: box.width, rows: cell.rowSpan, cols: cell.colSpan };
      const children = Array.from(cell.children);
      if (cell.querySelector('table')) {
        // The pair was laid out by layoutCellTablePairs. Require both live
        // frames on one line and only whitespace outside them.
        const frames = children.filter((el) => el.matches('.cell-table-frame'));
        if (
          frames.length !== 2 ||
          cell.querySelectorAll('table').length !== 2 ||
          children.length !== 3 ||
          children[0].tagName !== 'P' ||
          children[0].textContent?.trim()
        )
          return;
        const [a, b] = frames.map((el) => relative(el, paper));
        if (
          Math.abs(a.y - b.y) > 1 ||
          a.x + a.w > b.x ||
          a.w < 1 ||
          b.w < 1 ||
          a.x < box.left - paper.left - 1 ||
          b.x + b.w > box.right - paper.left + 1
        )
          return;
        item.pair = [a, b];
      } else if (
        children.length === 1 &&
        children[0].tagName === 'P' &&
        !cell.textContent?.trim() &&
        !cell.querySelector('img,svg,br,[data-document-field]')
      ) {
        const height = children[0].getBoundingClientRect().height;
        if (height >= 1 && height < box.height) item.empty = height;
      }
      cells.push(item);
    }
    rows.push(cells);
  }
  return rows;
}

/** A title anchored to the paper sits above the normal column origin.
 * A wrapped label, in contrast, is owned by the paragraph beside it.
 * Native paste initially puts both kinds on their own full-height line. */
export function measureColumnAnchors(body: Element, paper: DOMRect, page: number, anchors: ColumnAnchor[]) {
  if (!body.querySelector('[data-column-count="2"]')) return;
  const area = body.getBoundingClientRect();
  for (const table of body.querySelectorAll<HTMLTableElement>('table[data-table-anchor]')) {
    if (anchors.length >= 64) return;
    const anchor = tableAnchor(table.dataset.tableAnchor);
    const next = table.nextElementSibling;
    if (
      !anchor ||
      !next ||
      anchor.overlay ||
      table.closest('td,th') ||
      table.rows.length > 64 ||
      table.querySelector('[data-note-reference],[data-document-textbox],[data-document-note]')
    )
      continue;
    const text = table.textContent ?? '';
    if (!text.trim() || text.length > 8192) continue;
    const frame = relative(table, paper);
    const box = { ...frame, page, key: anchorKey(text), bottom: anchor.bottom };
    if (
      !page &&
      !anchor.reference &&
      !anchor.wrap &&
      !anchor.horizontal &&
      table.parentElement === body &&
      table.rows.length > 1 &&
      next.matches('[data-column-count="2"]') &&
      frame.y >= 0 &&
      frame.y + paper.top < area.top &&
      frame.y + frame.h + paper.top > area.top &&
      Math.abs(frame.w - area.width) <= 3 &&
      Math.abs(frame.x - anchor.x) < 1 &&
      Math.abs(frame.y - anchor.y) < 1 &&
      Math.abs(next.getBoundingClientRect().top - paper.top - frame.y - frame.h - anchor.bottom) < 1
    ) {
      const title = measuredCells(table, paper);
      if (title) anchors.push({ ...box, title });
    } else if (
      anchor.reference === 'paragraph' &&
      anchor.horizontal === 'column' &&
      anchor.wrap === 'right' &&
      !anchor.bottom &&
      table.parentElement?.matches('[data-column-count="2"]') &&
      next.tagName === 'P' &&
      next.textContent?.trim() &&
      !next.querySelector('br,img,table,svg,[data-note-reference]') &&
      frame.w < area.width / 4 &&
      frame.h > frame.w &&
      !table.querySelector('table,img,svg') &&
      Math.abs(next.getBoundingClientRect().top - paper.top + anchor.y - frame.y) < 1
    ) {
      anchors.push({
        ...box,
        label: { x: anchor.x, y: anchor.y, right: anchor.right ?? 0, next: anchorKey(next.textContent) },
      });
    }
  }
}
