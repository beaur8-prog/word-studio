import type { HwpDocument } from '@rhwp/core';
import { cellDiagonals } from '../cell-diagonals';

type Bounds = { cellIdx: number; x: number; y: number; w: number; h: number; pageIndex: number };
type Stroke = { x1: number; y1: number; x2: number; y2: number; size: number; color: string };

// The same slash flag can accompany a bent stroke or a cell with no paint.
// Require the Reader's straight stroke to join the two physical corners.
function diagonalStrokes(svg: string): Stroke[] {
  const strokes: Stroke[] = [];
  for (const line of svg.matchAll(/<line\s[^>]*>/g)) {
    const attrs = Object.fromEntries(Array.from(line[0].matchAll(/([\w-]+)="([^"]*)"/g), m => [m[1], m[2]]));
    const {x1, x2, y1, y2} = attrs;
    if (!x1 || !x2 || !y1 || !y2 || x1 === x2 || y1 === y2 || attrs['stroke-dasharray'] ||
        attrs.transform || !/^#[\da-f]{6}$/i.test(attrs.stroke)) continue;
    const width = Number(attrs['stroke-width']);
    if (!(width > 0)) continue;
    strokes.push({x1: +x1, x2: +x2, y1: +y1, y2: +y2, size: Math.max(2, Math.min(96, Math.round(width * 6))), color: attrs.stroke.slice(1).toLowerCase()});
  }
  return strokes;
}

export function hwpCellDiagonals(doc: HwpDocument, boxes: Bounds[]) {
  const pages = new Map<number, Stroke[]>();
  return (cell: { index: number; diagonalLine: number; diagonalSlash: number; diagonalBackSlash: number; diagonalColor: string }) => {
    if (cell.diagonalLine !== 1 || (cell.diagonalSlash !== 2 && cell.diagonalBackSlash !== 2)) return '';
    const fragments = boxes.filter(b => b.cellIdx === cell.index);
    if (fragments.length !== 1) return '';
    const b = fragments[0];
    if (!pages.has(b.pageIndex)) pages.set(b.pageIndex, diagonalStrokes(doc.renderPageSvg(b.pageIndex)));
    const lines = pages.get(b.pageIndex)!;
    let attributes = '';
    for (const {edge, attribute} of cellDiagonals) {
      const down = edge === 'tl2br';
      if ((down ? cell.diagonalBackSlash : cell.diagonalSlash) !== 2) continue;
      const leftY = down ? b.y : b.y + b.h, rightY = down ? b.y + b.h : b.y;
      const matches = lines.filter(line => '#' + line.color === cell.diagonalColor.toLowerCase() &&
        ((Math.hypot(line.x1 - b.x, line.y1 - leftY) <= .11 && Math.hypot(line.x2 - b.x - b.w, line.y2 - rightY) <= .15) ||
         (Math.hypot(line.x2 - b.x, line.y2 - leftY) <= .11 && Math.hypot(line.x1 - b.x - b.w, line.y1 - rightY) <= .15)));
      if (matches.length === 1) attributes += ' ' + attribute + '="' + matches[0].size + ' ' + matches[0].color + '"';
    }
    return attributes;
  };
}
