import type { HwpDocument } from '@rhwp/core';
import { sourceCellBoundsTolerance as tolerance, type HwpPaintedLine } from './paragraph-layout';

type Cell = { index: number; row: number; rowSpan: number; colSpan: number; isHeader?: boolean;
  verticalAlign: number; paddingTop: number; paddingBottom: number; textDirection: number; diagonalSlash: number; diagonalBackSlash: number };
type Box = { cellIdx: number; pageIndex: number; x: number; y: number; w: number; h: number };

/** At the end of a blank vertical merge, every neighbor may contain more
 * clearance above and below its ink than the cell padding. Require the same
 * final boundary on the owner and its peers before retaining that reserve. */
export function sourceMergedTailHeight(doc: HwpDocument, address: [number, number, number], owner: Cell,
  peers: readonly Cell[], tail: Box, boxes: readonly Box[], minimum: number, lines: ReadonlyMap<string, HwpPaintedLine[]>) {
  const first = boxes[0];
  if (!first || peers.length < 2 || peers.length !== boxes.length || !(minimum > 0 &&
      first.h > minimum + tolerance && first.h <= 2000) || owner.colSpan !== 1 || owner.rowSpan <= 1 ||
      owner.isHeader || owner.textDirection || owner.diagonalSlash || owner.diagonalBackSlash ||
      Math.abs(tail.y + tail.h - first.y - first.h) > tolerance) return;
  const [section, paragraph, controlIndex] = address;
  const path = (cellIndex: number, cellParaIndex: number) => JSON.stringify([{ controlIndex, cellIndex, cellParaIndex }]);
  const blank = path(owner.index, 0);
  if (doc.getCellParagraphCount(...address, owner.index) !== 1 || doc.getTextInCellByPath(section, paragraph, blank, 0, 0xffffffff) ||
      JSON.parse(doc.getParagraphLineMetrics(section, paragraph, blank)).controlCount) return;
  for (const peer of peers) {
    const box = boxes.find(b => b.cellIdx === peer.index);
    if (peer.row !== owner.row + owner.rowSpan - 1 || peer.isHeader || peer.rowSpan !== 1 || peer.colSpan !== 1 ||
        peer.verticalAlign !== 1 || peer.textDirection || peer.diagonalSlash || peer.diagonalBackSlash ||
        peer.paddingTop !== peer.paddingBottom || !box || box.pageIndex !== tail.pageIndex ||
        Math.abs(box.y - first.y) > tolerance || Math.abs(box.h - first.h) > tolerance) return;
    const count = doc.getCellParagraphCount(...address, peer.index);
    if (count < 1 || count > 16) return;
    let top = Infinity, bottom = -Infinity;
    for (let p = 0; p < count; p++) {
      const cellPath = path(peer.index, p);
      const stored = JSON.parse(doc.getParagraphLineMetrics(section, paragraph, cellPath));
      const ink = lines.get([...address, peer.index, p].join(':'));
      if (!stored.stored || stored.controlCount || !ink?.length || stored.lines?.length !== ink.length ||
          !ink.every(line => line.page === box.pageIndex && line.h > 0)) return;
      top = Math.min(top, ...ink.map(line => line.y));
      bottom = Math.max(bottom, ...ink.map(line => line.y + line.h));
    }
    const above = top - box.y - peer.paddingTop / 75;
    const below = box.y + box.h - bottom - peer.paddingBottom / 75;
    if (Math.min(above, below) <= tolerance || Math.abs(above - below) > tolerance) return;
  }
  return first.h;
}
