import type { DocumentTabStop } from '../document-tabs';
import { hwpBorderWidthsMillimeters } from './cell-borders';
import { sourceCellBoundsTolerance } from './paragraph-layout';
import { hwpExplicitTabStops } from './text-navigation';

type Side = { type: number; width: number };
type Cell = { width: number; paddingLeft: number; paddingRight: number; borderLeft?: Side; borderRight?: Side };
type Paragraph = { indent: number; marginLeft: number; marginRight: number; tabStops?: Parameters<typeof hwpExplicitTabStops>[0] };
type Ink = { text?: string; x: number; w: number };

function borderInset(side?: Side) {
  // Each neighbouring cell owns half the collapsed stroke.
  return side?.type ? Math.ceil((hwpBorderWidthsMillimeters[side.width] ?? .1) * 96 / 25.4) / 2 : 0;
}

/** Recover editable tab stops only for an intact line measured by the HWP reader.
 * A single tab is ambiguous unless the paragraph has a hanging indent. */
export function paintedCellTabStops(ends: readonly number[], origin: number, width: number,
    paragraph: Paragraph, cell: Cell, lastInk: () => Ink | undefined): DocumentTabStop[] | undefined {
  if (!ends.length || ends.length === 1 && !(paragraph.indent < 0 && paragraph.marginLeft > 0)) return;
  const offsets = ends.map(x => Math.round((x - origin) * 15) / 15);
  if (!offsets.every((x, i) => x > (offsets[i - 1] ?? 0) + 1 && x < width)) return;
  if (offsets.length > 1 || !paragraph.tabStops?.length)
    return offsets.map(position => ({ type: 'left', position }));

  // Hangul can clip an out-of-cell right stop to the inner edge of a TOC
  // cell. Use the number's painted right edge as proof. The tab end itself
  // is the *start* of that number, so a left stop there would lose alignment
  // after an edit. Keep the leader and round inwards to a whole Word twip.
  if (paragraph.tabStops.length !== 1 || Math.abs(cell.width / 75 - width) > sourceCellBoundsTolerance) return;
  const [declared] = hwpExplicitTabStops(paragraph.tabStops);
  if (declared?.type !== 'right' || declared.position <= width) return;
  const run = lastInk();
  if (!run || !/\t[0-9]+$/.test(run.text ?? '')) return;
  const right = run.x + run.w - origin;
  const room = (cell.width - cell.paddingLeft - cell.paddingRight) / 75 - paragraph.marginRight;
  if (!(right > offsets[0] && Math.abs(room - right) <= sourceCellBoundsTolerance)) return;
  const position = Math.floor((room - borderInset(cell.borderLeft) - borderInset(cell.borderRight)) * 15) / 15;
  if (position > offsets[0] && position <= width) return [{ ...declared, position }];
}
