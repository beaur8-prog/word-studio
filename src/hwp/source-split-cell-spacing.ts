import type { HwpDocument } from '@rhwp/core';
import { sourceCellBoundsTolerance, sourcePaintedCellBefore, type HwpPaintedLine } from './paragraph-layout';

type Cell = { index: number; paddingTop: number; paddingBottom: number };
type Fragment = { pageIndex: number; y: number; h: number };
type EdgeLine = {
  paragraph: number;
  index: number;
  count: number;
  forcedBreak: boolean;
  atInkBottom: boolean;
  atPitchBottom: boolean;
};

function bottomOwners(cells: readonly EdgeLine[][]) {
  return cells.flatMap((lines, c) => {
    const last = lines.at(-1);
    return last?.atInkBottom || last?.atPitchBottom ? [c] : [];
  });
}

/** Both cells have complete native line inventories. A measured single-line
 * fragment can prove a natural wrap; an authored hard break cannot. */
function measuredBoundary(above: EdgeLine[][], below: EdgeLine[][], first: boolean, last: boolean) {
  const end = above.map(lines => lines.at(-1));
  const start = below.map(lines => lines[0]);
  if (!bottomOwners(above).length) return;

  // Both cells end a paragraph on this sheet and start a new one on the next.
  if (end.every((line, c) => line && line.index === line.count - 1 &&
      start[c]?.paragraph === line.paragraph + 1 && start[c].index === 0)) return 'betweenParagraphs';

  // The only line in both opening fragments is followed by a full line
  // advance and continues in its own paragraph on the next sheet.
  if (first && above.every((lines, c) => {
    const line = lines[0], next = start[c];
    return lines.length === 1 && line.index === 0 && !line.forcedBreak && line.atPitchBottom &&
      next?.paragraph === line.paragraph && next.index === 1;
  })) return 'insideParagraph';

  // When just the final line is carried over, that story must determine
  // the physical bottom on both sides of the cut.
  if (!last || below[0].length + below[1].length !== 1) return;
  const c = below[0].length ? 0 : 1;
  const previous = end[c], line = start[c];
  if (previous && (previous.atInkBottom || previous.atPitchBottom) &&
    !line.forcedBreak && line.paragraph === previous.paragraph && line.index === previous.index + 1 &&
    line.index === line.count - 1 && line.atInkBottom) return 'insideParagraph';
}

export function sourceSplitCellSpacing(doc: HwpDocument, table: [number, number, number],
  cells: readonly Cell[], fragments: readonly (readonly Fragment[])[],
  paint: ReadonlyMap<string, HwpPaintedLine[]>, pitches: ReadonlyMap<string, number>) {
  if (cells.length !== 2 || fragments.length !== cells.length || fragments[0].length < 2 ||
      fragments.some(parts => parts.length !== fragments[0].length)) return;
  const profiles = cells.map((cell, c) => sourcePaintedCellBefore(doc, [...table, cell.index],
    paint, pitches, fragments[c], cell.paddingTop / 75, cell.paddingBottom / 75, true));
  const before = profiles.map(profile => profile?.before ?? []);
  const gap = before[0][0];
  if (!gap || !profiles.every(profile => profile && !profile.terminalBlank &&
      profile.before.every(value => value === gap)) || !profiles.some(profile => profile?.fillsRow)) return;

  // This proof relies on one advance for the row. A locally shorter final
  // font can also fit one line while representing a different source pitch.
  let rowPitch: number | undefined;
  const byCell: EdgeLine[][][] = [];
  for (const [c, cell] of cells.entries()) {
    const bands: EdgeLine[][] = fragments[c].map(() => []);
    for (let p = 0; p < before[c].length; p++) {
      const path = JSON.stringify([{ controlIndex: table[2], cellIndex: cell.index, cellParaIndex: p }]);
      const metrics = JSON.parse(doc.getParagraphLineMetrics(table[0], table[1], path)).lines as
        { height: number; spacing: number }[];
      const literal = doc.getTextInCellByPath(table[0], table[1], path, 0, 0xffffffff);
      const visible = paint.get([...table, cell.index, p].join(':'));
      if (!visible || visible.length !== metrics.length) return;
      for (const [index, line] of visible.entries()) {
        const band = fragments[c].findIndex(box => box.pageIndex === line.page);
        if (band < 0) return;
        const box = fragments[c][band], native = metrics[index];
        const pitch = native.height + native.spacing;
        rowPitch ??= pitch;
        if (Math.abs(rowPitch - pitch) > sourceCellBoundsTolerance) return;
        const room = box.y + box.h - cell.paddingBottom / 75 - line.y;
        bands[band].push({ paragraph: p, index, count: visible.length, forcedBreak: literal.includes('\n'),
          atInkBottom: Math.abs(room - line.h) <= sourceCellBoundsTolerance,
          atPitchBottom: Math.abs(room - pitch) <= sourceCellBoundsTolerance });
      }
    }
    byCell.push(bands);
  }
  let splitParagraphOrSwitchingOwner = false;
  for (let f = 0; f < fragments[0].length - 1; f++) {
    const above = byCell.map(bands => bands[f]), below = byCell.map(bands => bands[f + 1]);
    const boundary = measuredBoundary(above, below, f === 0, f === fragments[0].length - 2);
    if (!boundary) return;
    // If all paragraphs remain intact and the same cell sets both edges,
    // the physical row height is explained by a single uninterrupted story.
    const previousOwners = bottomOwners(above), nextOwners = bottomOwners(below);
    if (boundary === 'insideParagraph' || nextOwners.length && previousOwners.every(c => !nextOwners.includes(c))) {
      splitParagraphOrSwitchingOwner = true;
    }
  }
  return splitParagraphOrSwitchingOwner ? before : undefined;
}
