import type { HwpDocument } from '@rhwp/core';
import { strFromU8, strToU8, zipSync } from 'fflate';
import { elementRanges } from './markup-ranges';
import { attributes, readParts } from './native-column-lines';
import { rowCutError, type RepeatedGrid } from './native-flow-grid';
import { sameInkAcrossTableCuts } from './native-flow-lines';

type Box = { row: number; col: number; y: number; pageIndex: number };

function placement(doc: HwpDocument, section: number, p: number, { grid }: RepeatedGrid) {
  const frame = grid[3][0];
  if (frame.length !== 23) return;
  const [page, first, next] = [frame[20], frame[21], frame[22]];
  const boxes: Box[] = JSON.parse(doc.getTableCellBboxes(section, p, 0));
  const start = boxes[0];
  const second = boxes.find((b) => b.row === 0 && b.col === 0 && b.pageIndex === page + 1);
  if (!start || start.pageIndex !== page || !second) return;
  const error = rowCutError(boxes, grid);
  if (!error || !Number.isFinite(error)) return;
  const delta = first - Math.round(start.y * 75);
  const extra = Math.round(second.y * 75) - next;
  // The HWP5-compatible reader can apply an outside gap again on every
  // continuation. Only remove the duplicated gap if the second heading
  // proves it, and preserve a trailing gap unrelated to the wrong cut.
  const top = frame[6];
  const bottom = rowCutError(boxes, grid, true) ? frame[7] : 0;
  if (Math.abs(extra - top) > 8 || top > 375 || bottom > top || delta + top < -8 || delta > 750) return;
  // At zero the automatic anchor can move an entire row span across a
  // page edge. One native unit selects explicit placement (under 0.014px).
  const offset = Math.max(1, frame[13] + delta + top);
  if (frame[13] < 0 || offset > frame[13] + 750 || (offset === frame[13] && !top)) return;
  return {
    offset,
    bottom: frame[7] - bottom,
    matches(saved: HwpDocument) {
      const actual: Box[] = JSON.parse(saved.getTableCellBboxes(section, p, 0));
      const second = actual.find((b) => !b.row && !b.col && b.pageIndex === page + 1);
      return (
        actual[0]?.pageIndex === page &&
        !!second &&
        rowCutError(actual, grid) === 0 &&
        Math.abs(actual[0].y * 75 - first) <= 8 &&
        Math.abs(second.y * 75 - next) <= 8
      );
    },
  };
}

// Run only after body and inline-table fitting. A grid that was correct
// during the first pass may have moved up after the preceding lines fit.
// Match the serialized ID within the same section, not a paragraph index
// that may have changed when a caption was joined.
export function alignRepeatedRows(Core: typeof HwpDocument, doc: HwpDocument, measured: RepeatedGrid[]) {
  let candidate: HwpDocument | undefined;
  try {
    const files = readParts(doc);
    const keep = new Set<string>();
    const checks: ((saved: HwpDocument) => boolean)[] = [];
    for (const section of new Set(measured.map((g) => g.section))) {
      const key = 'Contents/section' + section + '.xml';
      const xml = strFromU8(files[key]);
      const owners = elementRanges(xml, 'hp:p');
      if (owners.length !== doc.getParagraphCount(section)) return doc;
      const hints = new Map(measured.filter((t) => t.section === section).map((t) => [t.id, t]));
      let at = 0,
        result = '';
      for (const [p, owner] of owners.entries()) {
        if (!owner.inner.includes('<hp:tbl ')) continue;
        const [t, other] = elementRanges(owner.inner, 'hp:tbl');
        if (!t || other || !t.open.includes('repeatHeader="1"') || !t.open.includes('textWrap="TOP_AND_BOTTOM"'))
          continue;
        const hint = hints.get(Number(/\bid="(\d+)"/.exec(t.open)?.[1]));
        if (!hint) continue;
        const frame = hint.grid[3][0];
        if (!t.open.includes('rowCnt="' + frame[0] + '"') || !t.open.includes('colCnt="' + frame[1] + '"')) continue;
        const anchor = /<hp:pos\b[^>]*\/>/.exec(t.inner)?.[0];
        const margin = /<hp:outMargin\b[^>]*\/>/.exec(t.inner)?.[0];
        if (
          !anchor ||
          !margin ||
          !anchor.includes('treatAsChar="0"') ||
          !anchor.includes('vertRelTo="PARA"') ||
          !anchor.includes('vertAlign="TOP"') ||
          !anchor.includes('flowWithText="1"') ||
          !anchor.includes('allowOverlap="0"') ||
          !anchor.includes('vertOffset="' + frame[13] + '"') ||
          !margin.includes('top="' + frame[6] + '"') ||
          !margin.includes('bottom="' + frame[7] + '"')
        )
          continue;
        const fit = placement(doc, section, p, hint);
        if (!fit) continue;
        const inner = owner.inner
          .replace(anchor, attributes(anchor, { vertOffset: fit.offset }))
          .replace(margin, attributes(margin, { top: 0, bottom: fit.bottom }));
        result += xml.slice(at, owner.start) + owner.open + inner + '</hp:p>';
        at = owner.end;
        checks.push(fit.matches);
        keep.add(section + '/' + p);
      }
      if (at) files[key] = strToU8(result + xml.slice(at));
    }
    if (!checks.length) return doc;
    candidate = new Core(zipSync(files, { level: 1 }));
    const saved = new Core(candidate.exportHwpx());
    try {
      if (
        saved.pageCount() !== doc.pageCount() ||
        !checks.every((check) => check(saved)) ||
        !sameInkAcrossTableCuts(doc, saved, keep)
      )
        return doc;
    } finally {
      saved.free();
    }
    const out = candidate;
    candidate = undefined;
    return out;
  } catch {
    return doc;
  } finally {
    candidate?.free();
  }
}
