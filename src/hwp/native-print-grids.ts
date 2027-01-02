import type { HwpDocument } from '@rhwp/core';
import { strFromU8, strToU8, zipSync } from 'fflate';
import { hwpWrapFingerprint } from '../hwp-text-advances';
import { elementRanges } from './markup-ranges';
import { attributes, bodyLines, lineArray, paragraphText, readParts } from './native-column-lines';
import { nativeBodyRuns, printedBody, nativePaintedControls } from './export-binary-pages';
import { onePrintColumn, printedLines, printedText, matchPrint } from './native-print-paragraphs';
import type { PrintedGrid, PrintedParagraph } from './print-paragraphs';

type Cell = PrintedGrid['rows'][number]['cells'][number];
type NativeCell = {
  row: number;
  col: number;
  colSpan: number;
  rowSpan: number;
  x: number;
  y: number;
  w: number;
  h: number;
};
type Goal = { sample: PrintedGrid; cells: Map<string, number> };
const text = (value: string) => value.replace(/\s/gu, '');
const number = (tag: string, key: string) => Number(new RegExp('\\b' + key + '="(\\d+)"').exec(tag)?.[1]);
const field = (value: string, tag: string) => new RegExp('<hp:' + tag + '\\b[^>]*>').exec(value)?.[0] ?? '';
const cellKey = (row: number, col: number) => row + '/' + col;

function restoreCell(content: string, cell: Cell, illustrated: boolean) {
  const margin = field(content, 'cellMargin');
  const width = cell.width - number(margin, 'left') - number(margin, 'right');
  if (!Number.isFinite(width) || width <= 0) return;
  if (cell.picture) {
    const pictures = elementRanges(content, 'hp:pic');
    if (cell.paragraphs.length || pictures.length !== 1 || elementRanges(content, 'hp:p').length !== 1) return;
    const picture = pictures[0],
      size = field(picture.inner, 'sz');
    if (
      number(field(picture.inner, 'pos'), 'treatAsChar') !== 1 ||
      !(
        Math.abs(number(size, 'width') - cell.picture.width) <= 15 &&
        Math.abs(number(size, 'height') - cell.picture.height) <= 15
      ) ||
      text(paragraphText(content.slice(0, picture.start) + content.slice(picture.end)))
    )
      return;
    return content;
  }
  let index = 0,
    xml = '',
    at = 0,
    top = 0;
  for (const p of elementRanges(content, 'hp:p')) {
    if (/<hp:(?!(?:run|t|tab|lineBreak|fwSpace|nbSpace|linesegarray|lineseg)\b)/.test(p.inner)) return;
    const value = paragraphText(p.inner);
    if (!text(value)) continue;
    const sample = cell.paragraphs[index++];
    if (!sample || sample.lines.join('') !== text(value)) return;
    // A picture in the opposite cell can absorb the spacing between
    // paragraphs. Use the live ink origins inside an intact top-aligned row.
    if (illustrated && field(content, 'subList').includes('vertAlign="TOP"')) top = sample.top;
    const rows = printedLines(value, { sample: { ...sample, top, width }, prefix: '' }, [0, 0, 0], []);
    if (!rows) return;
    xml += content.slice(at, p.start) + p.open + p.inner.replace(bodyLines, '') + rows + '</hp:p>';
    at = p.end;
    top += sample.pitch * sample.lines.length;
  }
  if (index === cell.paragraphs.length) return xml + content.slice(at);
}

function restoreTable(content: string, sample: PrintedGrid) {
  const frame = field(content, 'tbl'),
    size = field(content, 'sz');
  if (
    number(frame, 'rowCnt') !== sample.rows.length ||
    number(frame, 'cellSpacing') ||
    !size ||
    /<hp:(?:caption|ctrl|rect)\b/.test(content)
  )
    return;
  const rows = elementRanges(content, 'hp:tr');
  if (rows.length !== sample.rows.length || elementRanges(content, 'hp:tbl').length !== 1) return;
  let at = 0,
    xml = '',
    width = 0,
    height = 0;
  const cells = new Map<string, number>();
  for (const [i, r] of rows.entries()) {
    const row = sample.rows[i];
    const targets = elementRanges(r.inner, 'hp:tc');
    if (row.cells.length !== targets.length) return;
    const illustrated = row.pages.length === 1 && row.cells.some((c) => c.picture);
    const total = row.cells.reduce((n, c) => n + c.width, 0);
    if (width && Math.abs(total - width) > row.cells.length) return;
    width ||= total;
    height += row.height;
    let start = 0,
      body = '',
      column = 0;
    for (const [j, tc] of targets.entries()) {
      const pos = field(tc.inner, 'cellAddr'),
        span = field(tc.inner, 'cellSpan'),
        cell = row.cells[j];
      if (
        number(pos, 'rowAddr') !== i ||
        number(pos, 'colAddr') !== column ||
        number(span, 'colSpan') !== cell.span ||
        number(span, 'rowSpan') !== 1 ||
        tc.inner.includes('<hp:tbl ') ||
        !field(tc.inner, 'cellSz')
      )
        return;
      const value = restoreCell(tc.inner, cell, illustrated);
      if (!value) return;
      cells.set(cellKey(i, column), cells.size);
      column += cell.span;
      const w = j + 1 === targets.length ? cell.width + width - total : cell.width;
      body +=
        r.inner.slice(start, tc.start) +
        tc.open +
        value.replace(/<hp:cellSz\b[^>]*>/, (tag) => attributes(tag, { width: w, height: row.height })) +
        '</hp:tc>';
      start = tc.end;
    }
    if (column !== number(frame, 'colCnt')) return;
    xml += content.slice(at, r.start) + r.open + body + r.inner.slice(start) + '</hp:tr>';
    at = r.end;
  }
  if (!width || !height || !cells.size || Math.abs(number(size, 'width') - width) > Math.max(2 * 75, width * 0.03))
    return;
  return {
    xml: (xml + content.slice(at)).replace(size, () => attributes(size, { width, height })),
    goal: { sample, cells },
  };
}

// A split row has an address per painted fragment; the native cell index
// shown by the page painter starts over on every sheet. Match by row/column.
function inspect(doc: HwpDocument, goals: Map<string, Goal>) {
  const owners = new Map<string, string>(),
    controls = new Set<string>(),
    present = new Set<string>();
  const expected = new Set<string>();
  const images = new Map<string, NonNullable<Cell['picture']>>();
  const targetLines = new Map<string, string[]>(),
    actualLines = new Map<string, string[]>();
  const other = new Map<string, Set<number>>();
  let overflow = 0,
    drift = 0;
  for (const [key, { sample, cells }] of goals) {
    for (const [i, row] of sample.rows.entries()) {
      let col = 0;
      for (const cell of row.cells) {
        const index = cells.get(cellKey(i, col));
        if (cell.picture) images.set(key + '/' + index, cell.picture);
        if (cell.paragraphs.length)
          targetLines.set(
            key + '/' + index,
            cell.paragraphs.flatMap((p) => p.lines),
          );
        for (const pg of row.pages) expected.add(key + '/' + index + '/' + pg);
        col += cell.span;
      }
    }
  }
  const titles: string[] = [];
  for (let pg = 0; pg < doc.pageCount(); pg++) {
    const page = JSON.parse(doc.getPageInfo(pg));
    const boxes = new Map<string, NativeCell>();
    const painted = nativePaintedControls(doc, pg);
    for (const obj of painted) {
      const key = obj.secIdx + '/' + obj.paraIdx;
      controls.add(JSON.stringify([key, obj.type, obj.controlIdx, obj.cellPath]));
      const goal = goals.get(key);
      if (!goal || obj.type !== 'table' || obj.cellPath?.length) continue;
      const { sample, cells } = goal;
      if (pg === sample.rows[0].pages[0]) {
        drift +=
          Math.abs(obj.y - page.marginTop - page.marginHeader - sample.top / 75) +
          Math.abs(obj.x - page.marginLeft - sample.left / 75);
      }
      for (const c of (obj.cells ?? []) as NativeCell[]) {
        const id = key + '/' + cells.get(cellKey(c.row, c.col));
        present.add(id + '/' + pg);
        boxes.set(id, c);
        const row = sample.rows[c.row];
        if (row?.pages.length === 1) drift += Math.abs(row.height / 75 - c.h);
        if (
          c.y + c.h > page.height - page.marginBottom - page.marginFooter + 2 ||
          c.x + c.w > page.width - page.marginRight + 2
        )
          overflow++;
      }
    }
    if (images.size)
      for (const obj of painted) {
        if (obj.type !== 'image' || obj.cellPath?.length !== 1) continue;
        const id = obj.secIdx + '/' + obj.paraIdx + '/' + (obj.cellPath[0] as { cellIndex?: number }).cellIndex;
        const target = images.get(id);
        if (!target) continue;
        const cell = boxes.get(id);
        if (
          !cell ||
          pg !== target.page ||
          obj.x < cell.x - 1 ||
          obj.y < cell.y - 1 ||
          obj.x + obj.w > cell.x + cell.w + 1 ||
          obj.y + obj.h > cell.y + cell.h + 1 ||
          Math.abs(target.width / 75 - obj.w) > 1 ||
          Math.abs(target.height / 75 - obj.h) > 1
        )
          overflow++;
      }
    const last = new Map<string, { y: number; para: number }>();
    for (const r of printedBody(doc, pg, page, titles)) {
      const v = text(r.text);
      if (!v) continue;
      const key = r.secIdx + '/' + (r.parentParaIdx ?? r.paraIdx);
      const address = JSON.stringify([key, r.paraIdx, r.cellPath]);
      owners.set(address, (owners.get(address) ?? '') + v);
      if (!goals.has(key)) {
        let pages = other.get(address);
        if (!pages) other.set(address, (pages = new Set()));
        pages.add(pg);
        continue;
      }
      const n = (r.cellPath?.[0] as { cellIndex?: number } | undefined)?.cellIndex;
      const id = key + '/' + n;
      const cell = boxes.get(id);
      if (targetLines.has(id)) {
        const lines = actualLines.get(id) ?? [];
        const prior = last.get(id);
        if (!prior || prior.para !== r.paraIdx || Math.abs(prior.y - r.y) > r.h * 0.48) {
          lines.push('');
          last.set(id, { y: r.y, para: r.paraIdx });
        }
        lines[lines.length - 1] += v;
        actualLines.set(id, lines);
      }
      const right = r.x + (r.charX?.[Array.from(r.text.trimEnd()).length] ?? r.w);
      if (
        !cell ||
        r.x < cell.x - 1 ||
        r.y < cell.y - 2 ||
        right > cell.x + cell.w + 1 ||
        r.y + r.h > cell.y + cell.h + 2
      )
        overflow += v.length;
    }
  }
  let wrong = 0;
  for (const id of present) if (!expected.has(id)) wrong++;
  for (const id of expected) if (!present.has(id)) wrong++;
  const exact = new Set<string>();
  for (const [id, expected] of targetLines) {
    const measured = actualLines.get(id);
    if (measured?.length === expected.length && measured.every((line, i) => line === expected[i])) exact.add(id);
  }
  return {
    wrong,
    overflow,
    drift,
    exact,
    payload: JSON.stringify([[...owners].sort(), [...controls].sort(), titles]),
    other,
    owners,
  };
}

/** Only adjust unmerged row heights and text lines when every paragraph is
 * present in the original, editable grid. Read back both serializers to
 * catch missing continuation rows, overflow and unintended page moves. */
export function restorePrintedGrids(
  Core: typeof HwpDocument,
  doc: HwpDocument,
  format: 'hwpx' | 'hwp',
  grids: readonly PrintedGrid[] | undefined,
  pages: number,
  samples?: readonly PrintedParagraph[],
  pageKeys?: readonly string[][],
) {
  if (!grids?.length || grids.length > 256 || doc.pageCount() > 640) return doc;
  let next: HwpDocument | undefined;
  try {
    const files = readParts(doc),
      goals = new Map<string, Goal>();
    let index = 0;
    const match = matchPrint(samples ?? []);
    const paragraphs = new Map<string, number>();
    for (let s = 0; s < doc.getSectionCount(); s++) {
      const key = 'Contents/section' + s + '.xml';
      const source = strFromU8(files[key]),
        owners = elementRanges(source, 'hp:p');
      if (owners.length !== doc.getParagraphCount(s) || !onePrintColumn(doc, s)) continue;
      let at = 0,
        xml = '';
      for (const [i, p] of owners.entries()) {
        if (!p.inner.includes('<hp:tbl ')) {
          const original = printedText(p.inner);
          const goal = original && match(original.text);
          if (goal) paragraphs.set(s + '/' + i, goal.sample.page);
          continue;
        }
        for (let j = index; j < Math.min(grids.length, index + 8); j++) {
          const value = restoreTable(p.inner, grids[j]);
          if (!value) continue;
          // Word reserves the final line leading and the paragraph's
          // space-after before a table. Some native floating anchors
          // start at the bottom of the last glyph instead.
          const grid = grids[j],
            pg = grid.rows[0].pages[0];
          if (pg < doc.pageCount()) {
            const position = nativePaintedControls(doc, pg).find(
              (t) => t.type === 'table' && t.secIdx === s && t.paraIdx === i && !t.cellPath?.length,
            );
            const paper = JSON.parse(doc.getPageInfo(pg));
            const placement = field(value.xml, 'pos');
            const missing = position && Math.round(grid.top - (position.y - paper.marginTop - paper.marginHeader) * 75);
            if (
              missing &&
              missing > 5 &&
              missing <= 3600 &&
              number(placement, 'treatAsChar') === 0 &&
              placement.includes('vertRelTo="PARA"') &&
              !number(placement, 'vertOffset')
            )
              value.xml = value.xml.replace(/<hp:outMargin\b[^>]*>/, (tag) =>
                number(tag, 'top') === 0 ? attributes(tag, { top: missing }) : tag,
              );
          }
          xml += source.slice(at, p.start) + p.open + value.xml + '</hp:p>';
          at = p.end;
          goals.set(s + '/' + i, value.goal);
          index = j + 1;
          break;
        }
      }
      if (at) files[key] = strToU8(xml + source.slice(at));
    }
    if (!goals.size) return doc;
    next = new Core(zipSync(files, { level: 1 }));
    const read = (d: HwpDocument) => new Core(format === 'hwp' ? d.exportHwp() : d.exportHwpx());
    const baseline = read(doc);
    try {
      const check = read(next);
      try {
        const before = inspect(baseline, goals),
          after = inspect(check, goals);
        if (
          check.getSectionCount() !== baseline.getSectionCount() ||
          Math.abs(check.pageCount() - pages) > Math.abs(baseline.pageCount() - pages) ||
          before.payload !== after.payload ||
          after.overflow > before.overflow ||
          after.wrong > before.wrong ||
          [...before.exact].some((id) => !after.exact.has(id))
        )
          return doc;
        // An image can already determine the row height. Restoring its
        // neighbour's line ends then has no geometric gain beyond rounding.
        const recovered = after.exact.size > before.exact.size && after.drift <= before.drift + 1;
        if (after.wrong === before.wrong && after.drift >= before.drift - 1 && !recovered) return doc;
        const witnesses = pageKeys?.map((keys) => {
          const counts = new Map<string, number>();
          for (const entry of keys) counts.set(entry, (counts.get(entry) ?? 0) + 1);
          return counts;
        });
        for (const [key, set] of after.other) {
          const prior = before.other.get(key);
          const [owner, , path] = JSON.parse(key);
          const goal = path ? undefined : paragraphs.get(owner);
          if (!prior) return doc;
          const id = hwpWrapFingerprint(after.owners.get(key)!);
          for (const pg of set) {
            const counts = witnesses?.[pg],
              count = counts?.get(id) ?? 0;
            if (count) counts!.set(id, count - 1);
            if (pg !== goal && !prior.has(pg) && (!count || set.size !== 1 || check.pageCount() !== pages)) return doc;
          }
        }
        const out = next;
        next = undefined;
        return out;
      } finally {
        check.free();
      }
    } finally {
      baseline.free();
    }
  } catch {
    return doc;
  } finally {
    next?.free();
  }
}

// KEEP is preserved on disk but the default line breaker can still wrap
// the final digit of a narrow no-wrap cell. Only repair rounding errors
// that actually occurred, without changing column widths or font sizes.
function measureLabels(doc: HwpDocument) {
  const labels = new Map<string, { value: string; ink: number; font: number; row: number; split: boolean }>();
  const payload: string[] = [];
  for (let page = 0; page < doc.pageCount(); page++) {
    const owners = new Map<string, string>();
    for (const run of nativeBodyRuns(doc, page)) {
      const key = JSON.stringify([page, run.secIdx, run.parentParaIdx, run.paraIdx, run.cellPath]);
      owners.set(key, (owners.get(key) ?? '') + run.text);
      if (!run.cellPath?.length) continue;
      const item = labels.get(key) ?? { value: '', ink: 0, font: run.charShapeId, row: run.y, split: false };
      if (item.font !== run.charShapeId || run.charStart !== item.value.length) item.ink = Infinity;
      item.value += run.text;
      item.ink += run.charX?.[Array.from(run.text.trimEnd()).length] ?? run.w;
      item.split ||= item.row !== run.y;
      labels.set(key, item);
    }
    const controls = nativePaintedControls(doc, page).map((c) => [
      c.secIdx,
      c.paraIdx,
      c.type,
      c.controlIdx,
      c.cellPath,
      c.w,
      c.type === 'table' ? c.cells?.length : c.h,
    ]);
    payload.push(JSON.stringify([[...owners].sort(), controls]));
  }
  const widths = new Map<string, number>();
  let split = 0;
  for (const item of labels.values()) {
    const v = item.value.trimEnd();
    if (!item.split || !v || v.length > 128 || /\s/u.test(v)) continue;
    const k = item.font + '/' + v;
    widths.set(k, Math.max(item.ink, widths.get(k) ?? 0));
    split++;
  }
  return { payload, split, widths };
}

export function restorePrintedLabels(Core: typeof HwpDocument, doc: HwpDocument, format: 'hwpx' | 'hwp') {
  if (doc.pageCount() > 512) return doc;
  let next: HwpDocument | undefined, baseline: HwpDocument | undefined;
  try {
    const read = (d: HwpDocument) => new Core(format === 'hwp' ? d.exportHwp() : d.exportHwpx());
    baseline = read(doc);
    const prior = measureLabels(baseline);
    if (!prior.split) return doc;
    const files = readParts(doc);
    const fonts = new Map<number, number>();
    for (const [tag] of strFromU8(files['Contents/header.xml']).matchAll(/<hh:charPr\b[^>]*>/g))
      fonts.set(number(tag, 'id'), number(tag, 'height'));
    let changed = false;
    for (let s = 0; s < doc.getSectionCount(); s++) {
      const key = 'Contents/section' + s + '.xml',
        source = strFromU8(files[key]);
      // Only leaf cells can be changed; a nested table's outer cell is
      // a separate owner even if its first paragraph is empty.
      const xml = source.replace(/<hp:tc\b[^>]*>(?:(?!<hp:tc\b|<\/hp:tc>)[\s\S])*?<\/hp:tc>/g, (cell) => {
        if (!field(cell, 'subList').includes('lineWrap="KEEP"') || !/^<hp:tc\b[^>]*\bhasMargin="1"/.test(cell))
          return cell;
        const paragraph = elementRanges(cell, 'hp:p');
        if (paragraph.length !== 1 || !/^<hp:run\b[^>]*><hp:t>[^<]+<\/hp:t><\/hp:run>$/.test(paragraph[0].inner))
          return cell;
        const id = number(field(cell, 'run'), 'charPrIDRef'),
          font = fonts.get(id);
        const ink = prior.widths.get(id + '/' + paragraphText(paragraph[0].inner).trimEnd());
        const margin = field(cell, 'cellMargin'),
          size = field(cell, 'cellSz');
        const width = number(size, 'width') - number(margin, 'left') - number(margin, 'right');
        if (!font || !ink || !(width >= font && ink <= width / 75 + 1)) return cell;
        const lines = lineArray([[0, 0, font, font, Math.round(font * 0.85), 0, 0, width, 0x60000]]);
        return cell.replace('</hp:p>', lines + '</hp:p>');
      });
      if (xml !== source) {
        changed = true;
        files[key] = strToU8(xml);
      }
    }
    if (!changed) return doc;
    next = new Core(zipSync(files, { level: 1 }));
    const check = read(next);
    try {
      if (check.pageCount() !== baseline.pageCount()) return doc;
      const after = measureLabels(check);
      if (after.split >= prior.split || after.payload.some((part, i) => part !== prior.payload[i])) return doc;
      const out = next;
      next = undefined;
      return out;
    } finally {
      check.free();
    }
  } catch {
    return doc;
  } finally {
    baseline?.free();
    next?.free();
  }
}
