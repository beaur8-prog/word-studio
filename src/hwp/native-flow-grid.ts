import * as CFB from 'cfb';
import type { HwpDocument } from '@rhwp/core';
import { strFromU8, strToU8, zipSync } from 'fflate';
import {
  flowGridAttribute,
  gridAlignment,
  packFlowGrid,
  squareRepeatGrid,
  parseFlowGrid,
  type FlowCell,
  type FlowGrid,
  type FlowTable,
  type FlowInline,
} from '../hwp-flow-grid';
import {
  attributes,
  bodyLines,
  lineArray,
  metrics,
  paragraphText,
  readParts,
  restoreParagraph,
} from './native-column-lines';
import { nativeSpacingKinds, type FlowShape } from '../hwp-flow-line';
import { hwpWrapFingerprint } from '../hwp-text-advances';
import { elementRanges } from './markup-ranges';

const file = (section: number) => 'Contents/section' + section + '.xml';
const integer = (tag: string, key: string) => Number(new RegExp('\\b' + key + '="(-?\\d+)"').exec(tag)?.[1]);
const insets = ['left', 'right', 'top', 'bottom'];
const values = (tag: string, keys: string[]) => keys.map((key) => integer(tag, key));
const assign = (tag: string, keys: string[], data: number[], start: number) =>
  attributes(tag, Object.fromEntries(keys.map((k, i) => [k, data[start + i]])));
const framePattern = /<hp:tbl\b[^>]*>(?:\s*<hp:(?:sz|pos|outMargin|inMargin)\b[^>]*\/>){4}/g;
const head = (xml: string, name: string) => new RegExp('<hp:' + name + '\\b[^>]*>').exec(xml)?.[0] ?? '';
const frameSize = ['width', 'height'];
const cellAddr = ['rowAddr', 'colAddr'];
const span = ['rowSpan', 'colSpan'];
const tableSize = ['rowCnt', 'colCnt'];

export function paper(doc: HwpDocument, section: number): [number, number] {
  const info = JSON.parse(doc.getPageDef(section));
  return [
    (info.landscape ? info.height : info.width) - info.marginLeft - info.marginRight,
    (info.landscape ? info.width : info.height) -
      info.marginTop -
      info.marginBottom -
      info.marginHeader -
      info.marginFooter,
  ];
}
type CellBox = { row: number; col: number; pageIndex: number; y: number };
function pageCuts(boxes: CellBox[]) {
  const bounds = new Map<string, FlowGrid[6][number]>();
  const first = boxes[0]?.pageIndex;
  for (const { row, col, pageIndex } of boxes) {
    const key = row + '-' + col,
      index = pageIndex - first;
    const cell = bounds.get(key);
    if (cell) cell[3] = index;
    else bounds.set(key, [row, col, index, index]);
  }
  return [...bounds.values()].sort((x, y) => x[0] - y[0] || x[1] - y[1]);
}

export function shapes(header: string) {
  const definitions = new Map<number, string>();
  for (const m of header.matchAll(/<hh:paraPr\b[^>]*>[\s\S]*?<\/hh:paraPr>/g))
    definitions.set(integer(m[0], 'id'), m[0]);
  return definitions;
}
function gaps(shape: string) {
  return [
    integer(/<hc:prev\b[^>]*>/.exec(shape)?.[0] ?? '', 'value'),
    integer(/<hc:next\b[^>]*>/.exec(shape)?.[0] ?? '', 'value'),
  ] as const;
}
function frame(xml: string): FlowTable {
  const pos = head(xml, 'pos');
  return [
    ...values(xml, tableSize),
    ...values(head(xml, 'sz'), frameSize),
    ...values(head(xml, 'outMargin'), insets),
    ...values(head(xml, 'inMargin'), insets),
    integer(pos, 'horzOffset') | 0,
    integer(pos, 'vertOffset') | 0,
  ] as FlowTable;
}
function cellShape(tag: string, tail: string): FlowCell {
  return [
    ...values(head(tail, 'cellAddr'), cellAddr),
    ...values(head(tail, 'cellSpan'), span),
    ...values(head(tail, 'cellSz'), frameSize),
    ...values(head(tail, 'cellMargin'), insets),
    integer(tag, 'hasMargin'),
  ] as FlowCell;
}

type TagEdit = (open: string, body: string, index: number) => [string, string];
// Address an owner by its position in the actual nested grid, never by
// searching for a piece of cell text (empty and repeated cells are common).
function walk(source: string, tag: 'hp:tc' | 'hp:p', edit: TagEdit) {
  let index = 0;
  function tree(xml: string, depth: number): string {
    if (depth > 24) throw Error('중첩 표의 깊이가 너무 큽니다.');
    let at = 0,
      result = '';
    for (const node of elementRanges(xml, tag)) {
      const n = index++;
      const inner = node.inner.includes('<' + tag + ' ') ? tree(node.inner, depth + 1) : node.inner;
      const [open, body] = edit(node.open, inner, n);
      result += xml.slice(at, node.start) + open + body + '</' + tag + '>';
      at = node.end;
    }
    return result + xml.slice(at);
  }
  return { xml: tree(source, 0), count: index };
}
function suffix(body: string) {
  const at = body.lastIndexOf('</hp:subList>');
  if (at < 0) throw Error('표 안의 문단을 확인할 수 없습니다.');
  return at + '</hp:subList>'.length;
}
const splitModes = ['NONE', 'TABLE', 'CELL'];
const lateral = ['intent', 'left', 'right'];

function inlinePictures(inner: string) {
  const sizes: [number, number][] = [];
  for (const item of elementRanges(inner, 'hp:pic')) {
    if (
      !head(item.inner, 'pos').includes('treatAsChar="1"') ||
      item.inner.includes('<hp:caption') ||
      sizes.length >= 32
    )
      return;
    const size = head(item.inner, 'sz');
    sizes.push([integer(size, 'width'), integer(size, 'height')]);
  }
  return sizes;
}
function inlineInfo(
  doc: HwpDocument,
  section: number,
  paragraph: number,
  control: number,
  owner: { open: string; inner: string },
  grids: ReturnType<typeof elementRanges>,
  ordinal: number,
  definitions: Map<number, string>,
  bodyHeight: number,
  allowSingle: boolean,
): FlowInline | undefined {
  const t = grids[ordinal];
  if (
    !t ||
    grids.length > 2 ||
    /<hp:(?:header|footer|footNote|endNote|container|equation|ole|rect)\b/.test(owner.inner)
  )
    return;
  const carrier = metrics(owner.inner, true)[2];
  const standalone = allowSingle && grids.length === 1;
  // Small side-by-side tables have a single host line too. In a
  // one-column story both still need their measured gap and shared
  // baseline, otherwise Word's two editable blocks stack vertically.
  const pair = allowSingle && grids.length === 2;
  if (!carrier.length || carrier.length > (standalone ? 8 : 1) ||
      (!standalone && !pair && carrier[0][2] < bodyHeight * 0.55)) return;
  const whitespace = (s: string) => s.replace(/<hp:t\s*\/>/g, '').replace(/<\/?hp:(?:t|run)\b[^>]*>/g, '');
  const prefix = owner.inner
    .slice(0, grids[0].start)
    .replace(/<hp:secPr\b[^>]*>[\s\S]*?<\/hp:secPr>/g, '')
    .replace(/<hp:ctrl><hp:colPr\b[^>]*(?:\/>|>[\s\S]*?<\/hp:colPr>)<\/hp:ctrl>/g, '');
  const suffix = owner.inner.slice(grids.at(-1)!.end).replace(bodyLines, '');
  // A terminal run of spaces occupies the same native line as the grid.
  // The exporter rejoins it only when it fits beside the table. Preserve
  // the actual run and its formatting, never consume a second line.
  // Word has a block table followed by a normal paragraph where HWP
  // can put an inline label and its continuation in a single paragraph.
  // Only keep this measurement for a leading table and plain suffix.
  const label = standalone && !!paragraphText(suffix).trim();
  const leading = whitespace(prefix), trailing = whitespace(suffix);
  const padded = standalone && carrier.length === 1 && /^ {1,256}$/.test(leading) &&
    /^ {1,256}$/.test(trailing) && head(t.inner, 'pos').includes('treatAsChar="1"') &&
    !t.inner.includes('<hp:pic ');
  if ((leading && !padded) || (label
    ? /<hp:(?!(?:run|t|fwSpace|nbSpace)\b)/.test(suffix) ||
      !head(t.inner,'pos').includes('treatAsChar="1"') || t.inner.includes('<hp:pic ') ||
      carrier.some((l,i) => i && (l[0] < 8 || l[0] > paragraphText(suffix).length + 8))
    : carrier.length !== 1 || (whitespace(suffix) && !(standalone && /^ {1,256}$/.test(whitespace(suffix)))))) return;
  const between = grids.length === 2 ? whitespace(owner.inner.slice(grids[0].end, grids[1].start)) : '';
  if (!/^ {0,256}$/.test(between)) return;
  const modes: number[] = [];
  for (const [part] of owner.inner.slice(t.start, t.end).matchAll(framePattern)) {
    const pos = head(part, 'pos');
    const mode = splitModes.indexOf(/\bpageBreak="([A-Z]+)"/.exec(part)?.[1] ?? '');
    const anchored =
      standalone &&
      (mode === 0 || mode === 1) &&
      pos.includes('treatAsChar="0"') &&
      pos.includes('vertRelTo="PARA"') &&
      pos.includes('horzRelTo="PARA"') &&
      pos.includes('vertAlign="TOP"') &&
      pos.includes('horzAlign="LEFT"') &&
      pos.includes('flowWithText="1"') &&
      pos.includes('allowOverlap="0"') &&
      integer(pos, 'horzOffset') === 0 &&
      integer(pos, 'vertOffset') === 0;
    if (
      (!anchored && !/treatAsChar="1"/.test(pos)) ||
      !part.includes('textWrap="TOP_AND_BOTTOM"') ||
      !part.includes('cellSpacing="0"') ||
      mode < 0
    )
      return;
    modes.push(mode * 2 + integer(part, 'repeatHeader'));
  }
  const shape = definitions.get(integer(owner.open, 'paraPrIDRef')) ?? '';
  const [indent, left, right] = lateral.map((name) =>
    integer(new RegExp('<hc:' + name + '\\b[^>]*>').exec(shape)?.[0] ?? '', 'value'),
  );
  const { columnCount, spacing } = JSON.parse(doc.getColumnDef(section));
  const [box] = JSON.parse(doc.getTableCellBboxes(section, paragraph, control));
  if (!box) return;
  const info: FlowInline = [
    ordinal,
    grids.length === 2 ? between.length : -1,
    columnCount,
    spacing,
    indent,
    left,
    right,
    ...gaps(shape),
    modes,
    hwpWrapFingerprint(owner.inner),
    Math.round(box.x * 75),
    Math.round(box.y * 75),
  ];
  if (label && columnCount !== 1) return;
  if (standalone && columnCount === 1) {
    const index = gridAlignment.findIndex((k) => shape.includes('horizontal="' + k + '"'));
    if (index < 0) return;
    info[13] = index;
    const pictures = inlinePictures(t.inner);
    if (!pictures) return;
    if (pictures.length) info[14] = pictures;
    if (padded) {
      info[14] = [];
      info[15] = [leading.length, trailing.length];
    }
  } else if (padded || ((!pair || columnCount !== 1) && carrier[0][2] < bodyHeight * 0.55)) return;
  return info;
}
function read(
  owner: string,
  grid: string,
  definitions: Map<number, string>,
  size: [number, number],
  cuts: FlowGrid[6],
  inline?: FlowInline,
  host?: FlowShape,
  boxes?: CellBox[],
) {
  if (
    !bodyLines.test(owner) ||
    !cuts.length ||
    (!inline && cuts.every((v) => !v[3])) ||
    /<hp:(?:container|footNote|endNote|equation|ole|rect)\b/.test(grid) ||
    (!inline?.[14] && /<hp:(?:pic|shapeComment)\b/.test(grid))
  )
    return;
  const parts = Array.from(grid.matchAll(framePattern), (m) => m[0]);
  const tables = parts.map(frame);
  if (!tables.length || tables.length !== (grid.match(/<hp:tbl\b/g) ?? []).length || tables.length > 128) return;
  if (host && !inline) {
    // A Word grid can have a small left indent that belongs to its
    // exterior stroke. Do not add that width to its carrier on every save.
    tables[0].push(...host.slice(0, 5));
  }
  if (!inline) {
    for (const [i, part] of parts.entries()) {
      const mode = splitModes.indexOf(/\bpageBreak="([A-Z]+)"/.exec(part)?.[1] ?? '');
      if (mode < 0) continue;
      const policy = mode * 2 + integer(part, 'repeatHeader');
      const pos = head(part, 'pos');
      const square = i === 0 && policy === 5 && part.includes('textWrap="SQUARE"') &&
        pos.includes('treatAsChar="0"') && pos.includes('allowOverlap="0"') &&
        pos.includes('horzRelTo="COLUMN"') && pos.includes('vertRelTo="PARA"') &&
        pos.includes('horzAlign="LEFT"') && pos.includes('vertAlign="TOP"');
      tables[i].push(square ? squareRepeatGrid : policy);
    }
  }
  const cells: FlowCell[] = [],
    paragraphs: FlowGrid[5] = [];
  walk(grid, 'hp:tc', (open, body, i) => {
    cells[i] = cellShape(open, body.slice(suffix(body)));
    return [open, body];
  });
  walk(grid, 'hp:p', (open, body, i) => {
    const lines = metrics(body);
    // A pasted one-column newspaper control at the start of a cell has
    // no Word content. Its eight native positions count towards every
    // soft wrap after the first, but disappear in the editable DOCX.
    if (lines[2].length > 1 &&
        /^<hp:run\b[^>]*><hp:ctrl><hp:colPr\b[^>]*\bcolCount="1"[^>]*\/><\/hp:ctrl>/.test(body) &&
        body.indexOf('<hp:ctrl>', body.indexOf('</hp:ctrl>')) < 0 &&
        !/<hp:(?:tbl|pic|secPr)\b/.test(body) && lines[2][1][0] > 8) {
      for (const line of lines[2].slice(1)) line[0] -= 8;
    }
    paragraphs[i] = [lines, ...gaps(definitions.get(integer(open, 'paraPrIDRef')) ?? '')];
    return [open, body];
  });
  // A floating table may share its paragraph with a one-line title.
  // Keep only its fingerprint. The title itself must come from the
  // editable Word story at export time, even if it has been restyled.
  const titled = (!inline || inline[13] !== undefined) && !!paragraphText(owner).trim();
  const line = metrics(owner, !titled);
  if (titled && (line[1].length || (!inline && line[2].length !== 1))) return;
  // Keep the same absolute sheet and the origins of both fragments.
  // These are optional: a missing second heading is not evidence for a shift.
  const first = boxes?.[0];
  if (!inline && !titled && first && tables.length === 1 && tables[0].length === 20 &&
      (tables[0][19] === 3 || tables[0][19] === 5) && first.row === 0 && first.col === 0 &&
      parts[0].includes('textWrap="TOP_AND_BOTTOM"') && parts[0].includes('treatAsChar="0"')) {
    const next = boxes.find(box => box.row === 0 && box.col === 0 && box.pageIndex === first.pageIndex + 1);
    if (next && first.y > 0 && next.y > 0) tables[0].push(first.pageIndex, Math.round(first.y * 75), Math.round(next.y * 75));
  }
  const info: FlowGrid = [...size, line, tables, cells, paragraphs, cuts];
  if (inline) {
    info[7] = inline;
    if (head(grid, 'pos').includes('treatAsChar="0"')) info[8] = 1;
    else if (
      tables.length > 1 &&
      Array.from(grid.matchAll(framePattern)).some((m) => head(m[0], 'pos').includes('treatAsChar="0"'))
    )
      return;
  }
  return packFlowGrid(info);
}

// Paragraphs and grids share one lazily decoded set of metadata even
// in illustrated documents. Image data is never materialized here.
export function layoutSource(doc: HwpDocument) {
  let files: ReturnType<typeof readParts> | undefined;
  let owners: ReturnType<typeof elementRanges> = [],
    previous = -1,
    failed = false;
  let definitions: ReturnType<typeof shapes> | undefined;
  const bulletOffsets = new Map<number, number>(), numberOffsets = new Map<number,number>();
  let size: [number, number];
  let expected = 0;
  return (s: number, p: number) => {
    if (failed) return;
    try {
      files ??= readParts(doc, true);
      if (!definitions) {
        const header = strFromU8(files['Contents/header.xml']);
        definitions = shapes(header);
        for (const [bullet] of header.matchAll(/<hh:bullet\b[^>]*>[\s\S]*?<\/hh:bullet>/g)) {
          if (!bullet.includes('char="•"') || !bullet.includes('useImage="0"') ||
              !bullet.includes('autoIndent="1"') || !bullet.includes('textOffsetType="PERCENT"') ||
              !bullet.includes('useInstWidth="0"') || !bullet.includes('widthAdjust="0"')) continue;
          const offset = integer(bullet,'textOffset');
          if (offset >= 0 && offset <= 500) bulletOffsets.set(integer(bullet,'id'),offset);
        }
        for (const [numbering] of header.matchAll(/<hh:numbering\b[^>]*>[\s\S]*?<\/hh:numbering>/g)) {
          const first = /<hh:paraHead\b[^>]*>\^1\.<\/hh:paraHead>/.exec(numbering)?.[0];
          if (!first || !first.includes('level="1"') || !first.includes('start="1"') ||
              !first.includes('numFormat="DIGIT"') || !first.includes('autoIndent="1"') ||
              !first.includes('textOffsetType="PERCENT"') || !first.includes('useInstWidth="0"') ||
              !first.includes('widthAdjust="0"')) continue;
          const offset = integer(first,'textOffset');
          if (offset >= 0 && offset <= 500) numberOffsets.set(integer(numbering,'id'),offset);
        }
      }
      if (previous !== s) {
        owners = elementRanges(strFromU8(files[file(s)]), 'hp:p');
        size = paper(doc, s);
        expected = doc.getParagraphCount(s);
        previous = s;
      }
      if (owners.length === expected && owners[p]) return { owner: owners[p], definitions, size, bulletOffsets, numberOffsets };
    } catch {
      failed = true;
      files = undefined;
      owners = [];
    }
  };
}

// Consecutive inline tables can occupy different lines of one source
// paragraph, even on different pages. In Word these are distinct blocks.
// Keep each line with its own grid when the only characters in the host
// are the eight-unit table controls. Do not join side-by-side tables or
// consume literal separators, breaks, captions or other controls.
function separateTableLine(inner: string, grids: ReturnType<typeof elementRanges>, index: number) {
  if (grids.length < 2 || grids.length > 32 || !grids[index]) return;
  const lines = metrics(inner, true)[2];
  if (lines.length !== grids.length || lines.some((line, i) => line[0] !== i * 8)) return;
  let start = 0, rest = '';
  for (const grid of grids) {
    rest += inner.slice(start, grid.start);
    start = grid.end;
  }
  rest += inner.slice(start).replace(bodyLines, '');
  if (rest.replace(/<\/?hp:(?:run|t)\b[^>]*>/g, '')) return;
  const t = grids[index];
  const line = lines[index].slice() as typeof lines[number];
  line[0] = 0;
  return inner.slice(t.start, t.end) + lineArray([line]);
}

/** Read a whole table spanning pages or a full-height inline line.
 * No per-page copies of titles or hidden cell payloads. */
export function readFlowGrids(doc: HwpDocument, source = layoutSource(doc)) {
  let total = 0;
  return (s: number, p: number, c: number, ordinal?: number, allowSingle = false) => {
    if (total > 2 * 1024 * 1024) return;
    try {
      const boxes: CellBox[] = JSON.parse(doc.getTableCellBboxes(s, p, c));
      const cuts = pageCuts(boxes);
      const multiple = cuts.some((v) => v[3] > 0);
      if (!cuts.length || (!multiple && ordinal === undefined)) return;
      const record = source(s, p);
      if (!record) return;
      const { owner, definitions, size } = record;
      // The writer emits explicit blank stories to stop a preceding
      // section's odd/even header or footer from leaking into this one.
      // Ignore just empty control wrappers when measuring the body line.
      // The actual stories stay attached to their unmodified owner.
      let inner = owner.inner.replace(
        /<hp:ctrl><hp:(header|footer)\b[^>]*><hp:subList\b[^>]*><hp:p\b[^>]*>(?:<hp:run\b[^>]*><hp:t><\/hp:t><\/hp:run>)?<\/hp:p><\/hp:subList><\/hp:\1><\/hp:ctrl>/g,
        '',
      );
      let grids = elementRanges(inner, 'hp:tbl');
      // A full-width floating table and another table on later pages
      // may share one empty host in HWP. Word gives them separate blocks.
      // Measure just the leading grid when the native cell pages prove
      // they never share a sheet. Never copy or consume the second table.
      if (multiple && c === 0 && grids.length === 2 && grids[0].open.includes('textWrap="SQUARE"') &&
          head(grids[1].inner, 'pos').includes('treatAsChar="0"') &&
          !doc.getTextRange(s, p, 0, 0xffffffff).trim()) {
        const first = JSON.parse(doc.getTableCellBboxes(s, p, 0)) as { pageIndex: number }[];
        const next = JSON.parse(doc.getTableCellBboxes(s, p, 1)) as { pageIndex: number }[];
        const last = first.reduce((page, cell) => Math.max(page, cell.pageIndex), -1);
        if (last >= 0 && next.length && next.every((cell) => cell.pageIndex > last)) {
          inner = inner.slice(0, grids[1].start) + inner.slice(grids[1].end);
          grids = grids.slice(0, 1);
        }
      }
      if (allowSingle && !multiple && ordinal !== undefined && grids.length > 1) {
        const single = separateTableLine(inner, grids, ordinal);
        if (single) {
          inner = single;
          grids = elementRanges(inner, 'hp:tbl');
          ordinal = 0;
        }
      }
      const inline =
        !multiple && ordinal !== undefined
          ? inlineInfo(doc, s, p, c, { open: owner.open, inner }, grids, ordinal, definitions, size[1], allowSingle)
          : undefined;
      if (!inline && (grids.length !== 1 || /<hp:(?:secPr|header|footer|pic|footNote|endNote)\b/.test(inner)))
        return;
      const grid = grids[inline?.[0] ?? 0];
      if (!grid) return;
      const outside = inner.slice(0, grid.start) + inner.slice(grid.end);
      if (!inline && paragraphText(outside).trim()) {
        const pos = head(grid.inner, 'pos');
        if (!multiple || !allowSingle || paragraphText(inner.slice(0, grid.start)).trim() ||
            /<hp:(?!(?:run|t|fwSpace|nbSpace|linesegarray|lineseg)\b)/.test(outside) ||
            !grid.open.includes('textWrap="TOP_AND_BOTTOM"') || !pos.includes('treatAsChar="0"') ||
            !pos.includes('vertRelTo="PARA"') || !pos.includes('horzRelTo="COLUMN"') ||
            !pos.includes('vertAlign="TOP"') || !pos.includes('horzAlign="LEFT"') ||
            !pos.includes('allowOverlap="0"') || !(integer(pos, 'vertOffset') > 0)) return;
      }
      const host = !inline && definitions.get(integer(owner.open, 'paraPrIDRef'));
      const data = read(
        outside,
        grid.open + grid.inner + '</hp:tbl>',
        definitions,
        size,
        cuts,
        inline,
        host ? flowShape(host) : undefined,
        boxes,
      );
      if (data) total += data.length;
      return data;
    } catch {
      return;
    }
  };
}

export function flowShape(shape: string): FlowShape {
  const sides = lateral.map((name) =>
    integer(new RegExp('<hc:' + name + '\\b[^>]*>').exec(shape)?.[0] ?? '', 'value'),
  );
  const tag = /<hh:lineSpacing\b[^>]*>/.exec(shape)?.[0] ?? '';
  const kind = nativeSpacingKinds.findIndex((t) => tag.includes('type="' + t + '"'));
  return [sides[0], sides[1], sides[2], ...gaps(shape), kind, integer(tag, 'value')];
}

export function editSpacings(header: string) {
  const definitions = shapes(header);
  const known = new Map<string, number>(),
    add: string[] = [];
  for (const [id, shape] of definitions)
    if (!Number.isSafeInteger(id) || id < 0 || id >= definitions.size || !shape)
      throw Error('문단 서식 번호를 확인할 수 없습니다.');
  return {
    shape(open:string) {
      const shape = definitions.get(integer(open, 'paraPrIDRef'));
      return shape && flowShape(shape);
    },
    spaceBefore(open:string) {
      const original=definitions.get(integer(open, 'paraPrIDRef'));
      return original ? gaps(original)[0] : undefined;
    },
    absolute(open: string, type: 'AT_LEAST' | 'FIXED', twips: number) {
      const id = integer(open, 'paraPrIDRef');
      const original = definitions.get(id);
      if (!original || !Number.isSafeInteger(twips) || twips < 1 || twips > 30000) return;
      const key = type + ':' + id + ':' + twips;
      let output = known.get(key);
      if (output === undefined) {
        output = definitions.size + add.length;
        if (output > 65534 || add.length >= 4096 || !original.includes('<hh:lineSpacing ')) return;
        // Heading and body can share a shape. Clone just the edited
        // property; do not mutate every paragraph that happens to use it.
        const split = original.includes('<hp:default>');
        let line = 0;
        const updated = original
          .replace(/<hh:paraPr\b[^>]*>/, (tag) => attributes(tag, { id: output! }))
          .replace(/<hh:lineSpacing\b[^>]*>/g, (tag) =>
            attributes(tag, { type, value: twips * (split && !line++ ? 5 : 10) }),
          );
        add.push(updated);
        known.set(key, output);
      }
      return attributes(open, { paraPrIDRef: output });
    },
    soft(open: string) {
      const id = integer(open, 'paraPrIDRef'),
        original = definitions.get(id);
      if (!original) return;
      let output = id;
      if (/<hh:breakSetting\b[^>]*\bpageBreakBefore="1"/.test(original)) {
        const key = 'soft:' + id;
        output = known.get(key) ?? -1;
        if (output === -1) {
          output = definitions.size + add.length;
          if (output > 65534 || add.length >= 4096) return;
          const updated = original
            .replace(/<hh:paraPr\b[^>]*>/, (tag) => attributes(tag, { id: output }))
            .replace(/<hh:breakSetting\b[^>]*>/g, (tag) => attributes(tag, { pageBreakBefore: 0 }));
          add.push(updated);
          known.set(key, output);
        }
      }
      return attributes(open, { paraPrIDRef: output, pageBreak: 0 });
    },
    hard(owner: Owner) {
      const shape = definitions.get(integer(owner.open, 'paraPrIDRef')) ?? '';
      return owner.open.includes(' pageBreak="1"') || /<hh:breakSetting\b[^>]*\bpageBreakBefore="1"/.test(shape);
    },
    apply(
      open: string,
      before: number,
      after: number,
      sides?: number[],
      layout?: { hard: number; kind: number; value: number },
      alignment?: number,
    ) {
      const id = integer(open, 'paraPrIDRef');
      const original = definitions.get(id);
      if (!original) throw Error('문단 서식이 없습니다.');
      const [prev, next] = gaps(original);
      const sameAlignment = alignment === undefined || original.includes('horizontal="' + gridAlignment[alignment] + '"');
      if (prev === before && next === after && !sides && !layout && sameAlignment) return open;
      if (layout && sides) {
        const hard =
          open.includes(' pageBreak="1"') || /<hh:breakSetting\b[^>]*\bpageBreakBefore="1"/.test(original);
        if (
          sameAlignment && +hard === layout.hard &&
          flowShape(original).every((v, i) => v === [...sides, before, after, layout.kind, layout.value][i])
        )
          return open;
        open = attributes(open, { pageBreak: 0 });
      }
      if (!Number.isFinite(prev + next)) throw Error('문단 간격을 확인할 수 없습니다.');
      const key = [id, before, after, ...(sides ?? []), layout?.hard, layout?.kind, layout?.value, alignment].join(
        ':',
      );
      let output = known.get(key);
      if (output === undefined) {
        output = definitions.size + add.length;
        if (output > 65534 || add.length > 4095) throw Error('문단 서식이 너무 많습니다.');
        let margin = 0;
        let updated = original
          .replace(/<hh:paraPr\b[^>]*>/, (tag) => attributes(tag, { id: output! }))
          .replace(/<hh:margin\b[^>]*>[\s\S]*?<\/hh:margin>/g, (tag) => {
            // A compatibility switch may contain both ordinary HWP units
            // and twice those units for the old parser.
            const factor = margin++ > 0 && original.includes('<hp:default>') ? 2 : 1;
            return tag
              .replace(/<hc:(intent|left|right)\b[^>]*>/g, (s, k) =>
                sides ? attributes(s, { value: sides[lateral.indexOf(k)] * factor }) : s,
              )
              .replace(/<hc:prev\b[^>]*>/, (s) => attributes(s, { value: before * factor }))
              .replace(/<hc:next\b[^>]*>/, (s) => attributes(s, { value: after * factor }));
          });
        if (!margin) throw Error('문단 간격을 확인할 수 없습니다.');
        if (layout) {
          updated = updated
            .replace(/<hh:lineSpacing\b[^>]*>/g, (s) =>
              attributes(s, { type: nativeSpacingKinds[layout.kind], value: layout.value }),
            )
            .replace(/<hh:breakSetting\b[^>]*>/g, (s) => attributes(s, { pageBreakBefore: layout.hard }));
          if (!updated.includes('pageBreakBefore="' + layout.hard + '"'))
            throw Error('쪽 나눔을 복원하지 못했습니다.');
        }
        if (alignment !== undefined)
          updated = updated.replace(/<hh:align\b[^>]*>/g, (tag) =>
            attributes(tag, { horizontal: gridAlignment[alignment] }),
          );
        add.push(updated);
        known.set(key, output);
      }
      return attributes(open, { paraPrIDRef: output });
    },
    finish() {
      if (!add.length) return header;
      return header
        .replace(/<hh:paraProperties\b[^>]*>/, (tag) => attributes(tag, { itemCnt: definitions.size + add.length }))
        .replace('</hh:paraProperties>', () => add.join('') + '</hh:paraProperties>');
    },
  };
}

function restoreFrames(source: string, grid: FlowGrid, overflow: boolean, measuredMerge: boolean) {
  let index = 0;
  const transformed = source.replace(framePattern, (part) => {
    const stored = grid[3][index++],
      current = frame(part);
    if (
      !stored ||
      stored[0] !== current[0] ||
      stored[1] !== current[1] ||
      (grid[7] && (grid[7][13] === undefined || grid[8] === 1 || (overflow && (index === 1 || measuredMerge)))
        ? stored[2] > grid[0] + 750 || stored[2] < current[2] * 0.4 || stored[2] > current[2] * 2
        : Math.abs(stored[2] - current[2]) > 75 * Math.max(1, current[1]))
    )
      throw Error('표의 크기가 바뀌었습니다.');
    let result = part
      .replace(head(part, 'sz'), assign(head(part, 'sz'), frameSize, stored, 2))
      .replace(head(part, 'outMargin'), assign(head(part, 'outMargin'), insets, stored, 4))
      .replace(head(part, 'inMargin'), assign(head(part, 'inMargin'), insets, stored, 8));
    const pos = head(part, 'pos');
    if (grid[7]) {
      const mode = grid[7][9][index - 1];
      result = result
        .replace(/<hp:tbl\b[^>]*>/, (tag) =>
          attributes(tag, {
            textWrap: 'TOP_AND_BOTTOM',
            textFlow: 'BOTH_SIDES',
            pageBreak: splitModes[mode >> 1],
            repeatHeader: mode % 2,
            cellSpacing: 0,
          }),
        )
        .replace(
          pos,
          attributes(pos, {
            treatAsChar: grid[8] === 1 ? 0 : 1,
            affectLSpacing: 0,
            flowWithText: 1,
            allowOverlap: 0,
            holdAnchorAndSO: 0,
            vertRelTo: 'PARA',
            horzRelTo: 'PARA',
            vertAlign: 'TOP',
            horzAlign: 'LEFT',
            horzOffset: stored[12] >>> 0,
            vertOffset: stored[13] >>> 0,
          }),
        );
    } else {
      if (index === 1)
        result = result.replace(pos, attributes(pos, { horzOffset: stored[12] >>> 0, vertOffset: stored[13] >>> 0 }));
      if (stored.length === 15 || stored.length >= 20) {
        const mode = stored[19] ?? stored[14]!;
        const square = mode === squareRepeatGrid;
        result = result.replace(/<hp:tbl\b[^>]*>/, tag =>
          attributes(tag, { pageBreak: splitModes[(mode & 7) >> 1], repeatHeader: mode % 2,
            ...(square ? { textWrap: 'SQUARE' } : {}) }));
      }
    }
    return result;
  });
  if (index !== grid[3].length) throw Error('중첩 표의 구성이 바뀌었습니다.');
  return transformed;
}

// Word has to represent a nested table as a separate block. Blank
// runs on either side can return as a single prefix. Only redistribute
// those spaces if the entire original cell paragraph (including all
// nested text and tabs) matches. Never reconstruct text from metadata.
function restoreNestedPrefix(body: string, entry: FlowGrid[5][number][0]) {
  const prefix = /^(<hp:run\b[^>]*><hp:t>( {1,16})<\/hp:t><\/hp:run>)(<hp:run\b[^>]*><hp:t> {1,16}<\/hp:t><\/hp:run>)?(<hp:run\b[^>]*>)(?=<hp:tbl\b)/.exec(body);
  if (!prefix || !body.endsWith('</hp:tbl></hp:run>')) return;
  const tables = elementRanges(body, 'hp:tbl');
  if (tables.length !== 1 || tables[0].start !== prefix[0].length) return;
  if (prefix[3]) {
    const xml = prefix[1] + prefix[4] + body.slice(tables[0].start) + prefix[3];
    return restoreParagraph(xml, entry);
  }
  const spaces = prefix[2];
  for (let n = 1; n < spaces.length; n++) {
    const head = prefix[0].replace('>' + spaces + '<', '>' + spaces.slice(0, n) + '<');
    const xml = head + body.slice(tables[0].start, tables[0].end) + '<hp:t>' + spaces.slice(n) + '</hp:t></hp:run>';
    const result = restoreParagraph(xml, entry);
    if (result) return result;
  }
}

function editGrid(inner: string, grid: FlowGrid, styles: ReturnType<typeof editSpacings>, measuredMerge = false) {
  const expected = grid[7]?.[14] ?? [];
  if (expected.length || inner.includes('<hp:pic ')) {
    const actual = inlinePictures(inner);
    if (
      !actual ||
      actual.length !== expected.length ||
      actual.some(([w, h], i) => Math.abs(w - expected[i][0]) > 75 || Math.abs(h - expected[i][1]) > 75)
    )
      return;
  }
  // Paste estimates columns that appear only inside merged cells. The
  // result can be narrower as well as wider than the actual Word grid.
  // For a simple grid require the live widths of every Word cell.
  const overflow = measuredMerge || (
    grid[7]?.[13] !== undefined &&
    grid[3].length > 1 &&
    grid[3][0][2] <= grid[0] + 75 &&
    grid[4].some((c) => c[3] > 1) &&
    integer(head(inner, 'sz'), 'width') > grid[0] + 750);
  const frames = restoreFrames(inner, grid, overflow, measuredMerge);
  const cells = walk(frames, 'hp:tc', (tag, body, i) => {
    const record = grid[4][i];
    const offset = suffix(body),
      tail = body.slice(offset),
      now = cellShape(tag, tail);
    if (
      !record ||
      now.slice(0, 4).some((n, k) => n !== record[k]) ||
      (grid[7] &&
      (grid[7][13] === undefined ||
        grid[8] === 1 ||
        (measuredMerge && grid[3].length === 1) ||
        (overflow && (record[3] > 1 || Math.abs(now[4] - record[4]) < record[4] * 0.02)))
        ? record[4] > grid[0] + 750
        : Math.abs(now[4] - record[4]) > 75 * record[3])
    )
      throw Error('셀의 병합이나 너비가 바뀌었습니다.');
    const updated = tail
      .replace(head(tail, 'cellSz'), assign(head(tail, 'cellSz'), frameSize, record, 4))
      .replace(head(tail, 'cellMargin'), assign(head(tail, 'cellMargin'), insets, record, 6));
    return [attributes(tag, { hasMargin: record[10] }), body.slice(0, offset) + updated];
  });
  if (cells.count !== grid[4].length) return;
  // A native inline grid can follow a literal blank prefix in the same
  // paragraph. Word has to carry that prefix in a separate block. Rejoin
  // only when both the source paragraph count and every text key agree.
  const count = (cells.xml.match(/<hp:p\b/g) ?? []).length;
  if (grid[7]?.[13] !== undefined && count !== grid[5].length) return;
  const normalized =
    count > grid[5].length
      ? cells.xml.replace(
          /(<hp:p\b[^>]*>(?:<hp:run\b[^>]*><hp:t>[ \t\u2005\u00a0]+<\/hp:t><\/hp:run>){1,2})(?:<hp:linesegarray>[^]*?<\/hp:linesegarray>)?<\/hp:p><hp:p\b[^>]*>(?=<hp:run\b[^>]*><hp:tbl\b)/g,
          '$1',
        )
      : cells.xml;
  const paragraphs = walk(normalized, 'hp:p', (open, body, i) => {
    const entry = grid[5][i];
    const next = entry && (restoreParagraph(body, entry[0]) ??
      (grid[3].length > 1 ? restoreNestedPrefix(body, entry[0]) : undefined));
    if (!entry || next === undefined) throw Error('표의 본문 또는 탭이 바뀌었습니다.');
    return [styles.apply(open, entry[1], entry[2]), next];
  });
  if (paragraphs.count === grid[5].length) return paragraphs.xml;
}

export type RepeatedGrid = { section: number; id: number; grid: FlowGrid };
type Plan = { id: number; grid: FlowGrid; section: number; paragraph: number; original: number; prior: number; joined?: number; titleIndex?: number };
function cutDistance(doc: HwpDocument, s: number, p: number, grid: FlowGrid, c = 0) {
  return rowCutError(JSON.parse(doc.getTableCellBboxes(s, p, c)), grid);
}

export function rowCutError(boxes: CellBox[], grid: FlowGrid, afterFirst = false) {
  const cells = pageCuts(boxes);
  const source = grid[6];
  if (cells.length !== source.length) return Infinity;
  let count = 0;
  for (const [i, [r, col, first, last]] of cells.entries()) {
    const [row, column, a, b] = source[i];
    if (r !== row || col !== column || first < 0 || last < first) return Infinity;
    if (!afterFirst || Math.max(first, last, a, b) > 1) count += Math.abs(first - a) + Math.abs(last - b);
  }
  return count;
}

function tableControls(doc: HwpDocument) {
  const starts: number[] = [];
  let offset = 0;
  for (let s = 0; s < doc.getSectionCount(); s++) {
    starts.push(offset);
    offset += doc.getParagraphCount(s);
  }
  const indices = new Map<number, number[]>();
  for (const ctrl of JSON.parse(doc.getControls())) {
    if (ctrl.ctrlId !== 'tbl' || ctrl.list !== 0) continue;
    if (!indices.has(ctrl.para)) indices.set(ctrl.para, []);
    indices.get(ctrl.para)!.push(ctrl.controlIndex);
  }
  return (s: number, p: number) => indices.get(starts[s] + p);
}
function evaluateGridLayout(check: HwpDocument, doc: HwpDocument, touched: Plan[], misplaced?: Set<FlowGrid>) {
  if (check.getSectionCount() !== doc.getSectionCount()) return Infinity;
  const removed = new Map<number, number>();
  for (const { section, joined } of touched) if (joined) removed.set(section, (removed.get(section) ?? 0) + joined);
  const controls = tableControls(check);
  let total = 0;
  for (const { grid, section: s, paragraph: p, prior, titleIndex } of touched) {
    if (check.getParagraphCount(s) !== doc.getParagraphCount(s) - (removed.get(s) ?? 0)) return Infinity;
    const frame = grid[7];
    const owned = controls(s, p);
    const c = owned?.[frame?.[0] ?? 0];
    if (c === undefined || !owned || owned.length !== (frame && frame[1] >= 0 ? 2 : 1)) return Infinity;
    // The core exposes fixed spaces differently from the XML. Compare
    // the two live native ranges, including all whitespace, after joining.
    if (titleIndex !== undefined &&
        check.getTextRange(s,p,0,0xffffffff) !== doc.getTextRange(s,titleIndex,0,0xffffffff)) return Infinity;
    const error = cutDistance(check, s, p, grid, c);
    if (error > prior) {
      // A last row or a changed continuation may require another page.
      // Leave the failing table alone without discarding valid cuts on
      // all the independent grids. Paired inline tables stay atomic.
      if (!misplaced || (frame && frame[13] === undefined)) return Infinity;
      misplaced.add(grid);
      total = Infinity;
      continue;
    }
    if (frame) {
      if (frame[15] && check.getTextRange(s, p, 0, 0xffffffff) !== ' '.repeat(frame[15][0] + frame[15][1]))
        return Infinity;
      const [box] = JSON.parse(check.getTableCellBboxes(s, p, c));
      const paper = JSON.parse(check.getPageDef(s));
      const bottom = Math.max(frame[12] + grid[3][0][3], paper.marginTop + paper.marginHeader + grid[1]);
      const sheet = (paper.landscape ? paper.width : paper.height) - paper.marginFooter;
      const limit = grid[2][2][0][2] > grid[1] + 750 ? Math.min(sheet, bottom + 375) : bottom + 375;
      if (!box || Math.abs(box.x * 75 - frame[11]) > 375 || box.y * 75 + grid[3][0][3] > limit) {
        if (!misplaced || frame[13] === undefined) return Infinity;
        misplaced.add(grid);
        total = Infinity;
        continue;
      }
      if (frame[1] >= 0 && !frame[0]) {
        const [right] = JSON.parse(check.getTableCellBboxes(s, p, owned[1]));
        if (!right || right.pageIndex !== box.pageIndex || Math.abs(box.y - right.y) > 4) return Infinity;
      }
    }
    total += error;
  }
  return total;
}

type Owner = ReturnType<typeof elementRanges>[number];
type Candidate = { start: number; last: number; open: string; body: string; plans: Plan[]; used: FlowGrid[] };
function restoreLine(
  doc: HwpDocument,
  section: number,
  owners: Owner[],
  paragraph: number,
  removed: number,
  grid: FlowGrid,
  sibling: FlowGrid | undefined,
  styles: ReturnType<typeof editSpacings>,
  controls: ReturnType<typeof tableControls>,
  measured: Set<FlowGrid>,
): Candidate | undefined {
  const inline = grid[7];
  const first = owners[paragraph];
  let last = paragraph;
  const plans: Plan[] = [];
  const used = [grid];
  let start = paragraph;
  let title: Owner | undefined;
  let titleBreak: {hard: number; kind:number; value:number} | undefined;
  if (inline && grid[2][0] !== hwpWrapFingerprint('')) {
    // A stale label must not pull an unrelated paragraph into a table.
    // The eight-unit offset belongs to the inline control itself.
    title = owners[paragraph + 1];
    const shape = title && styles.shape(title.open);
    if (!title || !shape || inline[13] === undefined || inline[14] || grid[8] ||
        styles.hard(title) || first.open.includes('columnBreak="1"') ||
        title.open.includes('columnBreak="1"') || /<hp:(?!(?:run|t|fwSpace|nbSpace|linesegarray|lineseg)\b)/.test(title.inner) ||
        Math.abs(shape[1] - (inline[5] - Math.min(inline[4],0))) > 12 || Math.abs(shape[2] - inline[6]) > 12) return;
    const text = paragraphText(title.inner).replace(/[\u00a0\u2007]/g,' ');
    if (!text.trim() || hwpWrapFingerprint(text) !== grid[2][0] ||
        grid[2][2].some((l,i) => i && (l[0] < 8 || l[0] > text.length + 8))) return;
    // The break before the label is a break before the whole paragraph.
    // Copy it onto the live title style. Never cross a break after the label.
    if (styles.hard(first)) titleBreak = {hard: 1, kind:shape[5], value:shape[6]};
    last++;
  } else if (!inline && grid[2][0] !== hwpWrapFingerprint('')) {
    // Depending on the Word anchor, the title can precede or follow the
    // table. Never cross a hard break, choose among duplicate titles,
    // or pull notes, fields or other controls into the table's host.
    const matches = [paragraph - 1, paragraph + 1].filter(i => {
      const prev = owners[i];
      return prev && !/<hp:(?!(?:run|t|fwSpace|nbSpace|linesegarray|lineseg)\b)/.test(prev.inner) &&
        paragraphText(prev.inner).trim() && restoreParagraph(prev.inner, grid[2]);
    });
    if (matches.length !== 1 || grid[2][2].length !== 1 || grid[2][1].length ||
        grid[3][0].length < 19 || grid[3][0][13] < 1 || grid[3][0][13] > grid[1]) return;
    title = owners[matches[0]];
    start = Math.min(paragraph, matches[0]);
    last = Math.max(paragraph, matches[0]);
    if (styles.hard(first) || first.open.includes('columnBreak="1"') ||
        (last > paragraph && (styles.hard(title) || title.open.includes('columnBreak="1"')))) return;
  }
  let prefix = '', suffix = '';
  if (inline?.[15]) {
    // Word splits a single object line into a paragraph, a table and
    // another paragraph. Never consume a break, an edited run or a field.
    const blank = (item: Owner | undefined, count: number) => {
      if (!item || styles.hard(item) || item.open.includes('columnBreak="1"')) return;
      const content = item.inner.replace(bodyLines, '');
      if (/^(?:<hp:run\b[^>]*><hp:t> +<\/hp:t><\/hp:run>)+$/.test(content) &&
          paragraphText(content) === ' '.repeat(count)) return content;
    };
    const left = blank(owners[paragraph - 1], inline[15][0]);
    const right = blank(owners[paragraph + 1], inline[15][1]);
    if (!left || !right || title || styles.hard(first) || first.open.includes('columnBreak="1"')) return;
    prefix = left;
    suffix = right;
    start--;
    last++;
  }
  const owner = start - removed;
  if (inline) {
    if (inline[0] !== 0) return;
    const { columnCount, spacing } = JSON.parse(doc.getColumnDef(section));
    if (columnCount !== inline[2] || Math.abs(spacing - inline[3]) > 12) return;
    if (inline[1] >= 0) {
      const other = sibling?.[7];
      if (
        !sibling ||
        !other ||
        !other[0] ||
        other[10] !== inline[10] ||
        other[1] !== inline[1] ||
        sibling[0] !== grid[0] ||
        sibling[1] !== grid[1] ||
        grid[3][0][2] + sibling[3][0][2] > grid[0] + 75
      )
        return;
      used.push(sibling);
      last += inline[1] ? 2 : 1;
      if (!owners[last]) return;
      if (inline[1]) {
        const middle = owners[paragraph + 1];
        if (
          /(?:page|column)Break="1"/.test(middle.open) ||
          middle.inner.replace(bodyLines, '').replace(/<\/?hp:(?:run|t)\b[^>]*>/g, '') !== ' '.repeat(inline[1])
        )
          return;
      }
    }
  }
  let body = '';
  for (const [ordinal, source] of used.entries()) {
    const index = ordinal ? last : paragraph;
    const p = owners[index];
    const indices = controls(section, index);
    if (!indices || indices.length !== 1 || !p.inner.includes('<hp:tbl ')) return;
    const [t, ...others] = elementRanges(p.inner, 'hp:tbl');
    if (!t || others.length) return;
    const before = p.inner.slice(0, t.start);
    const after = p.inner.slice(t.end);
    if (!inline && /<hp:(?:ctrl|secPr)\b/.test(before)) return;
    if (/<hp:t\b[^>]*>\s*[^<\s]/.test(before + after)) return;
    if (
      ordinal &&
      (/(?:page|column)Break="1"/.test(p.open) ||
        (before + after).replace(bodyLines, '').replace(/<\/?hp:(?:run|t)\b[^>]*>/g, '') !== '')
    )
      return;
    if (source[8] && inline) {
      const props = JSON.parse(doc.getTableProperties(section, index, indices[0]));
      const [box] = JSON.parse(doc.getTableCellBboxes(section, index, indices[0]));
      if (
        !box ||
        Math.abs(box.x * 75 - inline[11]) > 75 ||
        props.treatAsChar ||
        props.textWrap !== 'TopAndBottom' ||
        props.vertRelTo !== 'Para' ||
        props.vertOffset ||
        props.allowOverlap ||
        props.hasCaption ||
        props.cellSpacing
      )
        return;
    }
    const position = head(t.inner, 'pos');
    // Pasting a nonzero left margin can introduce a synthetic column
    // anchor on an otherwise inline wrapper. Only the live, measured
    // grid may undo that projection, never an authored floating table.
    const projected = inline && measured.has(source) && position.includes('vertRelTo="PARA"') &&
      position.includes('horzRelTo="COLUMN"') && position.includes('allowOverlap="0"') && !integer(position,'vertOffset');
    if (title && (!t.open.includes('textWrap="TOP_AND_BOTTOM"') ||
        (!projected && !position.includes(inline ? 'treatAsChar="1"' : 'treatAsChar="0"')) ||
        (before + after).replace(bodyLines, '').replace(/<\/?hp:(?:run|t)\b[^>]*>/g, '').trim())) return;
    const prior = inline ? 0 : cutDistance(doc, section, index, source, indices[0]);
    if (!Number.isFinite(prior)) return;
    const edited = editGrid(p.inner.slice(t.start, t.end), source, styles, measured.has(source));
    if (!edited) return;
    plans.push({ id: integer(t.open, 'id'), grid: source, section, paragraph: owner, original: index, prior,
      joined: prefix ? 2 : title ? 1 : ordinal ? last - paragraph : 0,
      titleIndex: title ? (start === paragraph ? last : start) : undefined });
    if (ordinal && last - paragraph === 2) body += owners[paragraph + 1].inner.replace(bodyLines, '');
    body += before + edited + after.replace(bodyLines, '');
  }
  if (title) body += title.inner.replace(bodyLines, '');
  if (prefix) body = prefix + body + suffix;
  const host = inline ? (inline.slice(4, 9) as number[]) : grid[3][0].slice(14, 19);
  const open =
    host.length === 5
      ? styles.apply((title ?? first).open, host[3], host[4], host.slice(0, 3), titleBreak, inline?.[13])
      : first.open;
  return { start, last, open, body: body + lineArray(grid[2][2]), plans, used };
}

function contentStreams(bytes: Uint8Array) {
  const container = CFB.read(bytes, { type: 'array' });
  const entries = new Map<string, Uint8Array>();
  for (const [i, path] of container.FullPaths.entries()) {
    const name = path.slice(container.FullPaths[0].length);
    if (!/^(?:FileHeader|DocInfo|BodyText\/Section\d+|BinData\/.+)/.test(name)) continue;
    entries.set(name, container.FileIndex[i].content as Uint8Array);
  }
  return entries;
}

// Our intermediate HWPX can cause the core to label a new binary file
// as originating in HWPX. That private renderer marker changes where
// landscape rows split. Try the ordinary HWP profile on generated files
// only. The temporary CFB is never sent to the user. Require the native
// writer to return the same binary content streams, including every image.
export function binaryProfile(
  Core: typeof HwpDocument,
  bytes: Uint8Array,
  accept: (readback: HwpDocument, saved: Uint8Array) => boolean,
) {
  if (bytes.length > 32 * 1024 * 1024) return;
  let alternate: HwpDocument | undefined;
  try {
    const temp = CFB.read(bytes, { type: 'array' });
    const flag = CFB.find(temp, '/RhwpHwpxOrigin');
    if (flag?.size !== 1 || flag.content[0] !== 49 || !CFB.utils.cfb_del(temp, '/RhwpHwpxOrigin')) return;
    CFB.utils.cfb_gc(temp);
    alternate = new Core(new Uint8Array(CFB.write(temp, { type: 'array' })));
    const original = contentStreams(bytes);
    const saved = alternate.exportHwp(),
      changed = contentStreams(saved);
    if (!original.has('DocInfo') || !original.has('BodyText/Section0') || original.size !== changed.size) return;
    for (const [path, buffer] of original) {
      const value = changed.get(path);
      if (!value || value.length !== buffer.length || !buffer.every((x, i) => value[i] === x)) return;
    }
    const readback = new Core(saved);
    try {
      if (!accept(readback, saved)) return;
      const out = alternate;
      alternate = undefined;
      return out;
    } finally {
      readback.free();
    }
  } catch {
    /* Fall back to the normal writer with its original marker. */
  } finally {
    alternate?.free();
  }
}

/**
 * A standalone picture line is normally stored with a zero offset.
 * Once a measured table precedes it, zero can be read as a new sheet.
 * Carry forward the verified line end, only for an unbroken inline
 * picture that fits entirely inside the current text area.
 */
export function pictureFollowingGrid(inner: string, top: number, bodyHeight: number) {
  if (
    !inner.includes('<hp:pic ') ||
    !bodyLines.test(inner) ||
    /<hp:(?:tbl|ctrl|secPr|container|rect|equation|caption|lineBreak)\b/.test(inner) ||
    inner.match(/<hp:pic\b/g)?.length !== 1 ||
    paragraphText(inner).trim() ||
    !head(inner, 'pos').includes('treatAsChar="1"')
  )
    return;
  const lines = metrics(inner, true)[2];
  if (
    lines.length !== 1 ||
    lines[0][1] !== 0 ||
    !Number.isSafeInteger(top) ||
    top <= 0 ||
    !Number.isSafeInteger(lines[0][2]) ||
    lines[0][2] <= 0 ||
    top + lines[0][2] > bodyHeight
  )
    return;
  lines[0][1] = top;
  return inner.replace(bodyLines, '') + lineArray(lines);
}

// The HTML paste can assign a default width to columns that occur only
// inside a span. Check both painted edges, not just the XML width. A
// repair at the same page count must restore the original columns with
// no migration to another sheet, loss of a cell or new vertical overrun.
function correctedMergedWidth(doc: HwpDocument, check: HwpDocument, touched: Plan[]) {
  let fixed = false;
  for (const { grid, section, paragraph } of touched) {
    const frame = grid[7];
    if (!frame || frame[13] === undefined) return false;
    const measure = (d: HwpDocument) => {
      const boxes: { pageIndex: number; x: number; y: number; w: number; h: number }[] = JSON.parse(
        d.getTableCellBboxes(section, paragraph, 0),
      );
      if (!boxes.length || boxes.some((c) => c.pageIndex !== boxes[0].pageIndex)) return;
      const x = Math.min(...boxes.map((c) => c.x)),
        y = Math.min(...boxes.map((c) => c.y));
      const right = Math.max(...boxes.map((c) => c.x + c.w));
      const bottom = Math.max(...boxes.map((c) => c.y + c.h));
      const width = right - x;
      return {
        page: boxes[0].pageIndex,
        count: boxes.length,
        width,
        bottom,
        error: Math.abs(x - frame[11] / 75) + Math.abs(y - frame[12] / 75) + Math.abs(width - grid[3][0][2] / 75),
      };
    };
    const input = measure(doc),
      result = measure(check);
    if (
      !input ||
      !result ||
      input.page !== result.page ||
      input.count !== result.count ||
      result.error > input.error + 2 ||
      result.bottom > Math.max(input.bottom, (frame[12] + grid[3][0][3]) / 75) + 2
    )
      return false;
    if (input.width > grid[0] / 75 + 10 && result.width <= grid[0] / 75 + 1 && result.error + 8 < input.error)
      fixed = true;
  }
  return fixed;
}
/** Restore untouched whole grids after all other package rewrites. Always
 * verify the saved format, since the binary writer can paginate differently.
 * Edits and unsupported control arrangements use the live, editable grid. */
// Before the paste engine guesses widths for columns it sees only in
// merged cells, compare each actual Word cell against the native frame.
// A detached table, a moved anchor or resized columns invalidate the proof.
function ownsParagraphGrid(html: string, start: number, grid: FlowGrid) {
  const inner = grid[3].length === 2 && grid[3][0][0] === 1 && grid[3][0][1] === 1 && grid[6].length > 1;
  const end = html.indexOf('</table>', start);
  if (end < 0 || end - start > 2_000_000) return false;
  const stop = inner ? html.indexOf('</table>', end+8) : end;
  if (stop < 0 || stop - start > 2_000_000) return false;
  const table = html.slice(start, stop);
  const cells = table.match(/<t[dh]\b[^>]*>/g);
  if (!cells || cells.length !== grid[4].length || (table.match(/<table\b/g)?.length !== (inner ? 2 : 1))) return false;
  if (inner && (table.indexOf('<table',1) > end-start || table.indexOf('</table>') < 0)) return false;
  return cells.every((tag, index) => {
    const cell = grid[4][index];
    // Measured grids retain fractional CSS pixels (an integer number
    // of Word twips). Do not reject them or round each column again.
    const widths = /\bcolwidth="([\d.,]+)"/.exec(tag)?.[1].split(',').map(Number);
    return (
      widths?.length === cell[3] &&
      widths.every((w) => w > 0 && w <= 10000 && Math.abs(w * 15 - Math.round(w * 15)) < .001) &&
      Math.abs(widths.reduce((a, b) => a + b) * 75 - cell[4]) <=
        (widths.every(Number.isInteger) ? 75 * cell[3] : 5 * cell[3])
    );
  });
}

// This is the same dense, one-sheet inline form for which the reader
// budgets the collapsed border inside the padding. Even a single line per
// cell needs the original frame and CELL policy on the next import.
function compactInlineForm(grid: FlowGrid) {
  const frame = grid[7];
  return !!frame && (frame[9][0] >> 1) === 2 && frame[13] !== undefined &&
    grid[3].length === 1 && grid[3][0][0] >= 5 && grid[3][0][3] > grid[1] * .8;
}

export function restoreFlowGrids(
  Core: typeof HwpDocument,
  doc: HwpDocument,
  html: string,
  format: 'hwp' | 'hwpx',
  options: {
    scope?: 'continued' | 'single';
    confirmed?: RepeatedGrid[];
    target?: number;
    overflowOnly?: boolean;
    cellLinesOnly?: boolean;
    fitParagraphs?: (gridDoc: HwpDocument, verify: (doc: HwpDocument) => boolean, joined?: Map<number, number[]>, nested?: Map<string, number>) => HwpDocument | undefined;
    exclude?: ReadonlySet<number>;
    skippedSections?: ReadonlySet<number>;
    verify?: (
      check: HwpDocument,
      corrected: boolean,
      joined: Map<number, number[]>,
      wrappers: Set<string>,
      unsafeSections?: Set<number>,
    ) => boolean;
  } = {},
): HwpDocument {
  if (!html.includes(flowGridAttribute + '=')) return doc;
  let candidate: HwpDocument | undefined;
  try {
    const grids: FlowGrid[] = [];
    const measured = new Set<FlowGrid>();
    const offsets = new Map<FlowGrid, number>();
    let total = 0;
    for (const match of html.matchAll(/<table\b[^>]*\bdata-hwp-flow-grid="[^"]+"[^>]*>/g)) {
      const tag = match[0];
      const raw = /\bdata-hwp-flow-grid="([^"]+)"/.exec(tag)?.[1];
      if (!raw || (total += raw.length) > 2300000 || options.exclude?.has(match.index!)) continue;
      const grid = parseFlowGrid(raw);
      if (!grid || (grid[8] && (options.scope !== 'single' || !ownsParagraphGrid(html, match.index!, grid))))
        continue;
      offsets.set(grid, match.index!);
      const inline = grid[7];
      if (options.scope === 'single') {
        // Even on a matching page, recover split cell paragraphs and
        // inline grids whose strokes already straddle the measured edge.
        // Otherwise an extra stroke or baseline can push text to a new
        // sheet when exporting to Word again.
        if (options.cellLinesOnly && (
          grid[8] || (grid[3].length !== 1 && !inline?.[15]) ||
          (grid[5].length <= grid[4].length && !compactInlineForm(grid) && !tag.includes('data-hwp-centered-borders="inline"')) ||
          !tag.includes('data-hwp-inline-table-top=') || tag.includes('data-table-anchor=')
        )) continue;
        if (inline?.[13] !== undefined && !grid[8] && !tag.includes('data-table-anchor=') &&
            ((grid[3].length === 1 && tag.includes('data-hwp-native-grid=')) ||
              (grid[3].length === 2 && grid[3][0][0] === 1 && grid[3][0][1] === 1 && grid[6].length > 1)) &&
            grid[3][0][2] <= grid[0] + 75 && grid[4].some(c => c[3] > 1) && ownsParagraphGrid(html, match.index!, grid))
          measured.add(grid);
        if (inline?.[13] !== undefined && (!options.overflowOnly || grid[3].length > 1)) grids.push(grid);
      } else if (inline) {
        if (
          !options.scope &&
          (inline[13] === undefined || (inline[14] === undefined && grid[2][2][0][2] >= grid[1] * 0.55))
        )
          grids.push(grid);
      } else if (tag.includes('data-export-flow-grid=')) grids.push(grid);
    }
    if (!grids.length) return doc;
    const files = readParts(doc),
      header = 'Contents/header.xml';
    const styles = editSpacings(strFromU8(files[header]));
    const touched: Plan[] = [];
    const joined = new Map<number,number[]>();
    const controls = tableControls(doc);
    let attempts = 0;
    for (let section = 0; section < doc.getSectionCount() && grids.length; section++) {
      if (options.skippedSections?.has(section)) continue;
      const sectionKey = file(section);
      const source = strFromU8(files[sectionKey]);
      if (!source.includes('<hp:tbl ')) continue;
      const [width, height] = paper(doc, section);
      const owners = elementRanges(source, 'hp:p');
      if (owners.length !== doc.getParagraphCount(section)) continue;
      let result = '',
        at = 0,
        removed = 0;
      for (let paragraph = 0; paragraph < owners.length && grids.length; paragraph++) {
        const p = owners[paragraph];
        if (!p.inner.includes('<hp:tbl ')) continue;
        if (options.overflowOnly && integer(head(p.inner, 'sz'), 'width') <= width + 750) continue;
        const [rows, cols] = values(head(p.inner, 'tbl'), tableSize);
        for (const [index, grid] of grids.entries()) {
          if (
            grid[7]?.[0] ||
            grid[3][0][0] !== rows ||
            grid[3][0][1] !== cols ||
            Math.abs(grid[0] - width) > 12 ||
            Math.abs(grid[1] - height) > 12
          )
            continue;
          if (++attempts > 512) return doc;
          let edit: Candidate | undefined;
          try {
            edit = restoreLine(doc, section, owners, paragraph, removed, grid, grids[index + 1], styles, controls, measured);
          } catch {
            continue;
          }
          if (!edit || owners[edit.start].start < at) continue;
          result += source.slice(at, owners[edit.start].start) + edit.open + edit.body + '</hp:p>';
          at = owners[edit.last].end;
          if (edit.last > edit.start) {
            const skipped = joined.get(section) ?? [];
            for (let i = edit.start + 1; i <= edit.last; i++) skipped.push(i);
            joined.set(section,skipped);
          }
          removed += edit.last - edit.start;
          paragraph = edit.last;
          const next = owners[paragraph + 1];
          if (options.scope === 'single' && !options.cellLinesOnly && next && !styles.hard(next) && !next.open.includes('columnBreak="1"')) {
            const line = grid[2][2].at(-1)!;
            const body = pictureFollowingGrid(next.inner, line[1] + line[2] + line[5], height);
            if (body !== undefined) {
              result += source.slice(at, next.start) + next.open + body + '</hp:p>';
              at = next.end;
              paragraph++;
            }
          }
          grids.splice(index, edit.used.length);
          touched.push(...edit.plans);
          break;
        }
      }
      if (at) files[sectionKey] = strToU8(result + source.slice(at));
    }
    if (!touched.length) return doc;
    files[header] = strToU8(styles.finish());
    candidate = new Core(zipSync(files, { level: 1 }));
    const bytes = format === 'hwp' ? candidate.exportHwp() : candidate.exportHwpx();
    const check = new Core(bytes);
    const misplaced = !options.exclude && touched.length > 1 ? new Set<FlowGrid>() : undefined;
    const wrappers = new Set(touched.filter(({grid}) => grid[3].length === 2 &&
      grid[3][0][0] === 1 && grid[3][0][1] === 1 && grid[6].length > 1)
      .map(({section,paragraph}) => section+'/'+paragraph));
    const unsafe = options.scope === 'single' && !options.skippedSections &&
      touched.some((t) => t.section !== touched[0].section) ? new Set<number>() : undefined;
    const scoreOf = (next: HwpDocument) => {
      const target = options.target;
      if (target && Math.abs(next.pageCount() - target) > Math.abs(doc.pageCount() - target)) return Infinity;
      const value = evaluateGridLayout(next, doc, touched, misplaced);
      return Number.isFinite(value) &&
        options.verify &&
        !options.verify(next, next.pageCount() === doc.pageCount() && correctedMergedWidth(doc, next, touched), joined, wrappers, unsafe)
        ? Infinity
        : value;
    };
    let score: number;
    try {
      // Restoring a multi-sheet table can add a page until paragraph
      // advances are restored as well. Only accept the joint result
      // after checking the original cuts again on the saved bytes.
      if (options.fitParagraphs && !options.scope && options.target && doc.pageCount() > options.target &&
          check.pageCount() > doc.pageCount() && !touched.some(plan => plan.joined) &&
          touched.some(plan => !plan.grid[7])) {
        const both = options.fitParagraphs(check, actual => actual.pageCount() === options.target &&
          Number.isFinite(scoreOf(actual)));
        if (both) return both;
      }
      score = scoreOf(check);
      // Joining a table and its title before restoring the preceding
      // paragraphs can temporarily spill the last row onto another page.
      // Retry only the measured caption case. Verify *every* cut again on
      // the combined serialization and retain the standalone fallback.
      if (!Number.isFinite(score) && misplaced?.size && options.fitParagraphs && !options.scope &&
          options.target && doc.pageCount() > options.target && check.pageCount() > options.target &&
          touched.every(t => !t.joined || (!t.grid[7] && t.titleIndex !== undefined)) &&
          touched.some(t => t.joined && !t.prior && misplaced.has(t.grid))) {
        const target = options.target;
        const nested = new Map(touched.filter(t => t.grid[3][0][0] === 1 && t.grid[3][0][1] === 1)
          .map(t => [t.section+'/'+t.paragraph, t.original]));
        const both = options.fitParagraphs(check, actual => actual.pageCount() >= target &&
          actual.pageCount() < check.pageCount() && Number.isFinite(scoreOf(actual)), joined, nested);
        if (both) return both;
      }
    } finally {
      check.free();
    }
    if (format === 'hwp' && score > 0) {
      const alternate = binaryProfile(Core, bytes, (check) => scoreOf(check) < score);
      if (alternate) return alternate;
    }
    // A short inline table can push its following paragraph over the edge
    // without moving any of its own cells. On failure try just intact tall
    // forms once. The usual full-page text, object and cut checks still run.
    if (options.cellLinesOnly && !Number.isFinite(score) && misplaced && !misplaced.size &&
        touched.some(t => compactInlineForm(t.grid))) {
      for (const { grid } of touched) if (!compactInlineForm(grid)) misplaced.add(grid);
    }
    // One misplaced table must not invalidate independently measured
    // grids in every other section. Retry once from the unchanged input
    // without the affected frames. Every remaining check still applies.
    if (!Number.isFinite(score) && misplaced?.size && misplaced.size < touched.length) {
      candidate.free();
      candidate = undefined;
      // Offsets are identities in this immutable input, not content
      // hashes. Two identical tables may belong on different pages.
      const exclude = new Set([...misplaced].map(grid => offsets.get(grid)!));
      return restoreFlowGrids(Core, doc, html, format, { ...options, exclude });
    }
    // A valid table may still move a later paragraph into the footer.
    // In independent sections keep the original layout of the unsafe
    // story, then recheck every page of the combined file from scratch.
    if (!Number.isFinite(score) && unsafe?.size && touched.some((t) => unsafe.has(t.section)) &&
        touched.some((t) => !unsafe.has(t.section))) {
      candidate.free();
      candidate = undefined;
      return restoreFlowGrids(Core, doc, html, format, { ...options, skippedSections: unsafe });
    }
    if (!Number.isFinite(score))
      return !options.scope && touched.some((p) => p.grid[7])
        ? restoreFlowGrids(Core, doc, html, format, { ...options, scope: 'continued' })
        : doc;
    if (options.confirmed)
      for (const { grid, section, id } of touched)
        if (grid[3][0].length === 23 && Number.isSafeInteger(id)) options.confirmed.push({ grid, section, id });
    const out = candidate;
    candidate = undefined;
    return out;
  } catch {
    /* Measurement data is optional. Never make a valid document unsavable. */
  } finally {
    candidate?.free();
  }
  return doc;
}
