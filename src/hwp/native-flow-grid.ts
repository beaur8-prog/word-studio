import * as CFB from 'cfb';
import type { HwpDocument } from '@rhwp/core';
import { strFromU8, strToU8, zipSync } from 'fflate';
import {
  flowGridAttribute,
  packFlowGrid,
  parseFlowGrid,
  type FlowCell,
  type FlowGrid,
  type FlowTable,
} from '../hwp-flow-grid';
import { attributes, bodyLines, lineArray, metrics, readParts, restoreParagraph } from './native-column-lines';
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

function paper(doc: HwpDocument, section: number): [number, number] {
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
function pageCuts(doc: HwpDocument, s: number, p: number, c: number) {
  const boxes: { row: number; col: number; pageIndex: number }[] = JSON.parse(doc.getTableCellBboxes(s, p, c));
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

function shapes(header: string) {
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
function read(
  owner: string,
  grid: string,
  definitions: Map<number, string>,
  size: [number, number],
  cuts: FlowGrid[6],
) {
  if (
    !bodyLines.test(owner) ||
    !cuts.length ||
    cuts.every((v) => !v[3]) ||
    /<hp:(?:pic|container|footNote|endNote|equation|ole|rect|shapeComment)\b/.test(grid)
  )
    return;
  const tables = Array.from(grid.matchAll(framePattern), (m) => frame(m[0]));
  if (!tables.length || tables.length !== (grid.match(/<hp:tbl\b/g) ?? []).length || tables.length > 128) return;
  const cells: FlowCell[] = [],
    paragraphs: FlowGrid[5] = [];
  walk(grid, 'hp:tc', (open, body, i) => {
    cells[i] = cellShape(open, body.slice(suffix(body)));
    return [open, body];
  });
  walk(grid, 'hp:p', (open, body, i) => {
    paragraphs[i] = [metrics(body), ...gaps(definitions.get(integer(open, 'paraPrIDRef')) ?? '')];
    return [open, body];
  });
  return packFlowGrid([...size, metrics(owner, true), tables, cells, paragraphs, cuts]);
}

/** Only retain line records of a genuine, standalone table spanning
 * multiple pages. No per-page copies of titles or hidden cell payloads. */
export function readFlowGrids(doc: HwpDocument) {
  let files: ReturnType<typeof readParts> | undefined;
  let owners: ReturnType<typeof elementRanges> = [],
    previous = -1,
    total = 0;
  let definitions: ReturnType<typeof shapes> | undefined;
  return (s: number, p: number, c: number) => {
    if (total > 2 * 1024 * 1024) return;
    try {
      const cuts = pageCuts(doc, s, p, c);
      if (!cuts.some((v) => v[3] > 0)) return;
      files ??= readParts(doc);
      definitions ??= shapes(strFromU8(files['Contents/header.xml']));
      if (previous !== s) {
        owners = elementRanges(strFromU8(files[file(s)]), 'hp:p');
        previous = s;
      }
      if (owners.length !== doc.getParagraphCount(s)) return;
      const inner = owners[p]?.inner;
      if (!inner) return;
      const grids = elementRanges(inner, 'hp:tbl');
      if (grids.length !== 1 || /<hp:(?:secPr|header|footer|pic|footNote|endNote)\b/.test(inner)) return;
      const grid = grids[0];
      const outside = inner.slice(0, grid.start) + inner.slice(grid.end);
      if (/<hp:t\b[^>]*>[^<\s]/.test(outside)) return;
      const data = read(outside, grid.open + grid.inner + '</hp:tbl>', definitions, paper(doc, s), cuts);
      if (data) total += data.length;
      return data;
    } catch {
      return;
    }
  };
}

function editSpacings(header: string) {
  const definitions = shapes(header);
  const known = new Map<string, number>(),
    add: string[] = [];
  for (const [id, shape] of definitions)
    if (!Number.isSafeInteger(id) || id < 0 || id >= definitions.size || !shape)
      throw Error('문단 서식 번호를 확인할 수 없습니다.');
  return {
    apply(open: string, before: number, after: number) {
      const id = integer(open, 'paraPrIDRef');
      const original = definitions.get(id);
      if (!original) throw Error('문단 서식이 없습니다.');
      const [prev, next] = gaps(original);
      if (prev === before && next === after) return open;
      if (!Number.isFinite(prev + next)) throw Error('문단 간격을 확인할 수 없습니다.');
      const key = [id, before, after].join(':');
      let output = known.get(key);
      if (output === undefined) {
        output = definitions.size + add.length;
        if (output > 65534 || add.length > 4095) throw Error('문단 서식이 너무 많습니다.');
        let margin = 0;
        const updated = original
          .replace(/<hh:paraPr\b[^>]*>/, (tag) => attributes(tag, { id: output! }))
          .replace(/<hh:margin\b[^>]*>[\s\S]*?<\/hh:margin>/g, (tag) => {
            // A compatibility switch may contain both ordinary HWP units
            // and twice those units for the old parser.
            const factor = margin++ > 0 && original.includes('<hp:default>') ? 2 : 1;
            return tag
              .replace(/<hc:prev\b[^>]*>/, (s) => attributes(s, { value: before * factor }))
              .replace(/<hc:next\b[^>]*>/, (s) => attributes(s, { value: after * factor }));
          });
        if (!margin) throw Error('문단 간격을 확인할 수 없습니다.');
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

function restoreFrames(source: string, grid: FlowGrid) {
  let index = 0;
  const transformed = source.replace(framePattern, (part) => {
    const stored = grid[3][index++],
      current = frame(part);
    if (
      !stored ||
      stored[0] !== current[0] ||
      stored[1] !== current[1] ||
      Math.abs(stored[2] - current[2]) > 75 * Math.max(1, current[1])
    )
      throw Error('표의 크기가 바뀌었습니다.');
    let result = part
      .replace(head(part, 'sz'), assign(head(part, 'sz'), frameSize, stored, 2))
      .replace(head(part, 'outMargin'), assign(head(part, 'outMargin'), insets, stored, 4))
      .replace(head(part, 'inMargin'), assign(head(part, 'inMargin'), insets, stored, 8));
    const pos = head(part, 'pos');
    if (index === 1)
      result = result.replace(pos, attributes(pos, { horzOffset: stored[12] >>> 0, vertOffset: stored[13] >>> 0 }));
    return result;
  });
  if (index !== grid[3].length) throw Error('중첩 표의 구성이 바뀌었습니다.');
  return transformed;
}

function editGrid(inner: string, grid: FlowGrid, styles: ReturnType<typeof editSpacings>) {
  const frames = restoreFrames(inner, grid);
  const cells = walk(frames, 'hp:tc', (tag, body, i) => {
    const record = grid[4][i];
    const offset = suffix(body),
      tail = body.slice(offset),
      now = cellShape(tag, tail);
    if (!record || now.slice(0, 4).some((n, k) => n !== record[k]) || Math.abs(now[4] - record[4]) > 75 * record[3])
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
  const normalized =
    count > grid[5].length
      ? cells.xml.replace(
          /(<hp:p\b[^>]*><hp:run\b[^>]*><hp:t>[ \t\u2005\u00a0]+<\/hp:t><\/hp:run>)(?:<hp:linesegarray>[^]*?<\/hp:linesegarray>)?<\/hp:p><hp:p\b[^>]*>(?=<hp:run\b[^>]*><hp:tbl\b)/g,
          '$1',
        )
      : cells.xml;
  const paragraphs = walk(normalized, 'hp:p', (open, body, i) => {
    const entry = grid[5][i];
    const next = entry && restoreParagraph(body, entry[0]);
    if (!entry || next === undefined) throw Error('표의 본문 또는 탭이 바뀌었습니다.');
    return [styles.apply(open, entry[1], entry[2]), next];
  });
  if (paragraphs.count === grid[5].length) return paragraphs.xml;
}

type Plan = { grid: FlowGrid; section: number; paragraph: number; prior: number };
function cutDistance(doc: HwpDocument, s: number, p: number, grid: FlowGrid) {
  const cells = pageCuts(doc, s, p, 0);
  const source = grid[6];
  if (cells.length !== source.length) return Infinity;
  let count = 0;
  for (const [i, [r, c, first, last]] of cells.entries()) {
    const [row, col, a, b] = source[i];
    if (r !== row || c !== col || first < 0 || last < first) return Infinity;
    count += Math.abs(first - a) + Math.abs(last - b);
  }
  return count;
}

function evaluateGridLayout(check: HwpDocument, doc: HwpDocument, touched: Plan[]) {
  if (check.getSectionCount() !== doc.getSectionCount()) return Infinity;
  let total = 0;
  for (const { grid, section: s, paragraph: p, prior } of touched) {
    if (check.getParagraphCount(s) !== doc.getParagraphCount(s)) return Infinity;
    const error = cutDistance(check, s, p, grid);
    if (error > prior) return Infinity;
    total += error;
  }
  return total;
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
function binaryProfile(
  Core: typeof HwpDocument,
  bytes: Uint8Array,
  doc: HwpDocument,
  touched: Plan[],
  score: number,
) {
  if (!score || bytes.length > 32 * 1024 * 1024) return;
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
      if (evaluateGridLayout(readback, doc, touched) >= score) return;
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

/** Restore untouched whole grids after all other package rewrites. Always
 * verify the saved format, since the binary writer can paginate differently.
 * Edits and unsupported control arrangements use the live, editable grid. */
export function restoreFlowGrids(Core: typeof HwpDocument, doc: HwpDocument, html: string, format: 'hwp' | 'hwpx') {
  if (!html.includes(flowGridAttribute + '=')) return doc;
  let candidate: HwpDocument | undefined;
  try {
    const grids: FlowGrid[] = [];
    let total = 0;
    for (const [tag] of html.matchAll(/<table\b[^>]*\bdata-hwp-flow-grid="[^"]+"[^>]*>/g)) {
      const raw = /\bdata-hwp-flow-grid="([^"]+)"/.exec(tag)?.[1];
      if (!raw || !tag.includes('data-export-flow-grid=') || (total += raw.length) > 2300000) continue;
      const grid = parseFlowGrid(raw);
      if (grid) grids.push(grid);
    }
    if (!grids.length) return doc;
    const files = readParts(doc),
      header = 'Contents/header.xml';
    const styles = editSpacings(strFromU8(files[header]));
    const touched: Plan[] = [];
    let attempts = 0;
    for (let section = 0; section < doc.getSectionCount() && grids.length; section++) {
      const sectionKey = file(section);
      const source = strFromU8(files[sectionKey]);
      if (!source.includes('<hp:tbl ')) continue;
      const [width, height] = paper(doc, section);
      const owners = elementRanges(source, 'hp:p');
      if (owners.length !== doc.getParagraphCount(section)) continue;
      let result = '',
        at = 0;
      for (const [paragraph, p] of owners.entries()) {
        if (!grids.length) break;
        if (!p.inner.includes('<hp:tbl ') || /<hp:(?:ctrl|secPr)\b/.test(p.inner.split('<hp:tbl ', 1)[0])) continue;
        const tables = elementRanges(p.inner, 'hp:tbl');
        if (tables.length !== 1) continue;
        const t = tables[0];
        const rest = p.inner.slice(0, t.start) + p.inner.slice(t.end);
        if (/<hp:t\b[^>]*>[^<\s]/.test(rest)) continue;
        const [rows, cols] = values(t.open, tableSize);
        for (const [index, grid] of grids.entries()) {
          if (
            grid[3][0][0] !== rows ||
            grid[3][0][1] !== cols ||
            Math.abs(grid[0] - width) > 12 ||
            Math.abs(grid[1] - height) > 12
          )
            continue;
          if (++attempts > 512) return doc;
          const prior = cutDistance(doc, section, paragraph, grid);
          if (!Number.isFinite(prior)) continue;
          let edited: string | undefined;
          try {
            edited = editGrid(p.inner.slice(t.start, t.end), grid, styles);
          } catch {
            continue;
          }
          if (!edited) continue;
          const body = p.inner.slice(0, t.start) + edited + p.inner.slice(t.end);
          result +=
            source.slice(at, p.start) + p.open + body.replace(bodyLines, '') + lineArray(grid[2][2]) + '</hp:p>';
          at = p.end;
          grids.splice(index, 1);
          touched.push({ grid, section, paragraph, prior });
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
    let score: number;
    try {
      score = evaluateGridLayout(check, doc, touched);
    } finally {
      check.free();
    }
    if (format === 'hwp') {
      const alternate = binaryProfile(Core, bytes, doc, touched, score);
      if (alternate) return alternate;
    }
    if (!Number.isFinite(score)) return doc;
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
