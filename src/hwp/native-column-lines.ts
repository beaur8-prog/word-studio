import type { HwpDocument } from '@rhwp/core';
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';
import documentLimits from '../../electron/document-limits.json';
import {
  type ColumnLines,
  type ColumnGrid,
  type NativeLine,
  type ParagraphLines,
  hwpColumnLinesAttribute,
  parseColumnLines,
} from '../hwp-column-lines';
import { hwpWrapFingerprint } from '../hwp-text-advances';
import { entities } from './cell-content';
import { nativeBodyRuns, nativePaintedControls } from './export-binary-pages';
import { elementRanges } from './markup-ranges';

const fields = [
  'textpos',
  'vertpos',
  'vertsize',
  'textheight',
  'baseline',
  'spacing',
  'horzpos',
  'horzsize',
  'flags',
];
const number = (tag: string, field: string) => Number(new RegExp('\\b' + field + '="(-?\\d+)"').exec(tag)?.[1]);
export const bodyLines = /<hp:linesegarray>(?:<hp:lineseg\b[^>]*\/>\s*)+<\/hp:linesegarray>\s*$/;
const tabTag = /<hp:tab\b[^>]*\/>/g;
// A terminal seal is displayed as "(인)" in the editable document. There
// are no later line starts to shift when the two UTF-16 units become three.
const textKey = (value: string) =>
  hwpWrapFingerprint(value.replace(/\u{F012B}$/u, '(인)').replace(/[\u00a0\u2007]/g, ' '));
const tableStart = /<hp:tbl\b[^>]*>/;
const fileName = (section: number) => 'Contents/section' + section + '.xml';

export function readParts(doc: HwpDocument, onlySections = false) {
  let size = 0;
  return unzipSync(doc.exportHwpx(), {
    filter(file) {
      if ((size += file.originalSize) > documentLimits.documentInflatedBytes)
        throw Error('단 배치 정보가 너무 큽니다.');
      return !onlySections || /^Contents\/(?:header|section\d+)\.xml$/.test(file.name);
    },
  });
}
function columnWidth(doc: HwpDocument, section: number, count: number, space: number) {
  const paper = JSON.parse(doc.getPageDef(section));
  return Math.round(
    ((paper.landscape ? paper.height : paper.width) -
      paper.marginLeft -
      paper.marginRight -
      (count - 1) * space * 75) /
      count,
  );
}
export function paragraphText(inner: string) {
  let text = '';
  for (const [tag] of inner.matchAll(/<hp:t\b(?![^>]*\/>)[^>]*>[\s\S]*?<\/hp:t>/g)) {
    text += entities(
      tag
        .replace(tabTag, '\t')
        .replace(/<hp:nbSpace\b[^>]*\/>/g, ' ')
        .replace(/<hp:fwSpace\b[^>]*\/>/g, '\u2005')
        .replace(/<hp:lineBreak\b[^>]*\/>/g, '\n')
        .replace(/<[^>]+>/g, ''),
    );
  }
  return text;
}
// A HYPERLINK start/end pair is editable content in the native story.
// The two controls each occupy eight native offsets but no visible text.
// Return offsets only; never store a URL or an old run in the layout hint.
export function linkOffsets(inner:string) {
  if (!inner.includes('<hp:fieldBegin ')) return;
  const controls=elementRanges(inner,'hp:ctrl');
  if(!controls.length||controls.length>128||controls.length%2)return;
  const result:number[]=[];
  let offset=0,at=0;
  for(const [i,c]of controls.entries()){
    if((i%2===0 ? !/^<hp:fieldBegin\b[^>]*\btype="HYPERLINK"/.test(c.inner)
         : !/^<hp:fieldEnd\b/.test(c.inner)) || /<hp:(?:t|run|ctrl|p)\b/.test(c.inner))return;
    const part=inner.slice(at,c.start);
    if(/<hp:(?!run\b|t\b|lineBreak\b|nbSpace\b|fwSpace\b)/.test(part))return;
    offset+=paragraphText(part).length;
    result.push(offset);
    at=c.end;
  }
  if(/<hp:(?!run\b|t\b|lineBreak\b|nbSpace\b|fwSpace\b|linesegarray\b|lineseg\b)/.test(inner.slice(at)))return;
  return result;
}

export function metrics(inner: string, host = false): ParagraphLines {
  const stored = bodyLines.exec(inner)?.[0] ?? '';
  const lines = Array.from(
    stored.matchAll(/<hp:lineseg\b[^>]*\/>/g),
    ([tag]) => fields.map((field) => number(tag, field)) as NativeLine,
  );
  if (host) return [textKey(''), [], lines];
  return [
    textKey(paragraphText(inner)),
    Array.from(inner.matchAll(tabTag), ([tag]) => number(tag, 'width')),
    lines,
  ];
}

// Visit the cell paragraphs of nested tables in the same order as their
// closing tags. Each paragraph owns only its own text and line array.
function cellParagraphs(xml: string, visit: (inner: string, index: number) => string) {
  let n = 0;
  const process = (source: string, depth: number): string => {
    if (depth > 24) throw Error('중첩 표의 깊이가 너무 큽니다.');
    let at = 0,
      result = '';
    for (const p of elementRanges(source, 'hp:p')) {
      const nested = p.inner.includes('<hp:p ') ? process(p.inner, depth + 1) : p.inner;
      result += source.slice(at, p.start) + p.open + visit(nested, n++) + '</hp:p>';
      at = p.end;
    }
    return result + source.slice(at);
  };
  return process(xml, 0);
}

export function gridInfo(xml: string) {
  const tag = tableStart.exec(xml)?.[0],
    size = /<hp:sz\b[^>]*>/.exec(xml)?.[0];
  const margin = /<hp:outMargin\b[^>]*>/.exec(xml)?.[0];
  if (!tag || !size || !margin) return;
  return [
    number(size, 'width'),
    number(size, 'height'),
    number(margin, 'left'),
    number(margin, 'right'),
    number(margin, 'top'),
    number(margin, 'bottom'),
    number(tag, 'rowCnt'),
    number(tag, 'colCnt'),
  ] as ColumnGrid;
}

/** Read only the numeric cache already present in the normalized native
 * file. A missing cache, complex story or invalid geometry is optional. */
export function readColumnLines(doc: HwpDocument) {
  let files: Record<string, Uint8Array> | undefined;
  let lastSection = -1,
    unavailable = false,
    total = 0;
  let owners: ReturnType<typeof elementRanges> = [];
  return (section: number, para: number, count: number, space: number, table?: number) => {
    if (unavailable || count < 2 || total > 2 * 1024 * 1024) return '';
    try {
      if (lastSection !== section) {
        files ??= readParts(doc, true);
        owners = elementRanges(strFromU8(files[fileName(section)]), 'hp:p');
        if (owners.length !== doc.getParagraphCount(section)) {
          unavailable = true;
          owners = [];
          return '';
        }
        lastSection = section;
      }
      const p = owners[para];
      if (!p || !bodyLines.test(p.inner)) return '';
      const width = columnWidth(doc, section, count, space);
      const paragraphs: ParagraphLines[] = [];
      const proof: ColumnLines = [count, width, paragraphs];
      if (table === undefined) {
        if (/<hp:(?:secPr|footNote|endNote|fieldBegin|container)\b/.test(p.inner)) return '';
        const grid = tableStart.test(p.inner);
        if (grid && !hasInlinePicture(p.inner)) return '';
        paragraphs.push(metrics(p.inner, grid));
      } else {
        // Headers, footers and text boxes in the same control run may own
        // tables of their own. They are absent from the body's control list.
        const body = p.inner.replace(/<hp:(header|footer|footNote|endNote|drawText)\b[^>]*>[\s\S]*?<\/hp:\1>/g, '');
        const t = elementRanges(body, 'hp:tbl')[table];
        if (!t) return '';
        const xml = body.slice(t.start, t.end),
          grid = gridInfo(xml);
        if (!grid || grid[0] > width + 75 || /<hp:caption\b/.test(xml)) return '';
        const host = metrics(p.inner, true);
        const line = host[2][0];
        if (!line || host[2].length !== 1) return '';
        const inline = /<hp:pos\b[^>]*\btreatAsChar="1"/.test(xml.split('<hp:tr', 1)[0]);
        // A floating overlay that shares a line with a picture does not
        // reserve a second line of the picture's height.
        if (!inline && (line[2] < grid[1] - 75 || line[2] > grid[1] + 2250)) return '';
        proof[3] = grid;
        cellParagraphs(xml, (inner) => {
          paragraphs.push(metrics(inner));
          return inner;
        });
        paragraphs.push(host);
      }
      const value = JSON.stringify(proof);
      if (!parseColumnLines(value) || total + value.length > 2 * 1024 * 1024) return '';
      total += value.length;
      return ' ' + hwpColumnLinesAttribute + '="' + value.replaceAll('"', '&quot;') + '"';
    } catch {
      unavailable = true;
      return '';
    }
  };
}

// Only sibling body paragraphs take part in the match. A nested cell
// paragraph cannot shift the record for the paragraph following a table.
export function columnLineBlocks(html: string, spacing: number) {
  const plan: (ColumnLines | undefined)[] = [];
  const groups: { count: number; gap: number }[] = [];
  let depth = 0;
  for (const [tag] of html.matchAll(/<\/?(?:div|table)\b[^>]*>|<p\b[^>]*>/g)) {
    if (tag.startsWith('</table')) {
      depth--;
      continue;
    }
    if (depth) {
      if (tag.startsWith('<table')) depth++;
      continue;
    }
    if (tag.startsWith('</div')) {
      groups.pop();
      continue;
    }
    if (tag.startsWith('<div')) {
      const count = tag.includes('data-column-balance="false"') ? number(tag, 'data-column-count') : 0;
      const gap = Number(/\bdata-column-space="([\d.]+)"/.exec(tag)?.[1]);
      groups.push({ count, gap });
      continue;
    }
    const table = tag.startsWith('<table');
    if (table) depth++;
    const raw = /\bdata-hwp-column-lines="([^"]+)"/.exec(tag)?.[1];
    const record = raw ? parseColumnLines(entities(raw)) : undefined;
    const group = groups.at(-1);
    plan.push(
      record && group?.count === record[0] && Math.abs(75 * group.gap - spacing) <= 38 && !!record[3] === table
        ? record
        : undefined,
    );
  }
  return plan;
}

export function lineArray(lines: NativeLine[], left?: number, removeExtra = false) {
  if (!lines.length) return '';
  const parts = lines.map((item) => {
    const row = item.slice();
    // Keep the exact right edge, but use the reopened DOCX's twip-rounded
    // indent. Even two HWP units can otherwise invalidate a paragraph's cache.
    if (left !== undefined && Math.abs(row[6] - left) <= 10 && left < row[6] + row[7]) {
      row[7] += row[6] - left;
      row[6] = left;
    }
    if (removeExtra && row[5] > 0) row[5] = 0;
    return '<hp:lineseg ' + fields.map((name, i) => name + '="' + row[i] + '"').join(' ') + '/>';
  });
  return '<hp:linesegarray>' + parts.join('') + '</hp:linesegarray>';
}

export function restoreParagraph(inner: string, entry: ParagraphLines, left?: number, compact = false) {
  const [key, tabs, lines] = entry;
  const text = paragraphText(inner);
  if (textKey(text) !== key || (lines.length && lines.at(-1)![0] > text.length + 7 * tabs.length)) return;
  let i = 0;
  const xml = inner.replace(tabTag, (tag) => {
    const w = tabs[i++];
    return w === undefined ? tag : tag.replace(/\bwidth="\d+"/, 'width="' + w + '"');
  });
  if (i !== tabs.length) return;
  return xml.replace(bodyLines, '') + lineArray(lines, left, compact);
}

export function attributes(tag: string, properties: Record<string, number | string>) {
  return tag.replace(/(\w+)="[^"]*"/g, (s, k) =>
    Object.hasOwn(properties, k) ? k + '="' + properties[k] + '"' : s,
  );
}
function restoreGrid(inner: string, record: ColumnLines, compact: boolean) {
  const [, width, paragraphs, grid] = record;
  if (!grid) return;
  const tables = elementRanges(inner, 'hp:tbl');
  if (tables.length !== 1) return;
  const t = tables[0],
    table = inner.slice(t.start, t.end);
  const [w, h, left, right, top, bottom, rows, columns] = grid;
  const shape = gridInfo(table);
  const line = paragraphs.at(-1)![2];
  if (
    !shape ||
    shape[6] !== rows ||
    shape[7] !== columns ||
    Math.abs(shape[0] - w) > Math.max(75, Math.min(columns * 38, w * 0.01)) ||
    w > width + 75 ||
    line.length !== 1 ||
    Math.abs(line[0][2] - h) > 2250 ||
    !/\btextWrap="TOP_AND_BOTTOM"/.test(t.open)
  )
    return;
  const [head, ...body] = table.split(/(?=<hp:tr\b)/);
  if (!body.length) return;
  const header = head
    .replace(/<hp:pos\b[^>]*\/>/, (tag) =>
      attributes(tag, {
        treatAsChar: 1,
        flowWithText: 1,
        allowOverlap: 0,
        vertRelTo: 'PARA',
        horzRelTo: 'COLUMN',
        vertAlign: 'TOP',
        horzAlign: 'LEFT',
        vertOffset: 0,
        horzOffset: 0,
      }),
    )
    .replace(/<hp:sz\b[^>]*\/>/, (tag) => attributes(tag, { width: w, height: h }))
    .replace(/<hp:outMargin\b[^>]*\/>/, (tag) => attributes(tag, { left, right, top, bottom }));
  let valid = true,
    seen = 0;
  const rowsXml = cellParagraphs(body.join(''), (cell, index) => {
    seen++;
    const entry = paragraphs[index];
    if (!entry) {
      valid = false;
      return cell;
    }
    const restored = restoreParagraph(cell, entry);
    if (restored === undefined) valid = false;
    return restored ?? cell;
  });
  if (!valid || seen + 1 !== paragraphs.length) return;
  return (
    inner.slice(0, t.start) +
    header +
    rowsXml +
    inner.slice(t.end).replace(bodyLines, '') +
    lineArray(line, undefined, compact)
  );
}

function hasInlinePicture(source: string) {
  // Look at the drawing's own position. A following table or a paragraph
  // inside a text box may have a different anchoring mode.
  return ['hp:pic', 'hp:rect'].some((tag) =>
    elementRanges(source, tag).some((element) => {
      const pos = /<hp:pos\b[^>]*>/.exec(element.inner)?.[0];
      return !!pos && /\btreatAsChar="1"/.test(pos);
    }),
  );
}
function applyPlan(
  doc: HwpDocument,
  plan: (ColumnLines | undefined)[],
  xml: string,
  header: string,
  compact: Set<number>,
) {
  const owners = elementRanges(xml, 'hp:p');
  if (owners.length !== plan.length || owners.length !== doc.getParagraphCount(0)) return;
  const insets = new Map<number, number>();
  for (const [tag] of header.matchAll(/<hh:paraPr\b[^>]*>[\s\S]*?<\/hh:paraPr>/g)) {
    const left = /<hc:left\b[^>]*>/.exec(tag)?.[0];
    if (left) insets.set(number(tag, 'id'), number(left, 'value'));
  }
  let at = 0,
    result = '',
    captured = 0;
  const count = JSON.parse(doc.getColumnDef(0));
  const n = count.columnCount ?? count.count;
  const width = columnWidth(doc, 0, n, Number(count.spacing ?? 0) / 75);
  for (let k = 0; k < owners.length; k++) {
    const p = owners[k],
      entry = plan[k];
    let restored: string | undefined;
    if (entry) {
      if (entry[0] !== n || Math.abs(entry[1] - width) > 38) return;
      const indent = insets.get(number(p.open, 'paraPrIDRef'));
      restored = entry[3]
        ? restoreGrid(p.inner, entry, compact.has(k))
        : restoreParagraph(p.inner, entry[2][0], indent, compact.has(k) && hasInlinePicture(p.inner));
      if (restored !== undefined) captured++;
    } else if (
      k > 0 &&
      !bodyLines.test(p.inner) &&
      !doc.getParagraphLength(0, k) &&
      ((/<hp:tbl\b[^>]*\btextWrap="IN_FRONT_OF_TEXT"/.test(p.inner) &&
        hasInlinePicture(owners[k + 1]?.inner ?? '')) ||
        (/<hp:pic\b[^>]*\btextWrap="BEHIND_TEXT"/.test(p.inner) && plan[k + 1]?.[3]))
    ) {
      // An overlay detached from its original inline owner must not push the
      // following picture or grid into a new column with a full empty line.
      const first = plan[k + 1]?.[2].at(-1)?.[2][0];
      if (first) restored = p.inner + lineArray([[0, Math.max(0, first[1] - 75), 75, 75, 64, 0, 0, width, 393216]]);
    }
    if (restored !== undefined) {
      result += xml.slice(at, p.start) + p.open + restored + '</hp:p>';
      at = p.end;
    }
  }
  if (!captured) return;
  return result + xml.slice(at);
}

function observe(doc: HwpDocument, hasMasters: boolean) {
  const running = new Set<string>();
  const contents = new Map<string, string>(),
    controls = new Set<string>(),
    compact = new Set<number>();
  let overflow = 0;
  for (let page = 0; page < doc.pageCount(); page++) {
    const sheet = JSON.parse(doc.getPageInfo(page));
    const ranges = new Map<number, { first: number; last: number; excess: number }>();
    const painted = nativePaintedControls(doc, page);
    const masters = hasMasters ? painted.filter(t => t.type === 'table' && t.paraIdx === 0 && !t.cellPath?.length &&
      (t.y + t.h <= sheet.marginTop + sheet.marginHeader + .2 || t.y >= sheet.footerArea.y - .2)) : [];
    const story: string[] = [];
    for (const run of nativeBodyRuns(doc, page)) {
      const key = JSON.stringify([run.secIdx, run.parentParaIdx, run.paraIdx, run.cellPath]);
      const value = run.text.replace(/\s/gu, '');
      // The reader reports repeated master-cell runs as ordinary table
      // owners. Compare the complete rendered margin per parity, so removing
      // spill pages does not count as deleting repetitions from body text.
      if (value && run.cellPath?.length && run.parentParaIdx === 0 && masters.some(t =>
          (run.cellPath![0] as {controlIndex?:number}).controlIndex === t.controlIdx &&
          run.x >= t.x - 1 && run.x <= t.x + t.w + 1 && run.y >= t.y - 1 && run.y <= t.y + t.h + 1)) {
        story.push(key, value); continue;
      }
      if (value) contents.set(key, (contents.get(key) ?? '') + value);
      if (run.parentParaIdx !== undefined || run.cellPath?.length || !value) continue;
      const col = sheet.columns?.findLastIndex((x: { x: number }) => x.x <= run.x + 1) ?? 0;
      const range = ranges.get(col) ?? { first: run.paraIdx, last: run.paraIdx, excess: 0 };
      range.first = Math.min(range.first, run.paraIdx);
      range.last = Math.max(range.last, run.paraIdx);
      range.excess = Math.max(range.excess, run.y + run.h - sheet.footerArea.y);
      ranges.set(col, range);
    }
    if (story.length) running.add(JSON.stringify([page % 2, story]));
    for (const x of painted)
      controls.add(JSON.stringify([x.secIdx, x.paraIdx, x.controlIdx, x.type, x.cellPath]));
    for (const range of ranges.values()) {
      overflow = Math.max(overflow, range.excess);
      // Reflowed inline controls can already reserve the native line's
      // spacing. Suppress a duplicate tail only on a witnessed overrun.
      if (range.excess > 2 && range.excess < 32 && range.last - range.first < 4096)
        for (let i = Math.max(0, range.first - 1); i < range.last; i++) compact.add(i);
    }
  }
  return { payload: JSON.stringify([[...contents].sort(),[...running].sort()]), controls, overflow, compact };
}

/** The paste engine does not retain per-column line caches. Its additional
 * automatic column break can consume an entire page before an authored one.
 * Only replace the rendered candidate after reading it back, checking its
 * target page count and verifying all previously painted owners. */
export function restoreColumnLines(
  Core: typeof HwpDocument,
  doc: HwpDocument,
  html: string,
  expected: number | undefined,
  format: 'hwp' | 'hwpx',
) {
  if (
    !expected ||
    !html.includes(hwpColumnLinesAttribute + '=') ||
    doc.getSectionCount() !== 1 ||
    doc.pageCount() <= expected ||
    doc.pageCount() > 256
  )
    return doc;
  let candidate: HwpDocument | undefined;
  try {
    const plan = columnLineBlocks(html, Number(JSON.parse(doc.getColumnDef(0)).spacing ?? 0));
    if (!plan.some(Boolean)) return doc;
    const files = readParts(doc),
      name = fileName(0);
    const original = strFromU8(files[name]),
      header = strFromU8(files['Contents/header.xml']);
    const hasMasters = /<hp:masterPage\b/.test(original);
    const source = observe(doc, hasMasters);
    let compact = new Set<number>();
    for (let attempt = 0; attempt < 2; attempt++) {
      const xml = applyPlan(doc, plan, original, header, compact);
      if (!xml) break;
      files[name] = strToU8(xml);
      candidate = new Core(zipSync(files, { level: 1 }));
      if (candidate.pageCount() !== expected) break;
      const readback = new Core(format === 'hwp' ? candidate.exportHwp() : candidate.exportHwpx());
      try {
        if (readback.pageCount() !== expected) break;
        const observed = observe(readback, hasMasters);
        if ([...source.controls].some((item) => !observed.controls.has(item))) break;
        if (observed.payload !== source.payload) break;
        if (observed.overflow <= 2) {
          const accepted = candidate;
          candidate = undefined;
          return accepted;
        }
        if (!observed.compact.size) break;
        compact = observed.compact;
      } finally {
        readback.free();
      }
      candidate.free();
      candidate = undefined;
    }
  } catch {
    /* A cache cannot make an otherwise valid file unsavable. */
  } finally {
    candidate?.free();
  }
  return doc;
}
