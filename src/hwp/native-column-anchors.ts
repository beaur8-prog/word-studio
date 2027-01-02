import type { HwpDocument } from '@rhwp/core';
import { strFromU8, strToU8, zipSync } from 'fflate';
import { nativeBodyRuns, nativePaintedControls } from './export-binary-pages';
import { elementRanges } from './markup-ranges';
import {
  attributes,
  bodyLines,
  columnLineBlocks,
  lineArray,
  paragraphText,
  readParts,
  restoreParagraph,
} from './native-column-lines';
import { binaryProfile, paper } from './native-flow-grid';
import { anchorKey, type ColumnAnchor, type Frame } from './print-column-anchors';

type Owner = ReturnType<typeof elementRanges>[number];
const units = (px: number) => Math.round(px * 75);
const number = (tag: string, name: string) => Number(new RegExp('\\b' + name + '="(\\d+)"').exec(tag)?.[1]);
const visible = (text: string) => text.replace(/[\s\ufffc]/gu, '');
const sameFrame = (a: Frame, b: Frame, tolerance = 2) =>
  Math.abs(a.x - b.x) <= tolerance &&
  Math.abs(a.y - b.y) <= tolerance &&
  Math.abs(a.w - b.w) <= tolerance &&
  Math.abs(a.h - b.h) <= tolerance;

function singleLine(width: number, height: number) {
  return lineArray([[0, 0, height, height, Math.round(height * 0.85), 0, 0, width, 393216]]);
}

// Match complete ranges at one nesting depth only. A nested grid's cellSz
// belongs to that grid, never to the surrounding merged cell.
function rewrite(xml: string, name: string, transform: (node: Owner, index: number) => string | undefined) {
  let at = 0,
    out = '';
  for (const [index, item] of elementRanges(xml, name).entries()) {
    const value = transform(item, index);
    if (value === undefined) return;
    out += xml.slice(at, item.start) + item.open + value + '</' + name + '>';
    at = item.end;
  }
  return out + xml.slice(at);
}

function titleCells(xml: string, rows: NonNullable<ColumnAnchor['title']>) {
  if (elementRanges(xml, 'hp:tr').length !== rows.length) return;
  return rewrite(xml, 'hp:tr', (row, i) => {
    if (elementRanges(row.inner, 'hp:tc').length !== rows[i].length) return;
    return rewrite(row.inner, 'hp:tc', ({ inner }, j) => {
      const cell = rows[i][j];
      const span = [...inner.matchAll(/<hp:cellSpan\b[^>]*>/g)].at(-1)?.[0] ?? '';
      const size = inner.lastIndexOf('<hp:cellSz ');
      if (size < 0 || number(span, 'rowSpan') !== cell.rows || number(span, 'colSpan') !== cell.cols) return;
      const width = units(cell.width);
      let body = inner.slice(0, size);
      const tail = inner.slice(size).replace(/^<hp:cellSz\b[^>]*>/, (tag) => attributes(tag, { width }));
      const paras = elementRanges(body, 'hp:p');
      if (cell.pair) {
        // Two Word cell frames share a baseline. Paste makes two block
        // paragraphs after a spacer. Put the two editable tables back on
        // the SAME native line with the existing spaces between them.
        if (
          paras.length !== 3 ||
          paragraphText(paras[0].inner).trim() ||
          /<hp:(?!run\b|t\b|fwSpace\b|nbSpace\b|lineseg(?:array)?\b)/.test(paras[0].inner)
        )
          return;
        const [spacer, a, b] = paras;
        for (const p of [a, b]) {
          const items = elementRanges(p.inner, 'hp:tbl');
          if (items.length !== 1 || !/\btreatAsChar="1"/.test(items[0].inner.split('<hp:tr', 1)[0])) return;
          const other = p.inner.slice(0, items[0].start) + p.inner.slice(items[0].end);
          if (other.replace(bodyLines, '').replace(/<\/?hp:run\b[^>]*>/g, '')) return;
        }
        const height = units(Math.max(...cell.pair.map((t) => t.h)));
        body =
          body.slice(0, spacer.start) +
          spacer.open +
          [a, spacer, b].map((p) => p.inner.replace(bodyLines, '')).join('') +
          singleLine(width, height) +
          '</hp:p>' +
          body.slice(b.end);
      } else if (
        cell.empty &&
        paras.length === 1 &&
        !paragraphText(body).trim() &&
        !/<hp:(?:pic|tbl|ctrl|rect)\b/.test(body)
      ) {
        const p = paras[0];
        body =
          body.slice(0, p.start) +
          p.open +
          p.inner.replace(bodyLines, '') +
          singleLine(width, units(cell.empty)) +
          '</hp:p>' +
          body.slice(p.end);
      }
      return body + tail;
    });
  });
}

function place(inner: string, anchor: ColumnAnchor) {
  const tables = elementRanges(inner, 'hp:tbl');
  if (tables.length !== 1) return;
  const t = tables[0];
  const label = anchor.label;
  if (!t.open.includes('textWrap="TOP_AND_BOTTOM"') || anchorKey(paragraphText(t.inner)) !== anchor.key) return;
  const prefix = /^<hp:sz\b[^>]*\/><hp:pos\b[^>]*\/><hp:outMargin\b[^>]*\/>/.exec(t.inner)?.[0];
  if (
    !prefix?.includes('treatAsChar="1"') ||
    Math.abs(number(prefix, 'width') / 75 - anchor.w) > Math.max(2, anchor.w * 0.08)
  )
    return;
  const tag = label ? attributes(t.open, { textWrap: 'SQUARE', textFlow: 'RIGHT_ONLY' }) : t.open;
  const pos = label ? { vertRelTo: 'PARA', horzRelTo: 'COLUMN' } : { vertRelTo: 'PAPER', horzRelTo: 'PAPER' };
  const changed = prefix
    .replace(/<hp:sz\b[^>]*>/, (t) => attributes(t, { width: units(anchor.w) }))
    .replace(/<hp:pos\b[^>]*>/, (t) =>
      attributes(t, {
        ...pos,
        treatAsChar: 0,
        flowWithText: 1,
        allowOverlap: 0,
        vertOffset: units(label?.y ?? anchor.y),
        horzOffset: units(label?.x ?? anchor.x),
      }),
    )
    .replace(/<hp:outMargin\b[^>]*>/, (t) =>
      attributes(t, { left: 0, right: units(label?.right ?? 0), top: 0, bottom: units(anchor.bottom) }),
    );
  const rest = t.inner.slice(prefix.length);
  const body = anchor.title ? titleCells(rest, anchor.title) : rest;
  if (!body) return;
  return inner.slice(0, t.start) + tag + changed + body + '</hp:tbl>' + inner.slice(t.end);
}

// Moving a table out of flow can eliminate a second painting of a line
// that straddled two columns. Compare the result to the actual editable
// paragraphs, not to a possibly duplicated string from the old painter.
function inspect(doc: HwpDocument) {
  const flow: string[][] = [],
    ink = new Map<string, string>(),
    cells = new Map<string, string>();
  const controls: string[] = [],
    over = new Set<string>();
  let exact = true;
  for (let page = 0; page < doc.pageCount(); page++) {
    const info = JSON.parse(doc.getPageInfo(page));
    for (const r of nativeBodyRuns(doc, page)) {
      const text = visible(r.text);
      if (!text) continue;
      if (r.parentParaIdx !== undefined || r.cellPath?.length) {
        const key = JSON.stringify([r.secIdx, r.parentParaIdx, r.cellPath, r.paraIdx]);
        cells.set(key, (cells.get(key) ?? '') + text);
      } else {
        const key = r.secIdx + '/' + r.paraIdx;
        ink.set(key, (ink.get(key) ?? '') + text);
        if (r.y + r.h > info.footerArea.y + 2) over.add(key);
      }
    }
    for (const item of nativePaintedControls(doc, page)) controls.push(item.type);
  }
  for (let s = 0; s < doc.getSectionCount(); s++) {
    const paragraphs: string[] = [];
    const n = doc.getParagraphCount(s);
    for (let p = 0; p < n; p++) {
      const text = doc.getTextRange(s, p, 0, 0xffffffff);
      if (text.trim()) paragraphs.push(text);
      const key = s + '/' + p;
      if (visible(text) !== (ink.get(key) ?? '')) exact = false;
      ink.delete(key);
    }
    flow.push(paragraphs);
  }
  return {
    body: JSON.stringify(flow),
    exact: exact && !ink.size,
    over,
    items: [...controls.map((t) => '#' + t), ...[...cells.values()].map((t) => '=' + t)],
  };
}
function contains(items: string[], required: string[]) {
  const counts = new Map<string, number>();
  for (const k of items) counts.set(k, (counts.get(k) ?? 0) + 1);
  for (const k of required) {
    const n = counts.get(k);
    if (!n) return false;
    counts.set(k, n - 1);
  }
  return true;
}

/** Restore mixed paper and column anchors only with exact live ownership,
 * measured frames, page count and complete text after serialization. */
export function restoreColumnAnchors(
  Core: typeof HwpDocument,
  doc: HwpDocument,
  html: string,
  anchors: readonly ColumnAnchor[] | undefined,
  pages: number,
  format: 'hwpx' | 'hwp',
) {
  if (
    !anchors?.length ||
    !pages ||
    pages > 256 ||
    doc.pageCount() < pages ||
    doc.pageCount() > 320 ||
    !html.includes('data-hwp-column-lines=')
  )
    return doc;
  let candidate: HwpDocument | undefined;
  try {
    const sections = html.split(/(?=<div [^>]*\bdata-section-page=)/);
    if (sections.length !== doc.getSectionCount() || sections.length > 64) return doc;
    const files = readParts(doc);
    const before = inspect(doc);
    const applied = new Set<ColumnAnchor>();
    for (const [s, section] of sections.entries()) {
      if (!section.includes('data-column-count="2"')) continue;
      const key = 'Contents/section' + s + '.xml';
      const xml = strFromU8(files[key]);
      const owners = elementRanges(xml, 'hp:p');
      if (owners.length !== doc.getParagraphCount(s)) return doc;
      const title = !s && anchors.find((a) => a.title);
      let gap = Number(JSON.parse(doc.getColumnDef(s)).spacing);
      const [width] = paper(doc, s);
      if (title) {
        const col = /<hp:ctrl><hp:colPr\b[^>]*\/><\/hp:ctrl>/;
        const next = owners[1] && col.exec(owners[1].inner)?.[0];
        if (
          !next?.includes('colCount="2"') ||
          !col.exec(owners[0].inner)?.[0].includes('colCount="1"') ||
          Math.abs(title.w - width / 75) > 3
        )
          return doc;
        const header = place(owners[0].inner, title);
        if (!header) return doc;
        // The first table is now on the paper and no longer a one-column
        // section. The first body line can use the real two-column origin.
        owners[0].inner = header.replace(col, () => next);
        owners[1].inner = owners[1].inner.replace(col, '');
        gap = number(next, 'sameGap');
        applied.add(title);
      }
      const plan = columnLineBlocks(section, gap);
      if (plan.length !== owners.length) return doc;
      let at = 0,
        edited = '';
      for (let i = 0; i < owners.length; i++) {
        let p = owners[i],
          start = p.start;
        const next = owners[i + 1];
        if (
          p.inner.includes('<hp:tbl ') &&
          next &&
          !p.inner.includes('<hp:secPr') &&
          !/<hp:(?:ctrl|tbl|pic|rect)\b/.test(next.inner) &&
          !/ (?:column|page)Break="1"/.test(next.open)
        ) {
          const matches = anchors.filter(
            (a) =>
              a.label &&
              !applied.has(a) &&
              a.label.next === anchorKey(paragraphText(next.inner)) &&
              a.key === anchorKey(paragraphText(p.inner)),
          );
          if (matches.length === 1 && !doc.getParagraphLength(s, i)) {
            const label = matches[0],
              table = place(p.inner, label);
            if (!table) return doc;
            p = { ...next, inner: table.replace(bodyLines, '') + next.inner.replace(bodyLines, '') };
            applied.add(label);
            i++;
          }
        } else if (
          ((title && i > 0) || before.over.has(s + '/' + i)) &&
          !/<hp:(?:ctrl|tbl|secPr|fieldBegin)\b/.test(p.inner)
        ) {
          const row = plan[i];
          if (row && row[0] === 2 && Math.abs((width - gap) / 2 - row[1]) <= 38 && !row[3])
            p.inner = restoreParagraph(p.inner, row[2][0]) ?? p.inner;
        }
        edited += xml.slice(at, start) + p.open + p.inner + '</hp:p>';
        at = p.end;
      }
      files[key] = strToU8(edited + xml.slice(at));
    }
    if (applied.size !== anchors.length) return doc;
    candidate = new Core(zipSync(files, { level: 1 }));
    const verify = (actual: HwpDocument) => {
      if (actual.pageCount() !== pages || actual.getSectionCount() !== sections.length) return false;
      const after = inspect(actual);
      if (!after.exact || after.over.size || after.body !== before.body || !contains(after.items, before.items))
        return false;
      for (const a of applied) {
        const tables = nativePaintedControls(actual, a.page).filter((t) => t.type === 'table');
        // A column label is relative to the following text line. Its
        // origin also includes the independently rounded line leading.
        if (!tables.some((t) => sameFrame(t, a, a.label ? 2.5 : 2))) return false;
        if (a.title)
          for (const cell of a.title.flat())
            for (const frame of cell.pair ?? []) if (!tables.some((t) => sameFrame(t, frame, 5))) return false;
      }
      return true;
    };
    const bytes = format === 'hwp' ? candidate.exportHwp() : candidate.exportHwpx();
    const readback = new Core(bytes);
    try {
      if (!verify(readback)) return format === 'hwp' ? (binaryProfile(Core, bytes, verify) ?? doc) : doc;
      const result = candidate;
      candidate = undefined;
      return result;
    } finally {
      readback.free();
    }
  } catch {
    return doc;
  } finally {
    candidate?.free();
  }
}
