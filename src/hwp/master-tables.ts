import type { HwpDocument } from '@rhwp/core';
import { strFromU8 } from 'fflate';
import type { PageSettings } from '../types';
import { editableHeaderStories, type HeaderDefinition } from './header-stories';
import { elementRanges } from './markup-ranges';
import { entities } from './cell-content';

type Box = {
  type: string;
  x: number;
  y: number;
  w: number;
  h: number;
  zOrder: number;
  rowCount: number;
  colCount: number;
  headerFooter?: boolean;
};
type Master = HeaderDefinition & { box: Box; edge: number; hideFirst: boolean };
const warning = '바탕쪽의 일부 장식 또는 배치를 그대로 옮기지 못했습니다. 원본 보기와 비교하세요.';
const text = (s: string) => entities(s.replace(/<[^>]*>/g, '')).replace(/\s/g, '');
const attr = (s: string, key: string) => Number(new RegExp(' ' + key + '="(\\d+)"').exec(s)?.[1]);

// The isolated converter can keep a simple label editable inside its cell.
// Do not flatten multi-shape drawings or material outside that one label.
function labels(table: string) {
  for (const run of elementRanges(table, 'hp:run').reverse()) {
    const [rect, extra] = elementRanges(run.inner, 'hp:rect');
    if (
      !rect ||
      extra ||
      !rect.inner.includes('treatAsChar="1"') ||
      (run.inner.slice(0, rect.start) + run.inner.slice(rect.end)).trim()
    )
      continue;
    const ps = elementRanges(rect.inner, 'hp:p');
    if (ps.length !== 1 || /<hp:(?:pic|ctrl|tbl|rect|lineBreak)\b/.test(ps[0].inner)) continue;
    const [label, other] = elementRanges(ps[0].inner, 'hp:run');
    if (label && !other && text(label.inner)) {
      table = table.slice(0, run.start) + ps[0].inner.slice(label.start, label.end) + table.slice(run.end);
    }
  }
  return table;
}

// Zero-leading drawing hosts become real lines when a label is
// converted to editable text.
function masterParagraphs(html: string, xml: string) {
  const native = elementRanges(xml, 'hp:tc').flatMap((c) => elementRanges(c.inner, 'hp:p'));
  const paragraphs = elementRanges(html, 'p');
  if (native.length !== paragraphs.length) return html;
  for (const [i, p] of [...paragraphs.entries()].reverse()) {
    let { open, inner } = p;
    if (/line-height:0%;/.test(open) && text(inner)) {
      open = open.replace(/line-height:0(?:%|\.1px);/g, 'line-height:100%;').replace(/ data-hwp-fit-line="[^"]*"/, '');
    }
    html = html.slice(0, p.start) + open + inner + '</p>' + html.slice(p.end);
  }
  return html;
}

/** A table wholly in the paper margin can be an editable, page-positioned
 * Word header/footer. Only use an actual painted control, never the ordinal
 * of a background object (which can also be a watermark or a column rule). */
export function importMasterTables(
  doc: HwpDocument,
  files: Record<string, Uint8Array>,
  changes: Map<string, Partial<PageSettings>>,
  render: (doc: HwpDocument) => string,
  warnings: Set<string>,
) {
  if (!Object.keys(files).some((n) => /^Contents\/masterpage\d+\.xml$/.test(n))) return;
  const stories: Master[] = [];
  const seen = new Set<string>();
  const sections = new Map<number, { pages: number[]; hide: boolean; keys: string[] }>();
  for (let s = 0; s < doc.getSectionCount(); s++) {
    const bytes = files['Contents/section' + s + '.xml'];
    if (!bytes) continue;
    const xml = strFromU8(bytes);
    const keys = Array.from(xml.matchAll(/<hp:masterPage\b[^>]* idRef="(masterpage\d+)"/g), (m) => m[1]);
    if (!keys.length) continue;
    if (/<hp:pageHiding\b[^>]* hideMasterPage="1"/.test(xml)) {
      warnings.add(warning);
      continue;
    }
    sections.set(s, { pages: [], hide: /<hp:visibility\b[^>]* hideFirstMasterPage="1"/.test(xml), keys });
  }
  for (let p = 0; p < doc.pageCount(); p++) {
    const i = JSON.parse(doc.getPageInfo(p));
    sections.get(i.sectionIndex)?.pages.push(p);
  }
  for (const [section, { pages, keys, hide }] of sections) {
    const boxes = new Map<number, Box[]>();
    for (const key of keys) {
      const bytes = files['Contents/' + key + '.xml'];
      if (!bytes) continue;
      const master = strFromU8(bytes);
      const type = master.match(/<masterPage\b[^>]* type="(\w+)"/)?.[1];
      const tables = elementRanges(master, 'hp:tbl');
      if (!tables.length) continue;
      if (tables.length !== 1 || !type || !['BOTH', 'EVEN', 'ODD'].includes(type)) {
        warnings.add(warning);
        continue;
      }
      const table = tables[0],
        sz = table.inner.match(/<hp:sz\b[^>]*>/)?.[0] ?? '';
      const width = attr(sz, 'width') / 75,
        height = attr(sz, 'height') / 75;
      const pos = table.inner.match(/<hp:pos\b[^>]*>/)?.[0] ?? '';
      if (
        !pos.includes('treatAsChar="0"') ||
        !pos.includes('vertRelTo="PAPER"') ||
        !pos.includes('horzRelTo="PAPER"')
      ) {
        warnings.add(warning);
        continue;
      }
      const apply = type === 'EVEN' ? 1 : type === 'ODD' ? 2 : 0;
      const z = attr(table.open, 'zOrder');
      const slot = section + ':' + apply;
      if (seen.has(slot)) continue;
      for (const page of pages.slice(hide ? 1 : 0, 5)) {
        const info = JSON.parse(doc.getPageInfo(page));
        if (!boxes.has(page)) boxes.set(page, JSON.parse(doc.getPageControlLayout(page)).controls);
        const hits = boxes
          .get(page)!
          .filter(
            (b) =>
              b.type === 'table' &&
              !b.headerFooter &&
              b.zOrder === z &&
              b.rowCount === attr(table.open, 'rowCnt') &&
              b.colCount === attr(table.open, 'colCnt') &&
              Math.abs(b.w - width) < 0.25 &&
              Math.abs(b.h - height) <= Math.max(0.25, Math.min(2, height * 0.07)),
          );
        if (hits.length !== 1) continue;
        const box = hits[0];
        if (
          box.x < 0 ||
          box.x + box.w > info.width + 0.2 ||
          box.w < (info.bodyRight - info.bodyLeft) * 0.8 ||
          box.w > info.bodyRight - info.bodyLeft + 0.25 ||
          box.y < 0 ||
          box.y + box.h > info.height + 0.2 ||
          Math.max(box.x, box.y) > 5000
        )
          continue;
        const kind =
          box.y + box.h <= info.marginTop + info.marginHeader + 0.15
            ? 'header'
            : box.y >= info.height - info.marginBottom - info.marginFooter - 0.15
              ? 'footer'
              : undefined;
        if (!kind) continue;
        const edge = kind === 'header' ? box.y : info.height - box.y - box.h;
        const heading = changes.get(section + ':0');
        const original = heading?.[(kind + 'Html') as 'headerHtml'] ?? '';
        if (heading?.[kind]?.trim() || text(original) || /<(?:img|table)\b|data-page-number/.test(original)) continue;
        if (/<hp:(?:rect|polygon|line|ellipse)\b/.test(master)) warnings.add(warning);
        const content = labels(master.slice(table.start, table.end))
          .replace(
            pos,
            '<hp:pos treatAsChar="1" affectLSpacing="0" flowWithText="1" allowOverlap="0" holdAnchorAndSO="0" vertRelTo="PARA" horzRelTo="PARA" vertAlign="TOP" horzAlign="LEFT" vertOffset="0" horzOffset="0"/>',
          )
          .replace(/<hp:outMargin\b[^>]*\/>/, '<hp:outMargin left="0" right="0" top="0" bottom="0"/>');
        const xml =
          '<hp:subList><hp:p id="0" paraPrIDRef="0" styleIDRef="0" pageBreak="0" columnBreak="0" merged="0"><hp:run charPrIDRef="0">' +
          content +
          '</hp:run></hp:p></hp:subList>';
        seen.add(slot);
        stories.push({ section, para: 0, kind, apply, box, edge, xml, hideFirst: hide });
        break;
      }
      if (!seen.has(slot)) warnings.add(warning);
    }
  }
  if (!stories.length) return;
  const html = editableHeaderStories(doc, stories, render);
  for (const story of stories.sort((a, b) => a.apply - b.apply)) {
    const { section, kind, box, apply, edge, hideFirst } = story;
    const contents = html.get(story) ?? '';
    const grids = elementRanges(contents, 'table');
    const count = (s: string, r: RegExp) => (s.match(r) ?? []).length;
    if (
      grids.length !== 1 ||
      count(contents, /<t[dh]\b/g) !== count(story.xml, /<hp:tc\b/g) ||
      count(contents, /<img\b/g) !== count(story.xml, /<hp:pic\b/g) ||
      count(contents, /data-page-number=/g) !== count(story.xml, /<hp:autoNum\b/g) ||
      text(contents.replace(/<span data-page-number="[^"]*">\d+<\/span>/g, '')) !== text(story.xml)
    ) {
      warnings.add(warning);
      continue;
    }
    const grid = grids[0];
    const center =
      Math.abs((JSON.parse(doc.getPageInfo(sections.get(section)!.pages[0])).width - box.w) / 2 - box.x) < 4;
    const value = masterParagraphs(contents.slice(grid.start, grid.end), story.xml)
      .replace(
        '<table',
        '<table data-table-anchor="' + JSON.stringify({ x: box.x, y: box.y, bottom: 0 }).replace(/"/g, '&quot;') + '"',
      )
      .replace('style="', 'style="' + (center ? 'margin-left:auto;margin-right:auto;' : ''));
    const key = section + ':0',
      patch = changes.get(key) ?? {};
    patch[kind === 'header' ? 'headerDistance' : 'footerDistance'] = Math.round(((edge * 25.4) / 96) * 1000) / 1000;
    if (apply) patch.differentOddEven = true;
    if (apply !== 1) {
      patch[kind] = text(story.xml);
      patch[kind === 'header' ? 'headerHtml' : 'footerHtml'] = value;
    }
    if (apply !== 2) {
      patch[kind === 'header' ? 'evenHeader' : 'evenFooter'] = text(story.xml);
      patch[kind === 'header' ? 'evenHeaderHtml' : 'evenFooterHtml'] = value;
    }
    if (hideFirst) patch.differentFirstPage = true;
    if (hideFirst || patch.differentFirstPage) {
      if ((hideFirst && kind === 'header') || (!hideFirst && kind === 'footer')) {
        patch.firstFooter ??= patch.footer;
        patch.firstFooterHtml ??= patch.footerHtml;
      } else {
        patch.firstHeader ??= patch.header;
        patch.firstHeaderHtml ??= patch.headerHtml;
      }
    }
    changes.set(key, patch);
  }
}
