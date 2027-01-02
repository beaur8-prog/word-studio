import type { HwpDocument } from '@rhwp/core';
import { strFromU8, strToU8, zipSync, unzipSync } from 'fflate';
import { parseHwpxSection, type HwpLayoutMetadata } from './layout-metadata';
import { elementRanges } from './markup-ranges';
import { entities } from './cell-content';
import documentLimits from '../../electron/document-limits.json' with { type: 'json' };

export type HeaderDefinition = { section: number; para: number; kind: 'header' | 'footer'; apply: number; xml: string };

// The selection engine can add a space before or after an automatic
// field. It would become real text on every save. Within tables pair
// paragraphs per cell, never by the table's owning paragraph.
function cleanFieldPlaceholders(html: string, xml: string) {
  if (!xml.includes('<hp:autoNum') || !html.includes('data-page-number=')) return html;
  const tables = elementRanges(html, 'table');
  if (tables.length) {
    if (tables.length !== 1 || /<table\b/.test(tables[0].inner) || (xml.match(/<hp:tbl\b/g) ?? []).length !== 1) return html;
    const cells = [...elementRanges(html, 'td'), ...elementRanges(html, 'th')].sort((a,b) => a.start - b.start);
    const native = elementRanges(xml, 'hp:tc');
    if (cells.length !== native.length) return html;
    for (const [i, cell] of [...cells.entries()].reverse()) {
      const next = cleanFieldPlaceholders(cell.inner, native[i].inner);
      if (next !== cell.inner) html = html.slice(0, cell.start + cell.open.length) + next +
        html.slice(cell.start + cell.open.length + cell.inner.length);
    }
    return html;
  }
  const source = elementRanges(xml, 'hp:p'), output = elementRanges(html, 'p');
  if (source.length !== output.length) return html;
  for (const [index, p] of [...output.entries()].reverse()) {
    const native = source[index].inner;
    if ((native.match(/<hp:autoNum\b/g) ?? []).length !== 1 ||
        !/<hp:autoNum\b[^>]*\bnumType="(?:PAGE|TOTAL_PAGE)"/.test(native) ||
        /<hp:t(?:\s[^>]*)?>(?!<\/hp:t>)|<hp:(?:pic|tab|lineBreak|fieldBegin|tbl|fwSpace|nbSpace)\b/.test(native)) continue;
    const field = /<span data-page-number="(?:PAGE|NUMPAGES)">\d+<\/span>/.exec(p.inner);
    if (!field || p.inner.replace(field[0], '').replace(/<span(?: style="[^"]*")?>|<\/span>/g, '').trim()) continue;
    html = html.slice(0, p.start) + p.open + field[0] + '</p>' + html.slice(p.end);
  }
  return html;
}

/** Text, tables, inline pictures and fields can stay editable. Arbitrary drawing
 * controls retain the existing isolated drawing-layer rendering path. */
export function editableHeaderStories(doc: HwpDocument, definitions: HeaderDefinition[], render: (doc: HwpDocument) => string) {
  const plain = definitions.filter(d => !/<hp:(?:rect|line|ellipse|polygon|container|equation|ole|footNote|endNote)\b/.test(d.xml));
  const result = new Map<HeaderDefinition, string>();
  if (!plain.length) return result;
  const prefix = `WORDSTUDIO-HEADER-${crypto.randomUUID()}-`;
  const marker = (text: string) => `<hp:p id="0" paraPrIDRef="0" styleIDRef="0" pageBreak="0" columnBreak="0" merged="0"><hp:run charPrIDRef="0"><hp:t>${text}</hp:t></hp:run></hp:p>`;
  let size = 0;
  const copy = unzipSync(doc.exportHwpx(), { filter: file => {
    if ((size += file.originalSize) > documentLimits.documentInflatedBytes) throw Error('한글 머리말 변환 데이터가 너무 큽니다.');
    return true;
  } });
  for (const name of Object.keys(copy).filter(n => /^Contents\/section\d+\.xml$/.test(n))) {
    const xml = strFromU8(copy[name]);
    const body = name === 'Contents/section0.xml' ? plain.map((definition, i) => {
      const story = definition.xml.match(/<hp:subList\b[^>]*>([\s\S]*)<\/hp:subList>/)?.[1];
      if (!story) throw Error('머리말·꼬리말의 본문을 찾지 못했습니다.');
      return marker(`${prefix}${i}-START`) + story + marker(`${prefix}${i}-END`);
    }).join('') : marker('');
    copy[name] = strToU8(xml.replace(/(<hs:sec\b[^>]*>)[\s\S]*?(<\/hs:sec>)/, '$1' + body + '$2'));
  }
  const Core = doc.constructor as typeof HwpDocument, isolated = new Core(zipSync(copy, { level: 1 }));
  try {
    const html = render(isolated); let active = -1, from = 0;
    for (const p of elementRanges(html, 'p')) {
      const text = entities(p.inner.replace(/<[^>]*>/g, '')).trim();
      const start = plain.findIndex((_, i) => text === `${prefix}${i}-START`);
      if (start >= 0) { active = start; from = p.end; }
      else if (active >= 0 && text === `${prefix}${active}-END`) {
        const definition = plain[active];
        let content = html.slice(from, p.start).trim();
        content = cleanFieldPlaceholders(content, definition.xml);
        const tables = elementRanges(content, 'table');
        // Native tables used as inline header/footer content inherit their
        // owning paragraph's alignment. A block TABLE needs explicit margins.
        if (tables.length === 1 && !entities((content.slice(0, tables[0].start) + content.slice(tables[0].end)).replace(/<[^>]*>/g, '')).trim()) {
          // A standalone inline table ends the story. The line leading
          // added between body objects has no following line here. Keep
          // the native outer margin, without enlarging every body inset.
          const { open, start, end } = tables[0];
          if (start === 0 && end === content.length && open.includes('data-hwp-inline-table-top=')) {
            const gaps = [...open.matchAll(/margin-bottom:([\d.]+)px;/g)];
            if (gaps.length === 2 && Number(gaps[1][1]) > Number(gaps[0][1])) {
              content = content.slice(0, gaps[1].index) + content.slice(gaps[1].index! + gaps[1][0].length);
            }
          }
          const id = definition.xml.match(/<hp:p\b[^>]*paraPrIDRef="(\d+)"/)?.[1];
          const info = strFromU8(copy['Contents/header.xml']);
          const props = info.match(new RegExp(`<hh:paraPr\\b[^>]*\\bid="${id}"[^>]*>[\\s\\S]*?<\\/hh:paraPr>`))?.[0];
          const align = props?.match(/<hh:align\b[^>]*horizontal="([^"]+)"/)?.[1];
          if (align === 'CENTER' || align === 'RIGHT') content = content.replace(/<table\b([^>]*?)style="/, `<table$1style="margin-left:auto;margin-right:${align === 'CENTER' ? 'auto' : '0'};`);
        }
        result.set(definition, content); active = -1;
      }
    }
    if (result.size !== plain.length) throw Error('일부 머리말·꼬리말 본문을 변환하지 못했습니다.');
    return result;
  } finally { isolated.free(); }
}

/** Word reserves a small gap above page numbers. Fit a single native
 * footer inside the actual footer band when HWP has used its outer
 * margin for the trailing leading. Keep the field and font editable. */
export function fitPageNumberFooter(html: string, xml: string, available: number) {
  const trimmed = html.replace(/<p\b(?![^>]*\b(?:id|data-docx-bookmark|data-note-reference)=)[^>]*><\/p>\s*$/i, '');
  if (trimmed === html || !/^\s*<p\b/.test(trimmed) || (trimmed.match(/<p\b/g) ?? []).length !== 1 ||
      (trimmed.match(/data-page-number="PAGE"/g) ?? []).length !== 1 ||
      /[^\s\d\/\-–—.()]/.test(trimmed.replace(/<[^>]+>/g, '')) ||
      /<(?:table|img|br|svg|sup|sub)\b|data-(?:note-reference|docx-tab)/.test(trimmed)) return trimmed;
  const lines = xml.match(/<hp:lineseg\b[^>]*>/g);
  if (lines?.length !== 2) return trimmed;
  const value = (line: string, name: string) => Number(line.match(new RegExp(`\\s${name}="(\\d+)"`))?.[1]) / 75;
  const height = value(lines[0], 'textheight'), pitch = height + value(lines[0], 'spacing');
  const fit = Math.floor((available - 2.1) * 15) / 15;
  if (!(value(lines[0], 'vertpos') === 0 && Math.abs(value(lines[1], 'vertpos') - pitch) < .1 &&
        fit >= height + 1 && fit < pitch && pitch - fit <= pitch * .2)) return trimmed;
  return trimmed.replace(/^\s*<p\b[^>]*>/, tag => tag.replace(/line-height:([\d.]+)px/g,
    (css, amount) => Math.abs(Number(amount) - pitch) < .1 ? 'line-height:' + fit + 'px' : css));
}

/** The reader's plain header text joins paragraphs with LF. Seed the first
 * page with the same rich story used at its control when those LFs describe
 * real empty paragraphs and the native first page displays that story. */
export function initialBlankHeaderStory(doc: HwpDocument, definitions: HeaderDefinition[], stories: Map<HeaderDefinition, string>, text: string,
  nativeLayer: () => boolean): string | undefined {
  if (!/^\n+$/.test(text)) return;
  const both = definitions.filter(definition => definition.section === 0 && definition.kind === 'header' && definition.apply === 0);
  if (both.length !== 1) return;
  const html = stories.get(both[0]);
  if (!html || /<(?:br|img|svg|table)\b|data-(?:page-number|note-reference|docx-tab)/i.test(html) ||
      entities(html.replace(/<[^>]*>/g, '')).trim()) return;
  try {
    const header = JSON.parse(doc.getHeaderFooter(0, true, 0));
    if (!header.exists || header.text !== text || header.paraIndex !== both[0].para ||
        header.paraCount !== text.length + 1 || elementRanges(html, 'p').length !== header.paraCount) return;
    for (let index = 0; index < header.paraCount; index++) {
      const paragraph = JSON.parse(doc.getHeaderFooterParaInfo(0, true, 0, index));
      if (!paragraph.ok || paragraph.charCount !== 0) return;
    }
    const target = JSON.parse(doc.getHeaderFooterEditTarget(0, true));
    if (target.ok && target.sectionIndex === 0 && target.applyTo === 0 && nativeLayer()) return html;
  } catch {
    // Page preview data is corroboration of the source story, not a requirement for import.
  }
}

export function headerDefinitions(files: Record<string, Uint8Array>): HeaderDefinition[] {
  const result: HeaderDefinition[] = [];
  for (const [name, bytes] of Object.entries(files)) {
    const match = name.match(/^Contents\/section(\d+)\.xml$/); if (!match) continue;
    const section = Number(match[1]), xml = strFromU8(bytes);
    let depth = 0, para = -1, start = -1, kind: 'header' | 'footer' = 'header', apply = 0;
    for (const token of xml.matchAll(/<!--[\s\S]*?-->|<!\[CDATA\[[\s\S]*?\]\]>|<\/?(?:[\w.-]+:)?(?:p|header|footer)\b[^>]*>/g)) {
      const tag = token[0]; if (tag.startsWith('<!')) continue;
      if (/^<\/(?:[\w.-]+:)?p\b/.test(tag)) depth--;
      else if (/^<(?:[\w.-]+:)?p\b/.test(tag)) { if (depth++ === 0) para++; if (tag.endsWith('/>')) depth--; }
      else if (/^<\//.test(tag)) {
        if (start >= 0) result.push({ section, para, kind, apply, xml: xml.slice(start, token.index! + tag.length) });
        start = -1;
      } else {
        start = token.index!; kind = /:footer\b/.test(tag) ? 'footer' : 'header';
        const type = tag.match(/applyPageType="([^"]+)"/)?.[1]; apply = type === 'EVEN' ? 1 : type === 'ODD' ? 2 : 0;
      }
    }
  }
  return result;
}

/** Match a story by its owning source paragraph and parity. Header control
 * indices may collide with body tables or controls nested inside cells. */
export function headerPreviewPage(doc: HwpDocument, definition: HeaderDefinition): number | undefined {
  for (let page = 0; page < doc.pageCount(); page++) {
    // Odd and even definitions can belong to the same paragraph. Its
    // painted header follows the HWP folio, including page-number restarts.
    if (definition.apply) {
      const folio = JSON.parse(doc.getPageInfo(page)).pageNumber;
      if (folio % 2 !== (definition.apply === 1 ? 0 : 1)) continue;
    }
    const controls = JSON.parse(doc.getPageControlLayout(page)).controls ?? [];
    if (controls.some((c: any) => c.secIdx === definition.section && c.headerFooter?.kind === definition.kind && c.headerFooter.outerParaIdx === definition.para)) return page;
  }
}

export function headerLayer(root: any, kind: string): any | undefined {
  if (root?.groupKind?.kind === kind) return root;
  for (const child of root?.children ?? []) { const match = headerLayer(child, kind); if (match) return match; }
  return root?.child ? headerLayer(root.child, kind) : undefined;
}

function pageNumberHtml(family: string) {
  const font = 'font-family:' + family + ';font-size:10pt;color:#000000';
  return `<p style="${font};text-align:center;line-height:10pt;margin:0"><span style="${font}">- </span><span data-page-number="PAGE" style="${font}">1</span><span style="${font}"> -</span></p>`;
}

/** A section-start pageNum control paints outside the body, even when the
 * source has no footer story. Match the ordinary decimal source and its
 * first native page before representing it as a live footer field. */
export function initialPageNumberStory(doc: HwpDocument, controls: readonly { list: number; para: number; ctrlId: string }[],
    files: Record<string, Uint8Array>, nativeLayer: () => any): string | undefined {
  const positions = controls.filter(c => c.ctrlId === 'pgnp');
  if (positions.length !== 1 || positions[0].list !== 0 || positions[0].para !== 0 || doc.getSectionCount() !== 1 ||
      controls.some(c => ['foot', 'pghd', 'pgct'].includes(c.ctrlId))) return;
  const section = files['Contents/section0.xml'], header = files['Contents/header.xml'];
  if (!section || !header) return;
  const xml = strFromU8(section);
  const attribute = (tag: string, name: string) => tag.match(new RegExp(`\\s${name}="([^"]*)"`))?.[1];
  const number = [...xml.matchAll(/<hp:pageNum\b[^>]*>/g)].map(match => match[0]);
  const start = xml.match(/<hp:startNum\b[^>]*>/)?.[0] ?? '';
  const visibility = xml.match(/<hp:visibility\b[^>]*>/)?.[0] ?? '';
  const initial = strFromU8(header).match(/<hh:beginNum\b[^>]*>/)?.[0] ?? '';
  if (number.length !== 1 || attribute(number[0], 'pos') !== 'BOTTOM_CENTER' ||
      attribute(number[0], 'formatType') !== 'DIGIT' || attribute(number[0], 'sideChar') !== '-' ||
      attribute(initial, 'page') !== '1' || !['0', '1'].includes(attribute(start, 'page') ?? '') ||
      attribute(start, 'pageStartsOn') !== 'BOTH' || attribute(visibility, 'hideFirstPageNum') !== '0' ||
      attribute(visibility, 'hideFirstFooter') !== '0' || /<hp:(?:footer|pageHiding)\b/.test(xml) ||
      /<hp:(?:newNum|autoNum)\b[^>]*\bnumType="PAGE"/.test(xml)) return;
  try {
    const footer = nativeLayer();
    const operations: any[] = [];
    const visit = (node: any) => {
      operations.push(...(node.ops ?? []));
      node.children?.forEach(visit);
      if (node.child) visit(node.child);
    };
    if (!footer) return;
    visit(footer);
    const run = operations[0], style = run?.paintStyle ?? run?.style;
    if (operations.length !== 1 || run.type !== 'textRun' || (run.displayText ?? run.text) !== '- 1 -' ||
        style?.fontFamily !== '함초롬돋움' || !Number.isFinite(style.fontSize) || Math.abs(style.fontSize - 40 / 3) > .01 ||
        style.color !== '#000000' || style.bold || style.italic || !Number.isFinite(run.bbox?.height) ||
        Math.abs(run.bbox.height - style.fontSize) > .01) return;
    return pageNumberHtml('함초롬돋움');
  } catch {
    // The native footer is corroboration; the rest of the conversion can proceed without it.
  }
}

// A hidden cover can have its own unrelated starting number. Only use
// a single Word PAGE field if the following pages all show the same
// centred, consecutively numbered footer and no other footer content.
export function pageNumberAfterCover(doc: HwpDocument, controls: readonly { list: number; para: number; ctrlId: string }[]) {
  const positions = controls.filter(c => c.ctrlId === 'pgnp');
  if (positions.length !== 1 || positions[0].list || positions[0].para || doc.getSectionCount() !== 1 ||
      controls.some(c => ['foot', 'pgct'].includes(c.ctrlId))) return;
  const count = doc.pageCount();
  if (count < 3) return;
  try {
    // A hiding control belongs to the physical sheet containing its
    // paragraph. It is often anchored near the bottom of the cover.
    if (!controls.some(c => {
      if (c.ctrlId !== 'pghd' || c.list || !Number.isInteger(c.para) || c.para < 0) return false;
      if (c.para === 0) return true;
      const owner = JSON.parse(doc.getPageOfPosition(0, c.para));
      return owner.ok && owner.page === 0;
    })) return;
    let family = '';
    for (let index = 0; index < count; index++) {
      const page = JSON.parse(doc.getPageInfo(index));
      const area = page.footerArea;
      if (!area || !Number.isFinite(area.y) || index && page.pageNumber !== index) return;
      const runs = JSON.parse(doc.getPageTextLayout(index)).runs.filter((run: any) =>
        run.y >= area.y - .2 && run.text?.trim());
      if (!index) {
        if (runs.length) return;
        continue;
      }
      const run = runs[0];
      if (runs.length !== 1 || run.text !== '- ' + index + ' -' || run.paraIdx != null ||
          run.bold || run.italic || run.underline || run.strikethrough || run.textColor !== '#000000' ||
          ![run.x, run.w, run.y, run.h, run.fontSize, area.x, area.width, area.height].every(Number.isFinite) ||
          Math.abs(run.x + run.w / 2 - area.x - area.width / 2) > .2 || run.y + run.h > area.y + area.height ||
          Math.abs(run.fontSize - 40 / 3) > .1 || typeof run.fontFamily !== 'string' ||
          !/^[가-힣A-Za-z][가-힣A-Za-z0-9 ]{0,39}$/.test(run.fontFamily) ||
          family && run.fontFamily !== family) return;
      family = run.fontFamily;
    }
    return pageNumberHtml(family);
  } catch { return; }
}

/** A printed page restart can become a DOCX section at an existing page
 * boundary. Corroborate the authored control against the reader's own folio. */
export function sourcePageNumberRestarts(doc: HwpDocument, controls: { list: number; para: number; ctrlId: string }[],
  files: Record<string, Uint8Array>, metadata?: HwpLayoutMetadata) {
  const owners = controls.filter(c => c.list === 0 && c.ctrlId === 'nwno').map(c => c.para);
  const starts = new Map<string, number>();
  if (!owners.length) return starts;
  let first = 0;
  for (let section = 0; section < doc.getSectionCount(); section++) {
    const count = doc.getParagraphCount(section);
    const local = owners.filter(p => p >= first && p < first + count).map(p => p - first);
    first += count;
    const xml = files[`Contents/section${section}.xml`];
    if (!local.length || !xml) continue;
    let stored: HwpLayoutMetadata['paragraphs'] = {};
    if (local.some(para => metadata?.paragraphs[`${section}:${para}`]?.pageNumberStart === undefined)) {
      try { stored = parseHwpxSection(strFromU8(xml), section); }
      catch { /* Some binary sources provide no compatible serialized paragraph metadata. */ }
    }
    for (const para of local) {
      const key = `${section}:${para}`;
      const number = metadata?.paragraphs[key]?.pageNumberStart ?? stored[key]?.pageNumberStart;
      if (number === undefined || (para && !metadata?.paragraphs[key]?.pageBreak && !JSON.parse(doc.getParaPropertiesAt(section, para)).pageBreakBefore)) continue;
      const position = JSON.parse(doc.getPageOfPosition(section, para));
      if (!position.ok || !Number.isInteger(position.page) || position.page < 0 || position.page >= doc.pageCount()) continue;
      const info = JSON.parse(doc.getPageInfo(position.page));
      if (info.sectionIndex !== section || info.pageNumber !== number) continue;
      if (para && JSON.parse(doc.getPageOfPosition(section, para - 1)).page >= position.page) continue;
      const previous = position.page ? JSON.parse(doc.getPageInfo(position.page - 1)).pageNumber : 0;
      // An authored restart that happens to follow the preceding number
      // must still restart after new pages are inserted into that section.
      if (!para || number !== previous + 1) starts.set(key, number);
    }
  }
  return starts;
}

export function hiddenStories(files: Record<string, Uint8Array>) {
  const result: { section: number; para: number; header: boolean; footer: boolean }[] = [];
  for (const [name, bytes] of Object.entries(files)) {
    const match = name.match(/^Contents\/section(\d+)\.xml$/); if (!match) continue;
    let depth = 0, para = -1;
    for (const token of strFromU8(bytes).matchAll(/<!--[\s\S]*?-->|<!\[CDATA\[[\s\S]*?\]\]>|<\/?(?:[\w.-]+:)?(?:p|pageHiding)\b[^>]*>/g)) {
      const tag = token[0]; if (tag.startsWith('<!')) continue;
      if (/^<\/(?:[\w.-]+:)?p\b/.test(tag)) depth--;
      else if (/^<(?:[\w.-]+:)?p\b/.test(tag)) { if (depth++ === 0) para++; if (tag.endsWith('/>')) depth--; }
      else if (!tag.startsWith('</')) {
        const header = /hideHeader="1"/.test(tag), footer = /hideFooter="1"/.test(tag);
        if (header || footer) result.push({ section: Number(match[1]), para, header, footer });
      }
    }
  }
  return result;
}
