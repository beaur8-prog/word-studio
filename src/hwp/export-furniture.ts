import type { HwpDocument } from '@rhwp/core';
import { strFromU8, strToU8, zipSync, unzipSync } from 'fflate';
import type { PageSettings } from '../types';
import documentLimits from '../../electron/document-limits.json';
import { elementRanges, nativePasteHtml } from './markup-ranges';
import { blankMasterCover } from './master-cover';
import { stageMasterTables } from './export-master-tables';
import { entities } from './cell-content';

const escape = (text: string) => text.replace(/[&<>]/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;' }[c]!));
const textOf = (xml: string) => entities(xml.replace(/<[^>]*>/g, ''));
const withoutLines = (xml: string) => xml.replace(/<hp:linesegarray\b[^>]*>[\s\S]*?<\/hp:linesegarray>/g, '');

/** Header/footer fragments are staged in the worker, outside the live body
 * that editing.ts measures. Express the same authored grid in cell CSS for
 * the native paste engine. Keep automatic rows and intrinsic widths fluid. */
function storyGrid(html: string) {
  if (!/<table\b/i.test(html)) return html;
  const heights: (number | undefined)[] = [];
  const css = /\sstyle=(["'])([\s\S]*?)\1/i;
  return html.replace(/<\/?tr\b[^>]*>|<t[dh]\b[^>]*>/gi, tag => {
    if (/^<\/tr/i.test(tag)) { heights.pop(); return tag; }
    const style = css.exec(tag)?.[2] || '';
    if (/^<tr\b/i.test(tag)) {
      const n = Number(/(?:^|;)\s*height:\s*([\d.]+)px\s*(?:;|$)/i.exec(style)?.[1]);
      heights.push(n > 0 && n <= 5000 ? n : undefined);
      return tag;
    }
    const cols = /\scolwidth=["']([\d.,]+)["']/i.exec(tag)?.[1].split(',').map(Number);
    const width = cols?.length && cols.every(n => n > 0) ? cols.reduce((a, b) => a + b, 0) : 0;
    const height = heights[heights.length - 1];
    let next = style;
    if (width && width <= 5000) next = 'width:' + width + 'px;' + next.replace(/(^|;)\s*width:[^;]*/gi, '$1');
    if (height && !/\srowspan=/i.test(tag) && !/(?:^|;)\s*height:/i.test(style)) next = 'height:' + height + 'px;' + next;
    if (next === style) return tag;
    return css.test(tag) ? tag.replace(css, (_, q) => ' style=' + q + next + q) : tag.replace(/>$/, ' style="' + next + '">');
  });
}

/** Put stories through the same paste as body content so native font, table,
 * image and live-field references stay valid when moved to header controls. */
export function stageHwpFurniture(html: string, settings: PageSettings[], stageTables: (fragment: string) => string = text => text) {
  const prefix = `WORDSTUDIO-FURNITURE-${crypto.randomUUID()}-`;
  const stories: { section: number; kind: 'header' | 'footer'; apply: string; html: string; alignment?: 'center' | 'right'; xml?: string }[] = [];
  const replaced = new Set<number>();
  settings.forEach((page, section) => {
    if (!page.header && !page.footer && !page.headerHtml && !page.footerHtml && !page.pageNumbers && !page.differentOddEven) return;
    replaced.add(section);
    const types = page.differentOddEven ? ['ODD', 'EVEN'] : ['BOTH'];
    for (const apply of types) {
      const even = apply === 'EVEN';
      const header = even ? page.evenHeaderHtml || '' : page.headerHtml || '';
      const footer = even ? page.evenFooterHtml || '' : page.footerHtml || '';
      const numbers = even ? page.evenPageNumbers : page.pageNumbers;
      for (const kind of ['header', 'footer'] as const) {
        const rich = kind === 'header' ? header : footer;
        const text = even ? page[kind === 'header' ? 'evenHeader' : 'evenFooter'] : page[kind];
        let content = rich || `<p style="font-size:9pt;line-height:140%;margin:0">${escape(text || '')}</p>`;
        if (kind === 'footer' && numbers && !/data-page-number=/.test(header + footer)) {
          if (!rich && !text) content = '';
          content += '<p style="text-align:center;font-size:9pt;line-height:140%;margin:0"><span data-page-number="PAGE">1</span></p>';
        }
        // Explicit empty stories prevent inheritance from the preceding section.
        const tables = elementRanges(content, 'table');
        let alignment: 'center' | 'right' | undefined;
        if (tables.length === 1 && !textOf(content.slice(0, tables[0].start) + content.slice(tables[0].end)).trim() && /margin-left:\s*auto/.test(tables[0].open))
          alignment = /margin-right:\s*auto/.test(tables[0].open) ? 'center' : 'right';
        stories.push({ section, kind, apply, html: storyGrid(nativePasteHtml(content)), alignment });
      }
    }
  });
  const staged = html + stageTables(stories.map((story, i) => `<p>${prefix}${i}-START</p>${story.html}<p>${prefix}${i}-END</p>`).join(''));
  return { html: staged, restore(Core: typeof HwpDocument, doc: HwpDocument) {
    if (!stories.length) return doc;
    let size = 0;
    const files = unzipSync(doc.exportHwpx(), { filter: file => {
      if ((size += file.originalSize) > documentLimits.documentInflatedBytes) throw Error('한글 머리말 변환 데이터가 너무 큽니다.');
      return true;
    } });
    for (const name of Object.keys(files).filter(name => /^Contents\/section\d+\.xml$/.test(name))) {
      let xml = strFromU8(files[name]), active = -1, start = 0, from = 0;
      const removals: { start: number; end: number }[] = [];
      for (const p of elementRanges(xml, 'hp:p')) {
        const text = textOf(p.inner);
        const opening = stories.findIndex((_, i) => text === `${prefix}${i}-START`);
        if (opening >= 0) { if (active >= 0) throw Error('한글 머리말 변환 범위가 올바르지 않습니다.'); active = opening; start = p.start; from = p.end; }
        else if (active >= 0 && text === `${prefix}${active}-END`) {
          stories[active].xml = withoutLines(xml.slice(from, p.start)); removals.push({ start, end: p.end }); active = -1;
        }
      }
      if (active >= 0) throw Error('한글 머리말 변환 범위가 올바르지 않습니다.');
      for (const r of removals.reverse()) xml = xml.slice(0, r.start) + xml.slice(r.end);
      files[name] = strToU8(withoutLines(xml));
    }
    if (stories.some(story => !story.xml)) throw Error('일부 머리말·꼬리말을 한글로 저장하지 못했습니다.');
    const masters = stageMasterTables(files, settings, stories);
    for (const section of replaced) {
      const name = `Contents/section${section}.xml`;
      let xml = strFromU8(files[name]).replace(/<hp:(header|footer)\b[^>]*>[\s\S]*?<\/hp:\1>/g, '');
      const page = settings[section], margins = page.margins ?? { top: page.margin, bottom: page.margin };
      const controls = stories.filter(story => story.section === section && !masters.has(story)).map((story, i) => {
        const margin = margins[story.kind === 'header' ? 'top' : 'bottom'];
        const distance = page[story.kind === 'header' ? 'headerDistance' : 'footerDistance'] ?? Math.max(0, margin / 2 - 3);
        const height = Math.round(Math.max(0, margin - distance) * 7200 / 25.4);
        return `<hp:ctrl><hp:${story.kind} id="${i}" applyPageType="${story.apply}"><hp:subList id="" textDirection="HORIZONTAL" lineWrap="BREAK" vertAlign="${story.kind === 'footer' ? 'BOTTOM' : 'TOP'}" linkListIDRef="0" linkListNextIDRef="0" textWidth="0" textHeight="${height}" hasTextRef="0" hasNumRef="0">${story.xml}</hp:subList></hp:${story.kind}></hp:ctrl>`;
      }).join('');
      // Non-blank first stories are sent as their own section. The
      // remaining first-page flag represents a blank cover only.
      const hide = page.differentFirstPage
        ? blankMasterCover(page) ? '<hp:ctrl><hp:pageHiding hideHeader="1" hideFooter="0" hideMasterPage="0" hideBorder="0" hideFill="0" hidePageNum="0"/></hp:ctrl>'
          : '<hp:ctrl><hp:pageHiding hideHeader="1" hideFooter="1" hideMasterPage="0" hideBorder="0" hideFill="0" hidePageNum="1"/></hp:ctrl>' : '';
      xml = xml.replace(/(<hp:run\b[^>]*>)/, (_, opening: string) => opening + controls + hide);
      files[name] = strToU8(xml);
    }
    const restored = new Core(zipSync(files, { level: 1 }));
    try {
      for (const story of stories) {
        if (masters.has(story)) continue;
        const apply = story.apply === 'EVEN' ? 1 : story.apply === 'ODD' ? 2 : 0;
        const align = (para: number, alignment: string) =>
          restored.applyParaFormatInHf(story.section, story.kind === 'header', apply, para, JSON.stringify({ alignment }));
        const native = elementRanges(story.xml!, 'hp:p');
        if (story.alignment) {
          const para = native.findIndex(p => p.inner.includes('<hp:tbl'));
          if (para >= 0) align(para, story.alignment);
        } else if (!/<(?:table|img|svg)\b/.test(story.html)) {
          // The paste engine can drop alignment around a live PAGE field.
          // Match whole story paragraphs, never a table's nested cell text.
          const authored = elementRanges(story.html, 'p');
          if (authored.length !== native.length) continue;
          authored.forEach((paragraph, index) => {
            const css = /\sstyle=(["'])(.*?)\1/i.exec(paragraph.open)?.[2] ?? '';
            const value = [...css.matchAll(/(?:^|;)\s*text-align\s*:\s*([a-z-]+)\s*(?=;|$)/gi)].at(-1)?.[1]?.toLowerCase();
            // A unitless Word line multiplier is lost on empty paragraphs
            // and on PAGE fields in a text box. Leaving the paste default
            // here can push the entire body down on every page.
            const line = [...css.matchAll(/(?:^|;)\s*line-height\s*:\s*([\d.]+)(px|pt)?\s*(?=;|$)/gi)].at(-1);
            const multiple = Number(line?.[1]);
            const formatting: { alignment?: string; lineSpacingType?: string; lineSpacing?: number } = {};
            if (value === 'center' || value === 'right' || value === 'left') formatting.alignment = value;
            if (/\sdata-word-line-rule=["']auto["']/.test(paragraph.open) && !line?.[2] && multiple >= .5 && multiple <= 5) {
              formatting.lineSpacingType = 'Percent';
              formatting.lineSpacing = Math.round(multiple * 100);
            } else if (/\sdata-word-line-rule=["']exact["']/.test(paragraph.open) && line?.[2]) {
              // On subsequent saves the DOCX reader supplies an exact
              // line in points. Preserve the physical advance directly.
              const units = Math.round(multiple * (line[2].toLowerCase() === 'pt' ? 100 : 75));
              if (units >= 100 && units <= 30000) {
                formatting.lineSpacingType = 'Fixed';
                formatting.lineSpacing = units;
              }
            }
            if (formatting.alignment || formatting.lineSpacing)
              restored.applyParaFormatInHf(story.section, story.kind === 'header', apply, index, JSON.stringify(formatting));
          });
        }
      }
      return restored;
    } catch (error) { restored.free(); throw error; }
  } };
}
