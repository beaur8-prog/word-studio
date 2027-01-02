import type { HwpDocument } from '@rhwp/core';
import { strFromU8, strToU8, zipSync, unzipSync } from 'fflate';
import type { PageSettings } from '../types';
import documentLimits from '../../electron/document-limits.json';
import { elementRanges } from './markup-ranges';
import { entities } from './cell-content';
import { hwpColumnControl } from './export-columns';

/** Keep one shared style/image dictionary while partitioning the native paste
 * into real sections. Separate HTML pastes would duplicate or remap those IDs. */
export function stageHwpSections(html: string, page: PageSettings) {
  const prefix = `WORDSTUDIO-SECTION-${crypto.randomUUID()}-`, settings = [page];
  const columnDefaults = new Map<string, PageSettings['columns']>();
  const staged = html.replace(/<div\b[^>]*\bdata-section-page=(["'])([\s\S]*?)\1[^>]*>\s*<\/div>/gi, (_, _quote, value: string) => {
    const next = JSON.parse(entities(value)) as PageSettings;
    if (!next || !['A4', 'Letter', 'Custom'].includes(next.size) || !['portrait', 'landscape'].includes(next.orientation)) throw Error('한글 구역의 용지 설정이 올바르지 않습니다.');
    const token = `${prefix}${settings.push(next) - 1}-END`;
    columnDefaults.set(token, next.columns);
    return `<p>${token}</p>`;
  });
  return { html: staged, settings, columnDefaults, restore(Core: typeof HwpDocument, doc: HwpDocument, applyPage: (doc: HwpDocument, page: PageSettings, section: number) => void) {
    if (settings.length === 1 && page.pageNumberStart === undefined) return doc;
    if (settings.some(s => s.pageNumberStart !== undefined &&
        (!Number.isInteger(s.pageNumberStart) || s.pageNumberStart < 0 || s.pageNumberStart > 65535)))
      throw Error('한글 파일의 구역 시작 쪽 번호는 0부터 65,535까지 지정할 수 있습니다.');
    let size = 0;
    const files = unzipSync(doc.exportHwpx(), { filter: file => {
      if ((size += file.originalSize) > documentLimits.documentInflatedBytes) throw Error('한글 구역 변환 데이터가 너무 큽니다.');
      return true;
    } });
    const xml = strFromU8(files['Contents/section0.xml']);
    const paragraphs = elementRanges(xml, 'hp:p');
    const sectionDef = xml.match(/<hp:secPr\b[^>]*>[\s\S]*?<\/hp:secPr>/)?.[0];
    if (!sectionDef || !paragraphs.length) throw Error('한글 구역 정의를 찾지 못했습니다.');
    const start = xml.slice(0, paragraphs[0].start), end = xml.slice(paragraphs.at(-1)!.end);
    const groups: string[][] = [[]]; let found = 0;
    for (const [i, p] of paragraphs.entries()) {
      const text = [...p.inner.matchAll(/<hp:t\b[^>]*>([\s\S]*?)<\/hp:t>/g)].map(m => entities(m[1])).join('');
      if (text.startsWith(prefix)) {
        if (text !== `${prefix}${++found}-END`) throw Error('한글 구역 변환 위치가 올바르지 않습니다.');
        // A style-level break on an empty paragraph at the very end
        // of a section can be absorbed into the next section's start.
        // The last paragraph owns a separate sheet. Express its existing
        // break directly, only for an empty story with no other control.
        const group = groups.at(-1)!;
        const last = paragraphs[i - 1];
        if (group.length > 1 && last.open.includes(' pageBreak="0"') &&
            !last.open.includes(' columnBreak="1"') &&
            !/<hp:(?!run\b|t\b|lineseg(?:array)?\b)/.test(last.inner) &&
            doc.getParagraphLength(0,i - 1) === 0 &&
            JSON.parse(doc.getParaPropertiesAt(0,i - 1)).pageBreakBefore)
          group[group.length - 1] = last.open.replace(' pageBreak="0"',' pageBreak="1"') + last.inner + '</hp:p>';
        groups.push([]); continue;
      }
      groups.at(-1)!.push(xml.slice(p.start, p.end));
    }
    if (found !== settings.length - 1) throw Error('표·각주 안의 구역 나누기는 한글로 저장할 수 없습니다. DOCX 또는 백업으로 저장하세요.');
    // Empty sections are intentional blank pages, not discarded markers.
    const empty = '<hp:p id="0" paraPrIDRef="0" styleIDRef="0" pageBreak="0" columnBreak="0" merged="0"><hp:run charPrIDRef="0"><hp:t/></hp:run></hp:p>';
    groups.forEach((group, index) => {
      if (!group.length) group.push(empty);
      let body = group.join('').replace(/<hp:secPr\b[^>]*>[\s\S]*?<\/hp:secPr>/g, '')
        .replace(/<hp:linesegarray\b[^>]*>[\s\S]*?<\/hp:linesegarray>/g, '')
        .replace(/<hp:(header|footer)\b[^>]*>[\s\S]*?<\/hp:\1>/g, '');
      // An intentionally empty leading paragraph might have no run. A
      // section definition placed in a later paragraph lets the writer
      // synthesize a duplicate with the wrong paper settings.
      const [first] = elementRanges(body, 'hp:p');
      if (!first) throw Error('한글 구역의 첫 문단을 찾지 못했습니다.');
      const firstRun = /^\s*<hp:run\b[^>]*>/.exec(first.inner)?.[0];
      const openRun = firstRun && !firstRun.endsWith('/>') ? firstRun : '';
      const at = first.start + first.open.length + openRun.length;
      // The native setter replaces the first column control anywhere in
      // the section. Seed its initial columns at the first paragraph while
      // keeping any authored column change after a full-width introduction.
      const columns = settings[index].columns;
      const initialColumns = columns && !/<hp:colPr\b/.test(first.inner) ? hwpColumnControl(columns) : '';
      const folio = settings[index].pageNumberStart;
      const restart = folio === undefined ? '' : '<hp:ctrl><hp:newNum num="' + folio + '" numType="PAGE"/></hp:ctrl>';
      const startOfSection = sectionDef + initialColumns + restart;
      const definition = openRun ? startOfSection : `<hp:run charPrIDRef="0">${startOfSection}</hp:run>`;
      body = body.slice(0, at) + definition + body.slice(at);
      files[`Contents/section${index}.xml`] = strToU8(start + body + end);
    });
    let content = strFromU8(files['Contents/content.hpf']);
    content = content.replace(/<opf:item\b[^>]*\bid="section\d+"[^>]*\/>/g, '')
      .replace(/<opf:itemref\b[^>]*\bidref="section\d+"[^>]*\/>/g, '')
      .replace('</opf:manifest>', groups.map((_, i) => `<opf:item id="section${i}" href="Contents/section${i}.xml" media-type="application/xml"/>`).join('') + '</opf:manifest>')
      .replace('</opf:spine>', groups.map((_, i) => `<opf:itemref idref="section${i}" linear="yes"/>`).join('') + '</opf:spine>');
    files['Contents/content.hpf'] = strToU8(content);
    files['Contents/header.xml'] = strToU8(strFromU8(files['Contents/header.xml']).replace(/\bsecCnt="\d+"/, `secCnt="${groups.length}"`));
    const restored = new Core(zipSync(files, { level: 1 }));
    try {
      if (restored.getSectionCount() !== settings.length) throw Error('한글 구역을 다시 읽지 못했습니다.');
      settings.forEach((page, section) => {
        if (section) restored.applyParaFormat(section, 0, JSON.stringify({ pageBreakBefore: false }));
        applyPage(restored, { ...page, columns: undefined }, section);
      });
      return restored;
    } catch (error) { restored.free(); throw error; }
  } };
}
