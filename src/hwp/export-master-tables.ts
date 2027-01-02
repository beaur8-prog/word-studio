import { strFromU8, strToU8 } from 'fflate';
import { pageMargins, paperDimensions, type PageSettings } from '../types';
import { tableAnchor } from '../table-anchor-data';
import { gridAlignment } from '../hwp-flow-grid';
import { entities } from './cell-content';
import { attributes } from './native-column-lines';
import { editSpacings } from './native-flow-grid';
import { elementRanges } from './markup-ranges';

type Story = { section: number; kind: 'header' | 'footer'; apply: string; html: string; xml?: string };
const css = (tag: string, p: string) => Number(new RegExp('(?:^|[;"\\s])' + p + ':\\s*([\\d.]+)px\\b').exec(tag)?.[1]);

// A master table is reconstructed from the edited Word story, never from
// cached XML. It must still sit in the corresponding margin on this paper.
function liveGrid(story: Story, page: PageSettings) {
  const { html, xml, kind } = story;
  if (!xml || !html.includes('data-table-anchor=')) return;
  const [grid, other] = elementRanges(html, 'table');
  if (!grid || other || html.slice(0, grid.start).trim() || html.slice(grid.end).trim()) return;
  const anchor = tableAnchor(entities(/ data-table-anchor="([^"]+)"/.exec(grid.open)?.[1] ?? ''));
  if (!anchor || anchor.horizontal || anchor.reference || anchor.overlay || anchor.wrap || anchor.bottom) return;
  const rows = elementRanges(grid.inner, 'tr');
  if (rows.length !== 1 || /<table\b| (?:rowspan|colspan)="(?!1")/.test(grid.inner)) return;
  const height = css(rows[0].open, 'height');
  const widths = Array.from(rows[0].inner.matchAll(/<t[dh]\b[^>]* colwidth="([\d.]+)"/g), (m) =>
    Math.round(Number(m[1]) * 75),
  );
  const cells = xml.match(/<hp:cellSz\b[^>]*>/g);
  if (
    !widths.length ||
    !cells ||
    widths.length !== cells.length ||
    widths.some((n) => !(n > 0 && n < 375000)) ||
    !(height >= 2 && height <= 1000)
  )
    return;
  const [w, h] = paperDimensions(page).map((n) => (n * 96) / 25.4),
    m = pageMargins(page);
  const width = widths.reduce((a, b) => a + b, 0);
  if (
    width / 75 < (w - ((m.left + m.right) * 96) / 25.4) * 0.8 ||
    anchor.x + width / 75 > w + 0.25 ||
    anchor.y + height > h + 0.25 ||
    (kind === 'header' ? anchor.y + height > (m.top * 96) / 25.4 + 0.2 : anchor.y < h - (m.bottom * 96) / 25.4 - 0.2)
  )
    return;
  if (elementRanges(xml, 'hp:tbl').length !== 1 || !/<hp:pos\b/.test(xml)) return;
  const ps = elementRanges(grid.inner, 'p');
  if (ps.length !== (xml.match(/<hp:p\b/g)?.length ?? 0) - 1) return;
  return { anchor, widths, width, height: Math.round(height * 75), ps };
}

export function stageMasterTables(files: Record<string, Uint8Array>, settings: PageSettings[], stories: Story[]) {
  const moved = new Set<Story>();
  if (
    !stories.some((s) => s.html.includes('data-table-anchor=')) ||
    !files['Contents/content.hpf'] ||
    Object.keys(files).some((n) => /^Contents\/masterpage\d+\.xml$/.test(n))
  )
    return moved;
  let count = 0;
  const header = 'Contents/header.xml',
    manifest = 'Contents/content.hpf';
  let styles: ReturnType<typeof editSpacings> | undefined;
  let hpf = strFromU8(files[manifest]);
  if (!hpf.includes('</opf:manifest>')) return moved;
  for (const [section, page] of settings.entries()) {
    const name = 'Contents/section' + section + '.xml';
    if (!files[name]) continue;
    const body = strFromU8(files[name]);
    if (!body.includes('masterPageCnt="0"') || !body.includes('</hp:secPr>')) continue;
    const ns = body.match(/<hs:sec\b([^>]*)>/)?.[1];
    if (!ns) continue;
    const candidates = stories.filter((s) => s.section === section && s.html.includes('data-table-anchor='));
    if (!candidates.length || count >= 512 || candidates.some((s) => s.kind !== candidates[0].kind)) continue;
    const records = candidates.map((s) => ({ story: s, grid: liveGrid(s, page) }));
    if (records.some((r) => !r.grid)) continue;
    // The native reader drops a zero-sized master list on HWP save.
    const margins = pageMargins(page);
    const [w, h] = paperDimensions(page);
    const textWidth = Math.round(((w - margins.left - margins.right) * 7200) / 25.4);
    const textHeight = Math.round(((h - margins.top - margins.bottom) * 7200) / 25.4);
    if (!(textWidth > 0 && textHeight > 0)) continue;
    let refs = '';
    for (const { story, grid } of records) {
      const { anchor, width, widths, height, ps } = grid!;
      const id = 'masterpage' + count++;
      const href = 'Contents/' + id + '.xml';
      let col = 0,
        index = -1;
      const xml = story
        .xml!.replace(/<hp:tbl\b[^>]*>/, (tag) => attributes(tag, { zOrder: count, textWrap: 'TOP_AND_BOTTOM' }))
        .replace(/<hp:sz\b[^>]*>/, (tag) => attributes(tag, { width, height }))
        .replace(/<hp:pos\b[^>]*>/, (tag) =>
          attributes(tag, {
            treatAsChar: 0,
            vertRelTo: 'PAPER',
            horzRelTo: 'PAPER',
            vertAlign: 'TOP',
            horzAlign: 'LEFT',
            vertOffset: Math.round(anchor.y * 75),
            horzOffset: Math.round(anchor.x * 75),
            flowWithText: 1,
            allowOverlap: 0,
          }),
        )
        .replace(/<hp:outMargin\b[^>]*>/, (tag) => attributes(tag, { left: 0, right: 0, top: 0, bottom: 0 }))
        .replace(/<hp:cellSz\b[^>]*>/g, (tag) => attributes(tag, { width: widths[col++], height }))
        .replace(/<hp:p\b[^>]*>/g, (tag) => {
          const p = ps[index++];
          if (!p) return tag;
          const line = p.open.match(/(?:[;"\s])line-height:\s*([\d.]+)(px|pt)\b/);
          const fixed =
            p.open.includes('data-word-line-rule="exact"') && line
              ? Math.round(Number(line[1]) * (line[2] === 'pt' ? 100 : 75))
              : 0;
          const align = p.open.match(/(?:[;"\s])text-align:\s*(left|center|right|justify)\b/)?.[1];
          const key = gridAlignment.findIndex((name) => name === align?.toUpperCase());
          styles ??= editSpacings(strFromU8(files[header]));
          const shape = styles.shape(tag);
          if (!shape) return tag;
          const side = (key: string, fallback: number) => {
            const value = new RegExp('(?:[;"\\s])' + key + ':\\s*(-?[\\d.]+)px\\b').exec(p.open);
            const units = Math.round(Number(value?.[1]) * 75);
            return Math.abs(units) < 100000 ? units : fallback;
          };
          const left = side('margin-left', shape[1]),
            right = side('margin-right', shape[2]),
            hanging = side('text-indent', shape[0]);
          return styles.apply(
            tag,
            shape[3],
            shape[4],
            [hanging, left + Math.min(0, hanging), right],
            fixed > 0 && fixed < 150000 ? { kind: 1, value: fixed, hard: 0 } : undefined,
            key < 0 ? undefined : key,
          );
        });
      const apply = records.length === 2 && records[0].story.html === records[1].story.html ? 'BOTH' : story.apply;
      files[href] = strToU8(
        '<?xml version="1.0" encoding="UTF-8" standalone="yes" ?><masterPage' +
          ns +
          ' id="' +
          id +
          '" type="' +
          apply +
          '" pageNumber="0" pageDuplicate="0" pageFront="0"><hp:subList id="" textDirection="HORIZONTAL" lineWrap="BREAK" vertAlign="TOP" linkListIDRef="0" linkListNextIDRef="0" textWidth="' +
          textWidth +
          '" textHeight="' +
          textHeight +
          '" hasTextRef="0" hasNumRef="0">' +
          xml +
          '</hp:subList></masterPage>',
      );
      hpf = hpf.replace(
        '</opf:manifest>',
        '<opf:item id="' + id + '" href="' + href + '" media-type="application/xml"/></opf:manifest>',
      );
      refs += '<hp:masterPage idRef="' + id + '"/>';
      moved.add(story);
      if (apply === 'BOTH' && records.length === 2) {
        moved.add(records[1].story);
        break;
      }
    }
    let revised = body
      .replace('masterPageCnt="0"', 'masterPageCnt="' + (refs.match(/<hp:masterPage /g)?.length ?? 0) + '"')
      .replace('</hp:secPr>', refs + '</hp:secPr>');
    if (page.differentFirstPage) revised = revised.replace('hideFirstMasterPage="0"', 'hideFirstMasterPage="1"');
    files[name] = strToU8(revised);
  }
  if (moved.size) files[manifest] = strToU8(hpf);
  if (styles) files[header] = strToU8(styles.finish());
  return moved;
}
