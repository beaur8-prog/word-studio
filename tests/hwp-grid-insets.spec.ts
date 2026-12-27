import { expect, test } from '@playwright/test';
import fs from 'node:fs/promises';
import path from 'node:path';
import { createRequire } from 'node:module';
import { pathToFileURL } from 'node:url';
import JSZip from 'jszip';

// Build the two grids in memory. Neither the worker nor the test needs
// local fonts or a downloaded government form.
async function repeatedGrid(square: boolean) {
  const core = path.dirname(createRequire(import.meta.url).resolve('@rhwp/core'));
  const { default: init, HwpDocument } = await import(pathToFileURL(path.join(core, 'rhwp.js')).href);
  await init({ module_or_path: await fs.readFile(path.join(core, 'rhwp_bg.wasm')) });
  const doc = HwpDocument.createEmpty();
  try {
    doc.createBlankDocument();
    doc.setPageDef(0, JSON.stringify({ ...JSON.parse(doc.getPageDef(0)), width: 39000, height: 24750,
      marginTop: 3000, marginBottom: 3000, marginLeft: 3000, marginRight: 3000, marginHeader: 0, marginFooter: 0 }));
    const para = (value: string) => `<p style="font-size:10pt;line-height:130%;margin:0">${value}</p>`;
    const rows = Array.from({ length: 17 }, (_, i) => {
      const merged = !square && i === 1;
      const left = !square && i === 2 ? '' :
        `<td style="width:110px"${merged ? ' rowspan="2"' : ''}>${para(merged ? '' : 'LEFT ' + i)}</td>`;
      const right = square && i === 3 ? Array.from({ length: 16 }, (_, j) => para('inner ' + j)).join('') : para('RIGHT ' + i);
      return `<tr>${left}<td style="width:180px">${right}</td></tr>`;
    }).join('');
    doc.pasteHtml(0, 0, 0, '<table style="width:290px">' + rows + '</table>' + para('AFTER'));
    const table = JSON.parse(doc.getControls()).find(c => c.list === 0 && c.ctrlId === 'tbl');
    const address = [0, table.para, table.controlIndex] as const;
    doc.setTableProperties(...address, JSON.stringify({ pageBreak: square ? 2 : 1, repeatHeader: true,
      allowOverlap: false, treatAsChar: false, textWrap: square ? 'Square' : 'TopAndBottom',
      vertRelTo: 'Para', vertAlign: 'Top', horzRelTo: 'Column', horzAlign: 'Left',
      vertOffset: 0, horzOffset: 0, restrictInPage: false }));
    const count = JSON.parse(doc.getTableDimensions(...address)).cellCount;
    for (let index = 0; index < count; index++) {
      const { rowSpan } = JSON.parse(doc.getCellInfo(...address, index));
      doc.setCellProperties(...address, index, JSON.stringify({ height: 3000 * rowSpan,
        isHeader: index < 2, verticalAlign: 1, paddingTop: 300, paddingBottom: 300, applyInnerMargin: true }));
    }
    doc.reflowLinesegs();
    // The HTML importer supplies a four-sided outer margin and empty
    // strokes. Specify the collapsed strokes directly in the HWPX.
    const zip = await JSZip.loadAsync(doc.exportHwpx());
    const section = 'Contents/section0.xml', head = 'Contents/header.xml';
    zip.file(section, (await zip.file(section)!.async('string')).replace(/<hp:outMargin [^>]+>/g,
      '<hp:outMargin left="0" right="0" top="0" bottom="0"/>'));
    zip.file(head, (await zip.file(head)!.async('string')).replace(/Border type="NONE" width="0.1 mm"/g,
      'Border type="SOLID" width="0.12 mm"'));
    return [...await zip.generateAsync({ type: 'uint8array' })];
  } finally { doc.free(); }
}

test('a split square grid shares thin strokes while a centred merged grid retains both insets', async ({ page }) => {
  const files = [await repeatedGrid(true), await repeatedGrid(false)];
  await page.goto('/');
  const values = await page.evaluate(async files => {
    const { HwpReaderSession } = await import('/src/hwp/reader.ts');
    const result = [];
    for (const bytes of files) {
      const session = new HwpReaderSession();
      try {
        await session.open(new File([new Uint8Array(bytes)], 'grid.hwpx'));
        const { html, originalPages } = await session.editable();
        const t = document.createElement('template');
        t.innerHTML = html;
        const table = t.content.querySelector('table')!;
        const heading = table.rows[0].cells[0], body = table.rows[3].cells[0];
        result.push([originalPages, table.dataset.hwpCenteredBorders ?? '',
          heading.style.paddingBottom, body.style.paddingTop, body.style.paddingBottom]);
      } finally { session.close(); }
    }
    return result;
  }, files);
  expect(values).toEqual([[5, '', '4px', '3.5px', '3.5px'], [4, 'true', '4px', '4px', '4px']]);
});

test('mixed Korean and Latin runs share a single Windows grid strut without changing the glyphs', async ({ page }) => {
  await page.goto('/');
  const results = await page.evaluate(async () => {
    const { layoutHwpCellLines } = await import('/src/hwp-cell-line-metrics.ts');
    const root = document.createElement('div');
    root.className = 'tiptap';
    root.style.cssText = 'position:absolute;top:0;left:0;width:480px';
    document.body.append(root);
    try {
      return ['win32', 'header', 'unmarked header', 'darwin', 'linux', 'android', 'split', 'plain', 'resized', 'object', 'new font'].map(mode => {
        const platform = ['darwin', 'linux', 'android'].includes(mode) ? mode : 'win32';
        Object.defineProperty(window, 'wordDesktop', { value: { platform }, configurable: true });
        root.innerHTML = '<table data-hwp-centered-borders="continuation"><tr data-hwp-grid-row="true"><td>' +
          '<p data-exact-line-height="true" data-hwp-cell-line="1 Percent 16 21 16 16" ' +
          'style="margin:0;font:16px/16px Palatino Linotype;--exact-line-height:16px">' +
          '<span style="font-size:16px;font-family:Palatino Linotype">123 </span>' +
          '<span style="font-size:16px;font-family:휴먼명조" data-hwp-latin-font="true">구분</span></p></td></tr></table>';
        const p = root.querySelector('p')!, last = p.lastElementChild as HTMLElement;
        if (mode.endsWith('header')) {
          const header = document.createElement('th');
          p.parentElement!.replaceWith(header);
          header.append(p);
          p.firstElementChild!.remove();
          p.style.fontFamily = '휴먼명조, "Palatino Linotype"';
          if (mode === 'header') p.dataset.hwpKoreanSerifStrut = 'true';
        }
        if (mode === 'split') root.querySelector('tr')!.dataset.rowSplit = 'allow';
        if (mode === 'plain') delete root.querySelector('table')!.dataset.hwpCenteredBorders;
        if (mode === 'resized') last.style.fontSize = '18px';
        if (mode === 'object') last.append(document.createElement('sup'));
        if (mode === 'new font') last.style.fontFamily = 'serif';
        const range = document.createRange();
        range.selectNodeContents(last);
        const before = range.getBoundingClientRect();
        layoutHwpCellLines(root);
        const after = range.getBoundingClientRect();
        return { active: p.hasAttribute('data-hwp-grid-strut'), height: p.getBoundingClientRect().height,
          text: p.textContent, glyphs: [before.width, before.height, after.width, after.height] };
      });
    } finally { root.remove(); }
  });
  expect(results.map(r => r.active)).toEqual([true, true, ...Array(9).fill(false)]);
  expect(results[1].height).toBeCloseTo(16, 1);
  expect(results[0].height).toBeCloseTo(16, 1);
  expect(results[0].text).toBe('123 구분');
  const [width, height, newWidth, newHeight] = results[0].glyphs;
  expect(newWidth).toBeCloseTo(width, 1);
  expect(newHeight).toBeCloseTo(height, 1);
});
