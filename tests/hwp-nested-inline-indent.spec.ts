import { expect, test } from '@playwright/test';
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';
import { createRequire } from 'node:module';
import fs from 'node:fs/promises';
import path from 'node:path';
import { pathToFileURL } from 'node:url';

const require = createRequire(import.meta.url);

async function source(format: 'hwp' | 'hwpx', before: number) {
  const main = require.resolve('@rhwp/core');
  const { default: init, HwpDocument } = await import(pathToFileURL(main).href);
  await init({ module_or_path: await fs.readFile(path.join(path.dirname(main), 'rhwp_bg.wasm')) });
  const model = HwpDocument.createEmpty();
  const lines = (count: number, label: string) => Array.from({ length: count }, (_, i) => `<p>${label} ${i}</p>`).join('');
  try {
    model.createBlankDocument();
    model.pasteHtml(0, 0, 0, '<table><tr><td style="width:210px;padding:2px">' + lines(70, 'Left') +
      '</td><td style="width:250px;padding:2px">' + lines(before, 'Before') +
      '<table><tr><td style="width:180px;padding:2px;height:90px"><p>Nested text</p></td></tr></table>' +
      lines(30, 'After') + '</td></tr></table>');
    const files = unzipSync(model.exportHwpx());
    const section = 'Contents/section0.xml', xml = strFromU8(files[section]);
    const inner = xml.indexOf('<hp:tbl ', xml.indexOf('<hp:tbl ') + 1);
    expect(inner).toBeGreaterThan(0);
    const outer = xml.slice(0, inner).replace(/<hp:tbl [^>]+>/, tag => tag.replace(/pageBreak="[^"]+"/, 'pageBreak="CELL"'))
      .replace(/<hp:pos [^>]+>/, tag => tag.replace('treatAsChar="1"', 'treatAsChar="0"'));
    files[section] = strToU8(outer + xml.slice(inner).replace(/<hp:outMargin[^>]*\/>/,
      '<hp:outMargin left="200" right="250" top="0" bottom="0"/>'));
    const serialized = zipSync(files), reopened = new HwpDocument(serialized);
    try {
      const bytes = format === 'hwpx' ? serialized : reopened.exportHwp();
      const native = new HwpDocument(bytes);
      try {
        const { controlIndex } = JSON.parse(native.getControls()).find(c => c.list === 0 && c.ctrlId === 'tbl');
        const count = native.getCellParagraphLength(0, 0, controlIndex, 1, before - 1);
        const last = JSON.parse(native.getCursorRectInCell(0, 0, controlIndex, 1, before - 1, count - 1));
        const address = [{ controlIndex, cellIndex: 1, cellParaIndex: before }, { controlIndex: 0, cellIndex: 0, cellParaIndex: 0 }];
        const [child] = JSON.parse(native.getTableCellBboxesByPath(0, 0, JSON.stringify(address)));
        return { bytes: [...bytes], nextPage: child.pageIndex === last.pageIndex + 1 };
      } finally { native.free(); }
    } finally { reopened.free(); }
  } finally { model.free(); }
}

for (const format of ['hwp', 'hwpx'] as const) test(`${format} preserves a continued inline table's authored outer left margin`, async ({ page }) => {
  await page.goto('/');
  for (const before of [7, 37]) {
    const { bytes, nextPage } = await source(format, before);
    expect(nextPage).toBe(before === 37);
    const result = await page.evaluate(async ({ bytes, format }) => {
      const { HwpReaderSession } = await import('/src/hwp/reader.ts');
      const { importEditableHwp } = await import('/src/hwp/editing.ts');
      const { exportDocx, importFile } = await import('/src/document-io.ts');
      const { parseDocumentHtml } = await import('/src/extensions.ts');
      const reader = new HwpReaderSession(), filename = 'Mixed cell.' + format;
      try {
        await reader.open(new File([new Uint8Array(bytes)], filename));
        const editable = await reader.editable();
        const left = new DOMParser().parseFromString(editable.html, 'text/html').querySelector('table table').style.marginLeft;
        let doc = importEditableHwp(editable, filename);
        const saves: number[][] = [];
        for (let i = 0; i < 2; i++) {
          const blob = await exportDocx(doc);
          saves.push([...new Uint8Array(await blob.arrayBuffer())]);
          const loaded = await importFile(new File([blob], 'saved.docx'));
          doc = { ...loaded.document, content: parseDocumentHtml(loaded.html) };
        }
        return { left, saves };
      } finally { reader.close(); }
    }, { bytes, format });
    expect(result.left).toBe(nextPage ? '2.67px' : '');
    for (const bytes of result.saves) {
      const xml = strFromU8(unzipSync(Uint8Array.from(bytes))['word/document.xml']);
      const start = xml.indexOf('<w:tbl>', xml.indexOf('<w:tbl>') + 1);
      const properties = xml.slice(start, xml.indexOf('</w:tblPr>', start));
      const indent = Number(properties.match(/<w:tblInd[^>]*w:w="(\d+)"/)?.[1] ?? 0);
      expect(indent).toBe(nextPage ? 40 : 0);
      expect(xml).toContain('Nested text');
      expect(xml.indexOf('Before 0')).toBeLessThan(start);
      expect(xml.indexOf('After 0')).toBeGreaterThan(start);
    }
  }
});
