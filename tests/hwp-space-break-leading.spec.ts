import { test, expect } from '@playwright/test';
import { readFile } from 'node:fs/promises';
import { createRequire } from 'node:module';
import { dirname, join } from 'node:path';
import { pathToFileURL } from 'node:url';
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';

test('a trailing space before a manual cell break never multiplies authored line advance', async ({ page }) => {
  const library = dirname(createRequire(import.meta.url).resolve('@rhwp/core'));
  const { default: init, HwpDocument } = await import(pathToFileURL(join(library, 'rhwp.js')).href);
  await init({ module_or_path: await readFile(join(library, 'rhwp_bg.wasm')) });
  const d = HwpDocument.createEmpty();
  let source: Uint8Array;
  try {
    d.createBlankDocument();
    d.pasteHtml(
      0,
      0,
      0,
      '<table><tr><td style="padding:0;width:201px"><p style="font-size:11pt;font-family:Arial;line-height:130%;margin:0;text-align:justify;text-indent:-35px"><span style="font-size:11pt;font-family:Arial">가나다 라마바 사아 자차카타 <br>둘째줄</span></p></td></tr></table>',
    );
    const files = unzipSync(d.exportHwpx());
    const path = 'Contents/section0.xml';
    files[path] = strToU8(
      strFromU8(files[path]).replace(/<hp:linesegarray\b[^>]*>[\s\S]*?<\/hp:linesegarray>/g, ''),
    );
    source = zipSync(files);
  } finally {
    d.free();
  }
  const original = new HwpDocument(source);
  try {
    const runs = JSON.parse(original.getPageTextLayout(0)).runs.filter((r) => r.cellIdx === 0);
    expect(runs.find((run) => run.text === '' && run.w > 0)?.charStart).toBe(16);
  } finally {
    original.free();
  }
  await page.goto('/');
  const result = await page.evaluate(
    async (bytes) => {
      const { HwpReaderSession } = await import('/src/hwp/reader.ts');
      const { exportEditableHwp, importEditableHwp } = await import('/src/hwp/editing.ts');
      const { exportDocx, importFile } = await import('/src/document-io.ts');
      const { parseDocumentHtml } = await import('/src/extensions.ts');
      let file = new File([new Uint8Array(bytes)], 'sample.hwpx');
      const out = [];
      for (let i = 0; i < 2; i++) {
        const reader = new HwpReaderSession();
        try {
          await reader.open(file);
          const input = importEditableHwp(await reader.editable(), file.name);
          const word = await importFile(new File([await exportDocx(input)], 'test.docx'));
          const doc = { ...word.document, content: parseDocumentHtml(word.html!) };
          const saved = await exportEditableHwp(doc, 'hwpx');
          file = new File([saved.blob], 'result.hwpx');
          out.push([...new Uint8Array(await file.arrayBuffer())]);
        } finally {
          reader.close();
        }
      }
      return out;
    },
    [...source],
  );
  for (const bytes of result) {
    const doc = new HwpDocument(new Uint8Array(bytes));
    try {
      const table = JSON.parse(doc.getControls()).find((c) => c.ctrlId === 'tbl' && c.list === 0);
      const { para, controlIndex } = table;
      const text = doc.getTextInCellByPath(
        0,
        para,
        JSON.stringify([{ controlIndex, cellIndex: 0, cellParaIndex: 0 }]),
        0,
        0xffffffff,
      );
      expect(text).toBe('가나다 라마바 사아 자차카타 \n둘째줄');
      expect(JSON.parse(doc.getCellParaPropertiesAt(0, para, controlIndex, 0, 0))).toMatchObject({
        lineSpacingType: 'Percent',
        lineSpacing: 130,
      });
    } finally {
      doc.free();
    }
  }
});
