import { expect, test } from '@playwright/test';
import { createRequire } from 'node:module';
import { readFile } from 'node:fs/promises';
import { dirname, join } from 'node:path';
import { pathToFileURL } from 'node:url';

for (const format of ['hwpx', 'hwp'] as const) {
  test(
    format + ' preserves the width of emphasized text and inherited ink across two Word cycles',
    async ({ page }) => {
      await page.goto('/');
      const results = await page.evaluate(async (format) => {
        const { parseDocumentHtml } = await import('/src/extensions.ts');
        const { exportDocx, importFile } = await import('/src/document-io.ts');
        const { exportEditableHwp, importEditableHwp } = await import('/src/hwp/editing.ts');
        const { HwpReaderSession } = await import('/src/hwp/reader.ts');
        const { defaultPage } = await import('/src/types.ts');
        let doc = {
          format: 'word-studio',
          version: 1,
          title: 'Width',
          page: defaultPage,
          updatedAt: new Date().toISOString(),
          comments: [],
          content: parseDocumentHtml(
            '<p><span style="--word-character-scale:84;font-size:12pt;color:#185693"><strong><em>Bold</em></strong></span>' +
              '<span style="font-size:12pt;color:#185693">Plain</span>' +
              '<span style="--word-character-scale:119;font-size:12pt"><strong>Wide</strong></span></p>',
          ),
        };
        const out = [];
        for (let pass = 0; pass < 2; pass++) {
          const word = await importFile(new File([await exportDocx(doc)], 'emphasis.docx'));
          doc = { ...word.document, content: parseDocumentHtml(word.html!) };
          const output = await exportEditableHwp(doc, format);
          out.push([...new Uint8Array(await output.blob.arrayBuffer())]);
          const reader = new HwpReaderSession();
          try {
            await reader.open(new File([output.blob], 'emphasis.' + format));
            doc = importEditableHwp(await reader.editable(), 'emphasis.' + format);
          } finally {
            reader.close();
          }
        }
        return out;
      }, format);
      const path = dirname(createRequire(import.meta.url).resolve('@rhwp/core'));
      const { default: init, HwpDocument } = await import(pathToFileURL(join(path, 'rhwp.js')).href);
      await init({ module_or_path: await readFile(join(path, 'rhwp_bg.wasm')) });
      const ink = [];
      for (const bytes of results) {
        const d = new HwpDocument(Uint8Array.from(bytes));
        try {
          expect(d.getTextRange(0, 0, 0, 0xffffffff)).toBe('BoldPlainWide');
          const at = (i: number) => JSON.parse(d.getCharPropertiesAt(0, 0, i));
          const [a, b, c] = [at(1), at(5), at(10)];
          expect(a).toMatchObject({ bold: true, italic: true, ratios: Array(7).fill(84), textColor: '#185693' });
          expect(b).toMatchObject({ bold: false, ratios: Array(7).fill(100), textColor: '#185693' });
          expect(c).toMatchObject({ bold: true, ratios: Array(7).fill(119) });
          ink.push(c.textColor);
        } finally {
          d.free();
        }
      }
      expect(ink[0]).toBe(ink[1]);
    },
  );
}
