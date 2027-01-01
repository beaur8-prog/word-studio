import { expect, test } from '@playwright/test';
import { readFile } from 'node:fs/promises';
import { createRequire } from 'node:module';
import { dirname, join } from 'node:path';
import { pathToFileURL } from 'node:url';
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';

for (const extension of ['hwpx', 'hwp'] as const) {
  test(
    extension + ': trailing spaces share the live table carrier after two Word round trips, unless edited',
    async ({ page }) => {
      const library = dirname(createRequire(import.meta.url).resolve('@rhwp/core'));
      const { default: init, HwpDocument } = await import(pathToFileURL(join(library, 'rhwp.js')).href);
      await init({ module_or_path: await readFile(join(library, 'rhwp_bg.wasm')) });
      const fixture = HwpDocument.createEmpty();
      let source: Uint8Array;
      try {
        fixture.createBlankDocument();
        fixture.pasteHtml(
          0,
          0,
          0,
          '<p>BEFORE</p><table><tr><td style="width:220px;height:48px"><p>GRID</p></td></tr><tr><td style="width:220px;height:36px"><p>END GRID</p></td></tr></table><p>AFTER</p>',
        );
        const item = JSON.parse(fixture.getControls()).find((c) => c.ctrlId === 'tbl' && !c.list);
        fixture.setTableProperties(0, item.para, item.controlIndex, JSON.stringify({ treatAsChar: true }));
        const files = unzipSync(fixture.exportHwpx()),
          path = 'Contents/section0.xml';
        files[path] = strToU8(strFromU8(files[path]).replace('</hp:tbl>', '</hp:tbl><hp:t>  </hp:t>'));
        source = zipSync(files);
      } finally {
        fixture.free();
      }
      await page.goto('/');
      const result = await page.evaluate(
        async ({ bytes, extension }) => {
          const { HwpReaderSession } = await import('/src/hwp/reader.ts');
          const { exportEditableHwp, importEditableHwp } = await import('/src/hwp/editing.ts');
          const { exportDocx, importFile } = await import('/src/document-io.ts');
          const { parseDocumentHtml } = await import('/src/extensions.ts');
          const read = async (file: File) => {
            const reader = new HwpReaderSession();
            try {
              await reader.open(file);
              return importEditableHwp(await reader.editable(), file.name);
            } finally {
              reader.close();
            }
          };
          let doc = await read(new File([new Uint8Array(bytes)], 'sample.hwpx'));
          const out = [];
          for (let i = 0; i < 2; i++) {
            const word = await importFile(new File([await exportDocx(doc)], 'next.docx'));
            doc = { ...word.document, content: parseDocumentHtml(word.html!) };
            const tail = doc.content.content!.find((p) => p.attrs?.hwpInlineTableSpaces === 'after');
            if (!tail) throw Error('Missing tail at save ' + i);
            const saved = await exportEditableHwp(doc, extension);
            out.push([...new Uint8Array(await saved.blob.arrayBuffer())]);
            if (i === 0) doc = await read(new File([saved.blob], 'test.' + extension));
            else {
              // A long edited gap could wrap and alter the table carrier.
              // Rejoining it would disturb both lines. Keep the text separate.
              tail.content = [{ type: 'text', text: ' '.repeat(240) }];
              const extended = await exportEditableHwp(doc, extension);
              out.push([...new Uint8Array(await extended.blob.arrayBuffer())]);
              tail.content = [{ type: 'text', text: 'EDITED' }];
              const edited = await exportEditableHwp(doc, extension);
              out.push([...new Uint8Array(await edited.blob.arrayBuffer())]);
            }
          }
          return out;
        },
        { bytes: [...source], extension },
      );
      for (const [i, raw] of result.entries()) {
        const reopened = new HwpDocument(new Uint8Array(raw));
        try {
          const table = JSON.parse(reopened.getControls()).find((c) => c.ctrlId === 'tbl' && !c.list);
          const value = (n: number) => reopened.getTextRange(0, n, 0, 0xffffffff);
          expect(value(table.para)).toBe(i < 2 ? '  ' : '');
          expect(value(table.para + 1)).toBe(i < 2 ? 'AFTER' : i === 2 ? ' '.repeat(240) : 'EDITED');
          expect(value(reopened.getParagraphCount(0) - 1)).toBe('AFTER');
        } finally {
          reopened.free();
        }
      }
    },
  );
}
