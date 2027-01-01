import { expect, test } from '@playwright/test';
import { readFile } from 'node:fs/promises';

for (const format of ['hwpx', 'hwp'] as const)
  test(
    'a one-page form keeps inline margins and an editable nested grid through two ' + format + ' cycles',
    async ({ page }) => {
      test.setTimeout(60_000);
      const bytes = [...(await readFile('tests/fixtures/hwp/public/05-return-form.hwp'))];
      await page.goto('/');
      const results = await page.evaluate(
        async ({ bytes, format }) => {
          const { readLocalDocument, measuredPages } = await import('/src/local-conversion.ts');
          const { exportDocx } = await import('/src/document-io.ts');
          const { exportEditableHwp } = await import('/src/hwp/editing.ts');
          const { editorExtensions } = await import('/src/extensions.ts');
          const { generateHTML } = await import('/node_modules/.vite/deps/@tiptap_react.js');
          const signal = new AbortController().signal;
          const open = (blob: Blob, ext: string) => readLocalDocument(new File([blob], 'form.' + ext), signal);
          const saveWord = async (doc) => (await open(await exportDocx(doc), 'docx')).document;
          const source = await open(new Blob([Uint8Array.from(bytes)]), 'hwp');
          let doc = await saveWord(source.document);
          const snapshot = async (nativePages?: number) => {
            const root = document.createElement('div');
            root.innerHTML = generateHTML(doc.content, editorExtensions);
            const all = [...root.querySelectorAll('table')];
            const cells = all[2].rows[0].cells;
            return {
              nativePages,
              pages: await measuredPages(doc, signal),
              left: all.map((t) => parseFloat(t.style.marginLeft)),
              below: all.map((t) => parseFloat(t.style.marginBottom)),
              outer: all.slice(0, 3).map((t) => [t.dataset.hwpInlineTableTop, t.dataset.hwpInlineTableBottom]),
              contents: [...cells[0].children].map((t) => t.tagName),
              nestedCells: cells[0].querySelectorAll('td,th').length,
              text: (root.textContent ?? '').replace(/\s+/g, ''),
            };
          };
          const results = [await snapshot(source.originalPages)];
          for (let i = 0; i < 2; i++) {
            const file = await exportEditableHwp(doc, format);
            const opened = await open(file.blob, format);
            doc = await saveWord(opened.document);
            results.push(await snapshot(opened.originalPages));
          }
          const base = results[0].text;
          return results.map(({ text, ...info }) => ({ ...info, intact: text.length > 0 && text === base }));
        },
        { bytes, format },
      );
      for (const current of results) {
        expect(current.nativePages).toBe(1);
        expect(current.pages).toBe(1);
        expect(current.intact).toBe(true);
        expect(current.outer).toEqual(Array(3).fill(['140', '140']));
        expect(current.contents).toEqual(['TABLE']);
        expect(current.nestedCells).toBe(6);
        [22.7333, 28.3333, 1.9333, 0].forEach((value, i) => expect(current.left[i]).toBeCloseTo(value, 1));
        [7.2, 8.2667, 0, 0].forEach((value, i) => expect(current.below[i]).toBeCloseTo(value, 1));
      }
    },
  );
