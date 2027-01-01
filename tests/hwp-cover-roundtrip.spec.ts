import { expect, test } from '@playwright/test';

for (const format of ['hwpx', 'hwp'] as const)
  test(
    'cover and live centred folios survive two ' + format + ' cycles without a section or an extra page',
    async ({ page }) => {
      test.setTimeout(120_000);
      await page.goto('/');
      await page.evaluate(() => {
        const input = document.createElement('input');
        input.type = 'file';
        input.id = 'test-cover';
        document.body.append(input);
      });
      const input = page.locator('#test-cover');
      await input.setInputFiles('tests/fixtures/hwp/public/fsc-remarks.hwp');
      const stages = await input.evaluate(async (input: HTMLInputElement, format) => {
        const { readLocalDocument } = await import('/src/local-conversion.ts');
        const { exportDocx } = await import('/src/document-io.ts');
        const { exportEditableHwp } = await import('/src/hwp/editing.ts');
        const { createPrintLayout } = await import('/src/print-layout.ts');
        const { editorExtensions } = await import('/src/extensions.ts');
        const { generateHTML } = await import('/node_modules/.vite/deps/@tiptap_react.js');
        const { wordLayoutOptions } = await import('/src/word-trailing-spaces.ts');
        const signal = new AbortController().signal;
        const read = (blob: Blob, ext: string) => readLocalDocument(new File([blob], 'cover.' + ext), signal);
        let native = await readLocalDocument(input.files![0], signal);
        const stages = [];
        for (let cycle = 0; cycle < 3; cycle++) {
          const word = (await read(await exportDocx(native.document), 'docx')).document;
          const html = generateHTML(word.content, editorExtensions);
          const layout = await createPrintLayout(html, word.page, undefined, signal, wordLayoutOptions(word));
          try {
            const fields = Array.from(layout.element.querySelectorAll('.print-page'), (sheet) => {
              const field = sheet.querySelector<HTMLElement>('.print-footer [data-page-number="PAGE"]');
              return field ? [field.textContent, getComputedStyle(field.closest('p')!).textAlign] : null;
            });
            stages.push({
              original: native.originalPages,
              sections: word.content.content?.filter((n) => n.type === 'sectionBreak').length,
              start: word.page.pageNumberStart,
              fields,
            });
          } finally {
            layout.dispose();
          }
          if (cycle < 2) native = await read((await exportEditableHwp(word, format)).blob, format);
        }
        return stages;
      }, format);
      for (const stage of stages)
        expect(stage).toEqual({
          original: 4,
          sections: 0,
          start: 0,
          fields: [null, ['1', 'center'], ['2', 'center'], ['3', 'center']],
        });
    },
  );
