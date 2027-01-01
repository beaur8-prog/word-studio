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

for (const format of ['hwpx', 'hwp'] as const)
  test(
    'continuous cover flags do not turn a later page break into a hidden ' + format + ' section',
    async ({ page }) => {
      await page.goto('/');
      const result = await page.evaluate(async (format) => {
        const { exportEditableHwp } = await import('/src/hwp/editing.ts');
        const { parseDocumentHtml } = await import('/src/extensions.ts');
        const { defaultPage } = await import('/src/types.ts');
        const { default: init, HwpDocument } = await import('/node_modules/@rhwp/core/rhwp.js');
        await init({ module_or_path: new URL('/node_modules/@rhwp/core/rhwp_bg.wasm', location.origin) });
        const body = { ...defaultPage, pageNumbers: false, header: 'REGULAR', differentFirstPage: false };
        const section = (settings: object) =>
          '<div data-section-page="' + JSON.stringify(settings).replaceAll('"', '&quot;') + '"></div>';
        const cover = {
          ...body,
          breakType: 'continuous',
          differentFirstPage: true,
          firstHeader: '',
          firstFooter: '',
        };
        const checks = [];
        for (const change of ['same', 'newHeader', 'landscape']) {
          const current = change === 'newHeader' ? { ...cover, header: 'NEW' } : cover;
          const content = parseDocumentHtml(
            '<p>Start</p>' +
              section(current) +
              '<p>Middle</p><div data-page-break="true"></div><p>Next</p>' +
              (change === 'landscape'
                ? section({ ...body, orientation: 'landscape', breakType: 'nextPage' }) + '<p>Last</p>'
                : ''),
          );
          const output = await exportEditableHwp(
            {
              format: 'word-studio',
              version: 1,
              title: 'Title',
              content,
              comments: [],
              page: body,
              updatedAt: new Date().toISOString(),
            },
            format,
          );
          const model = new HwpDocument(new Uint8Array(await output.blob.arrayBuffer()));
          try {
            const text = Array.from({ length: model.pageCount() }, (_, i) =>
              new DOMParser()
                .parseFromString(model.renderPageSvg(i), 'image/svg+xml')
                .documentElement.textContent?.replace(/\s/g, ''),
            );
            checks.push({ pages: model.pageCount(), sections: model.getSectionCount(), text });
          } finally {
            model.free();
          }
        }
        return checks;
      }, format);
      expect(result.map((r) => [r.pages, r.sections])).toEqual([
        [2, 1],
        [2, 2],
        [3, 2],
      ]);
      expect(result[0].text[0]).not.toContain('REGULAR');
      expect(result[0].text[1]).toContain('REGULAR');
      expect(result[1].text[1]).toContain('NEW');
      expect(result[2].text[2]).toContain('Last');
    },
  );

test('a continuous restart on a shared sheet keeps its printed number in both editable Hancom formats', async ({
  page,
}) => {
  await page.goto('/');
  const result = await page.evaluate(async () => {
    const { exportEditableHwp } = await import('/src/hwp/editing.ts');
    const { parseDocumentHtml } = await import('/src/extensions.ts');
    const { defaultPage } = await import('/src/types.ts');
    const { default: init, HwpDocument } = await import('/node_modules/@rhwp/core/rhwp.js');
    await init({ module_or_path: new URL('/node_modules/@rhwp/core/rhwp_bg.wasm', location.origin) });
    const marker = JSON.stringify({ ...defaultPage, breakType: 'continuous', pageNumberStart: 8 }).replaceAll(
      '"',
      '&quot;',
    );
    const br = '<div data-page-break="true"></div>';
    const content = parseDocumentHtml(
      '<p>Start</p>' +
        br +
        '<p>Before</p><div data-section-page="' +
        marker +
        '"></div><p>During</p>' +
        br +
        '<p>Next</p>',
    );
    const results = [];
    for (const kind of ['hwpx', 'hwp'] as const) {
      const output = await exportEditableHwp(
        {
          format: 'word-studio',
          version: 1,
          title: 'Counter',
          content,
          comments: [],
          page: defaultPage,
          updatedAt: new Date().toISOString(),
        },
        kind,
      );
      const model = new HwpDocument(new Uint8Array(await output.blob.arrayBuffer()));
      try {
        results.push(
          Array.from({ length: model.pageCount() }, (_, i) =>
            new DOMParser()
              .parseFromString(model.renderPageSvg(i), 'image/svg+xml')
              .documentElement.textContent?.replace(/\s/g, ''),
          ),
        );
      } finally {
        model.free();
      }
    }
    return results;
  });
  for (const pages of result) {
    expect(pages).toHaveLength(3);
    expect(pages[0]).toContain('1');
    expect(pages[1]).toContain('8');
    expect(pages[1]).toContain('BeforeDuring');
    expect(pages[2]).toContain('9');
  }
});
