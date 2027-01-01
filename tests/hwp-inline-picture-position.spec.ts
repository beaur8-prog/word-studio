import { test, expect } from '@playwright/test';
import { readFileSync } from 'node:fs';

for (const name of ['06-image.hwp', '07-image.hwpx']) {
  test(
    name + ' preserves a measured mixed picture baseline with w:position and ordinary wrap modes',
    async ({ page }) => {
      await page.goto('/');
      const raw = readFileSync('tests/fixtures/hwp/public/' + name).toString('base64');
      const report = await page.evaluate(
        async ({ raw, name }) => {
          const { HwpReaderSession } = await import('/src/hwp/reader.ts');
          const { importEditableHwp } = await import('/src/hwp/editing.ts');
          const { parseDocumentHtml, editorExtensions } = await import('/src/extensions.ts');
          const { exportDocx, importFile, validateDocument } = await import('/src/document-io.ts');
          const { generateHTML } = await import('/node_modules/.vite/deps/@tiptap_react.js');
          const JSZip = (await import('/node_modules/.vite/deps/jszip.js')).default;
          const { createPrintLayout } = await import('/src/print-layout.ts');
          const { wordLayoutOptions } = await import('/src/word-trailing-spaces.ts');
          const reader = new HwpReaderSession();
          const rows = [];
          try {
            await reader.open(new File([Uint8Array.from(atob(raw), (s) => s.charCodeAt(0))], name));
            const original = (await reader.layoutPage(4)).runs.find((r: any) => Number.isFinite(r.imageBaseline));
            let doc = importEditableHwp(await reader.editable(), name);
            for (let i = 0; i < 3; i++) {
              const layout = await createPrintLayout(
                generateHTML(doc.content, editorExtensions),
                doc.page,
                undefined,
                undefined,
                { ...wordLayoutOptions(doc), nativeDesktop: true },
              );
              try {
                const pages = Array.from(layout.element.querySelectorAll('.print-page'));
                const inline = pages[4].querySelector(
                  '.print-content img[data-inline-image]:not([data-image-floating])',
                )!;
                const style = getComputedStyle(inline);
                const y =
                  inline.getBoundingClientRect().bottom -
                  pages[4].getBoundingClientRect().top +
                  parseFloat(style.verticalAlign);
                const modes = pages.map((p) => {
                  const img = p.querySelector('.print-content img[data-inline-image]')!;
                  const data = img?.getAttribute('data-image-floating');
                  return data ? JSON.parse(data).wrap.type : 'inline';
                });
                const blob = await exportDocx(doc);
                const xml = await (await JSZip.loadAsync(blob)).file('word/document.xml').async('string');
                const word = new DOMParser().parseFromString(xml, 'application/xml');
                const positions = Array.from(
                  word.querySelectorAll('r:has(> drawing > inline) > rPr > position'),
                ).map((element) => element.getAttribute('w:val'));
                rows.push({
                  modes,
                  positions,
                  error: Math.abs(y - Number(original?.imageBaseline)),
                  height: inline.getBoundingClientRect().height,
                  anchors: word.querySelectorAll('drawing > anchor').length,
                  other: word.querySelectorAll('r:has(> drawing > anchor) > rPr > position').length,
                });
                if (i < 2) {
                  const imported = await importFile(new File([blob], 'mixed.docx'));
                  doc = validateDocument({ ...imported.document, content: parseDocumentHtml(imported.html!) });
                }
              } finally {
                layout.dispose();
              }
            }
          } finally {
            reader.close();
          }
          return rows;
        },
        { raw, name },
      );
      for (const row of report) {
        expect(row.modes).toEqual([3, 1, 0, 0, 'inline']);
        expect(row.positions).toEqual(['-46']);
        expect(row.anchors).toBe(4);
        expect(row.other).toBe(0);
        expect(row.error).toBeLessThan(0.5);
        expect(row.height).toBeCloseTo(202.4, 1);
      }
    },
  );
}

test('an inline run position accepts Word half-points or points and will not parse injected CSS', async ({
  page,
}) => {
  await page.goto('/');
  const values = await page.evaluate(async () => {
    const { picturePosition } = await import('/src/inline-picture-position.ts');
    return ['-46', '-23pt', '0.5pt', '47', '', 0, true, 1585, '2em', '30;opacity:0', {}, 'NaN'].map(
      picturePosition,
    );
  });
  expect(values).toEqual([-46, -46, 1, 47, null, null, null, null, null, null, null, null]);
});

test('a single drawing can use its own measured half baseline without inventing a descent', async () => {
  const { sourcePicturePosition: position } = await import('../src/inline-picture-position');
  const line = { verticalPosition: 300, baseline: 18, height: 36, textHeight: 36 };
  const run = (actual: number, text = '', delta = 0) => {
    const model = {
      getParagraphLineMetrics: () =>
        JSON.stringify({ stored: true, controlCount: 1, lines: [{ ...line, baseline: line.baseline + delta }] }),
      getTextRange: () => text,
      getPageInfo: () => JSON.stringify({ marginTop: 40, marginHeader: 20 }),
      getPageTextLayout: () => '{"runs":[]}',
    } as unknown as Parameters<typeof position>[0];
    return position(model, 0, 8, 36, () => ({ type: 'image', page: 1, y: actual, h: 36 }));
  };
  expect(run(360)).toBe(-27);
  expect(run(360, ' ')).toBeNull();
  expect(run(380)).toBeNull();
  expect(run(360, '', 2)).toBeNull();
  expect(run(360, 'body')).toBeNull();
});
