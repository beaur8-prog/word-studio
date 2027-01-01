import { expect, test } from '@playwright/test';
import { readFile } from 'node:fs/promises';

for (const format of ['hwpx', 'hwp'] as const) {
  test(
    'a multi-sheet form retains the merged child grids and paints all nested paragraphs after two ' +
      format +
      ' saves',
    async ({ page }) => {
      test.setTimeout(240_000);
      const bytes = [...(await readFile('tests/fixtures/hwp/standard-lease.hwp'))];
      await page.goto('/');
      const snapshots = await page.evaluate(
        async ({ bytes, format }) => {
          const { exportDocx } = await import('/src/document-io.ts');
          const { editorExtensions } = await import('/src/extensions.ts');
          const { generateHTML } = await import('/node_modules/.vite/deps/@tiptap_react.js');
          const { exportEditableHwp, importEditableHwp } = await import('/src/hwp/editing.ts');
          const { HwpReaderSession } = await import('/src/hwp/reader.ts');
          const { readLocalDocument, measuredPages } = await import('/src/local-conversion.ts');
          const signal = new AbortController().signal;
          const all = [];
          let file = new File([Uint8Array.from(bytes)], 'nested.hwp');
          for (let index = 0; index <= 2; index++) {
            const session = new HwpReaderSession();
            const pages = [],
              tables = [];
            let source;
            try {
              const { count } = await session.open(file);
              for (let i = 0; i < count; i++) {
                const layout = await session.layoutPage(i);
                const paragraphs = new Map<string, string>();
                for (const run of layout.runs) {
                  const text = String(run.text).replace(/\s/gu, '');
                  if (!text) continue;
                  const key = JSON.stringify([run.secIdx, run.paraIdx, run.cellPath]);
                  paragraphs.set(key, (paragraphs.get(key) ?? '') + text);
                }
                pages.push([...paragraphs.values()].sort());
                tables.push(layout.tables.map((t) => ({ x: t.x, w: t.w, cells: t.cells.length })));
              }
              source = importEditableHwp(await session.editable(), file.name);
            } finally {
              session.close();
            }
            const word = await readLocalDocument(new File([await exportDocx(source)], 'nested.docx'), signal);
            const dom = document.createElement('div');
            dom.innerHTML = generateHTML(word.document.content, editorExtensions);
            const grids = [...dom.querySelectorAll('table')];
            const widths = grids[5].rows[15].cells[0].getAttribute('colwidth');
            const pageCount = await measuredPages(word.document, signal);
            all.push({ pages, tables, widths, pageCount });
            if (index < 2)
              file = new File([(await exportEditableHwp(word.document, format)).blob], 'nested.' + format);
          }
          return all.map(({ pages, tables, widths, pageCount }) => ({
            pageCount,
            nativeCount: pages.length,
            widths,
            paragraphCount: pages.flat().length,
            unchanged: JSON.stringify(pages) === JSON.stringify(all[0].pages),
            shape: tables.map((ts) => ts.map((t) => t.cells)),
            firstX: tables[0][0].x,
            firstChild: tables[0][1].w,
            secondChild: tables[1][1].w,
          }));
        },
        { bytes, format },
      );
      const first = snapshots[0];
      expect(first.paragraphCount).toBe(222);
      expect(first.widths).toBe('121,107,16,70,19,42,40,91,132');
      for (const stage of snapshots) {
        expect(stage.nativeCount).toBe(6);
        expect(stage.pageCount).toBe(6);
        expect(stage.shape).toEqual(first.shape);
        expect(stage.unchanged).toBe(true);
        expect(stage.firstX).toBeCloseTo(first.firstX, 0);
        expect(stage.widths).toBe(first.widths);
        expect(Math.abs(stage.firstChild - first.firstChild)).toBeLessThan(2);
        expect(Math.abs(stage.secondChild - first.secondChild)).toBeLessThan(2);
      }
    },
  );
}
