import { expect, test } from '@playwright/test';

for (const mixed of [false, true]) {
  test(
    'full width groups keep physical breaks and ' + (mixed ? 'different' : 'balanced') + ' column flows',
    async ({ page }) => {
      test.setTimeout(90_000);
      await page.goto('/');
      const records = await page.evaluate(async (mixed) => {
        const { parseDocumentHtml } = await import('/src/extensions.ts');
        const { exportDocx, importFile } = await import('/src/document-io.ts');
        const { exportEditableHwp, importEditableHwp } = await import('/src/hwp/editing.ts');
        const { HwpReaderSession } = await import('/src/hwp/reader.ts');
        const page = {
          size: 'A4',
          orientation: 'portrait',
          margin: 20,
          pageNumberStart: 8,
          pageNumbers: true,
          header: 'ODD-A',
          evenHeader: 'EVEN-A',
          differentOddEven: true,
          footer: 'FOOT-A',
          evenFooter: 'FOOT-E',
          evenPageNumbers: true,
        };
        const second = {
          ...page,
          orientation: 'landscape',
          pageNumberStart: 2,
          header: 'ODD-B',
          evenHeader: 'EVEN-B',
          breakType: 'nextPage',
        };
        function flow(count: number, space: number, balance: boolean) {
          return (
            '<div data-column-count="' +
            count +
            '" data-column-space="' +
            space +
            '" data-column-balance="' +
            balance +
            '">' +
            Array.from({ length: count }, (_, k) =>
              Array.from({ length: 4 }, (_, j) => '<p>BLOCK-' + count + '-' + (k + 1) + '-' + j + ' 문단</p>').join(
                '',
              ),
            ).join('<div data-column-break="true"></div>') +
            '</div>'
          );
        }
        const content = parseDocumentHtml(
          '<p>ONE</p>' +
            flow(2, 25, !mixed) +
            '<p>END-ONE</p><div data-page-break="true"></div><p>TWO</p>' +
            '<div data-section-page="' +
            JSON.stringify(second).replaceAll('"', '&quot;') +
            '"></div>' +
            '<p>THREE</p>' +
            flow(3, 30, true) +
            '<p>END-THREE</p><div data-page-break="true"></div><p>FOUR</p>',
        );
        const word = async (doc: any) => {
          const saved = await exportDocx(doc);
          const opened = await importFile(new File([saved], 'section.docx'));
          return { ...opened.document, content: parseDocumentHtml(opened.html) };
        };
        const start = await word({
          format: 'word-studio',
          version: 1,
          title: 'Column test',
          comments: [],
          updatedAt: new Date().toISOString(),
          page,
          content,
        });
        const rows = [];
        for (const format of ['hwpx', 'hwp']) {
          let doc = start;
          for (let i = 0; i < 2; i++) {
            const result = await exportEditableHwp(doc, format);
            const reader = new HwpReaderSession();
            try {
              const info = await reader.open(new File([result.blob], 'section.' + format));
              const paints = [];
              const starts = [];
              for (let j = 0; j < info.count; j++) {
                const { svg } = await reader.page(j, 'print');
                const xml = new DOMParser().parseFromString(svg, 'image/svg+xml');
                paints.push(
                  [...xml.querySelectorAll('text')]
                    .map((t) => t.textContent)
                    .join('')
                    .replace(/\s/g, ''),
                );
                const { runs } = await reader.layoutPage(j);
                starts.push(
                  runs.filter((r) => /^BLOCK-\d-\d-0/.test(String(r.text))).map((r) => [Number(r.x), Number(r.y)]),
                );
              }
              const original = await reader.editable();
              const div = document.createElement('div');
              div.innerHTML = original.html;
              doc = await word(importEditableHwp(original, 'section.' + format));
              const tally = { papers: 0, sections: 0, columns: [] as Array<[number, number, boolean]> };
              function visit(node: any) {
                if (node.type === 'sectionBreak') tally.sections++;
                if (node.type === 'pageBreak') tally.papers++;
                if (node.type === 'columnGroup')
                  tally.columns.push([node.attrs.count, node.attrs.space, node.attrs.balance]);
                node.content?.forEach(visit);
              }
              visit(doc.content);
              rows.push({
                format,
                i,
                paints,
                starts,
                inputPages: result.wordPages,
                boundaries: div.querySelectorAll('[data-section-page]').length,
                breaks: div.querySelectorAll('[data-page-break]').length,
                ...tally,
              });
            } finally {
              reader.close();
            }
          }
        }
        return rows;
      }, mixed);
      expect(records).toHaveLength(4);
      for (const r of records) {
        expect(r).toMatchObject({
          boundaries: 1,
          breaks: 2,
          sections: 5,
          papers: 2,
          inputPages: 4,
          columns: [
            [2, 25, !mixed],
            [3, 30, true],
          ],
        });
        expect(r.paints).toHaveLength(4);
        ['EVEN-A', 'ODD-A', 'EVEN-B', 'ODD-B'].forEach((title, i) => expect(r.paints[i]).toContain(title));
        ['FOOT-E8', 'FOOT-A9', 'FOOT-E2', 'FOOT-A3'].forEach((end, i) => expect(r.paints[i]).toContain(end));
        expect(r.starts.map((s) => s.length)).toEqual([2, 0, 3, 0]);
        for (const starts of [r.starts[0], r.starts[2]])
          for (let i = 1; i < starts.length; i++) {
            expect(starts[i][0] - starts[i - 1][0]).toBeGreaterThan(200);
            expect(Math.abs(starts[i][1] - starts[i - 1][1])).toBeLessThan(1);
          }
        expect(r.paints).toEqual(records[0].paints);
      }
    },
  );
}
