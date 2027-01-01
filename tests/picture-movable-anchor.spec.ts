import { expect, test } from '@playwright/test';

for (const format of ['hwpx', 'hwp'] as const)
  test(
    format + ' keeps moving Word picture anchors, wrap sides, asymmetric margins and the no-overlap flag',
    async ({ page }) => {
      test.setTimeout(90_000);
      await page.goto('/');
      const result = await page.evaluate(async (format) => {
        const { parseDocumentHtml, editorExtensions } = await import('/src/extensions.ts');
        const { generateHTML } = await import('/node_modules/.vite/deps/@tiptap_react.js');
        const { exportDocx, importFile } = await import('/src/document-io.ts');
        const { exportEditableHwp, importEditableHwp } = await import('/src/hwp/editing.ts');
        const { HwpReaderSession } = await import('/src/hwp/reader.ts');
        const { createPrintLayout } = await import('/src/print-layout.ts');
        const png =
          'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR4nGP4z8DwHwAFAAH/iZk9HQAAAABJRU5ErkJggg==';
        const coordinate = (relative: string, v: string | number) =>
          typeof v === 'string' ? { relative, align: v } : { relative, offset: v * 9525 };
        const cases: [string, string, number, string, string | number, string | number][] = [
          ['column', 'paragraph', 1, 'right', 91, 12],
          ['column', 'paragraph', 1, 'left', 'right', 9],
          ['column', 'paragraph', 3, '', 'center', 18],
          ['column', 'paragraph', 1, 'bothSides', 12, -12],
          ['margin', 'margin', 1, 'largest', 132, 59],
          ['margin', 'margin', 3, '', 'right', 'bottom'],
          ['margin', 'margin', 3, '', 'center', 'center'],
          ['page', 'page', 1, 'bothSides', 120, 160],
        ];
        const html = cases
          .map(([h, v, type, side, x, y], i) => {
            const geometry = {
              horizontalPosition: coordinate(h, x),
              verticalPosition: coordinate(v, y),
              allowOverlap: i === 4,
              wrap: type === 1 ? { type, side } : { type },
              margins: { left: 9 * 9525, right: 15 * 9525, top: 6 * 9525, bottom: 14 * 9525 },
            };
            return (
              '<p>Title-' +
              i +
              '</p><p>before<img alt="figure-' +
              i +
              '" width="96" height="78" data-inline-image="true" data-image-floating="' +
              JSON.stringify(geometry).replaceAll('"', '&quot;') +
              '" src="data:image/png;base64,' +
              png +
              '">after ' +
              '그림 테스트 문단입니다. '.repeat(18) +
              '</p><p>끝</p>'
            );
          })
          .join('<div data-page-break="true"></div>');
        const word = async (input: any) => {
          const saved = await exportDocx(input);
          const opened = await importFile(new File([saved], 'pictures.docx'));
          return { ...opened.document, content: parseDocumentHtml(opened.html) };
        };
        const printed = async (doc: any) => {
          const layout = await createPrintLayout(generateHTML(doc.content, editorExtensions), doc.page);
          try {
            return [...layout.element.querySelectorAll<HTMLElement>('.print-content img')].map((img) => {
              const g = JSON.parse(img.dataset.imageFloating!);
              const paper = img.closest('.print-page')!.getBoundingClientRect(),
                r = img.getBoundingClientRect();
              return {
                x: r.left - paper.left,
                y: r.top - paper.top,
                geometry: [g.horizontalPosition, g.verticalPosition, g.wrap, g.margins, g.allowOverlap],
              };
            });
          } finally {
            layout.dispose();
          }
        };
        const doc = {
          format: 'word-studio',
          version: 1,
          title: 'Pictures',
          comments: [],
          updatedAt: new Date().toISOString(),
          page: { size: 'A4', orientation: 'portrait', margin: 20, header: '', footer: '', pageNumbers: false },
          content: parseDocumentHtml(html),
        };
        let source = await word(doc);
        const input = await printed(doc),
          first = await printed(source);
        const cycles = [];
        for (let i = 0; i < 2; i++) {
          const saved = await exportEditableHwp(source, format);
          const reader = new HwpReaderSession();
          try {
            const info = await reader.open(new File([saved.blob], 'pictures.' + format));
            const pictures = [];
            for (let p = 0; p < info.count; p++) {
              const page = await reader.layoutPage(p);
              pictures.push(...page.pictures.map(({ x, y, w, h }) => ({ x, y, w, h })));
            }
            source = await word(importEditableHwp(await reader.editable(), 'pictures.' + format));
            cycles.push({ pages: info.count, pictures, output: await printed(source) });
          } finally {
            reader.close();
          }
        }
        // Inserting a paragraph before the owner must also move the picture.
        const nodes = source.content.content;
        const added = parseDocumentHtml('<p style="line-height:26px;margin:0">새 문단</p>').content[0];
        nodes.splice(1, 0, added);
        const moved = await printed(await word(source));
        return { input, first, cycles, moved };
      }, format);
      expect(result.input).toHaveLength(8);
      expect(result.first.map((k) => k.geometry)).toEqual(result.input.map((k) => k.geometry));
      for (const { pages, pictures, output } of result.cycles) {
        expect(pages).toBe(8);
        expect(pictures).toHaveLength(8);
        expect(output.map((k) => k.geometry)).toEqual(result.input.map((k) => k.geometry));
        for (const [i, reference] of result.first.entries()) {
          expect(pictures[i]).toMatchObject({ w: 96, h: 78 });
          for (const ax of ['x', 'y'] as const) {
            expect(Math.abs(reference[ax] - Number(pictures[i][ax]))).toBeLessThan(0.56);
            expect(Math.abs(reference[ax] - output[i][ax])).toBeLessThan(0.15);
          }
        }
      }
      expect(result.moved[0].y - result.first[0].y).toBeCloseTo(26, 0);
      expect(result.moved.slice(1).map((g) => g.y)).toEqual(result.cycles[1].output.slice(1).map((g) => g.y));
    },
  );
