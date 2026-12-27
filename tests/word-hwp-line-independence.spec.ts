import { expect, test } from '@playwright/test';

// The same print pass can contain Word paragraphs and retained HWP cell metrics.
// Vary each policy separately, then restore the input to check for stale state.
for (const scale of [1, 1.25, 1.5]) {
  test.describe(`mixed Word and HWP spacing at ${scale}x`, () => {
    test.use({ deviceScaleFactor: scale });

    test('Word automatic leading and HWP terminal height stay independent', async ({ page }) => {
      await page.goto('/');
      const results = await page.evaluate(async () => {
        const { createPrintLayout } = await import('/src/print-layout.ts');
        const { defaultPage } = await import('/src/types.ts');
        const { encodeHwpCellLine } = await import('/src/hwp-cell-line.ts');

        async function measure(auto: number, end: number) {
          // 276 in DOCX means 1.15 lines in auto mode, 13.8 pt in the other modes.
          // The last line is the cell's base height in both source variants.
          const cell = encodeHwpCellLine({ rule: 'Percent', font: 14.7, advance: 19.1, end, base: end });
          const rows = [
            `<p data-word-line-rule="auto" data-word-line="${auto}" style="font:14px monospace">자동 ABC</p>`,
            '<p data-word-line-rule="exact" data-word-line="13.8pt" style="font:14px/13.8pt monospace">고정 ABC</p>',
            '<p data-word-line-rule="atLeast" data-word-line="13.8pt" style="font:28px monospace">최소 ABC</p>',
            `<p data-hwp-cell-line="${cell}" style="font:14.7px monospace">한글 ABC</p>`,
          ];
          const html = '<table style="table-layout:fixed;width:400px"><tbody>' +
            rows.map(p => '<tr><td>' + p + '</td></tr>').join('') + '</tbody></table>';
          const layout = await createPrintLayout(html, defaultPage, undefined, undefined, { nativeDesktop: true });
          try {
            const paragraphs = [...layout.element.querySelectorAll<HTMLElement>('.print-content td p')];
            return {
              pages: layout.pages,
              text: paragraphs.map(p => p.textContent),
              heights: paragraphs.map(p => parseFloat(getComputedStyle(p).lineHeight)),
            };
          } finally {
            layout.dispose();
          }
        }
        return [await measure(1.15, 14.7), await measure(1.5, 14.7),
          await measure(1.15, 17), await measure(1.15, 14.7)];
      });

      const [initial, word, hwp, restored] = results;
      for (const result of results) {
        expect(result.pages).toBe(1);
        expect(result.text).toEqual(['자동 ABC', '고정 ABC', '최소 ABC', '한글 ABC']);
        expect(result.heights[1]).toBeCloseTo(13.8 * 4 / 3, 2);
        expect(result.heights[2]).toBeGreaterThan(result.heights[1]);
      }
      expect(initial.heights[3]).toBeCloseTo(14.7, 2);
      expect(word.heights[0] / initial.heights[0]).toBeCloseTo(1.5 / 1.15, 3);
      expect(word.heights.slice(1)).toEqual(initial.heights.slice(1));
      expect(hwp.heights.slice(0, 3)).toEqual(initial.heights.slice(0, 3));
      expect(hwp.heights[3]).toBeCloseTo(17, 2);
      expect(restored).toEqual(initial);
    });
  });
}
