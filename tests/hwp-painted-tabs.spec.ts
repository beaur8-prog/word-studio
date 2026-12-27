import { test, expect } from '@playwright/test';

test('a hanging tab in a table retains its measured stop or a proven clipped TOC leader', async ({ page }) => {
  await page.goto('/');
  const cases = await page.evaluate(async () => {
    const { paintedCellTabStops } = await import('/src/hwp/painted-tabs.ts');
    const cell = { width: 34525, paddingLeft: 392, paddingRight: 393,
      borderLeft: { type: 1, width: 0 }, borderRight: { type: 1, width: 0 } };
    const stop = { type: 1, position: 82000, fill: 3 };
    const paragraph = { marginLeft: 20, indent: -20, marginRight: 0 };
    const last = { x: 555, w: 15, text: '\t72' };
    const probe = (tabStops = [stop], ink = last, style = paragraph, box = cell, width = 460.3, ends = [555]) =>
      paintedCellTabStops(ends, 120, width, { ...style, tabStops }, box, () => ink) ?? [];
    return {
      toc: probe(), defaultTab: probe([], last, paragraph, cell, 460.3, [158.17]),
      multi: probe([], last, { ...paragraph, indent: 0 }, cell, 460.3, [145, 200]),
      rejected: [
        probe([stop], { ...last, text: '\tA' }), probe([stop], { ...last, x: 552 }),
        probe([{ ...stop, type: 0 }]), probe([{ ...stop, position: 57000 }]),
        probe([{ ...stop, type: 99 }]), probe([stop, stop]),
        probe([], last, { ...paragraph, indent: 0 }), probe([], last, { ...paragraph, marginLeft: 0 }),
        probe([stop], last, paragraph, cell, 480), probe([stop], last, paragraph, cell, 460.3, [569.5]),
        probe([], last, paragraph, cell, 460.3, [160, 155]),
      ],
    };
  });
  // The rounded paint box alone would reject the valid 450px ink edge.
  expect(cases.toc).toEqual([{ type: 'right', leader: 'dot', position: 6733 / 15 }]);
  expect(cases.defaultTab).toEqual([{ type: 'left', position: 573 / 15 }]);
  expect(cases.multi).toEqual([{ type: 'left', position: 25 }, { type: 'left', position: 80 }]);
  expect(cases.rejected.flat()).toEqual([]);
});
