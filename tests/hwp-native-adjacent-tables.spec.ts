import { expect, test } from '@playwright/test';

test('an automatic table boundary preserves the short hidden spacer and distinguishes authored breaks', async ({ page }) => {
  await page.goto('/');
  await page.locator('#root .tiptap[role="textbox"]').waitFor();
  const result = await page.evaluate(async () => {
    const { createPrintLayout } = await import('/src/print-layout.ts');
    const { hiddenEmptyLineClass } = await import('/src/page-empty-lines.ts');
    const { cssPixels } = await import('/src/hwp-cell-line.ts');
    const { defaultPage } = await import('/src/types.ts');
    const settings = { ...defaultPage, size: 'Custom' as const, width: 10 + 400 * 25.4 / 96, height: 10 + 600 * 25.4 / 96,
      margin: 5, pageNumbers: false, hideEmptyLines: true };
    const anchor = { x: 0, y: 1.88, bottom: 1.88, reference: 'paragraph', horizontal: 'margin' };
    // A 600px body has room for the 562px lead and 33px title table,
    // but the following 8pt spacer crosses its bottom edge.
    const label = '<p style="font-size:12px;line-height:562px;margin:0">Earlier source material</p>' +
      '<table data-hwp-inline-table-top="141" style="width:400px;height:32px;margin:0">' +
      '<colgroup><col style="width:400px"></colgroup><tbody><tr style="height:32px">' +
      '<td style="padding:0;line-height:16px;font-size:12px">Table title</td></tr></tbody></table>';
    const main = '<table data-table-anchor=\'' + JSON.stringify(anchor) + '\' style="width:400px;height:500px;margin:0">' +
      '<colgroup><col style="width:200px"><col style="width:200px"></colgroup>' +
      '<tbody><tr style="height:250px"><td>One</td><td>Two</td></tr>' +
      '<tr style="height:250px"><td>Three</td><td>Four</td></tr></tbody></table>';
    const observe = async (boundary: string, inside = '') => {
      const spacer = '<p style="font-size:5pt;line-height:8pt;margin:0">' + inside + '</p>';
      const layout = await createPrintLayout(label + spacer + boundary + main, settings);
      try {
        const bodies = [...layout.element.querySelectorAll<HTMLElement>('.print-content')];
        const tables = [...layout.element.querySelectorAll<HTMLTableElement>('.print-content > table')];
        const blank = layout.element.querySelector<HTMLElement>('.print-content > p.' + hiddenEmptyLineClass);
        const sheet = tables[1]?.closest<HTMLElement>('.print-page');
        return {
          pages: bodies.map(body => body.textContent),

          labelRows: tables[0]?.rows.length, rows: tables[1]?.rows.length, columns: tables[1]?.rows[0].cells.length,
          spacer: blank && [bodies.indexOf(blank.parentElement!), Math.round(cssPixels(blank.style.fontSize)! * 75),
            blank.getBoundingClientRect().height, blank.childNodes.length],
          explicit: sheet?.dataset.keepBlank === 'true', section: sheet?.dataset.sectionFirst === 'true',
          hardBreaks: layout.element.querySelectorAll('.print-content > p br').length,
        };
      } finally { layout.dispose(); }
    };
    return {
      automatic: await observe(''),
      explicit: await observe('<div data-page-break="true"></div>'),
      section: await observe('<div data-section-page=\'' + JSON.stringify(settings) + '\'></div>'),
      hardBreak: await observe('', '<br>'),
    };
  });
  for (const state of Object.values(result)) {
    expect(state.pages).toEqual(['Earlier source materialTable title', 'OneTwoThreeFour']);
    expect([state.labelRows, state.rows, state.columns]).toEqual([1, 2, 2]);
  }
  expect(result.automatic).toMatchObject({ spacer: [0, 500, 0, 0], explicit: false, section: false, hardBreaks: 0 });
  expect(result.explicit).toMatchObject({ spacer: [0, 500, 0, 0], explicit: true, section: false, hardBreaks: 0 });
  expect(result.section).toMatchObject({ spacer: [0, 500, 0, 0], explicit: true, section: true, hardBreaks: 0 });
  expect(result.hardBreak).toMatchObject({ spacer: null, explicit: false, section: false, hardBreaks: 1 });
});
