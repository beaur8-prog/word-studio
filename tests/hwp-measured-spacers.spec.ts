import { test, expect } from '@playwright/test';

test('empty HWP paragraphs retain the measured start of a sheet before a label or a grid', async ({ page }) => {
  await page.goto('/');
  const results = await page.evaluate(async () => {
    const { applyHwpFlow } = await import('/src/hwp/import-flow.ts');
    return [
      'label',
      'grid',
      'gap',
      'unmeasured',
      'font',
      'newFrame',
      'otherPage',
      'tableAnchor',
      'badTop',
      'jump',
    ].map((mode) => {
      const t = document.createElement('template');
      const line = (s: string) => 'data-hwp-guide="' + s + ' 50 600" data-hwp-body-bottom="800"';
      const prior = '<p style="line-height:20px" ' + line('0 770 14 120 1') + '>앞</p>';
      const empty = (guide: string) => '<p style="line-height:20px" ' + line(guide) + '></p>';
      const story = document.createElement('div');
      story.dataset.sectionPage = JSON.stringify({ breakType: mode === 'newFrame' ? 'nextPage' : 'continuous' });
      const p = '<p ' + line('1 ' + (mode === 'gap' ? 95 : 90) + ' 14 120 1') + '>다음</p>';
      const table =
        '<table ' +
        line('1 92 80 560 0') +
        (mode === 'tableAnchor' ? ' data-table-anchor="unknown"' : '') +
        '><tr><td>예시</td></tr></table>';
      t.innerHTML =
        prior +
        empty('1 ' + (mode === 'badTop' ? 57 : 50) + ' 14 0 0') +
        (mode === 'unmeasured'
          ? '<p></p>'
          : empty(
              (mode === 'otherPage' ? 2 : 1) +
                ' ' +
                (mode === 'jump' ? 66 : 70) +
                ' ' +
                (mode === 'font' ? 29 : 14) +
                ' 0 0',
            )) +
        (['grid', 'newFrame', 'tableAnchor'].includes(mode) ? story.outerHTML + table : p);
      const targets = applyHwpFlow(t.content, false) || [];
      const cut = t.content.querySelector('[data-page-break]');
      return [targets, cut?.previousElementSibling?.textContent ?? ''];
    });
  });
  expect(results.slice(0, 2)).toEqual([
    [[2], '앞'],
    [[2], '앞'],
  ]);
  expect(results.slice(2)).toEqual(Array(8).fill([[], '']));
});

test('spacing after a wrapped picture requires a stored line and the actual inline table on the same sheet', async ({
  page,
}) => {
  await page.goto('/');
  const values = await page.evaluate(async () => {
    const { sourcePictureTableGap } = await import('/src/hwp/paragraph-layout.ts');
    return [
      'pitch',
      'em',
      'separate',
      'noImage',
      'behind',
      'inline',
      'unstored',
      'unmatched',
      'reflow',
      'cell',
    ].map((mode) => {
      const target = mode === 'em' ? 184 : 190;
      const json = JSON.stringify;
      const doc = {
        getTextRange: () => '',
        getParagraphLineMetrics: (_s: number, p: number) =>
          json({
            stored: mode !== 'unstored',
            controlCount: p === 5 ? 1 : 0,
            lines: [
              {
                height: p === 5 ? 80 : 14,
                spacing: 6,
                verticalPosition: p === 5 ? target : target - 20 + (mode === 'reflow' ? 2 : 0),
              },
            ],
          }),
        getTableProperties: () =>
          json({
            treatAsChar: mode !== 'inline',
            pageBreak: 2,
            textWrap: 'TopAndBottom',
            horzRelTo: 'Para',
            vertRelTo: 'Para',
            vertAlign: 'Top',
            outerTop: 225,
            outerBottom: 225,
          }),
        getTableDimensions: () => json({ cellCount: 1, rowCount: 1 }),
        getTableCellBboxes: () =>
          json([
            {
              cellIdx: 0,
              row: 0,
              x: 60,
              y: target + 53 + (mode === 'unmatched' ? 5 : 0),
              w: 500,
              h: 74,
              pageIndex: mode === 'separate' ? 2 : 1,
            },
          ]),
        getPageInfo: () =>
          json({ marginTop: 30, marginHeader: 20, footerArea: { y: 700 }, columns: [{ x: 60, width: 500 }] }),
        getPageControlLayout: () =>
          json({
            controls:
              mode === 'noImage'
                ? []
                : [
                    {
                      type: 'image',
                      secIdx: 0,
                      paraIdx: 1,
                      controlIdx: 0,
                      y: 110,
                      h: 89,
                      cellPath: mode === 'cell' ? [{}] : [],
                    },
                  ],
          }),
        getPictureProperties: () => json({ textWrap: mode === 'behind' ? 'Behind' : 'Square' }),
      };
      return sourcePictureTableGap(doc as never, 0, 4, 0, 1, 200) ?? 0;
    });
  });
  expect(values).toEqual([23, 17, 0, 0, 0, 0, 0, 0, 0, 0]);
});
