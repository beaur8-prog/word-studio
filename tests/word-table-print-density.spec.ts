import { expect, test } from '@playwright/test';

// Playwright's emulated deviceScaleFactor changes the JavaScript property
// without necessarily changing Chromium's border snapping. Start the real
// renderer at each scale and let the native viewport keep that scale.
for (const scale of [1.25, 1.5]) test('AutoFit reserves the printed border at ' + scale + ' scale', async ({ playwright, baseURL, channel }) => {
  const browser = await playwright.chromium.launch({ channel, args: ['--force-device-scale-factor=' + scale] });
  try {
    const page = await browser.newPage({ viewport: null, baseURL });
    await page.goto('/');
    const result = await page.evaluate(async () => {
      const { layoutWordAutoFitTables } = await import('/src/word-table-autofit.ts');
      const { layoutWordLines } = await import('/src/word-line-metrics.ts');
      const host = document.body.appendChild(document.createElement('div'));
      host.className = 'print-layout';
      const cell = (s: string) => '<td colwidth="30" data-word-cell-width-auto="true" style="padding:0;border:0.5pt solid black">' +
        '<p data-word-paragraph-style="Normal" data-word-line-rule="auto" data-word-line="1" ' +
        'style="font:12pt Arial;line-height:20px;margin:0"><span>' + s + '</span></p></td>';
      host.innerHTML = '<div class="tiptap print-content" style="width:600px;padding:0">' +
        '<table data-word-table-layout="autofit" data-word-table-width-auto="true" style="border-collapse:collapse">' +
        '<colgroup><col><col></colgroup><tbody><tr>' + cell('Number of items') + cell('Repair type') + '</tr></tbody></table></div>';
      await document.fonts.ready;
      const first = host.querySelector('td')!;
      const p = first.querySelector('p')!;
      p.id = 'measured-grid-line';
      const rule = parseFloat(getComputedStyle(first).borderLeftWidth);
      layoutWordLines(host);
      layoutWordAutoFitTables(host, true);
      const col = host.querySelector('col')!;
      const text = p.querySelector('span')!;
      return { ratio: devicePixelRatio, rule, space: parseFloat(col.style.width) - text.getBoundingClientRect().width,
        screenMargin: parseFloat(getComputedStyle(p).marginBottom), grid: first.getAttribute('colwidth'),
        border: first.style.borderLeftWidth, lines: text.getClientRects().length };
    });
    // A platform that ignores the Chromium switch cannot reproduce this case.
    if (process.platform !== 'win32') test.skip(Math.abs(result.ratio - scale) > .01, 'Unsupported native scale');
    expect(result.ratio).toBeCloseTo(scale, 3);
    expect(result.rule).toBeCloseTo(1 / scale, 3);
    expect(result.space).toBeCloseTo(1, 1);
    expect(result.screenMargin).toBeCloseTo(2 / 3 - result.rule, 2);
    expect([result.grid, result.border, result.lines]).toEqual(['30', '0.5pt', 1]);
    await page.emulateMedia({ media: 'print' });
    const margin = await page.locator('#measured-grid-line').evaluate(p => parseFloat(getComputedStyle(p).marginBottom));
    expect(margin).toBeCloseTo(2 / 3 - 1, 2);
  } finally { await browser.close(); }
});
