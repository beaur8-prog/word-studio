import { expect, test } from '@playwright/test';

test('an intact nested table uses the painted face for its final line box when the observed cell height is recovered', async ({page}) => {
  await page.goto('/');
  const results = await page.evaluate(async () => {
    const {layoutHwpContainerTerminal} = await import('/src/hwp-container-terminal.ts');
    const {sealHwpRowReserves} = await import('/src/hwp-row-reserve.ts');
    const {layoutHwpCellLines} = await import('/src/hwp-cell-line-metrics.ts');
    const {paragraphLineOffsets} = await import('/src/paragraph-fragments.ts');
    const {hwpWrapFingerprint, normalizeHwpWrapText} = await import('/src/hwp-text-advances.ts');
    // The paragraph strut and the glyphs use different ascent/descent metrics.
    const url = 'url("/node_modules/@fontsource/noto-sans-kr/files/noto-sans-kr-latin-400-normal.woff2")';
    const face = new FontFace('Container strut', url, {ascentOverride:'65%', descentOverride:'35%', lineGapOverride:'0%'});
    const drawn = new FontFace('Drawn glyphs', url, {ascentOverride:'90%', descentOverride:'20%', lineGapOverride:'0%'});
    for (const font of [face, drawn]) document.fonts.add(await font.load());
    const root = document.createElement('div');
    document.body.append(root);
    try {
      return ['source', 'edited', 'wrong height', 'changed ends', 'already compact'].map(mode => {
        root.innerHTML = '<table style="width:172px;table-layout:fixed;border-collapse:collapse"><tbody>' +
          '<tr data-row-split="avoid"><td colwidth="172" style="border:1px solid;padding:2px;vertical-align:middle">' +
          '<table><tbody><tr><td><p>Nested</p></td></tr></tbody></table>' +
          '<p data-hwp-korean-serif-strut="true" data-hwp-cell-line="1 Percent 16 26 16 26" style="margin:0;font:16px/26px Drawn glyphs">' +
          '<span style="font-family:Drawn glyphs;line-height:16px">An editable line of words with another line below</span></p></td></tr></tbody></table>';
        const table = root.querySelector('table')!, row = table.rows[0], cell = row.cells[0];
        const tail = () => cell.lastElementChild as HTMLParagraphElement;
        const original = tail().cloneNode(true) as HTMLParagraphElement;
        layoutHwpCellLines(tail());
        const height = cell.getBoundingClientRect().height;
        const text = tail().textContent!;
        const ends = [...paragraphLineOffsets(tail()), text.length].map(offset => normalizeHwpWrapText(text.slice(0, offset)).length);
        tail().replaceWith(original);
        if (mode !== 'already compact') tail().style.fontFamily = '"Container strut"';
        if (mode === 'changed ends') ends[0]--;
        tail().dataset.hwpSourceWrap = JSON.stringify({fingerprint: hwpWrapFingerprint(text), ends, cellWidth: {outer:172,text:167}});
        row.style.height = height + 'px';
        row.dataset.hwpRowReserve = '3 ' + height + ' ' + (mode === 'wrong height' ? height - 4 : height);
        sealHwpRowReserves(root);
        if (mode === 'edited') tail().firstElementChild!.append(' changed');
        layoutHwpCellLines(tail());
        const before = cell.getBoundingClientRect().height, prior = tail(), initialText = prior.textContent;
        layoutHwpContainerTerminal(table);
        return {height, before, after:cell.getBoundingClientRect().height, changed:tail() !== prior,
          lines:ends.length, preserved:tail().textContent === initialText};
      });
    } finally {root.remove();document.fonts.delete(face);document.fonts.delete(drawn);}
  });
  expect(results[0].lines).toBeGreaterThan(1);
  expect(results[0].before).toBeGreaterThan(results[0].height + 1);
  expect(results[0]).toMatchObject({changed:true, preserved:true});
  expect(results[0].after).toBeCloseTo(results[0].height, 1);
  for (const control of results.slice(1)) expect(control).toMatchObject({changed:false, after:control.before, preserved:true});
});
