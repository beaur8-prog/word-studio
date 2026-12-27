import { test, expect } from '@playwright/test';

test('fixed HWP cells use only same-height source lines and release them on edits', async ({ page }) => {
  await page.goto('/');
  const states = await page.evaluate(async () => {
    const { fixedHwpCellWrap } = await import('/src/hwp-text-advances.ts');
    const { layoutHwpFittedCellLineEnds } = await import('/src/hwp-source-cell-lines.ts');
    const { paragraphLineOffsets } = await import('/src/paragraph-fragments.ts');
    const text = 'ABCDEFGHIJKLMNOPQRSTUVWXYZ1234';
    const root = document.createElement('section');
    document.body.appendChild(root);
    try {
      return ['unchanged', 'edited', 'width', 'different lines', 'overflow', 'autofit',
        'body line', 'numbered', 'auto width', 'missing grid', 'foreign grid'].map(change => {
        root.innerHTML = '<div class="print-content" style="position:static;width:360px;height:200px;">' +
          '<table style="border-collapse:collapse;table-layout:fixed;width:180px"><colgroup><col style="width:180px"></colgroup>' +
          '<tbody><tr><td colwidth="180" style="padding:0;border:none"><p style="font:16px/24px monospace;margin:0;' +
          'word-break:break-all;text-align:left"><span></span></p></td></tr></tbody></table></div>';
        const p = root.querySelector('p')!, td = root.querySelector('td')!;
        const table = root.querySelector('table')!;
        p.firstElementChild!.textContent = change === 'edited' ? text.replace('B', 'C') : text;
        const before = paragraphLineOffsets(p), height = p.getBoundingClientRect().height;
        const cut = before[0] - 1;
        const starts = change === 'different lines' ? [0, 10, 20] : [0, change === 'overflow' ? 2 : cut];
        p.dataset.hwpSourceWrap = fixedHwpCellWrap({ stored: true, controlCount: 0,
          lines: starts.map(textStart => ({ textStart, width: 180 })) }, () => text, 180)!;
        if (change === 'width') td.setAttribute('colwidth', '179');
        if (change === 'autofit') table.dataset.wordTableLayout = 'autofit';
        if (change === 'body line') p.dataset.hwpBodyLine = 'true';
        if (['numbered', 'auto width', 'missing grid', 'foreign grid'].includes(change)) {
          table.dataset.wordTableLayout = 'autofit';
          const witness = table.insertRow().insertCell();
          witness.dataset.wordNoWrapDxa = '2700';
          witness.style.whiteSpace = 'nowrap';
          witness.textContent = '1.';
          if (change === 'auto width') table.dataset.wordTableWidthAuto = 'true';
          if (change === 'missing grid') table.querySelector('col')!.style.width = '';
          if (change === 'foreign grid') {
            const foreign = document.createElement('table');
            table.after(foreign);
            foreign.insertRow().append(witness);
          }
        }
        layoutHwpFittedCellLineEnds(root);
        return { change, before, cut, after: paragraphLineOffsets(p),
          projected: !!p.querySelector('wbr'), hard: !!p.querySelector('br'),
          transparent: p.firstElementChild instanceof HTMLSpanElement && p.firstElementChild.style.display === 'contents',
          height, afterHeight: p.getBoundingClientRect().height, text: p.textContent };
      });
    } finally { root.remove(); }
  });
  for (const state of states) {
    const accepted = ['unchanged', 'numbered', 'body line'].includes(state.change);
    expect(state.transparent, state.change).toBe(state.change === 'body line');
    expect(state.before, state.change).toHaveLength(1);
    expect(state.after, state.change).toEqual(accepted ? [state.cut] : state.before);
    expect(state.projected, state.change).toBe(accepted);
    expect(state.hard).toBe(false);
    expect(state.afterHeight).toBe(state.height);
    expect(state.text).toBe((state.change === 'edited' ? 'ACC' : 'ABC') + 'DEFGHIJKLMNOPQRSTUVWXYZ1234');
  }
});
