import { test, expect } from '@playwright/test';

test('a line measured before font substitution can use spare cell height without moving the row', async ({ page }) => {
  await page.goto('/');
  const cases = await page.evaluate(async () => {
    const { layoutRetainedHwpLines } = await import('/src/hwp-retained-lines.ts');
    const { paragraphLineOffsets } = await import('/src/paragraph-fragments.ts');
    const { hwpWrapFingerprint } = await import('/src/hwp-text-advances.ts');
    const root = document.createElement('div');
    document.body.append(root);
    const records = [];
    try {
      for (const mode of [
        'original',
        'edited',
        'short',
        'resized',
        'link',
        'field',
        'different-column',
        'native-break',
      ]) {
        const text = 'Alpha Beta';
        root.innerHTML =
          '<div class="print-content" style="position:fixed;width:320px;height:200px;top:0;left:0;padding:0"><table style="border-collapse:collapse;table-layout:fixed;width:160px"><tbody><tr><td colwidth="160" style="vertical-align:middle;padding:4px;border:0"><p style="font:16px/22px monospace;text-align:left;margin:0;white-space:break-spaces"></p></td></tr></tbody></table><div class="peer">End</div></div>';
        const p = root.querySelector('p')!,
          cell = p.closest('td')!,
          peer = root.querySelector('.peer')!;
        cell.style.height = mode === 'short' ? '24px' : '66px';
        p.innerHTML = '<strong>Alpha</strong> Beta';
        p.dataset.hwpSourceWrap = JSON.stringify({
          fingerprint: hwpWrapFingerprint(text),
          ends: [5, 9],
          fixedCell: { outer: 160, text: 152 },
        });
        if (mode === 'edited') p.lastChild!.textContent = ' Zeta';
        if (mode === 'resized') p.closest('table')!.style.width = '167px';
        if (mode === 'link') p.innerHTML = '<a href="#example">Alpha</a> Beta';
        if (mode === 'field') p.innerHTML = '<span data-document-field="PAGE">Alpha</span> Beta';
        if (mode === 'different-column') cell.setAttribute('colwidth', '156');
        if (mode === 'native-break') p.innerHTML = 'Alpha<br> Beta';
        const before = p.innerHTML,
          y = peer.getBoundingClientRect().top;
        await layoutRetainedHwpLines(root);
        records.push({
          mode,
          changed: p.innerHTML !== before,
          still: y === peer.getBoundingClientRect().top,
          ends: paragraphLineOffsets(p),
          text: p.textContent,
          breaks: p.querySelectorAll('br').length,
          bold: p.querySelector('strong')?.textContent,
        });
      }
    } finally {
      root.remove();
    }
    return records;
  });
  expect(cases[0]).toMatchObject({
    mode: 'original',
    changed: true,
    still: true,
    ends: [6],
    text: 'Alpha Beta',
    breaks: 0,
    bold: 'Alpha',
  });
  for (const item of cases.slice(1)) expect(item, item.mode).toMatchObject({ changed: false, still: true });
});

test('an untouched body line keeps font runs, source text and next position while a changed measure stays live', async ({
  page,
}) => {
  await page.goto('/');
  const cases = await page.evaluate(async () => {
    const { layoutRetainedHwpLines } = await import('/src/hwp-retained-lines.ts');
    const { paragraphLineOffsets } = await import('/src/paragraph-fragments.ts');
    const { hwpWrapFingerprint } = await import('/src/hwp-text-advances.ts');
    const root = document.createElement('div');
    document.body.append(root);
    try {
      const out = [];
      for (const mode of [
        'fit',
        'new font size',
        'changed text',
        'narrow',
        'excess ink',
        'different line count',
        'incomplete',
      ]) {
        root.innerHTML =
          '<div class="print-content" style="position:fixed;left:0;top:0;width:165px;height:275px;padding:0"><p style="font:16px/22px monospace;margin:0;text-align:left;white-space:break-spaces;overflow-wrap:normal;word-break:normal">AAAA BBBB CCCC DDDD EEEE</p><div>After</div></div>';
        const p = root.querySelector('p')!;
        const text = p.textContent!;
        const line = (start: number, i: number) => [start, 1650 * i, 1200, 1200, 1020, 450, 0, 12375, 393216];
        const lines = [line(0, 0), line(mode === 'excess ink' ? 20 : 10, 1)];
        if (mode === 'different line count') lines.push(line(15, 2));
        p.dataset.hwpFlowLine = JSON.stringify([
          12375,
          20000,
          1,
          0,
          1,
          text.length,
          0,
          [hwpWrapFingerprint(text), [], lines],
          [0, 0, 0, 0, 0, 0, 137],
        ]);
        if (mode === 'incomplete') p.dataset.hwpFlowLine = p.dataset.hwpFlowLine.slice(0, -1);
        if (mode === 'narrow') p.style.width = '155px';
        if (mode === 'new font size') p.style.fontSize = '17px';
        if (mode === 'changed text') p.textContent = text.replace('DDDD', 'DDDc');
        const initial = p.innerHTML,
          before = paragraphLineOffsets(p),
          y = p.nextElementSibling!.getBoundingClientRect().top;
        await layoutRetainedHwpLines(root);
        out.push({
          mode,
          before,
          after: paragraphLineOffsets(p),
          text: p.textContent,
          changed: initial !== p.innerHTML,
          still: y === p.nextElementSibling!.getBoundingClientRect().top,
        });
      }
      return out;
    } finally {
      root.remove();
    }
  });
  expect(cases[0]).toMatchObject({
    before: [15],
    after: [10],
    changed: true,
    text: 'AAAA BBBB CCCC DDDD EEEE',
    still: true,
  });
  for (const item of cases.slice(1)) expect(item, item.mode).toMatchObject({ changed: false, still: true });
});
