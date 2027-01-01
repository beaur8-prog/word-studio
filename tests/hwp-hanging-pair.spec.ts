import { expect, test, type Locator } from '@playwright/test';
import path from 'node:path';

const paired = 'p[data-hwp-source-wrap*="terminalInk"]:has(br:not(.ProseMirror-trailingBreak))';
const title = '^[가-힣]+·[가-힣]+·[0-9][가-힣]+$';

async function layout(root: Locator) {
  return root.evaluate(async (root, { paired, title }) => {
    const { paragraphLineOffsets } = await import('/src/paragraph-fragments.ts');
    const { hangingPairBottom } = await import('/src/hwp-body-end-editor.ts');
    const targets = [...root.querySelectorAll<HTMLElement>(paired)];
    const headings = [...root.querySelectorAll<HTMLElement>('td p,th p')].filter(p => new RegExp(title).test(p.textContent ?? ''));
    return {
      titles: headings.map(p => paragraphLineOffsets(p).length + 1),
      pairs: targets.map(p => {
        const pitch = parseFloat(getComputedStyle(p).lineHeight);
        const room = pitch * 2 - 0.1;
        const accepted = hangingPairBottom(p, 1, room);
        const tooShort = hangingPairBottom(p, 1, pitch);
        return { accepted: !!accepted && accepted <= room, rejected: tooShort === undefined };
      })
    };
  }, { paired, title });
}

test('a proved manual break consumes only its ink at a page edge and a scaled label stays on one line', async ({ page }, info) => {
  test.setTimeout(200_000);
  await page.goto('/');
  const open = page.locator('input[type=file]').first();
  await open.setInputFiles(path.resolve('tests/fixtures/hwp/public/mofe-budget.hwpx'));
  await expect(page.getByTestId('hwp-page-count')).toHaveText('/ 11', { timeout: 30_000 });
  await page.getByRole('button', { name: 'Word 화면에서 편집' }).click();
  const editor = page.getByRole('textbox', { name: '문서 편집 영역' });
  const status = page.getByRole('button', { name: /\/11 페이지$/ });
  for (let save = 0; save <= 2; save++) {
    await expect(editor.locator(paired).first()).toBeAttached({ timeout: 35_000 });
    await expect.poll(async () => (await layout(editor)).titles, { timeout: 12_000 }).toEqual([1]);
    await expect(status).toBeVisible({ timeout: 20_000 });
    if (!save) {
      const p = editor.locator('p').filter({ hasText: new RegExp(title) }).first();
      await p.click();
      await page.keyboard.insertText('QA-EDIT');
      await expect(editor).toContainText('QA-EDIT');
      await expect(editor.locator('p').filter({ hasText: 'QA-EDIT' }).locator('[data-hwp-source-advance-run]')).toHaveCount(0);
      await page.keyboard.press('ControlOrMeta+z');
      await expect.poll(async () => (await layout(editor)).titles, { timeout: 12_000 }).toEqual([1]);
      await expect(status).toBeVisible({ timeout: 20_000 });
    }
    if (save === 2) break;
    const download = page.waitForEvent('download', { timeout: 30_000 });
    await page.keyboard.press('ControlOrMeta+s');
    const id = 'pair-' + (save + 1);
    const output = info.outputPath(id + '.docx');
    await (await download).saveAs(output);
    await open.setInputFiles(output);
    await expect(page.getByRole('textbox', { name: '문서 제목' })).toHaveValue(id, { timeout: 30_000 });
  }
  await page.getByRole('button', { name: '파일', exact: true }).click();
  await page.locator('.backstage-nav button').filter({ hasText: '인쇄 미리보기' }).click();
  const sheets = page.locator('.print-layout.preview .print-page .print-content');
  await expect(sheets).toHaveCount(11, { timeout: 20_000 });
  const result = await layout(sheets.first().locator('xpath=../..'));
  expect(result.titles).toEqual([1]);
  expect(result.pairs.length).toBeGreaterThanOrEqual(2);
  expect(result.pairs.filter(p => p.accepted).length).toBeGreaterThanOrEqual(2);
  expect(result.pairs.every(p => p.rejected)).toBeTruthy();
});

test('centred grid labels and nested inline illustrations keep their source sheets across saves', async ({ page }, info) => {
  test.setTimeout(430_000);
  await page.goto('/');
  const open = page.locator('input[type=file]').first();
  await open.setInputFiles(path.resolve('tests/fixtures/hwp/public/mss-funding-guidance.hwpx'));
  await expect(page.getByTestId('hwp-page-count')).toHaveText('/ 48', { timeout: 40_000 });
  await page.getByRole('button', { name: 'Word 화면에서 편집' }).click();
  const editor = page.getByRole('textbox', { name: '문서 편집 영역' });
  const status = page.getByRole('button', { name: /\/48 페이지$/ });
  const label = /^\([가-힣 ]+·[가-힣]+·[가-힣 ]+\)$/;
  const labels = editor.locator('td > p[data-hwp-source-wrap*="cellWidth"]').filter({ hasText: label });
  const sizes = (root: Locator) => root.evaluate(box => {
    const groups = [...box.querySelectorAll<HTMLElement>('table table p[data-word-text-alignment="top"]')]
      .filter(p => p.textContent?.trim() && p.querySelector('img[data-inline-image]'));
    return groups.map(p => Math.round(parseFloat(getComputedStyle(p).lineHeight) * 10));
  });
  const expected = expect.arrayContaining([192, 176]);
  for (let save = 0; save <= 2; save++) {
    await expect(labels.first()).toBeAttached({ timeout: 65_000 });
    await expect.poll(() => labels.evaluateAll(async labels => {
      const { paragraphLineOffsets } = await import('/src/paragraph-fragments.ts');
      return labels.filter(p => paragraphLineOffsets(p as HTMLElement).length === 0).length;
    }), { timeout: 20_000 }).toBeGreaterThanOrEqual(2);
    await expect(status).toBeVisible({ timeout: 45_000 });
    expect(await sizes(editor)).toEqual(expected);
    if (save === 2) break;
    const download = page.waitForEvent('download', { timeout: 60_000 });
    await page.keyboard.press('ControlOrMeta+s');
    const id = 'illustrations-' + (save + 1);
    const output = info.outputPath(id + '.docx');
    await (await download).saveAs(output);
    await open.setInputFiles(output);
    await expect(page.getByRole('textbox', { name: '문서 제목' })).toHaveValue(id, { timeout: 65_000 });
  }
  await page.getByRole('button', { name: '파일', exact: true }).click();
  await page.locator('.backstage-nav button').filter({ hasText: '인쇄 미리보기' }).click();
  const sheets = page.locator('.print-layout.preview .print-page .print-content');
  await expect(sheets).toHaveCount(48, { timeout: 50_000 });
  expect(await sizes(sheets.nth(45))).toEqual(expected);
});

test('a headerless grid only defers its intact source row while the text and geometry still match', async ({ page }, info) => {
  test.setTimeout(310_000);
  await page.goto('/');
  const open = page.locator('input[type=file]').first();
  await open.setInputFiles(path.resolve('tests/fixtures/hwp/public/04-language-plan.hwp'));
  await expect(page.getByTestId('hwp-page-count')).toHaveText('/ 35', { timeout: 30_000 });
  await page.getByRole('button', { name: 'Word 화면에서 편집' }).click();
  const editor = page.getByRole('textbox', { name: '문서 편집 영역' });
  const selector = 'table:not(:has(th)) tr[data-hwp-intact-top-row*="paintedBoundary"][data-row-split="allow"]';
  for (let save = 0; save <= 2; save++) {
    await expect(editor.locator(selector).first()).toBeAttached({ timeout: 50_000 });
    await expect(page.getByRole('button', { name: /\/35 페이지$/ })).toBeVisible({ timeout: 40_000 });
    if (save === 2) break;
    const download = page.waitForEvent('download', { timeout: 55_000 });
    await page.keyboard.press('ControlOrMeta+s');
    const id = 'row-evidence-' + (save + 1);
    const output = info.outputPath(id + '.docx');
    await (await download).saveAs(output);
    await open.setInputFiles(output);
    await expect(page.getByRole('textbox', { name: '문서 제목' })).toHaveValue(id, { timeout: 45_000 });
  }
  await page.getByRole('button', { name: '파일', exact: true }).click();
  await page.locator('.backstage-nav button').filter({ hasText: '인쇄 미리보기' }).click();
  const sheets = page.locator('.print-layout.preview .print-page .print-content');
  await expect(sheets).toHaveCount(35, { timeout: 45_000 });
  // A transparent empty paragraph above a mixed title contributes height,
  // but no ink. Keep all three originals' line ends after the second save.
  for (const [sheet, ends] of [[20, [34, 64, 90]], [23, [32, 65, 94]], [26, [28, 54]]] as const) {
    const item = sheets.nth(sheet-1).locator('p[data-hwp-source-wrap*="'+JSON.stringify(ends)+'"]');
    await expect(item).toHaveCount(1);
    expect(await item.evaluate(async p => {
      const { paragraphLineOffsets } = await import('/src/paragraph-fragments.ts');
      const { normalizeHwpWrapText } = await import('/src/hwp-text-advances.ts');
      const text = p.textContent!;
      return [...paragraphLineOffsets(p as HTMLElement),text.length].map(i => normalizeHwpWrapText(text.slice(0,i)).length);
    }), 'wraps on sheet '+sheet).toEqual(ends);
  }
  const row = sheets.nth(31).locator(selector).first();
  await expect(row).toBeAttached();
  expect(await row.evaluate(async r => {
    const { matchesHwpIntactTopRow } = await import('/src/hwp-intact-row.ts');
    const tr = r as HTMLTableRowElement;
    const fits = () => matchesHwpIntactTopRow(tr, tr.getBoundingClientRect().height, 1, true);
    const intact = fits();
    const more = tr.cells[0].querySelector('p')!.appendChild(document.createTextNode('edit'));
    const edited = fits();
    more.remove();
    return [intact, edited, fits(), tr.cells.length];
  })).toEqual([true, false, true, 5]);
});
