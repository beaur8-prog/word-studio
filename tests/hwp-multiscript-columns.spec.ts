import { expect, test, type Locator } from '@playwright/test';
import path from 'node:path';

async function measured(root: Locator) {
  return root.evaluate(async root => {
    const { paragraphLineOffsets } = await import('/src/paragraph-fragments.ts');
    const { parseHwpSourceWrap } = await import('/src/hwp-text-advances.ts');
    const multi = [...root.querySelectorAll<HTMLElement>('p[data-hwp-source-wrap*="authoredColumnRuns"]')].filter(p =>
      parseHwpSourceWrap(p.dataset.hwpSourceWrap)?.authoredColumnRuns?.runs.some(run => run.scale === 100));
    return multi.map(p => ({ text: p.textContent, lines: paragraphLineOffsets(p).length + 1 }));
  });
}

test('native mixed-script columns stay within their original sheet after editing and two Word saves', async ({ page }, info) => {
  test.setTimeout(180_000);
  await page.goto('/');
  const open = page.locator('input[type=file]').first();
  await open.setInputFiles(path.resolve('tests/fixtures/hwp/public/07-english-exam.hwp'));
  await expect(page.getByTestId('hwp-page-count')).toHaveText('/ 8', { timeout: 30_000 });
  await page.getByRole('button', { name: 'Word 화면에서 편집' }).click();
  const editor = page.getByRole('textbox', { name: '문서 편집 영역' });
  const status = page.getByRole('button', { name: /\/8 페이지$/ });
  let expected: { text: string | null; lines: number }[] = [];
  for (let save = 0; save <= 2; save++) {
    await expect(editor.locator('[data-column-count="2"]').first()).toBeVisible({ timeout: 35_000 });
    await expect.poll(async () => (await measured(editor)).length, { timeout: 10_000 }).toBeGreaterThanOrEqual(2);
    if (!save) expected = (await measured(editor)).map(item => ({ ...item, lines: 1 }));
    await expect.poll(() => measured(editor), { timeout: 15_000 }).toEqual(expected);
    await expect(status).toBeVisible({ timeout: 20_000 });
    if (!save) {
      const paragraph = editor.locator('p').filter({ hasText: expected[0].text! }).first();
      await paragraph.click();
      await page.keyboard.insertText('QA-EDIT');
      await expect(editor).toContainText('QA-EDIT');
      await expect(editor.locator('p').filter({hasText:'QA-EDIT'}).locator('[data-hwp-source-advance-run]')).toHaveCount(0);
      await page.keyboard.press('ControlOrMeta+z');
      await expect.poll(() => measured(editor), { timeout: 15_000 }).toEqual(expected);
      await expect(status).toBeVisible({ timeout: 20_000 });
    }
    if (save === 2) break;
    const download = page.waitForEvent('download', {timeout:30_000});
    await page.keyboard.press('ControlOrMeta+s');
    const title = 'mixed-columns-' + (save+1);
    const output = info.outputPath(title + '.docx');
    await (await download).saveAs(output);
    await open.setInputFiles(output);
    await expect(page.getByRole('textbox', {name:'문서 제목'})).toHaveValue(title, {timeout:30_000});
  }
  await page.getByRole('button', { name: '파일', exact: true }).click();
  await page.locator('.backstage-nav button').filter({ hasText: '인쇄 미리보기' }).click();
  const sheets = page.locator('.print-page .print-content');
  await expect(sheets).toHaveCount(8, { timeout: 20_000 });
  expect(await measured(sheets.first().locator('xpath=../..'))).toEqual(expected);
});
