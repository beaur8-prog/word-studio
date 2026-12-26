import { expect, test } from '@playwright/test';
import fs from 'node:fs/promises';
import path from 'node:path';

for (const [name, pages] of [['standard-lease', 6], ['deposit-guarantee-consent', 2]] as const) {
  test(name + ' keeps the text of each HWP sheet after DOCX save and reopen', async ({ page }, info) => {
    const source = path.resolve('tests/fixtures/hwp', name + '.hwp');
    await page.goto('/');
    const input = page.locator('input[type=file]').first();
    await input.setInputFiles(source);
    await expect(page.getByTestId('hwp-page-count')).toHaveText('/ ' + pages);
    await page.getByRole('button', { name: 'Word 화면에서 편집' }).click();
    const editor = page.getByRole('textbox', { name: '문서 편집 영역' });
    await expect(editor.locator('table').first()).toBeVisible();
    const status = page.getByRole('button', { name: new RegExp('/' + pages + ' 페이지$') });
    await expect(status).toBeVisible();
    const pending = page.waitForEvent('download');
    await page.keyboard.press('ControlOrMeta+s');
    const saved = await pending;
    expect(saved.suggestedFilename()).toBe(name + '.docx');
    const output = info.outputPath(name + '-saved.docx');
    await saved.saveAs(output);
    await input.setInputFiles(output);
    await expect(page.getByRole('textbox', { name: '문서 제목' })).toHaveValue(name + '-saved');
    await expect(status).toBeVisible();
    const expected = await page.evaluate(async bytes => {
      const { HwpReaderSession } = await import('/src/hwp/reader.ts');
      const reader = new HwpReaderSession();
      try {
        const { count } = await reader.open(new File([new Uint8Array(bytes)], 'form.hwp'));
        const text = [];
        for (let i = 0; i < count; i++) text.push((await reader.pageText(i)).replace(/\s/g, ''));
        return text;
      } finally { reader.close(); }
    }, [...await fs.readFile(source)]);
    await page.getByRole('button', { name: '파일', exact: true }).click();
    await page.locator('.backstage-nav button').filter({ hasText: '인쇄 미리보기' }).click();
    const sheets = page.locator('.print-page .print-content');
    await expect(sheets).toHaveCount(pages);
    expect(await sheets.evaluateAll(all => all.map(sheet => (sheet.textContent ?? '').replace(/\s/g, '')))).toEqual(expected);
    expect(await sheets.evaluateAll(all => all.every(sheet => sheet.scrollHeight <= sheet.clientHeight + 1))).toBe(true);
  });
}
