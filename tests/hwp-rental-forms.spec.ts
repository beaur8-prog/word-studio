import { expect, test } from '@playwright/test';
import fs from 'node:fs/promises';
import path from 'node:path';

for (const [name, pages] of [['standard-lease', 6], ['deposit-guarantee-consent', 2]] as const) {
  test(name + ' keeps the text of each HWP sheet after DOCX save and reopen', async ({ page }, info) => {
    test.setTimeout(180_000);
    const source = path.resolve('tests/fixtures/hwp', name + '.hwp');
    await page.goto('/');
    const input = page.locator('input[type=file]').first();
    await input.setInputFiles(source);
    await expect(page.getByTestId('hwp-page-count')).toHaveText('/ ' + pages, { timeout: 30_000 });
    await page.getByRole('button', { name: 'Word 화면에서 편집' }).click();
    const editor = page.getByRole('textbox', { name: '문서 편집 영역' });
    await expect(editor.locator('table').first()).toBeVisible({ timeout: 60_000 });
    const status = page.getByRole('button', { name: new RegExp('/' + pages + ' 페이지$') });
    await expect(status).toBeVisible({ timeout: 30_000 });
    // The second sheet is a single outer column with nested tables.
    // Its source grid extends just into the right margin.
    const width = () => editor.evaluate(root => {
      const tables = [...root.querySelectorAll('table')].filter(table => !table.closest('td,th'));
      const col = tables[1]?.querySelector<HTMLTableColElement>(':scope > colgroup > col');
      return parseFloat(col?.style.width ?? '');
    });
    const before = name === 'standard-lease' ? await width() : 0;
    const pending = page.waitForEvent('download');
    await page.keyboard.press('ControlOrMeta+s');
    const saved = await pending;
    expect(saved.suggestedFilename()).toBe(name + '.docx');
    const output = info.outputPath(name + '-saved.docx');
    await saved.saveAs(output);
    await input.setInputFiles(output);
    await expect(page.getByRole('textbox', { name: '문서 제목' })).toHaveValue(name + '-saved', { timeout: 30_000 });
    await expect(status).toBeVisible({ timeout: 30_000 });
    if (name === 'standard-lease') {
      expect(before).toBeCloseTo(644.73, 1);
      expect(await width()).toBeCloseTo(before, 2);
    }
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
    await expect(sheets).toHaveCount(pages, { timeout: 30_000 });
    expect(await sheets.evaluateAll(all => all.map(sheet => (sheet.textContent ?? '').replace(/\s/g, '')))).toEqual(expected);
    expect(await sheets.evaluateAll(all => all.every(sheet => sheet.scrollHeight <= sheet.clientHeight + 1))).toBe(true);
    if (name === 'deposit-guarantee-consent') {
      const geometry = await sheets.evaluateAll(async pages => {
        const { useWindowsHwpMetrics } = await import('/src/hwp/layout-platform.ts');
        const signature = [...pages[0].querySelectorAll('p')].find(p => p.textContent?.includes('동의인(임차인)'))!;
        const visible = document.createRange();
        visible.selectNodeContents(signature);
        visible.setEndBefore(signature.lastChild!);
        const grids = [...pages[1].querySelectorAll<HTMLTableElement>('td > table')];
        const amount = [...pages[1].querySelectorAll('p')].find(p => p.textContent?.includes('4,800만원'))!;
        return {
          end: signature.getBoundingClientRect().right - visible.getBoundingClientRect().right,
          spaces: signature.textContent?.match(/ +$/)?.[0].length,
          insets: grids.map(t => t.getBoundingClientRect().left - t.closest('td')!.getBoundingClientRect().left),
          oneLine: !useWindowsHwpMetrics() || amount.getBoundingClientRect().height <= parseFloat(getComputedStyle(amount).lineHeight) + 1,
        };
      });
      expect(geometry.spaces).toBe(15);
      expect(Math.abs(geometry.end)).toBeLessThan(3);
      expect(geometry.insets).toHaveLength(2);
      expect(Math.abs(geometry.insets[0] - 7.2)).toBeLessThan(2);
      expect(Math.abs(geometry.insets[1] - 20.2)).toBeLessThan(2);
      expect(geometry.oneLine).toBe(true);
    }
  });
}
