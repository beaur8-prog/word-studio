import { expect, test, type Locator } from '@playwright/test';
import path from 'node:path';

async function storedLines(root: Locator) {
  return root.evaluate(async root => {
    const { parseHwpSourceWrap, hwpWrapFingerprint } = await import('/src/hwp-text-advances.ts');
    const { paragraphTextWalker } = await import('/src/paragraph-fragments.ts');
    const { matchesStoredWrap } = await import('/src/hwp-text-advance-layout.ts');
    const matched: string[] = [], differences: string[] = [];
    for (const p of root.querySelectorAll<HTMLElement>('td > p[data-hwp-source-wrap]')) {
      const ref = parseHwpSourceWrap(p.dataset.hwpSourceWrap);
      if (!ref || !(ref.cellWidth || ref.nestedMeasure) || ref.ends.length < 2) continue;
      const walker = paragraphTextWalker(p), pieces: string[] = [];
      while (walker.nextNode()) {
        const n = walker.currentNode;
        if (n instanceof HTMLBRElement && n.classList.contains('ProseMirror-trailingBreak')) continue;
        pieces.push(n instanceof Text ? n.data : '\n');
      }
      const text = pieces.join('');
      (hwpWrapFingerprint(text) === ref.fingerprint && matchesStoredWrap(p, text, ref.ends) ?
        matched : differences).push(ref.fingerprint);
    }
    return { measured: matched.length + differences.length, differences };
  });
}

for (const [name, pages] of [['standard-lease', 6], ['deposit-guarantee-consent', 2]] as const) {
  test(name+' keeps measured cell breaks in the editable view and print after two DOCX saves', async ({ page }, info) => {
    test.setTimeout(100_000);
    await page.goto('/');
    const open = page.locator('input[type=file]').first();
    await open.setInputFiles(path.resolve('tests/fixtures/hwp', name + '.hwp'));
    await expect(page.getByTestId('hwp-page-count')).toHaveText('/ ' + pages, { timeout: 30_000 });
    await page.getByRole('button', { name: 'Word 화면에서 편집' }).click();
    const editor = page.getByRole('textbox', { name: '문서 편집 영역' });
    await expect(editor.locator('table').first()).toBeVisible({ timeout: 30_000 });
    const status = page.getByRole('button', { name: new RegExp('/' + pages + ' 페이지$') });
    let count = 0;
    for (let save=0; save<=2; save++) {
      await expect(status).toBeVisible({timeout:20_000});
      await expect.poll(async () => {
        const result = await storedLines(editor);
        if (save === 0) count = result.measured;
        return result;
      }, { timeout: 8_000 }).toEqual({ measured: expect.any(Number), differences: [] });
      expect(count).toBeGreaterThan(0);
      expect((await storedLines(editor)).measured).toBe(count);
      if (save === 0) {
        const paragraph = editor.locator('td > p[data-hwp-source-wrap*="cellWidth"]').first();
        const before = await paragraph.textContent();
        await paragraph.click();
        await page.keyboard.insertText('LOCAL-QA');
        await expect(paragraph).toContainText('LOCAL-QA');
        await expect(paragraph.locator('[data-hwp-source-advance-run]')).toHaveCount(0);
        await page.keyboard.press('ControlOrMeta+z');
        await expect.poll(() => paragraph.textContent()).toBe(before);
        await expect.poll(() => storedLines(editor)).toEqual({ measured: count, differences: [] });
      }
      if (save === 2) break;
      const next = page.waitForEvent('download');
      await page.keyboard.press('ControlOrMeta+s');
      const saved = await next;
      const title = name + '-round-' + (save+1);
      const output = info.outputPath(title+'.docx');
      await saved.saveAs(output);
      await open.setInputFiles(output);
      await expect(page.getByRole('textbox',{name:'문서 제목'})).toHaveValue(title,{timeout:20_000});
    }
    await page.getByRole('button', { name: '파일', exact: true }).click();
    await page.locator('.backstage-nav button').filter({ hasText: '인쇄 미리보기' }).click();
    const sheets = page.locator('.print-layout.preview .print-page .print-content');
    await expect(sheets).toHaveCount(pages, { timeout: 20_000 });
    expect(await storedLines(sheets.first().locator('xpath=../..'))).toEqual({ measured: count, differences: [] });
  });
}

test('the continued hanging list keeps two source lines beside an article number even after undo', async ({ page }) => {
  test.setTimeout(180_000);
  await page.goto('/');
  await page.locator('input[type=file]').first().setInputFiles(path.resolve('tests/fixtures/hwp/public/02-work-rules.hwp'));
  await expect(page.getByTestId('hwp-page-count')).toHaveText('/ 163', { timeout: 40_000 });
  await page.getByRole('button', { name: 'Word 화면에서 편집' }).click();
  const editor = page.getByRole('textbox', { name: '문서 편집 영역', exact: true });
  const item = editor.locator('tr[data-hwp-split-row-minimum] > td:nth-child(2) > p:first-child[data-hwp-source-wrap*="splitCell"][data-hwp-source-wrap*="[22,43]"]').last();
  await expect(item).toBeAttached({ timeout: 50_000 });
  const lines = () => item.evaluate(async p => {
    const { paragraphLineOffsets } = await import('/src/paragraph-fragments.ts');
    return paragraphLineOffsets(p).length + 1;
  });
  await expect.poll(lines, { timeout: 50_000 }).toBe(2);
  await expect(page.locator('.document-stack')).toHaveAttribute('data-pages', '163');
  await expect(item).toHaveAttribute('data-hwp-measured-terminal', /[1-9]/);
  const before = await item.textContent();
  await item.evaluate(p => {
    const root = p.closest('.ProseMirror') as HTMLElement & { editor: import('@tiptap/core').Editor };
    const at = root.editor.view.posAtDOM(p, 0);
    root.editor.commands.insertContentAt(at, 'QA-EDIT '.repeat(15));
  });
  await expect(item).toContainText('QA-EDIT');
  // Generic missing-font spacing still applies to the new text, but the
  // two-line plan and the measured terminal from the source must disappear.
  await expect(item).not.toHaveAttribute('data-hwp-measured-terminal', /./, { timeout: 30_000 });
  await expect.poll(lines).toBeGreaterThan(2);
  await editor.evaluate(el => (el as HTMLElement & { editor: import('@tiptap/core').Editor }).editor.commands.undo());
  await expect.poll(() => item.textContent()).toBe(before);
  await expect.poll(lines, { timeout: 45_000 }).toBe(2);
  await expect(page.locator('.document-stack')).toHaveAttribute('data-pages', '163', { timeout: 20_000 });
});
