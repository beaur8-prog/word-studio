import { test, expect } from '@playwright/test';

test('find owns typing before and after navigating results', async ({ page }) => {
  await page.goto('/');
  const editor = page.locator('.document-stack .tiptap');
  const before = 'first plan and second plan';
  await editor.fill(before);
  await page.keyboard.press('ControlOrMeta+a');
  await page.keyboard.press('ControlOrMeta+f');
  const find = page.getByRole('textbox', { name: '문서에서 찾기' });
  await expect(find).toBeFocused();
  await page.keyboard.type('plan');
  for (const [key, offset] of [['Enter', 7], ['Enter', 23], ['Shift+Enter', 7]] as const) {
    await page.keyboard.press(key);
    await expect(find).toBeFocused();
    await expect.poll(() => editor.evaluate((el: any) => el.editor.state.selection.from)).toBe(offset);
    expect(await page.evaluate(() => CSS.highlights.has('word-studio-find'))).toBeTruthy();
  }
  await page.keyboard.insertText('추가');
  await expect(find).toHaveValue('plan추가');
  await expect(editor).toHaveText(before);
  await page.keyboard.press('ControlOrMeta+f');
  await page.keyboard.type('and');
  await expect(find).toHaveValue('and');
  await page.getByRole('button', { name: '파일', exact: true }).click();
  await expect(page.locator('#file-menu-panel')).toBeFocused();
  await page.keyboard.press('ControlOrMeta+f');
  await expect(find).toBeFocused();
  await expect(editor).toHaveText(before);
  await page.keyboard.press('Escape');
  await expect(editor).toBeFocused();
  await expect(find).toHaveCount(0);
});

for (const width of [1280, 464]) {
  test(`find reveals the actual words across pages and returns to the visible selection at ${width}px`, async ({ page }) => {
    await page.setViewportSize({ width, height: width < 500 ? 239 : 720 });
    await page.goto('/');
    const editor = page.locator('.document-stack .tiptap');
    await editor.fill('대상 첫 쪽');
    await page.keyboard.press('ControlOrMeta+Enter');
    await page.keyboard.insertText('두 번째 쪽 '.repeat(5) + '대상');
    const visible = () => editor.evaluate(el => {
      const { view, state } = (el as any).editor;
      const a = view.coordsAtPos(state.selection.from);
      const b = view.coordsAtPos(state.selection.to, -1);
      return [a, b].every(c => el.contains(document.elementFromPoint(c.left, (c.top + c.bottom) / 2)));
    });
    await page.keyboard.press('ControlOrMeta+f');
    const find = page.getByRole('textbox', { name: '문서에서 찾기' });
    await find.fill('대상');
    await expect(page.locator('.search-result')).toHaveCount(2);
    await page.locator('.document-workspace').evaluate(el => { el.scrollTop = el.scrollHeight; });
    for (const [key, index] of [['Enter', 0], ['Enter', 1], ['Shift+Enter', 0]] as const) {
      await find.press(key);
      await expect(find).toBeFocused();
      await expect(page.locator('.search-result').nth(index)).toHaveClass(/selected/);
      await expect.poll(visible).toBe(true);
    }
    await find.press('Escape');
    await expect(editor).toBeFocused();
    await expect.poll(visible).toBe(true);
    expect(await page.evaluate(() => getSelection()?.toString())).toBe('대상');
  });
}

test('file and preview protect the document from typing and desktop shortcuts', async ({ page }) => {
  await page.addInitScript(() => {
    (window as any).wordDesktop = {
      platform: 'win32', readRecovery: async () => [], saveRecovery: async () => true, setTheme: () => {},
      onMenu: (fn: unknown) => { (window as any).sendMenu = fn; return () => {}; },
    };
  });
  await page.goto('/');
  const editor = page.locator('.document-stack .tiptap');
  const file = page.locator('#file-menu-panel');
  await editor.fill('protected');
  await page.getByRole('button', { name: '파일', exact: true }).click();
  await expect(file).toBeFocused();
  await page.keyboard.type('2027');
  await page.keyboard.press('Escape');
  await expect(editor).toBeFocused();
  await expect(editor).toHaveText('protected');
  const button = (name: string) => page.getByRole('button', { name, exact: true });
  await button('보기').click();
  await button('인쇄 미리보기').click();
  const preview = page.locator('.print-preview-controls');
  await expect(preview).toBeFocused();
  for (const k of ['Shift+s', 'f', 'n', 'Shift+k']) await page.keyboard.press('ControlOrMeta+' + k);
  for (const k of ['save-as', 'new']) await page.evaluate(k => (window as any).sendMenu(k), k);
  await page.keyboard.type('2027');
  await expect(preview).toBeFocused();
  await page.keyboard.press('Escape');
  await expect(preview).toHaveCount(0);
  await expect(page.locator('#file-menu-panel,.navigation-pane,.modal')).toHaveCount(0);
  await expect(editor).toHaveText('protected');
});

test('all ribbon popup choices and margins remain reachable at the overflow breakpoint', async ({ page }) => {
  await page.goto('/');
  const ribbon = page.locator('.ribbon');
  for (const width of [1080, 1100, 1536]) {
    await page.setViewportSize({ width, height: 720 });
    for (const [section, label] of [['홈','줄 간격'], ['삽입','표'], ['삽입','기호'], ['레이아웃','여백'], ['레이아웃','용지 방향'], ['레이아웃','크기']]) {
      await page.locator('nav.tabs').getByRole('button', {name: section, exact: true}).click();
      await ribbon.locator('.dropdown').filter({hasText: label}).locator('button').first().click();
      const menu = ribbon.locator('.popover');
      await expect(menu).toBeVisible();
      expect(await menu.evaluate(el => {
        const buttons = [...el.querySelectorAll('button')];
        return buttons.length > 0 && buttons.every(b => {
          const r = b.getBoundingClientRect();
          return b.contains(document.elementFromPoint(r.x + r.width / 2, r.y + r.height / 2));
        });
      }), width + ' ' + label).toBeTruthy();
      await page.keyboard.press('Escape');
      await expect(menu).toHaveCount(0);
    }
    for (const side of ['위', '오른쪽', '아래', '왼쪽']) {
      const input = ribbon.getByRole('spinbutton', { name: side + ' 여백' });
      await input.click();
      await input.fill('15.5');
      await expect(input).toHaveValue('15.5');
      expect(await input.evaluate(el => {
        const r = el.getBoundingClientRect(), bar = el.closest('.ribbon')!.getBoundingClientRect();
        return r.top >= bar.top && r.bottom <= bar.bottom;
      })).toBeTruthy();
    }
    await expect(ribbon).toContainText('여백 15.5 mm');
  }
});

test('editing custom margins keeps a binding gutter separate and clears the preset', async ({ page }) => {
  await page.goto('/');
  const doc = await page.evaluate(async () => {
    const { defaultPage } = await import('/src/types.ts');
    return {
      format: 'word-studio', version: 1, id: 'margins', title: 'Margins', updatedAt: new Date().toISOString(),
      page: { ...defaultPage, gutter: 5 }, comments: [],
      content: { type: 'doc', content: [{ type: 'paragraph', content: [{ type: 'text', text: 'Binding' }] }] },
    };
  });
  await page.locator('input[type=file]').first().setInputFiles({
    name: 'margins.wordstudio', mimeType: 'application/json', buffer: Buffer.from(JSON.stringify(doc)),
  });
  await expect(page.locator('.document-stack .tiptap')).toHaveText('Binding');
  await page.getByRole('button', { name: '레이아웃', exact: true }).click();
  const ribbon = page.locator('.ribbon');
  const left = ribbon.getByRole('spinbutton', { name: '왼쪽 여백' });
  await expect(left).toHaveValue('25.4');
  await ribbon.getByRole('spinbutton', { name: '위 여백' }).fill('18');
  await expect(left).toHaveValue('25.4');
  await expect(ribbon).toContainText('사용자 지정 여백');
  await ribbon.getByRole('button', { name: '여백', exact: true }).click();
  await expect(ribbon.locator('.popover')).not.toContainText('✓');
  await ribbon.locator('.popover button').filter({ hasText: '보통' }).click();
  await expect(left).toHaveValue('20');
  await expect(ribbon).toContainText('여백 20 mm');
});

test('leaving the table restores the last regular ribbon', async ({ page }) => {
  await page.goto('/');
  const editor = page.locator('.document-stack .tiptap');
  await editor.fill('Title');
  await page.keyboard.press('End');
  await page.keyboard.press('Enter');
  for (const name of ['삽입', '표', '3행 3열 표', '표 레이아웃']) {
    await page.getByRole('button', { name, exact: true }).click();
  }
  await editor.locator('p').filter({ hasText: 'Title' }).click();
  await expect(page.getByRole('toolbar', { name: '삽입 도구' })).toBeVisible();
  await expect(page.getByRole('button', { name: '표 레이아웃', exact: true })).toHaveCount(0);
});
