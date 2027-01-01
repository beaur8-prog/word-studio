import { expect, test, type Locator, type Page } from '@playwright/test';

async function start(page: Page, native = true) {
  if (native) await page.addInitScript(() => {
    (window as any).wordDesktop = {
      platform: 'win32', setTheme() {}, onMenu: (handler: unknown) => { (window as any).nativeMenu = handler; },
      readRecovery: async () => [], saveRecovery: async () => true, updateDocument() {},
    };
  });
  await page.goto('/');
  const editor = page.locator('.document-stack .tiptap');
  await editor.fill('보존할 본문');
  return editor;
}

async function covered(element: Locator) {
  return element.evaluate(el => {
    const b = el.getBoundingClientRect();
    const inCaption = !!document.querySelector('.desktop-windows') && b.y < 40 && b.right > innerWidth - 150;
    return inCaption || !el.contains(document.elementFromPoint(b.x + b.width / 2, b.y + b.height / 2));
  });
}

test('dialogs take focus before typing, keep Tab in the dialog and protect the selection behind it', async ({ page }) => {
  const editor = await start(page);
  await page.keyboard.press('Control+a');
  await page.keyboard.press('Control+n');
  const modal = page.getByRole('dialog', { name: '새 문서' });
  await expect(modal).toBeVisible();
  await page.keyboard.insertText('뒤에서 수정되면 안 됨');
  await page.evaluate(() => (window as any).nativeMenu('open'));
  for (const key of ['Shift+Tab', 'Tab', 'Tab', 'Tab', 'Tab', 'Tab']) {
    await page.keyboard.press(key);
    expect(await modal.evaluate(el => el.contains(document.activeElement))).toBe(true);
  }
  await page.keyboard.press('Escape');
  await expect(editor).toBeFocused();
  await expect(editor).toHaveText('보존할 본문');
  await page.keyboard.press('Control+k');
  const address = page.getByLabel('링크 주소');
  await expect(address).toBeFocused();
  await address.fill('잘못된 주소');
  await page.getByRole('dialog').getByText('삽입', { exact: true }).click();
  await expect(page.getByRole('dialog').getByRole('alert')).toBeVisible();
  await page.keyboard.press('Escape');
  await expect(editor).toHaveText('보존할 본문');
});

test('short Windows dialogs leave the system caption clear and fit template labels', async ({ page }) => {
  await page.setViewportSize({ width: 464, height: 239 });
  const editor = await start(page);
  await page.keyboard.press('Control+n');
  const modal = page.getByRole('dialog', { name: '새 문서' });
  await expect(modal).toBeVisible();
  for (const template of await modal.locator('.template-card').all()) {
    await template.scrollIntoViewIfNeeded();
    expect(await covered(template)).toBe(false);
    await expect(template.locator(':scope > strong')).toBeInViewport({ ratio: 1 });
    await expect(template.locator('span')).toBeInViewport({ ratio: 1 });
  }
  await page.keyboard.press('Escape');
  await page.locator('[data-ribbon-tab="파일"]').click();
  await page.getByRole('button', { name: '수동 업데이트·설정', exact: true }).click();
  const close = page.getByRole('button', { name: '업데이트 창 닫기' });
  await expect(close).toBeVisible();
  expect(await covered(close)).toBe(false);
  await close.click();
  await expect(editor).toHaveText('보존할 본문');
});

test('narrow title, command search and every ribbon group remain accessible by mouse', async ({ page }) => {
  const editor = await start(page);
  const quick = page.locator('.quick-actions');
  await quick.locator('.quick-customize > button').click();
  for (const name of ['새 문서', '파일 열기', '인쇄 미리보기']) await quick.getByRole('button', { name, exact: true }).click();
  await page.keyboard.press('Escape');
  await page.getByLabel('문서 제목').fill('긴 문서 제목과 공백 '.repeat(12));
  for (const width of [973, 840, 720, 541, 540, 320]) {
    await page.setViewportSize({ width, height: 520 });
    const indicator = page.locator('.save-indicator');
    await expect(indicator).toContainText('수정됨');
    await expect(indicator.locator('svg')).toBeVisible();
    expect(await covered(indicator), 'save status at ' + width).toBe(false);
    for (const row of ['.topbar', '.statusbar']) {
      await expect.poll(() => page.locator(row).evaluate(el => el.scrollWidth - el.clientWidth)).toBe(0);
      for (const button of await page.locator(row + ' button:visible:enabled').all()) {
        expect(await covered(button), await button.getAttribute('title') ?? '').toBe(false);
      }
    }
    await page.getByLabel('명령 검색 열기').click();
    expect(await covered(page.locator('.command-input button'))).toBe(false);
    await page.keyboard.press('Escape');
  }
  for (const row of ['.tabs', '.ribbon']) {
    const bar = page.locator(row);
    const next = bar.locator('[data-ribbon-page]').last();
    await expect(next).toBeEnabled();
    const controls = await bar.locator('button:not([data-ribbon-page]):visible:enabled, select:visible:enabled, input:visible:enabled').all();
    const missing = new Set(controls);
    for (let i = 0; i < 10; i++) {
      for (const el of missing) if (!await covered(el)) missing.delete(el);
      if (await next.isDisabled()) break;
      const before = await bar.evaluate(el => el.scrollLeft);
      await next.click();
      await expect.poll(() => bar.evaluate(el => el.scrollLeft)).toBeGreaterThan(before);
    }
    await expect(next).toBeDisabled();
    expect(await Promise.all([...missing].map(el => el.evaluate(e => e.getAttribute('aria-label') || e.textContent || e.title))), row).toEqual([]);
  }
  await page.getByLabel('스타일 더 보기').click();
  await page.locator('.popover').getByText('제목 3').click();
  await expect(editor.locator('h3')).toHaveText('보존할 본문');
  await page.setViewportSize({ width: 1280, height: 720 });
  await expect(page.locator('[data-ribbon-page]')).toHaveCount(0);
});

test('F10, arrow keys and Tab keep keyboard focus clear of the sticky arrows after resizing', async ({ page }) => {
  const editor = await start(page);
  await page.locator('[data-ribbon-tab="도움말"]').click();
  await page.keyboard.press('Escape');
  await expect(editor).toBeFocused();
  await page.setViewportSize({ width: 320, height: 550 });
  await expect(page.locator('.tab-pager button')).toHaveCount(2);
  const focused = page.locator(':focus');
  const visible = async () => {
    expect(await focused.evaluate(el => {
      const b = el.getBoundingClientRect();
      return [.15, .5, .85].every(t => el.contains(document.elementFromPoint(b.left + t * b.width, b.top + b.height / 2)));
    }), await focused.getAttribute('aria-label') || await focused.innerText()).toBe(true);
  };
  await page.keyboard.press('F10');
  await expect(focused).toHaveAttribute('data-ribbon-tab', '도움말');
  await visible();
  for (const key of ['Home', ...Array(7).fill('ArrowRight'), 'End', 'Home', 'ArrowRight']) {
    await page.keyboard.press(key);
    await visible();
  }
  await expect(focused).toHaveAttribute('data-ribbon-tab', '홈');
  await page.keyboard.press('ArrowDown');
  await expect(page.locator('.ribbon :focus')).toHaveCount(1);
  let steps = 0;
  while (await page.locator('.ribbon :focus').count() && steps < 64) {
    await visible();
    await page.keyboard.press('Tab');
    steps++;
  }
  expect(steps).toBeGreaterThan(20);
  expect(steps).toBeLessThan(64);
  await expect(editor).toHaveText('보존할 본문');
});

test('split windows preserve a workspace, reach file actions and keep print buttons above page one', async ({ page }) => {
  const editor = await start(page);
  await page.locator('.tabs .tab-action').click();
  await page.keyboard.press('Control+f');
  await expect(page.locator('.navigation-pane, .comments-pane')).toHaveCount(2);
  await page.setViewportSize({ width: 320, height: 300 });
  await expect(page.locator('.navigation-pane, .comments-pane')).toHaveCount(1);
  await expect(page.locator('.ribbon')).toHaveCount(0);
  expect(await page.locator('.workspace-shell').evaluate(e => e.scrollWidth - e.clientWidth)).toBe(0);
  await page.locator('[data-ribbon-tab="파일"]').click();
  await page.locator('.backstage-nav button').last().click({ trial: true });
  await page.locator('.backstage-content button').last().click({ trial: true });
  await page.keyboard.press('Escape');
  await page.setViewportSize({ width: 1080, height: 720 });
  await expect(page.locator('.navigation-pane, .comments-pane')).toHaveCount(2);
  await page.locator('[data-ribbon-tab="보기"]').click();
  await page.getByRole('button', { name: '인쇄 미리보기', exact: true }).click();
  const preview = page.locator('.print-preview-controls');
  await expect(preview).toBeVisible();
  for (const width of [960, 700, 375, 320]) {
    await page.setViewportSize({ width, height: 360 });
    await expect.poll(() => preview.evaluate(bar => bar.getBoundingClientRect().bottom <=
      document.querySelector('.print-layout.preview .print-page')!.getBoundingClientRect().top)).toBe(true);
    for (const action of await preview.getByRole('button').all()) expect(await covered(action)).toBe(false);
  }
  await preview.getByText('편집으로 돌아가기').click();
  await expect(editor).toHaveText('보존할 본문');
});

test('web editor keeps short table pickers usable after resizing without native APIs', async ({ page }) => {
  const editor = await start(page, false);
  await page.setViewportSize({ width: 480, height: 330 });
  await page.locator('[data-ribbon-tab="삽입"]').click();
  await page.getByRole('button', { name: '표', exact: true }).click();
  await page.setViewportSize({ width: 320, height: 275 });
  await expect.poll(() => page.locator('.popover').evaluate(el => el.clientHeight)).toBeGreaterThan(110);
  await page.locator('.popover').getByLabel('6행 8열 표').click();
  await expect(editor.locator('table tr')).toHaveCount(6);
  await expect(editor).toContainText('보존할 본문');
  expect(await page.locator('.office-shell').evaluate(el => el.scrollWidth - el.clientWidth)).toBe(0);
});
