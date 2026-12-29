import { expect, test, type Page } from '@playwright/test';

test.use({
  hasTouch: true,
  userAgent: 'Mozilla/5.0 (Linux; Android 14; Pixel 8) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/130.0.0.0 Mobile Safari/537.36',
});

async function blank(page: Page, tablet: boolean) {
  await page.setViewportSize({ width: tablet ? 768 : 390, height: 900 });
  await page.addInitScript(tablet => { (window as any).__studioHostConfig = { studio: 'word', tablet }; }, tablet);
  await page.goto('/');
  await page.getByRole('button', { name: '새 문서', exact: true }).tap();
  const editor = page.getByLabel(tablet ? '문서 편집 영역' : 'Android 문서 편집 영역', { exact: true });
  await expect(editor).toBeVisible();
  await editor.tap();
  await page.keyboard.type('KEEP');
  return editor;
}

test('tablet split screen keeps the PC tabs, styles, page dimensions and undo history', async ({ page }) => {
  const editor = await blank(page, true);
  const pc = page.locator('.office-shell[data-android-desktop=true]');
  const paperSize = () => pc.locator('.paper').first().evaluate(el => [el.offsetWidth, el.offsetHeight]);
  const size = await paperSize();
  const tabs = pc.locator('[data-ribbon-tab]');
  const names = await tabs.allTextContents();
  expect(names).toContain('검토');
  const next = pc.getByRole('button', { name: '다음 도구 그룹' });
  const prev = pc.getByRole('button', { name: '이전 도구 그룹' });
  await expect(next).toHaveCount(0);
  for (const width of [600, 420, 320]) {
    await page.setViewportSize({ width, height: 800 });
    await expect(next).toBeEnabled();
    await expect(tabs).toHaveText(names);
    for (const selector of ['.topbar', '.tabs', '.ribbon']) {
      const row = pc.locator(selector);
      expect(await row.evaluate(el => el.scrollHeight - el.clientHeight), selector).toBe(0);
    }
    expect(await pc.evaluate(el => el.scrollWidth - el.clientWidth)).toBe(0);
    expect(await pc.locator('.topbar').evaluate(el => el.scrollWidth - el.clientWidth)).toBe(0);
    expect(await paperSize()).toEqual(size);
    const bar = pc.locator('.ribbon');
    for (let i = 0; i < 5; i++) {
      if (await bar.evaluate(el => el.scrollLeft + el.clientWidth >= el.scrollWidth - 1)) break;
      await next.tap();
    }
    await expect(next).toBeDisabled();
    const styles = pc.getByRole('button', { name: '스타일 더 보기' });
    await expect(styles).toBeInViewport({ ratio: 0.99 });
    await styles.tap();
    await expect(pc.locator('.popover').getByText('제목 3')).toBeInViewport();
    await page.keyboard.press('Escape');
    for (let i = 0; i < 5; i++) {
      if (await bar.evaluate(el => el.scrollLeft <= 1)) break;
      await prev.tap();
    }
    await expect(prev).toBeDisabled();
    await next.tap();
    await pc.locator('[data-ribbon-tab="삽입"]').tap();
    await expect(pc.locator('.ribbon')).toHaveJSProperty('scrollLeft', 0);
    await pc.locator('[data-ribbon-tab="홈"]').tap();
  }
  await page.setViewportSize({ width: 1280, height: 800 });
  await expect(next).toHaveCount(0);
  await expect(editor).toContainText('KEEP');
  await pc.getByRole('button', { name: '실행 취소 (Ctrl+Z)', exact: true }).tap();
  await expect(editor).not.toContainText('KEEP');
});

test('short tablet windows make room for editing and allow temporary or pinned PC tools', async ({ page }) => {
  const editor = await blank(page, true);
  const pc = page.locator('.office-shell');
  const bar = pc.locator('.ribbon');
  await page.setViewportSize({ width: 600, height: 340 });
  await expect(bar).toHaveCount(0);
  expect(await pc.locator('.workspace-shell').evaluate(el => el.clientHeight)).toBeGreaterThan(200);
  await pc.locator('[data-ribbon-tab="홈"]').tap();
  await pc.getByRole('button', { name: '다음 도구 그룹' }).tap();
  await expect(pc.locator('.temporary-ribbon')).toBeVisible();
  await pc.getByRole('button', { name: '리본 메뉴 고정' }).tap();
  await expect(bar).toBeVisible();
  await page.keyboard.press('Control+F1');
  await expect(bar).toHaveCount(0);
  await page.setViewportSize({ width: 600, height: 900 });
  await expect(bar).toBeVisible();
  await expect(editor).toContainText('KEEP');
});

test('phone adapts to the visible keyboard area and restores the portrait choice', async ({ page }) => {
  const editor = await blank(page, false);
  const panel = page.locator('.android-ribbon-content');
  await expect(panel).toBeVisible();
  expect(await panel.evaluate(el => el.scrollWidth - el.clientWidth)).toBe(0);
  const keyboard = (height: number) => page.evaluate(height => {
    const viewport = window.visualViewport!;
    Object.defineProperty(viewport, 'height', { configurable: true, value: height });
    viewport.dispatchEvent(new Event('resize'));
  }, height);
  await keyboard(350);
  await expect(panel).toBeHidden();
  await page.getByRole('button', { name: '도구 모음 펼치기' }).tap();
  for (const tab of ['삽입', '표', '홈']) {
    await page.getByRole('tab', { name: tab, exact: true }).tap();
    expect(await panel.evaluate(el => el.scrollHeight - el.clientHeight)).toBe(0);
    expect(await panel.evaluate(el => el.clientHeight)).toBeLessThan(70);
    expect(await panel.locator('button').evaluateAll(els => els.every(el => el.offsetHeight >= 48))).toBe(true);
  }
  await page.getByRole('button', { name: '도구 모음 접기' }).tap();
  await keyboard(900);
  await expect(panel).toBeVisible();
  await page.setViewportSize({ width: 740, height: 360 });
  await keyboard(360);
  await expect(panel).toBeHidden();
  await expect(editor).toContainText('KEEP');
});
