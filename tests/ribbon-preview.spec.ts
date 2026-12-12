import { expect, test } from '@playwright/test';

test('file and export panels yield to the first ribbon click', async ({ page }) => {
  await page.goto('/');
  const tabs = page.getByRole('navigation', { name: '리본 메뉴' });
  const button = (name: string) => tabs.getByRole('button', { name, exact: true });
  const panel = page.locator('#file-menu-panel');
  await page.locator('.collapse-ribbon').click();
  for (const [trigger, target] of [['파일', '홈'], ['내보내기', '삽입'], ['파일', '보기']]) {
    await button(trigger).click();
    await expect(panel).toBeVisible();
    await expect(button('파일')).toHaveAttribute('aria-expanded', 'true');
    await button(target).click();
    await expect(panel).toHaveCount(0);
    await expect(button('파일')).toHaveAttribute('aria-expanded', 'false');
    await expect(page.getByRole('toolbar', { name: target + ' 도구' })).toBeVisible();
  }
  await button('파일').click();
  await button('편집 모드').click();
  await expect(panel).toHaveCount(0);
  await expect(tabs.locator('.popover')).toBeVisible();
  await button('파일').click();
  await expect(panel).toBeVisible();
  await button('파일').click();
  await expect(panel).toHaveCount(0);
});

test('Windows preview actions stay outside the caption buttons after resizing', async ({ page }) => {
  await page.addInitScript(() => {
    (window as any).wordDesktop = {
      platform: 'win32', readRecovery: async () => [], onMenu: () => () => {}, setTheme: () => {},
    };
  });
  await page.goto('/');
  const button = (name: string) => page.getByRole('button', { name, exact: true });
  await button('파일').click();
  await button('보기').click();
  await button('인쇄 미리보기').click();
  const toolbar = page.getByRole('toolbar', { name: '인쇄 미리보기' });
  await expect(toolbar).toBeVisible();
  // Playwright's browser clicks bypass the native Windows drag hit-test.
  for (const button of await toolbar.getByRole('button').all()) {
    await expect(button).toHaveCSS('-webkit-app-region', 'no-drag');
  }
  await toolbar.locator('.preview-warning').evaluate(el => { el.textContent = '긴 경고 문구 '.repeat(120); });
  for (const width of [1536, 1080, 840]) {
    await page.setViewportSize({ width, height: 720 });
    for (const name of ['PDF 저장', '인쇄', '편집으로 돌아가기']) {
      const action = toolbar.getByRole('button', { name, exact: true });
      const box = (await action.boundingBox())!;
      expect(box.x + box.width).toBeLessThanOrEqual(width - 149);
      await action.click({ trial: true });
    }
  }
  await button('편집으로 돌아가기').click();
  await expect(toolbar).toHaveCount(0);
  await button('인쇄 미리보기').click();
  await expect(toolbar).toBeVisible();
  await page.keyboard.press('Escape');
  await expect(toolbar).toHaveCount(0);
  await expect(page.locator('.print-layout.preview')).toHaveCount(0);
});
