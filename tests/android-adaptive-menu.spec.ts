import { expect, test, type Page } from '@playwright/test';

test.use({
  hasTouch: true,
  userAgent: 'Mozilla/5.0 (Linux; Android 14; Pixel 8) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/130.0.0.0 Mobile Safari/537.36',
});

async function blank(page: Page, tablet: boolean, text = 'KEEP') {
  await page.setViewportSize({ width: tablet ? 768 : 390, height: 900 });
  await page.addInitScript(tablet => { (window as any).__studioHostConfig = { studio: 'word', tablet }; }, tablet);
  await page.goto('/');
  await page.getByRole('button', { name: '새 문서', exact: true }).tap();
  const editor = page.getByLabel(tablet ? '문서 편집 영역' : 'Android 문서 편집 영역', { exact: true });
  await expect(editor).toBeVisible();
  await editor.tap();
  if (text) await page.keyboard.type(text);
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

test('tablet rename survives further typing and determines the actual DOCX file name', async ({ page }) => {
  await page.addInitScript(() => {
    (window as any).wordAndroid = { saveFile: async (file: File) => {
      (window as any).savedName = file.name;
      return 'completed';
    } };
  });
  const editor = await blank(page, true);
  const menu = page.getByRole('button', { name: '문서 메뉴', exact: true });
  await menu.tap();
  const title = page.locator('.android-sheet input[aria-label="문서 제목"]');
  await title.fill('보고서 최종');
  await page.keyboard.press('Escape');
  await expect(page.locator('.office-shell input[aria-label="문서 제목"]')).toHaveValue('보고서 최종');
  await editor.fill('수정 후에도 제목 유지');
  await page.keyboard.press('Control+s');
  await expect.poll(() => page.evaluate(() => (window as any).savedName)).toBe('보고서 최종.docx');
  await menu.tap();
  await expect(title).toHaveValue('보고서 최종');
});

test('tablet table picker stays tappable over a save notice and after a resize', async ({ page }) => {
  await page.addInitScript(() => { (window as any).wordAndroid = { saveFile: async () => 'completed' }; });
  const editor = await blank(page, true);
  await page.setViewportSize({ width: 480, height: 330 });
  await page.keyboard.press('Control+s');
  await expect(page.locator('.toast')).toBeVisible();
  await page.locator('[data-ribbon-tab="삽입"]').tap();
  await page.getByRole('button', { name: '표', exact: true }).tap();
  const menu = page.locator('.popover');
  await expect(menu).toBeVisible();
  await expect(page.locator('.toast')).toBeVisible();
  expect(await menu.evaluate(el => {
    const b = el.getBoundingClientRect();
    return el.contains(document.elementFromPoint(b.x + b.width / 2, b.y + b.height / 2));
  })).toBe(true);
  await page.setViewportSize({ width: 320, height: 265 });
  await menu.getByRole('button', { name: '6행 8열 표' }).tap();
  await expect(editor.locator('table tr')).toHaveCount(6);
  await expect(editor.locator('table tr').last().locator('td')).toHaveCount(8);
  await expect(editor).toContainText('KEEP');
});

for (const tablet of [true, false]) {
  for (const duringComposition of [false, true]) {
    test(`${tablet ? 'tablet' : 'phone'} protects ${duringComposition ? 'Korean composition' : 'the very first change'} when another file arrives`, async ({ page }) => {
      await page.addInitScript(() => {
        (window as any).wordAndroid = { onOpenFile: (callback: unknown) => {
          (window as any).receiveTestFile = callback;
          return () => {};
        } };
      });
      const editor = await blank(page, tablet, '');
      if (duringComposition) await editor.dispatchEvent('compositionstart', { data: '한' });
      await editor.evaluate(el => {
        (el as any).editor.commands.insertContent('한글 첫 입력');
        (window as any).receiveTestFile({ name: '별도.txt', data: new TextEncoder().encode('새 파일 본문') });
      });
      const leave = page.getByRole('dialog', { name: '변경 내용 보관' });
      if (duringComposition) {
        await expect(leave).toHaveCount(0);
        await editor.dispatchEvent('compositionend', { data: '한글' });
      }
      await expect(leave).toBeVisible();
      await expect(editor).toContainText('한글 첫 입력');
      await leave.getByRole('button', { name: '복구본 보관 후 계속' }).tap();
      await expect(page.locator('.android-paper-layer')).toContainText('새 파일 본문');
      await page.reload();
      await page.getByRole('button', { name: '최근 문서·복구본', exact: true }).tap();
      await page.getByRole('button', { name: /^문서1 ·/ }).tap();
      await expect(page.locator('.android-paper-layer')).toContainText('한글 첫 입력');
    });
  }

  test(`${tablet ? 'tablet' : 'phone'} only leaves after an acknowledged save, keeping edits on cancellation`, async ({ page }) => {
    await page.addInitScript(() => {
      let n = 0;
      (window as any).wordAndroid = { saveFile: async () => {
        (window as any).attempts = ++n;
        return n === 1 ? 'cancelled' : 'completed';
      } };
    });
    const editor = await blank(page, tablet);
    await page.getByRole('button', { name: '문서 메뉴', exact: true }).tap();
    await page.locator('.android-sheet').getByText('새 문서', { exact: true }).tap();
    const save = page.getByRole('button', { name: 'Word 문서 사본 저장', exact: true });
    await save.tap();
    await expect.poll(() => page.evaluate(() => (window as any).attempts)).toBe(1);
    await expect(save).toBeEnabled();
    await expect(editor).toContainText('KEEP');
    await save.tap();
    await expect.poll(() => page.evaluate(() => (window as any).attempts)).toBe(2);
    await expect(page.locator('.android-sheet')).toHaveCount(0);
    await expect(editor).toBeVisible();
    await expect(editor).toHaveText('');
  });
}

async function keyboardWindow(page: Page, height: number) {
  await page.evaluate(height => {
    const viewport = window.visualViewport!;
    Object.defineProperty(viewport, 'height', { configurable: true, value: height });
    viewport.dispatchEvent(new Event('resize'));
  }, height);
}

async function aboveKeyboard(page: Page, selector: string) {
  const target = page.locator(selector);
  await expect(target).toBeVisible();
  await expect.poll(() => target.evaluate(el => {
    const r = el.getBoundingClientRect();
    const viewport = window.visualViewport!;
    return r.y >= viewport.offsetTop && r.bottom <= viewport.offsetTop + viewport.height &&
      el.contains(document.elementFromPoint(r.x + r.width / 2, r.y + r.height / 2));
  })).toBe(true);
}

for (const tablet of [true, false]) {
  test(`${tablet ? 'tablet' : 'phone'} title field stays above the keyboard while the layout viewport is unchanged`, async ({ page }) => {
    const editor = await blank(page, tablet);
    await page.getByRole('button', { name: '문서 메뉴', exact: true }).tap();
    const field = '.android-sheet input[aria-label="문서 제목"]';
    await page.locator(field).tap();
    await keyboardWindow(page, 295);
    await aboveKeyboard(page, field);
    await page.locator(field).fill('화면에 보이는 제목');
    await page.keyboard.press('Escape');
    await keyboardWindow(page, 900);
    await expect(editor).toContainText('KEEP');
  });
}

test('tablet command results, table choices and comment actions all fit above the keyboard', async ({ page }) => {
  const editor = await blank(page, true);
  await keyboardWindow(page, 285);
  await expect(page.locator('.ribbon')).toHaveCount(0);
  await page.locator('[data-ribbon-tab="삽입"]').tap();
  await page.getByRole('button', { name: '표', exact: true }).tap();
  await aboveKeyboard(page, '.popover');
  await page.keyboard.press('Escape');
  await page.getByLabel('명령 검색 열기').tap();
  await aboveKeyboard(page, '.command-results');
  await page.keyboard.press('Escape');
  await keyboardWindow(page, 900);
  await page.locator('[data-ribbon-tab="삽입"]').tap();
  await page.getByRole('button', { name: '새 메모', exact: true }).tap();
  await keyboardWindow(page, 295);
  await aboveKeyboard(page, '.dialog textarea');
  await aboveKeyboard(page, '.dialog-actions button.primary');
  await page.keyboard.press('Escape');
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
