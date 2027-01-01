'use strict';

// Exercise the actual native caption and display work area. Do not override
// Playwright's viewport: the bounds chosen by the application are under test.
const { _electron: electron, expect } = require('@playwright/test');
const assert = require('node:assert/strict');
const { mkdtemp, rm } = require('node:fs/promises');
const { tmpdir } = require('node:os');
const path = require('node:path');
const lifetime = require('../native-smoke-lifetime.cjs');
const { layoutArgs, isolateLayoutWindows, checkDisplayScale } = require('./native-layout-window.cjs');

async function run() {
  const profile = await mkdtemp(path.join(tmpdir(), 'word-studio-menu-'));
  const env = { ...process.env, STUDIO_DISABLE_UPDATES: '1' };
  delete env.ELECTRON_RUN_AS_NODE;
  delete env.WORD_STUDIO_DEV;
  const packaged = process.env.WORD_STUDIO_EXECUTABLE;
  const app = await electron.launch({
    executablePath: packaged || require('electron'),
    args: [...(packaged ? [] : [path.resolve(__dirname, '../..')]), ...layoutArgs(profile)],
    env, timeout: 60000,
  });
  let close;
  try {
    await isolateLayoutWindows(app, profile);
    close = await lifetime(app, 'Window and ribbon');
    const page = await app.firstWindow();
    const errors = [];
    page.on('pageerror', error => errors.push(error.name));
    const editor = page.locator('.office-shell .tiptap').first();
    await editor.waitFor({ timeout: 60000 });
    const scale = await checkDisplayScale(page);
    const { work, bounds } = await app.evaluate(({ screen, BrowserWindow }) => {
      const bounds = BrowserWindow.getAllWindows()[0].getBounds();
      return { work: screen.getDisplayMatching(bounds).workArea, bounds };
    });
    assert(bounds.x >= work.x && bounds.x + bounds.width <= work.x + work.width, 'window wider than work area');
    assert(bounds.y >= work.y && bounds.y + bounds.height <= work.y + work.height, 'window taller than work area');
    const button = name => page.getByRole('button', { name, exact: true });
    const press = key => page.keyboard.press(key);
    const reachable = async el => {
      await expect(el).toBeVisible();
      assert(await el.evaluate(node => {
        const b = node.getBoundingClientRect();
        const caption = navigator.windowControlsOverlay?.getTitlebarAreaRect();
        if (caption?.width && b.top < caption.bottom && b.right > caption.right) return false;
        return b.left >= -1 && b.right <= innerWidth + 1 && b.top >= -1 && b.bottom <= innerHeight + 1 &&
          node.contains(document.elementFromPoint(b.x + b.width / 2, b.y + b.height / 2));
      }), 'inaccessible control: ' + el);
    };
    const text = '편집 문장을 유지합니다';
    await editor.fill(text);
    await expect(page.locator('.save-indicator')).toContainText('수정됨');
    await reachable(page.locator('.save-indicator'));
    await reachable(button('화면 테마 전환'));
    await reachable(page.locator('.zoom-value'));
    await reachable(button('명령 검색 열기'));
    await button('명령 검색 열기').click();
    await reachable(page.locator('.command-input button'));
    await press('Escape');
    await page.locator('[data-ribbon-tab="파일"]').click();
    await page.locator('.backstage-nav button').last().click({ trial: true });
    await button('수동 업데이트·설정').click();
    const closeUpdates = button('업데이트 창 닫기');
    await reachable(closeUpdates);
    await closeUpdates.click();
    await page.locator('[data-ribbon-tab="삽입"]').click();
    await button('표').click();
    await reachable(page.locator('.popover'));
    assert(await page.locator('.popover').evaluate(el => el.clientHeight >= 110), 'table picker too short');
    await button('6행 8열 표').click();
    await expect(editor.locator('table tr')).toHaveCount(6);
    await press('Control+z');
    await expect(editor.locator('table')).toHaveCount(0);
    await press('Control+n');
    await expect(page.locator('.modal-overlay')).toBeVisible();
    const cards = page.locator('.template-card');
    await expect(cards).toHaveCount(3);
    const labels = cards.locator(':scope > strong');
    await expect(labels).toHaveCount(3);
    for (const label of await labels.all()) {
      await label.scrollIntoViewIfNeeded();
      await reachable(label);
    }
    await press('Tab');
    await page.keyboard.insertText('이 입력은 본문에 들어가면 안 됩니다.');
    await press('Escape');
    await expect(editor).toHaveText(text);
    await page.locator('input[type=file]').first().setInputFiles(
      path.resolve(__dirname, '../../tests/fixtures/hwp/landscape-pagination.hwp'));
    const reader = page.getByRole('dialog', { name: 'HWP 읽기' });
    const view = reader.getByLabel('HWP 문서 스크롤');
    await expect(reader.getByTestId('hwp-page')).toHaveAttribute('aria-label', '1쪽', { timeout: 30000 });
    await expect.poll(() => view.evaluate(el => el.clientHeight >= 64 && el.scrollWidth <= el.clientWidth + 1)).toBe(true);
    for (const action of await reader.locator('button, input, select').all()) await reachable(action);
    await press('Control+f');
    const search = reader.getByLabel('HWP 문서에서 찾기');
    await expect(search).toBeFocused();
    await search.fill('ROW-24-COLUMN-2');
    await button('다음 찾기').click();
    await expect(reader.getByTestId('hwp-page')).toHaveAttribute('aria-label', '4쪽');
    const hwpViewportHeight = await view.evaluate(el => el.clientHeight);
    await button('HWP 읽기 닫기').click();
    await expect(editor).toHaveText(text);
    assert.deepEqual(errors, []);
    console.log(JSON.stringify({ passed: true, scale, work, bounds, hwpViewportHeight }));
  } finally {
    if (close) await close(); else await app.close();
    await rm(profile, { recursive: true, force: true, maxRetries: 3 });
  }
}
run().catch(error => { console.error(error); process.exitCode = 1; });
