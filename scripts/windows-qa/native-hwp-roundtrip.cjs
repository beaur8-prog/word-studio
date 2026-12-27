'use strict';

// Run against a packaged Windows build. The default fixtures must retain
// every printed page, including its text, table rows and images.
const { _electron: electron, expect } = require('@playwright/test');
const { strict: assert } = require('node:assert');
const { mkdtemp, copyFile, readFile, rm } = require('node:fs/promises');
const { createHash } = require('node:crypto');
const { tmpdir } = require('node:os');
const path = require('node:path');
const lifetime = require('../native-smoke-lifetime.cjs');

const scale = process.env.WORD_STUDIO_TEST_SCALE;
if (scale !== undefined)
  assert(/^(1(?:\.\d{1,3})?|[23](?:\.\d{1,3})?|4)$/.test(scale), 'Expected a test scale between 1 and 4');

async function inspect(page) {
  await page.locator('.busy-indicator').waitFor({ state: 'hidden', timeout: 300000 });
  await page.evaluate(() => document.fonts.ready);
  if (scale !== undefined)
    assert(Math.abs(await page.evaluate(() => window.devicePixelRatio) - Number(scale)) < .001, 'Unexpected display scale');
  await expect(page.locator('.document-stack')).toHaveAttribute('data-pages', /^[1-9]\d*$/, { timeout: 90000 });
  await page.locator('nav.tabs').getByRole('button', { name: '보기', exact: true }).click();
  await page.locator('.ribbon').getByRole('button', { name: '인쇄 미리보기', exact: true }).click();
  const pages = page.locator('.print-layout.preview .print-page .print-content');
  await pages.first().waitFor({ state: 'attached', timeout: 600000 });
  const sheets = await pages.evaluateAll(items => items.map(item => ({
    text: item.textContent, rows: item.querySelectorAll('tr').length, images: item.querySelectorAll('img').length,
  })));
  await page.locator('.print-preview-controls').getByRole('button', { name: '편집으로 돌아가기' }).click();
  await page.locator('.print-preview-controls').waitFor({ state: 'hidden' });
  // The editor can finish paginating after the first font-ready signal.
  // Check the reflowed document after leaving the print view.
  await expect.poll(() => page.locator('.document-stack').evaluate(async stack => {
    const frames = [];
    for (let i = 0; i < 4; i++) {
      await new Promise(requestAnimationFrame);
      frames.push(Number(stack.dataset.pages));
    }
    return frames;
  }), { timeout: 90000 }).toEqual(Array(4).fill(sheets.length));
  // Hash inside the test so assertion failures never print document text.
  return sheets.map(({ text, ...rest }) => ({ ...rest, hash: createHash('sha256').update(text).digest('hex') }));
}

async function check(file, expectedPages, expectedRows) {
  const name = path.basename(file);
  const directory = await mkdtemp(path.join(tmpdir(), 'word-studio-hwp-'));
  const profile = path.join(directory, 'profile');
  const saved = path.join(directory, '저장.docx'), reopened = path.join(directory, '재열기.docx');
  const env = { ...process.env, STUDIO_DISABLE_UPDATES: '1' };
  delete env.ELECTRON_RUN_AS_NODE;
  delete env.WORD_STUDIO_DEV;
  let app, close;
  try {
    app = await electron.launch({
      executablePath: path.resolve(process.env.WORD_STUDIO_EXECUTABLE || 'release/windows/Word Studio/Word Studio.exe'),
      args: ['--user-data-dir=' + profile, '--disable-background-timer-throttling',
        ...(scale === undefined ? [] : ['--force-device-scale-factor=' + scale]), file],
      env, timeout: 60000,
    });
    // Keep the test profile and the user's desktop independent. Saving,
    // reopening and the new-window IPC all run through the packaged app.
    await app.evaluate(({ app, BrowserWindow }) => {
      const hide = window => {
        window.setSkipTaskbar(true);
        window.setFocusable(false);
        window.webContents.setBackgroundThrottling(false);
        window.show = () => {};
        window.focus = () => {};
        if (window.isVisible()) window.hide();
      };
      BrowserWindow.getAllWindows().forEach(hide);
      app.on('browser-window-created', (_, window) => hide(window));
    });
    close = await lifetime(app, name, 1800000);
    const errors = [];
    const listen = window => window.on('pageerror', error => errors.push(error.name));
    const page = await app.firstWindow();
    listen(page);
    app.on('window', listen);
    await app.evaluate(({ app, dialog }, { profile, saved, reopened }) => {
      if (app.getPath('userData') !== profile) throw new Error('Test profile unavailable');
      globalThis.saveExtensions = [];
      globalThis.messageBoxes = 0;
      dialog.showMessageBox = async () => { globalThis.messageBoxes++; return { response: 1 }; };
      dialog.showMessageBoxSync = () => { globalThis.messageBoxes++; return 1; };
      dialog.showSaveDialog = async (_, options) => {
        globalThis.saveExtensions = options.filters.flatMap(filter => filter.extensions);
        return { canceled: false, filePath: saved };
      };
      dialog.showOpenDialog = async () => ({ canceled: false, filePaths: [reopened] });
    }, { profile, saved, reopened });
    const count = page.getByTestId('hwp-page-count');
    await expect(count).toHaveText(/\/\s*\d+/, { timeout: 90000 });
    const pages = Number((await count.textContent()).replace(/\D/g, ''));
    assert(pages > 0);
    if (expectedPages) assert.equal(pages, expectedPages, name + ' original');
    await expect(page.locator('.hwp-source-warning')).toHaveCount(0);
    await page.getByRole('button', { name: 'Word 화면에서 편집', exact: true }).click();
    await page.locator('.document-stack[data-hwp-comparison]').waitFor({ state: 'attached', timeout: 600000 });
    const before = await inspect(page);
    await page.keyboard.press('Control+s');
    await page.getByText('DOCX 파일을 저장했습니다', { exact: true }).first().waitFor({ state: 'attached', timeout: 300000 });
    assert.deepEqual(await app.evaluate(() => globalThis.saveExtensions), ['docx']);
    assert.equal((await readFile(saved)).readUInt32LE(0), 0x04034b50, 'Missing DOCX ZIP header');
    // A distinct path forces a real load instead of activating the existing editor.
    await copyFile(saved, reopened);
    const next = app.waitForEvent('window', { timeout: 90000 });
    await page.keyboard.press('Control+o');
    const second = await next;
    await expect(second.locator('.topbar').getByRole('textbox', { name: '문서 제목', exact: true }))
      .toHaveValue(path.basename(reopened, '.docx'), { timeout: 300000 });
    const after = await inspect(second);
    assert.equal(await app.evaluate(() => globalThis.messageBoxes), 0, name + ' unexpected modal');
    assert.deepEqual(errors, []);
    console.log(name, 'reader', pages, 'print', before.length, 'reopened', after.length);
    assert.equal(before.length, pages, name + ' converted');
    if (expectedRows) assert.deepEqual(before.map(p => p.rows), expectedRows, name + ' printed rows');
    assert.deepEqual(after, before, name + ' DOCX page contents');
  } finally {
    try {
      if (close) await close();
      else if (app) await app.close();
    } finally {
      await rm(directory, { recursive: true, force: true, maxRetries: 5 });
    }
  }
}

async function main() {
  const inputs = process.argv.slice(2);
  if (inputs.length) {
    for (const input of inputs) {
      assert(/\.hwpx?$/i.test(input), 'Expected an HWP or HWPX path');
      await check(path.resolve(input));
    }
  } else {
    await check(path.resolve('tests/fixtures/hwp/standard-lease.hwp'), 6);
    await check(path.resolve('tests/fixtures/hwp/deposit-guarantee-consent.hwp'), 2);
    for (const extension of ['hwp', 'hwpx'])
      await check(path.resolve('tests/fixtures/hwp/landscape-pagination.' + extension), 4, [7, 7, 7, 7]);
  }
}

main().catch(error => { console.error(error); process.exitCode = 1; });
