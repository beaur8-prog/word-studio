'use strict';
const { _electron: electron, expect } = require('@playwright/test');
const fs = require('node:fs/promises');
const path = require('node:path');
const assert = require('node:assert/strict');
const { createHash } = require('node:crypto');
const root = path.resolve(__dirname, '..');

async function main() {
  const directory = await fs.mkdtemp(path.join(root, '.cache/hwp-editing-native-'));
  const packaged = process.env.WORD_STUDIO_EXECUTABLE;
  const env = { ...process.env }; delete env.ELECTRON_RUN_AS_NODE; delete env.WORD_STUDIO_DEV;
  const app = await electron.launch({ executablePath: packaged || require('electron'), args: [...(packaged ? [] : [root]), '--user-data-dir=' + path.join(directory, 'profile')], env });
  const close = await require('./native-smoke-lifetime.cjs')(app, 'HWP editing');
  try {
    const first = await app.firstWindow(), errors = [], reports = [];
    let page = first;
    let largeDocument;
    page.on('pageerror', error => errors.push(error.message));
    await page.setViewportSize({ width: 1440, height: 1000 });
    await page.locator('.tiptap').fill('NATIVE HWP EDITING — disposable test document');
    await expect(page.locator('.save-indicator')).toContainText('수정됨');
    // Wait for the first recovery snapshot before starting a separate undo group.
    await expect.poll(() => first.evaluate(async () =>
      (await window.wordDesktop.readRecovery()).some(x => x.current.includes('NATIVE HWP EDITING')))).toBe(true);
    await page.keyboard.press('End');
    await page.keyboard.insertText(' undo-marker');
    await expect(page.locator('.tiptap')).toContainText('undo-marker');
    const open = async file => {
      const previous = page;
      const contents = await previous.locator('.tiptap').first().textContent();
      await app.evaluate(({ dialog }, value) => { dialog.showOpenDialog = async () => ({ canceled: false, filePaths: [value] }); }, file);
      const viewer = app.waitForEvent('window', { timeout: 90000 });
      await page.keyboard.press('ControlOrMeta+o');
      page = await viewer;
      const reader = page.getByRole('dialog', { name: 'HWP 읽기', exact: true });
      await expect(reader.getByTestId('hwp-page')).toBeVisible({ timeout: 60000 });
      await reader.getByRole('button', { name: 'Word 화면에서 편집', exact: true }).click();
      page.on('pageerror', error => errors.push(error.message));
      // HWP and HWPX copies may have the same basename as the current editor.
      // Wait for the actual transition, not an already-matching title.
      await expect(reader).not.toBeVisible({ timeout: 60000 });
      assert.equal(await previous.locator('.tiptap').first().textContent(), contents);
      if (!first.isClosed()) await expect(first.locator('.tiptap')).toContainText('NATIVE HWP EDITING');
      await page.bringToFront();
      await expect(page.getByRole('region', { name: 'HWP 처리 진행', exact: true })).toHaveCount(0, { timeout: 60000 });
      await expect(page.getByRole('textbox', { name: '문서 제목', exact: true })).toHaveValue(path.basename(file).replace(/\.(hwp|hwpx)$/i, ''), { timeout: 60000 });
    };
    await open(path.join(root, 'tests/fixtures/hwp/reader.hwp'));
    await page.locator('.tiptap td').filter({ hasText: '테이블 속 한글' }).locator('p').first().fill('NATIVE 편집한 표 2026');
    for (const format of ['hwp', 'hwpx']) {
      const file = path.join(directory, 'edited.' + format);
      await app.evaluate(({ dialog }, value) => {
        dialog.showSaveDialog = async (_window, options) => {
          const name = value.format === 'hwp' ? '한글 문서 (.hwp)' : '한글 표준 문서 (.hwpx)';
          if (!options.filters.some(filter => filter.extensions.includes(value.format) && filter.name === name)) throw Error('Missing native Hancom save filter');
          return { canceled: true };
        };
      }, { format });
      if (format === 'hwp') {
        await page.getByRole('button', { name: '내보내기', exact: true }).click();
        await page.getByRole('region', { name: '다른 형식으로 저장', exact: true }).getByRole('button', { name: /^한글 문서 \(\.hwp\)/ }).click();
      } else await app.evaluate(({ Menu }, value) => {
        const fileMenu = Menu.getApplicationMenu().items.find(item => item.label === 'File');
        const item = fileMenu.submenu.items.find(item => item.label === `Export Hangul Document (${value.toUpperCase()})…`);
        if (!item) throw Error('Missing native export menu'); item.click();
      }, format);
      const dialog = page.getByRole('dialog', { name: '한글 문서로 내보내기', exact: true });
      await expect(dialog).toBeVisible({ timeout: 60000 });
      await dialog.getByRole('button', { name: format.toUpperCase() + ' 파일 저장', exact: true }).click();
      await expect(dialog.getByRole('button', { name: format.toUpperCase() + ' 파일 저장', exact: true })).toBeEnabled();
      await expect(dialog).toBeVisible(); // Native cancellation retains the staged export.
      await app.evaluate(({ dialog }, value) => { dialog.showSaveDialog = async () => ({ canceled: false, filePath: value }); }, file);
      await dialog.getByRole('button', { name: format.toUpperCase() + ' 파일 저장', exact: true }).click();
      await expect(dialog).not.toBeVisible();
      const bytes = await fs.readFile(file);
      assert.equal(bytes.subarray(0, format === 'hwp' ? 8 : 2).toString('hex'), format === 'hwp' ? 'd0cf11e0a1b11ae1' : '504b');
      await open(file);
      await expect(page.locator('.tiptap')).toContainText('NATIVE 편집한 표 2026');
      await expect(page.locator('.tiptap table')).toHaveCount(1);
      reports.push({ format, bytes: bytes.length, sha256: createHash('sha256').update(bytes).digest('hex'), file });
    }
    await first.bringToFront();
    await first.locator('.tiptap').focus();
    await first.keyboard.press('ControlOrMeta+z');
    await expect(first.locator('.tiptap')).not.toContainText('undo-marker');
    await expect(first.locator('.tiptap')).toContainText('NATIVE HWP EDITING');
    await expect(first.locator('.save-indicator')).toContainText('수정됨');
    await first.close();
    await page.bringToFront();
    await expect(page.locator('.tiptap')).toContainText('NATIVE 편집한 표 2026');
    const independent = path.join(directory, 'independent.wordstudio');
    await app.evaluate(({ dialog }, filePath) => { dialog.showSaveDialog = async () => ({ canceled: false, filePath }); }, independent);
    await page.keyboard.press('ControlOrMeta+s');
    await expect.poll(async () => fs.readFile(independent, 'utf8').catch(() => '')).toContain('NATIVE 편집한 표 2026');
    if (process.env.HWP_LARGE_FIXTURE_JSON) {
      const fixture = JSON.parse(await fs.readFile(process.env.HWP_LARGE_FIXTURE_JSON, 'utf8'));
      await open(path.resolve(fixture.files.hwp.file));
      await expect(page.locator('.tiptap img:not(.ProseMirror-separator)')).toHaveCount(fixture.imageSHA256.length);
      const source = 'data:image/png;base64,' + (await fs.readFile(fixture.largeImage)).toString('base64');
      const copies = Number(process.env.HWP_LARGE_STORAGE_COPIES || 2);
      assert.ok(Number.isInteger(copies) && copies >= 2 && copies <= 8);
      const id = 'large-native-' + Date.now(), title = 'LARGE NATIVE STORAGE';
      const original = path.join(directory, 'large-storage.wordstudio'), saved = path.join(directory, 'large-saved.wordstudio');
      await fs.writeFile(original, JSON.stringify({ format: 'word-studio', version: 1, id, title, updatedAt: new Date().toISOString(), comments: [],
        page: { size: 'A4', orientation: 'portrait', margin: 25, header: '', footer: '', pageNumbers: false },
        content: { type: 'doc', content: Array.from({ length: copies }, () => ({ type: 'image', attrs: { src: source, width: 320, height: 875 } })) } }));
      await app.evaluate(({ dialog }, value) => { dialog.showOpenDialog = async () => ({ canceled: false, filePaths: [value] }); }, original);
      const copyWindow = app.waitForEvent('window', { timeout: 90000 });
      await page.keyboard.press('ControlOrMeta+o');
      page = await copyWindow;
      await expect(page.getByRole('textbox', { name: '문서 제목', exact: true })).toHaveValue(title, { timeout: 60000 });
      await expect(page.locator('.tiptap img:not(.ProseMirror-separator)')).toHaveCount(copies);
      const profile = await app.evaluate(({ app }) => app.getPath('userData'));
      const sessionId = await page.evaluate(async title => (await window.wordDesktop.listWindows()).find(w => w.title === title).id, title);
      const recovery = path.join(profile, 'recovery', sessionId + '.json');
      await expect.poll(async () => fs.stat(recovery).then(s => s.size).catch(() => 0), { timeout: 60000 }).toBeGreaterThan(0);
      const records = await require('../electron/recovery.cjs').createRecoveryStore(path.dirname(recovery)).list();
      const recovered = JSON.parse(records.find(record => { try { return JSON.parse(record.current).id === sessionId; } catch { return false; } }).current);
      const recoveredImages = recovered.content.content.filter(node => node.type === 'image');
      assert.equal(recovered.title, title); assert.equal(recoveredImages.length, copies);
      for (const image of recoveredImages) assert.equal(image.attrs.src, source);
      await app.evaluate(({ dialog }, value) => { dialog.showSaveDialog = async () => ({ canceled: false, filePath: value }); }, saved);
      await page.keyboard.press('ControlOrMeta+Shift+s');
      await page.getByRole('button', { name: /편집본 다른 이름으로 저장/ }).click();
      await expect(page.getByText('편집본 (.wordstudio)을 저장했습니다', { exact: true })).toBeVisible({ timeout: 60000 });
      await expect.poll(async () => fs.stat(saved).then(s => s.size).catch(() => 0), { timeout: 60000 }).toBeGreaterThan(40 * 1024 * 1024);
      const reopened = JSON.parse(await fs.readFile(saved, 'utf8'));
      const savedImages = reopened.content.content.filter(node => node.type === 'image');
      assert.equal(savedImages.length, copies);
      for (const image of savedImages) assert.equal(image.attrs.src, source);
      largeDocument = { version: await app.evaluate(({ app }) => app.getVersion()), sourceBytes: fixture.files.hwp.bytes,
        importedImages: fixture.imageSHA256.length, individualImageBytes: (await fs.stat(fixture.largeImage)).size,
        savedBytes: (await fs.stat(saved)).size, savedImages: copies, nativeRecovery: true, nativeOpenAndSave: true, imagesPreserved: true };
    }
    await page.screenshot({ path: path.join(directory, 'edited-word-screen.png') });
    assert.deepEqual(errors, []);
    const report = { passed: true, platform: process.platform, packaged: Boolean(packaged), nativeCancellation: true, nativeMenuAndFilters: true, reports, largeDocument, rendererErrors: errors, directory };
    await fs.writeFile(path.join(directory, 'result.json'), JSON.stringify(report, null, 2) + '\n');
    console.log(JSON.stringify(report, null, 2));
  } catch (error) {
    const page = await app.firstWindow().catch(() => undefined);
    if (page) {
      await page.screenshot({ path: path.join(directory, 'failure.png') }).catch(() => {});
      await fs.writeFile(path.join(directory, 'failure.txt'), await page.locator('body').innerText().catch(() => 'Renderer unavailable'));
    }
    console.error('HWP editing evidence:', directory);
    throw error;
  } finally { await close(); }
}
main().catch(error => { console.error(error); process.exitCode = 1; });
