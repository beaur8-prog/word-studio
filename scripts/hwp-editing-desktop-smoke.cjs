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
    await app.evaluate(({ dialog, Menu }) => {
      const fileMenu = Menu.getApplicationMenu().items.find(item => item.label === 'File');
      if (fileMenu.submenu.items.filter(item => /Export Hangul/.test(item.label)).length !== 2)
        throw Error('Expected separate HWPX and HWP export actions');
      dialog.showSaveDialog = async (_window, options) => {
        globalThis.filters = options.filters;
        return { canceled: true };
      };
    });
    await page.keyboard.press('ControlOrMeta+s');
    await expect.poll(() => app.evaluate(() => globalThis.filters)).toEqual([{ name: 'Word 문서 (.docx)', extensions: ['docx'] }]);
    await expect(page.locator('.busy-indicator')).toHaveCount(0);
    await expect(page.locator('.tiptap')).toContainText('NATIVE 편집한 표 2026');
    await first.bringToFront();
    await first.locator('.tiptap').focus();
    await first.keyboard.press('ControlOrMeta+z');
    await expect(first.locator('.tiptap')).not.toContainText('undo-marker');
    await expect(first.locator('.tiptap')).toContainText('NATIVE HWP EDITING');
    await expect(first.locator('.save-indicator')).toContainText('수정됨');
    await first.close();
    await page.bringToFront();
    await expect(page.locator('.tiptap')).toContainText('NATIVE 편집한 표 2026');
    const independent = path.join(directory, 'independent.docx');
    await app.evaluate(({ dialog }, filePath) => { dialog.showSaveDialog = async () => ({ canceled: false, filePath }); }, independent);
    await page.keyboard.press('ControlOrMeta+s');
    await expect(page.getByText('DOCX 파일을 저장했습니다', { exact: true })).toBeVisible();
    assert.match((await require('mammoth').extractRawText({ path: independent })).value, /NATIVE 편집한 표 2026/);
    const bytes = await fs.readFile(independent);
    reports.push({ format: 'docx', bytes: bytes.length, sha256: createHash('sha256').update(bytes).digest('hex'), file: independent });
    if (process.env.HWP_LARGE_FIXTURE_JSON) {
      const fixture = JSON.parse(await fs.readFile(process.env.HWP_LARGE_FIXTURE_JSON, 'utf8'));
      await open(path.resolve(fixture.files.hwp.file));
      await expect(page.locator('.tiptap img:not(.ProseMirror-separator)')).toHaveCount(fixture.imageSHA256.length);
      const source = 'data:image/png;base64,' + (await fs.readFile(fixture.largeImage)).toString('base64');
      const copies = Number(process.env.HWP_LARGE_STORAGE_COPIES || 2);
      assert.ok(Number.isInteger(copies) && copies >= 2 && copies <= 8);
      const id = 'large-native-' + Date.now(), title = 'LARGE NATIVE STORAGE';
      const original = path.join(directory, 'large-storage.wordstudio'), saved = path.join(directory, 'large-saved.docx');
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
      await expect(page.getByText('DOCX 파일을 저장했습니다', { exact: true })).toBeVisible({ timeout: 60000 });
      const reopened = await require('jszip').loadAsync(await fs.readFile(saved));
      const xml = await reopened.file('word/document.xml').async('string');
      assert.equal((xml.match(/<w:drawing>/g) || []).length, copies);
      const images = reopened.file(/^word\/media\/.+\.png$/);
      assert.ok(images.length);
      for (const image of images) assert.equal('data:image/png;base64,' + await image.async('base64'), source);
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
