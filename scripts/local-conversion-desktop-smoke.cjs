'use strict';

const { _electron: electron, expect } = require('@playwright/test');
const fs = require('node:fs/promises');
const path = require('node:path');
const assert = require('node:assert/strict');
const JSZip = require('jszip');
const { openHancomReview } = require('./native-hangul-review.cjs');

async function main() {
  const root = path.resolve(__dirname, '..');
  const directory = await fs.mkdtemp(path.join(root, '.cache/desktop-conversion-'));
  const source = path.join(directory, 'input');
  const packaged = process.env.WORD_STUDIO_EXECUTABLE;
  const env = { ...process.env };
  delete env.ELECTRON_RUN_AS_NODE;
  delete env.WORD_STUDIO_DEV;
  const app = await electron.launch({
    executablePath: packaged || require('electron'),
    args: [...(packaged ? [] : [root]), '--user-data-dir=' + path.join(directory, 'profile')],
    env,
  });
  const close = await require('./native-smoke-lifetime.cjs')(app, 'Offline document conversion');
  try {
    await fs.mkdir(path.join(source, 'nested'), { recursive: true });
    const page = await app.firstWindow();
    const errors = [], network = [];
    page.on('pageerror', error => errors.push(error.message));
    page.on('request', req => {
      if (/^https?:/.test(req.url())) network.push(req.resourceType());
    });
    await page.setViewportSize({ width: 1440, height: 1000 });
    const editor = page.getByRole('textbox', { name: '문서 편집 영역', exact: true });
    const initial = '로컬 문서 편집 / Local document 42';
    await editor.fill(initial);
    // Only the native path chooser is stubbed. Exercise the actual menu,
    // preload, renderer, native file validation and atomic file writes.
    const choose = async filename => app.evaluate(({ dialog }, destination) => {
      dialog.showSaveDialog = async (...args) => {
        globalThis.savedFilters = args.at(-1).filters;
        return destination ? { canceled: false, filePath: destination } : { canceled: true };
      };
    }, filename);
    const menu = async label => app.evaluate(({ Menu }, name) => {
      const file = Menu.getApplicationMenu().items.find(item => item.label === 'File');
      const entry = file.submenu.items.find(item => item.label === name);
      if (!entry) throw new Error('Missing menu entry ' + name);
      entry.click();
    }, label);
    const filters = () => app.evaluate(() => globalThis.savedFilters?.[0]?.extensions);
    const owner = path.join(source, 'doc.docx');
    await choose(owner);
    await menu('Save As…');
    await expect.poll(async () => fs.stat(owner).then(x => x.size, () => 0)).toBeGreaterThan(0);
    const saved = await fs.readFile(owner);
    const later = initial + ' · 후속 편집';
    await editor.fill(later);
    const dialog = page.locator('.conversion-dialog[open]');
    for (const format of ['hwpx','hwp']) {
      const output = path.join(source, 'nested', 'doc.' + format);
      const { button, inputPages, outputPages } = await openHancomReview(app, page, format, 30_000);
      assert.deepEqual([inputPages, outputPages], [1, 1]);
      await expect(button).toBeEnabled({ timeout: 30_000 });
      if (format === 'hwpx') {
        await choose(null);
        await button.click();
        await expect.poll(filters).toEqual([format]);
        await expect(button).toBeEnabled();
      }
      await choose(output);
      await button.click();
      await expect(dialog).toHaveCount(0);
      assert.deepEqual(await filters(), [format]);
      const data = await fs.readFile(output);
      if (format === 'hwpx') {
        const zip = await JSZip.loadAsync(data, { checkCRC32: true });
        assert.ok((await zip.file('Contents/section0.xml').async('text')).includes('후속 편집'));
      } else assert.equal(data.subarray(0,8).toString('hex'), 'd0cf11e0a1b11ae1');
      await expect(page.locator('.save-indicator')).toContainText('수정됨');
    }
    const batch = path.join(directory, 'output.zip');
    await menu('Batch Convert Folder…');
    await dialog.getByLabel('폴더 선택', { exact: true }).setInputFiles(source);
    await dialog.getByRole('button', { name: '변환 시작' }).click();
    await expect(dialog).toContainText('성공 3개 · 실패 0개', { timeout: 60_000 });
    await choose(batch);
    await dialog.getByRole('button', { name: 'ZIP 파일 저장' }).click();
    await expect(dialog).toHaveCount(0);
    assert.deepEqual(await filters(), ['zip']);
    const zip = await JSZip.loadAsync(await fs.readFile(batch), { checkCRC32: true });
    const report = JSON.parse(await zip.file('conversion-report.json').async('text'));
    assert.equal(report.converted, 3);
    for (const record of report.records) {
      assert.equal(record.sourcePages, 1);
      assert.equal(record.outputPages, 1);
      const fromWord = record.source.endsWith('.docx');
      const item = await JSZip.loadAsync(await zip.file(record.output).async('nodebuffer'), { checkCRC32: true });
      const xml = await item.file(fromWord ? 'Contents/section0.xml' : 'word/document.xml').async('text');
      assert.ok(xml.includes('Local document 42'));
      assert.equal(xml.includes('후속 편집'), !fromWord);
    }
    assert.deepEqual(await fs.readFile(owner), saved);
    await expect(editor).toContainText(later);
    // An export or batch job must not bind the active editor to a copy.
    await choose(null);
    await menu('Save');
    await expect.poll(async () => (await fs.readFile(owner)).equals(saved)).toBe(false);
    const updated = await JSZip.loadAsync(await fs.readFile(owner), { checkCRC32: true });
    assert.ok((await updated.file('word/document.xml').async('text')).includes('후속 편집'));
    assert.deepEqual(network, []);
    assert.deepEqual(errors, []);
    console.log('Native exports, cancel, offline folder conversion, re-open and document binding passed.');
  } finally {
    await close();
    await fs.rm(directory, { recursive:true, force:true });
  }
}
main().catch(error => { console.error(error); process.exitCode = 1; });
