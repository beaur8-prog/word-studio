'use strict';

const { _electron: electron, expect } = require('@playwright/test');
const fs = require('node:fs/promises');
const path = require('node:path');
const { layoutArgs, isolateLayoutWindows, checkDisplayScale, checkNativePages } = require('./native-layout-window.cjs');

// A title change precedes pagination and late font loads. Do not record
// the temporary page count of the previous or partially laid-out file.
async function settledPageCount(stack) {
  let result = 0;
  await expect.poll(async () => {
    result = await stack.evaluate(async element => {
      await document.fonts.ready;
      const count = Number(element.dataset.pages);
      for (let frame = 0; frame < 6; frame++) {
        await new Promise(requestAnimationFrame);
        if (document.fonts.status !== 'loaded' || Number(element.dataset.pages) !== count) return 0;
      }
      return count;
    });
    return result;
  }, { timeout: 90000 }).toBeGreaterThan(0);
  return result;
}

async function main() {
  const fromSource = process.argv.includes('--from-source');
  const executablePath = fromSource ? require('electron') : path.resolve(process.env.WORD_STUDIO_EXECUTABLE);
  const inventory = JSON.parse(await fs.readFile(process.env.WINDOWS_PUBLIC_QA_INVENTORY, 'utf8'));
  const directory = await fs.mkdtemp(path.join(process.env.RUNNER_TEMP, 'studio-native-originals-'));
  const env = { ...process.env, STUDIO_DISABLE_UPDATES: '1' };
  delete env.ELECTRON_RUN_AS_NODE;
  delete env.WORD_STUDIO_DEV;
  let failures = 0;
  let measured = 0;

  for (const item of inventory.filter(row => row.verified)) {
    const pdf = path.join(directory, item.id + '.pdf');
    let stage = 'launch';
    let app;
    let close;
    try {
      const profile = path.join(directory, item.id);
      app = await electron.launch({
        executablePath,
        args: [...layoutArgs(profile), ...(fromSource ? [path.resolve(__dirname, '../..')] : [])],
        env, timeout: 60000,
      });
      await isolateLayoutWindows(app, profile);
      close = await require('../native-smoke-lifetime.cjs')(app, 'Public original ' + item.id, 1050000);
      const page = await app.firstWindow();
      // Playwright viewport emulation resets Electron's device scale to 1.
      const window = await app.browserWindow(page);
      await window.evaluate(win => win.setContentSize(1440, 1000));
      await window.dispose();
      const displayScale = await checkDisplayScale(page);
      await page.evaluate(() => {
        const tasks = [];
        window.qaLongTasks = tasks;
        new PerformanceObserver(list => {
          for (const task of list.getEntries()) tasks.push({ at: task.startTime, duration: task.duration });
        }).observe({ type: 'longtask' });
      });
      await page.locator('.tiptap').first().waitFor({ state: 'visible' });
      await app.evaluate(({ dialog }, files) => {
        dialog.showOpenDialog = async () => ({ canceled: false, filePaths: [files.source] });
        dialog.showSaveDialog = async () => ({ canceled: false, filePath: files.pdf });
      }, { source: item.path, pdf });
      stage = 'open';
      await page.keyboard.press('ControlOrMeta+o');
      let readerPages = null, readyStarted = Date.now(), rendererStarted = 0;
      if (item.ext !== 'docx') {
        const reader = page.getByRole('dialog', { name: 'HWP 읽기', exact: true });
        await reader.getByTestId('hwp-page').waitFor({ state: 'visible', timeout: 75000 });
        readerPages = Number((await reader.getByTestId('hwp-page-count').textContent()).replace(/\D/g, ''));
        if (!Number.isSafeInteger(readerPages) || readerPages < 1) throw new Error('Reader page count unavailable');
        console.log('WINDOWS_NATIVE_READER ' + item.id + ' ' + readerPages);
        stage = 'convert-analysis';
        const conversionStarted = Date.now();
        await reader.getByRole('button', { name: 'Word 화면에서 편집', exact: true }).click();
        stage = 'convert-editor-command';
        readyStarted = Date.now();
        rendererStarted = await page.evaluate(() => performance.now());
        stage = 'convert-editor-view';
        await reader.waitFor({ state: 'hidden', timeout: 360000 });
        const comparison = await page.locator('.document-stack[data-hwp-comparison]').getAttribute('data-hwp-comparison', { timeout: 10000 });
        const previewEstimate = comparison?.match(/Word(?: Studio)? 인쇄 (\d+)쪽/);
        console.log('WINDOWS_NATIVE_ESTIMATE ' + item.id + ' ' + (previewEstimate?.[1] ?? 'unavailable'));
        console.log('WINDOWS_NATIVE_CONVERT ' + item.id + ' ' + (Date.now() - conversionStarted));
      }
      stage = 'editor-title';
      await expect(page.locator('.topbar').getByRole('textbox', { name: '문서 제목', exact: true }))
        .toHaveValue(item.id, { timeout: 60000 });
      stage = 'editor-ready';
      await page.locator('.busy-indicator').waitFor({ state: 'hidden', timeout: 90000 });
      await page.evaluate(() => document.fonts.ready);
      const stack = page.locator('.document-stack');
      await expect(stack).toHaveAttribute('data-pages', /^[1-9]\d*$/, { timeout: 60000 });
      const editorPages = await settledPageCount(stack);
      const editorMilliseconds = Date.now() - readyStarted;
      const editorLongTasks = await page.evaluate(start => window.qaLongTasks.filter(task => task.at >= start)
        .map(task => Math.round(task.duration)).sort((a,b) => b-a).slice(0,5), rendererStarted);
      console.log('WINDOWS_HWP_EDITOR_READY ' + JSON.stringify({ id: item.id, editorPages, editorMilliseconds, editorLongTasks }));
      stage = 'preview-tab';
      const previewStarted = Date.now();
      await page.locator('nav.tabs').getByRole('button', { name: '보기', exact: true }).click({ timeout: 75000 });
      stage = 'preview-command';
      await page.locator('.ribbon').getByRole('button', { name: '인쇄 미리보기', exact: true }).click({ timeout: 75000 });
      stage = 'preview-layout';
      const toolbar = page.locator('.print-preview-controls');
      await toolbar.waitFor({ state: 'visible', timeout: 120000 });
      const previewPages = await page.locator('.print-layout.preview .print-page').count();
      const previewMilliseconds = Date.now() - previewStarted;
      stage = 'pdf';
      const pdfStarted = Date.now();
      await toolbar.getByRole('button', { name: 'PDF 저장', exact: true }).click({ timeout: 75000 });
      await expect.poll(() => fs.stat(pdf).then(item => item.size).catch(() => 0), { timeout: 90000 }).toBeGreaterThan(0);
      const bytes = await fs.readFile(pdf);
      const pdfPages = (bytes.toString('latin1').match(/\/Type\s*\/Page\b/g) || []).length;
      if (!pdfPages) throw new Error('Native PDF page count unavailable');
      const pdfMilliseconds = Date.now() - pdfStarted;
      stage = 'resume-editor';
      await toolbar.getByRole('button', { name: '편집으로 돌아가기' }).click();
      await toolbar.waitFor({ state: 'hidden' });
      const resumedPages = await settledPageCount(stack);
      const metrics = { id: item.id, displayScale, readerPages, editorPages, previewPages, pdfPages, resumedPages,
        previewMilliseconds, pdfMilliseconds };
      console.log('WINDOWS_NATIVE_ORIGINAL ' + JSON.stringify(metrics));
      if (process.argv.includes('--strict-pages')) {
        stage = 'verify-pages';
        await checkNativePages(item, metrics);
      }
      measured++;
    } catch (error) {
      // Playwright errors can include source content. Emit only fixed stage labels.
      const reason = error?.name === 'TimeoutError'
        ? (/intercepts pointer events/.test(error.message) ? 'pointer-interception' : 'timeout')
        : 'error';
      console.log('WINDOWS_NATIVE_FAILURE ' + item.id + ' ' + stage + ' ' + reason);
      failures++;
    } finally {
      if (close) await close().catch(() => { failures++; });
      else if (app?.process().exitCode === null) app.process().kill();
    }
  }
  console.log('WINDOWS_NATIVE_TOTAL expected ' + inventory.length + ' measured ' + measured + ' failed ' + failures);
  if (failures || !measured || measured !== inventory.length) process.exitCode = 1;
}

main().catch(() => { console.error('Native original check failed outside a document stage'); process.exitCode = 1; });
