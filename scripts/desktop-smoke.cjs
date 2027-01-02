'use strict';
const { _electron: electron, expect } = require('@playwright/test');
const fs = require('node:fs/promises');
const fsSync = require('node:fs');
const path = require('node:path');
const assert = require('node:assert/strict');
const root = path.resolve(__dirname, '..');

async function run() {
  const directory = await fs.mkdtemp(path.join(root, '.cache', 'desktop-smoke-'));
  const packaged = process.env.WORD_STUDIO_EXECUTABLE;
  const suffix = process.platform === 'darwin' ? 'Electron.app/Contents/MacOS/Electron'
    : process.platform === 'win32' ? 'electron.exe' : 'electron';
  const binary = packaged || [root, path.dirname(root), path.join(path.dirname(root), 'slide-studio')]
    .map(dir => path.join(dir, 'node_modules/electron/dist', suffix)).find(file => fsSync.existsSync(file));
  if (!binary) throw new Error('Install Electron before running the desktop smoke test.');
  const env = { ...process.env }; delete env.ELECTRON_RUN_AS_NODE; delete env.WORD_STUDIO_DEV;
  const app = await electron.launch({ executablePath: binary, args: [...(packaged ? [] : [root]), `--user-data-dir=${path.join(directory, 'profile')}`], env });
  const closeTestApp = await require('./native-smoke-lifetime.cjs')(app, 'Word editor');
  try {
    let window = await app.firstWindow();
    const openNext = async () => {
      const next = app.waitForEvent('window');
      await window.bringToFront();
      await window.keyboard.press('ControlOrMeta+o');
      window = await next;
      window.on('pageerror', error => errors.push(error.message));
      await window.setViewportSize({ width: 1440, height: 1000 });
    };
    const rendererSandboxed = await app.evaluate(({ BrowserWindow }) => BrowserWindow.getAllWindows()[0].webContents.getLastWebPreferences().sandbox);
    assert.equal(rendererSandboxed, true, 'Packaged apps must keep the renderer sandbox enabled.');
    // Hosted Windows runners can have a 1024px display, where the responsive
    // ribbon intentionally hides the save label. Keep this desktop scenario
    // at the same viewport as the browser suite on every host.
    await window.setViewportSize({ width: 1440, height: 1000 });
    const errors = []; window.on('pageerror', error => errors.push(error.message));
    if (process.platform === 'win32') {
      // The native menu bar must not appear above the KeyTips. Browser-only
      // tests do not cover the Windows caption or Electron accelerators.
      await window.locator('.topbar').waitFor();
      await window.keyboard.press('Alt');
      await expect(window.locator('.office-shell')).toHaveAttribute('data-ribbon-tips', 'true');
      assert.equal(await app.evaluate(({ BrowserWindow }) => BrowserWindow.getAllWindows()[0].isMenuBarVisible()), false);
      await window.keyboard.press('p');
      await expect(window.getByRole('toolbar', { name: '레이아웃 도구' })).toBeVisible();
      await window.keyboard.press('Alt+h');
      const search = window.getByRole('button', { name: '명령 검색 열기' });
      await expect(search).toHaveCSS('-webkit-app-region', 'no-drag');
      await window.keyboard.press('Alt+q');
      await expect(window.getByRole('combobox', { name: '명령 검색' })).toBeFocused();
      await window.keyboard.press('Escape');
      await expect(window.locator('.tiptap')).toBeFocused();
      await window.keyboard.press('Control+F1');
      await expect(window.locator('.ribbon')).toHaveCount(0);
      await window.keyboard.press('Control+F1');
      await expect(window.getByRole('toolbar', { name: '홈 도구' })).toBeVisible();
    }
    await window.locator('.tiptap[role="textbox"]').fill('FORMAT SAVE ROUNDTRIP 형식 저장 확인');
    if (process.platform === 'linux' && packaged && process.env.CI === 'true') {
      // The clean Ubuntu package runners have no Office installation.
      const metrics = await window.evaluate(async () => {
        const ctx = document.createElement('canvas').getContext('2d');
        const rows = [];
        for (const family of ['Calibri', 'Calibri Light', 'Candara']) {
          for (const style of ['', 'bold', 'italic', 'bold italic']) {
            ctx.font = style + ' 2048px "' + family + '"';
            const faces = await document.fonts.load(ctx.font, 'Aa');
            if (faces.length !== 1 || faces[0].status !== 'loaded') throw Error(family + ' ' + style);
            if (!style) rows.push([family, ctx.measureText(' ').width, (await document.fonts.load(ctx.font, '한글')).length]);
          }
        }
        return rows;
      });
      console.log('Installed Linux Latin faces', JSON.stringify(metrics));
      assert.deepEqual(metrics, [['Calibri', 463, 0], ['Calibri Light', 463, 0], ['Candara', 444, 0]]);
    }
    const docxCopy = path.join(directory, 'word-compatible.docx');
    const editingCopy = path.join(directory, 'editing-copy.docx');
    await app.evaluate(({ dialog }, paths) => {
      dialog.showSaveDialog = async (_window, options) => {
        globalThis.formatSaveOptions = options;
        return { canceled: false, filePath: globalThis.saveAsCopy ? paths.editingCopy : paths.docxCopy };
      };
    }, { docxCopy, editingCopy });
    await window.getByRole('button', { name: '내보내기', exact: true }).click();
    let formats = window.getByRole('region', { name: '저장 및 PDF 인쇄', exact: true });
    await expect(formats).toBeVisible();
    await expect(formats.getByRole('button')).toHaveCount(5);
    await expect(formats.locator('button strong')).toHaveText([
      'Word 문서 (.docx)', 'PDF 문서 (.pdf)', '한글 표준 문서 (.hwpx)', '한글 문서 (.hwp)', '폴더 일괄 변환',
    ]);
    await window.screenshot({ path: path.join(directory, 'save-formats.png') });
    await formats.getByRole('button', { name: /^Word 문서 \(\.docx\)/ }).click();
    await expect(window.getByText('DOCX 파일을 저장했습니다', { exact: true })).toBeVisible();
    const docxOptions = await app.evaluate(() => globalThis.formatSaveOptions);
    assert.equal(docxOptions.title, 'Word 문서 (.docx) 저장');
    assert.equal(path.dirname(docxOptions.defaultPath), await app.evaluate(({ app }) => app.getPath('documents')));
    assert.deepEqual(docxOptions.filters, [{ name: 'Word 문서 (.docx)', extensions: ['docx'] }]);
    const original = await fs.readFile(docxCopy);
    assert.equal(original.subarray(0, 2).toString(), 'PK');
    // The mocked save panel still returns the DOCX path. The main process
    // must reject it even if the operating system does not enforce its filter.
    await assert.rejects(window.evaluate(() => window.wordDesktop.exportPdf({
      name: 'wrong-extension.pdf', paginated: true,
    })), /PDF 확장자/);
    assert.deepEqual(await fs.readFile(docxCopy), original);
    await app.evaluate(({ dialog }, filename) => { dialog.showOpenDialog = async (_window, options) => {
      globalThis.fileOpenOptions = options;
      return { canceled: false, filePaths: [filename] };
    }; }, path.join(directory, 'reopened.docx'));
    await fs.copyFile(docxCopy, path.join(directory, 'reopened.docx'));
    await openNext();
    await expect(window.getByRole('textbox', { name: '문서 제목' })).toHaveValue('reopened');
    assert.equal(await app.evaluate(() => globalThis.fileOpenOptions.defaultPath), directory);
    await expect(window.locator('.tiptap[role="textbox"]')).toHaveText('FORMAT SAVE ROUNDTRIP 형식 저장 확인');
    // Simulate a second writer changing even a same-sized file. Saving must
    // leave those bytes and the editor's pending changes intact for Save As.
    const reopened = path.join(directory, 'reopened.docx');
    const external = Buffer.from(original);
    external[10] ^= 1;
    await fs.writeFile(reopened, external);
    const local = 'FORMAT SAVE ROUNDTRIP 형식 저장 확인 · 저장 충돌 후 사본';
    await window.locator('.tiptap[role="textbox"]').fill(local);
    await window.keyboard.press('ControlOrMeta+s');
    await expect(window.locator('.toast')).toContainText(/저장 실패.*다른 이름/);
    await expect(window.locator('.save-indicator')).toContainText('수정됨');
    await expect(window.locator('.tiptap[role="textbox"]')).toHaveText(local);
    assert.deepEqual(await fs.readFile(reopened), external);
    await app.evaluate(() => { globalThis.saveAsCopy = true; });
    await window.keyboard.press('ControlOrMeta+Shift+s');
    await expect.poll(() => fsSync.existsSync(editingCopy)).toBe(true);
    const editingOptions = await app.evaluate(() => globalThis.formatSaveOptions);
    // After a conflict even explicit Save As should suggest a different path.
    assert.equal(editingOptions.title, '원본 보존 · 편집본 저장');
    assert.equal(editingOptions.defaultPath, path.join(directory, 'reopened - 편집본.docx'));
    assert.deepEqual(editingOptions.filters, docxOptions.filters);
    assert.equal((await require('mammoth').extractRawText({ path: editingCopy })).value.trim(), local);
    assert.deepEqual(await fs.readFile(reopened), external);
    // A DOCX may display just the final text. Ctrl+S must not erase a
    // reviewer's history from that source, including in a forwarded window.
    const tracked = path.join(directory, '검토 원본.docx'), reviewed = path.join(directory, '편집본.docx');
    const zip = await require('jszip').loadAsync(original);
    const body = await zip.file('word/document.xml').async('string');
    zip.file('word/document.xml', body.replace('</w:p>',
      '<w:del w:id="4" w:author="QA"><w:r><w:delText>이전 검토 기록</w:delText></w:r></w:del></w:p>'));
    const trackedBytes = await zip.generateAsync({ type: 'nodebuffer' });
    await fs.writeFile(tracked, trackedBytes);
    await app.evaluate(({ dialog }, paths) => {
      dialog.showOpenDialog = async () => ({ canceled: false, filePaths: [paths.tracked] });
      globalThis.reviewSaves = [];
      dialog.showSaveDialog = async (_win, options) => {
        globalThis.reviewSaves.push(options.defaultPath);
        return { canceled: false, filePath: globalThis.reviewSaves.length === 1 ? paths.tracked : paths.reviewed };
      };
    }, { tracked, reviewed });
    await openNext();
    await expect(window.getByRole('textbox', { name: '문서 제목' })).toHaveValue('검토 원본');
    const reviewBody = window.locator('.document-stack .tiptap');
    await reviewBody.fill('새로운 편집');
    await window.keyboard.press('ControlOrMeta+s');
    await expect(window.locator('.toast')).toContainText(/저장 실패.*원본/);
    await expect(window.locator('.save-indicator')).toContainText('수정됨');
    assert.deepEqual(await fs.readFile(tracked), trackedBytes);
    assert.equal(path.basename(await app.evaluate(() => globalThis.reviewSaves[0])), '검토 원본 - 편집본.docx');
    await window.keyboard.press('ControlOrMeta+s');
    await expect(window.locator('.save-indicator')).toContainText('저장됨');
    await reviewBody.fill('편집본에서 재저장');
    await window.keyboard.press('ControlOrMeta+s');
    await expect(window.locator('.save-indicator')).toContainText('저장됨');
    assert.equal((await require('mammoth').extractRawText({ path: reviewed })).value.trim(), '편집본에서 재저장');
    assert.equal(await app.evaluate(() => globalThis.reviewSaves.length), 2);
    assert.deepEqual(await fs.readFile(tracked), trackedBytes);

    const fixture = path.join(directory, 'long-document.html');
    const pdf = path.join(directory, 'preview.pdf');
    const paragraph = '한글 PDF 페이지 배치 검증과 혼합 English 문장입니다. '.repeat(180);
    const rows = Array.from({ length: 80 }, (_, i) => `<tr><td><p>${i + 1}</p></td><td><p>행 내용 ${i + 1}</p></td></tr>`).join('');
    await fs.writeFile(fixture, `<p>${paragraph}</p><table><tr><th><p>번호</p></th><th><p>내용</p></th></tr>${rows}</table>`);
    await app.evaluate(({ dialog }, paths) => {
      dialog.showOpenDialog = async () => ({ canceled: false, filePaths: [paths.fixture] });
      dialog.showSaveDialog = async (_window, options) => {
        globalThis.pdfSaveOptions = options;
        return { canceled: false, filePath: paths.pdf };
      };
    }, { fixture, pdf });
    await window.locator('.tiptap[role="textbox"]').waitFor();
    await openNext();
    formats = window.getByRole('region', { name: '저장 및 PDF 인쇄', exact: true });
    // Page overlays repeat headers outside the editable document. Count only
    // source rows inside the textbox, excluding pagination spacer widgets.
    await expect(window.locator('.tiptap[role="textbox"] table tr:not(.ProseMirror-widget)')).toHaveCount(81);
    await expect.poll(() => window.evaluate(async () => (await window.wordDesktop.readRecovery()).some(r =>
      JSON.parse(r.current).title === 'long-document'))).toBe(true);
    const recovery = await window.evaluate(() => window.wordDesktop.readRecovery());
    assert.ok(recovery.some(record => JSON.parse(record.current).title === 'long-document'));
    const cells = window.locator('.tiptap[role="textbox"] tr:not(.ProseMirror-widget) > td,.tiptap[role="textbox"] tr:not(.ProseMirror-widget) > th');
    await cells.nth(0).click(); await cells.nth(3).click({ modifiers: ['Shift'] });
    await expect(window.locator('.tiptap[role="textbox"] .selectedCell')).toHaveCount(4);
    await cells.nth(1).click({ button: 'right' });
    const tableMenu = window.getByRole('dialog', { name: '표 셀 편집' });
    await expect(tableMenu).toBeVisible();
    await tableMenu.getByRole('button', { name: '셀 배경 #e2efd9', exact: true }).click();
    await tableMenu.getByRole('tab', { name: '테두리', exact: true }).click();
    await tableMenu.getByLabel('테두리 선 종류').selectOption('dashed');
    await tableMenu.getByLabel('테두리 굵기').selectOption('1.5');
    await tableMenu.getByRole('button', { name: '모든 테두리', exact: true }).click();
    await expect(cells.first()).toHaveCSS('border-top-style', 'dashed');
    await window.screenshot({ path: path.join(directory, 'table-menu.png') });
    await window.keyboard.press('Escape');
    const firstRow = window.locator('.tiptap[role="textbox"] tr:not(.ProseMirror-widget)').first();
    const rowBounds = await firstRow.boundingBox(), cellBounds = await cells.first().boundingBox();
    const edgeX = cellBounds.x + cellBounds.width / 2, edgeY = cellBounds.y + cellBounds.height - 1;
    await window.mouse.move(edgeX, edgeY);
    await expect(window.locator('.tiptap[role="textbox"]')).toHaveClass(/row-resize-cursor/);
    await window.mouse.down(); await window.mouse.move(edgeX, edgeY + 40, { steps: 6 });
    await expect(firstRow).toHaveClass(/row-height-preview/);
    await window.screenshot({ path: path.join(directory, 'row-height-drag.png') });
    await window.mouse.up();
    await expect.poll(async () => (await firstRow.boundingBox()).height).toBeCloseTo(rowBounds.height + 40, 0);
    const rowStyle = await firstRow.getAttribute('style');
    assert.match(rowStyle, /height: \d+px/);
    await window.getByRole('button', { name: '내보내기', exact: true }).click();
    await expect(formats).toBeVisible();
    await formats.getByRole('button', { name: /^PDF 문서 \(\.pdf\)/ }).click();
    await expect(window.locator('.print-page').first()).toBeVisible();
    await expect(window.locator('.print-layout th').first()).toHaveCSS('background-color', 'rgb(226, 239, 217)');
    await expect(window.locator('.print-layout th').first()).toHaveCSS('border-top-style', 'dashed');
    await expect(window.locator('.print-layout tr').first()).toHaveAttribute('style', rowStyle);
    const previewPages = await window.locator('.print-page').count();
    await window.screenshot({ path: path.join(directory, 'preview.png') });
    await expect(window.getByText('PDF를 저장했습니다', { exact: true })).toBeVisible();
    assert.equal(await app.evaluate(() => globalThis.pdfSaveOptions.defaultPath), path.join(directory, 'long-document.pdf'));
    const data = await fs.readFile(pdf);
    assert.equal(data.subarray(0, 4).toString(), '%PDF');
    const pdfPages = (data.toString('latin1').match(/\/Type\s*\/Page\b/g) || []).length;
    assert.equal(pdfPages, previewPages, 'Native PDF must match the preview page count.');
    await window.getByRole('button', { name: '편집으로 돌아가기', exact: true }).click();
    assert.equal(await window.locator('.print-layout').count(), 0);
    const isolation = await window.evaluate(() => ({ node: typeof window.require, bridge: typeof window.wordDesktop.saveRecovery, paste: typeof window.wordDesktop.paste }));
    assert.deepEqual(isolation, { node: 'undefined', bridge: 'function', paste: 'function' });

    // Exercise real IPC and filesystem errors, using only this run's profile.
    const recoveryDirectory = path.join(directory, 'profile', 'recovery');
    const recoveryBackup = path.join(directory, 'recovery-before-fault');
    const nextFixture = path.join(directory, 'next.txt');
    const savedCopy = path.join(directory, 'preserved.docx');
    await fs.writeFile(nextFixture, 'NEXT DOCUMENT');
    await fs.rename(recoveryDirectory, recoveryBackup);
    await fs.writeFile(recoveryDirectory, 'Deliberately block recovery writes in this test profile.');
    try {
      await window.locator('.document-stack .tiptap[role="textbox"]').fill('UNSAVED DESKTOP EDIT');
      await expect(window.getByText('자동 저장 실패 · 파일로 저장하세요', { exact: true })).toBeVisible();
      await app.evaluate(({ dialog }, filename) => {
        dialog.showOpenDialog = async () => ({ canceled: false, filePaths: [filename] });
        dialog.showSaveDialog = async () => ({ canceled: true });
      }, nextFixture);
      const unsaved = window;
      await openNext();
      await expect(window.locator('.document-stack .tiptap')).toHaveText('NEXT DOCUMENT');
      await expect(unsaved.locator('.document-stack .tiptap')).toHaveText('UNSAVED DESKTOP EDIT');
      await unsaved.bringToFront();
      await unsaved.keyboard.press('ControlOrMeta+s');
      await expect(unsaved.locator('.document-stack .tiptap')).toHaveText('UNSAVED DESKTOP EDIT');
      await app.evaluate(({ dialog }, filename) => {
        dialog.showSaveDialog = async () => ({ canceled: false, filePath: filename });
      }, savedCopy);
      await unsaved.keyboard.press('ControlOrMeta+s');
      await expect.poll(() => fsSync.existsSync(savedCopy)).toBe(true);
      await window.bringToFront();
      assert.match((await require('mammoth').extractRawText({ path: savedCopy })).value, /UNSAVED DESKTOP EDIT/);
      await expect(window.getByRole('button', { name: process.platform === 'darwin' ? '실행 취소 (⌘Z)' : '실행 취소 (Ctrl+Z)', exact: true })).toBeDisabled();
    } finally {
      await fs.unlink(recoveryDirectory);
      await fs.rename(recoveryBackup, recoveryDirectory);
    }
    await expect(window.locator('.document-stack .tiptap')).toHaveText('NEXT DOCUMENT');
    const layoutFlow = await require('./layout-desktop-smoke.cjs')(app, window, directory);
    const userWorkflows = await require('./workflow-desktop-smoke.cjs')(app, window, directory);
    assert.deepEqual(errors, []);
    const report = { passed: true, packaged: Boolean(packaged), platform: process.platform, tableContextMenu: true, tableRowResize: true,
      layoutFlow, userWorkflows, previewPages, pdfPages, pdfBytes: data.length, recoveryRecords: recovery.length,
      failedRecoveryProtected: true, savedCopyVerified: true, trackedSourceProtected: true, formatPicker: true, docxRoundtrip: true, distinctEditingCopy: true,
      rendererSandboxed, rendererErrors: errors, directory };
    await fs.writeFile(path.join(directory, 'result.json'), JSON.stringify(report, null, 2));
    console.log(JSON.stringify(report, null, 2));
  } catch (error) { console.error('Native editor assertion failed:', error); throw error; }
  finally { await closeTestApp(); }
}
fs.mkdir(path.join(root, '.cache'), { recursive: true }).then(run).catch(error => { console.error(error); process.exitCode = 1; });
