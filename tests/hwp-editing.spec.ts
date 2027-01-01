import { test, expect, type Page } from '@playwright/test';
import path from 'node:path';
import fs from 'node:fs/promises';
import { createRequire } from 'node:module';
const { createLargeHwpFixture } = createRequire(import.meta.url)('./large-hwp-fixture.cjs');
let largeFixture: Promise<any> | undefined;
const temporaryFixtureDirectories: string[] = [];
async function temporaryLargeFixture(prefix: string, copies = 1) {
  await fs.mkdir('.cache', { recursive: true });
  const directory = await fs.mkdtemp(path.resolve('.cache/' + prefix));
  temporaryFixtureDirectories.push(directory);
  return createLargeHwpFixture(directory, copies);
}
test.afterAll(async () => {
  await Promise.all(temporaryFixtureDirectories.map(directory => fs.rm(directory, { recursive: true, force: true })));
});
test.afterEach(async ({}, info) => {
  if (info.status !== 'passed') return;
  // Preserve failure downloads, but do not accumulate hundreds of megabytes
  // of already-verified random-image exports on successful corpus runs.
  const entries = await fs.readdir(info.outputDir, { withFileTypes: true }).catch(() => []);
  const removed: { name: string; bytes: number }[] = [];
  for (const entry of entries) {
    if (!entry.isFile() || !/\.(wordstudio|docx|hwp|hwpx|html)$/i.test(entry.name)) continue;
    const file = path.join(info.outputDir, entry.name), bytes = (await fs.stat(file)).size;
    if (bytes <= 10 * 1024 * 1024) continue;
    try { await fs.unlink(file); removed.push({ name: entry.name, bytes }); }
    catch { /* A browser or Windows scanner may still hold a download. Keep it. */ }
  }
  if (removed.length) await fs.writeFile(info.outputPath('removed-test-downloads.json'), JSON.stringify({ reason: 'Verified generated exports; fixture generators, result JSON and failure artifacts remain', removed }, null, 2));
});
async function largeDocument() {
  if (!largeFixture) largeFixture = temporaryLargeFixture('hwp-large-regression-');
  return largeFixture;
}

async function editorImageHashes(page: Page) {
  return page.locator('.tiptap').evaluate(async root => {
    const result: string[] = [];
    for (const image of root.querySelectorAll('img:not(.ProseMirror-separator)')) {
      const bytes = await (await fetch(image.getAttribute('src')!)).arrayBuffer();
      result.push([...new Uint8Array(await crypto.subtle.digest('SHA-256', bytes))].map(n => n.toString(16).padStart(2, '0')).join(''));
    }
    return result;
  });
}

async function editFile(page: Page, file: string, timeout = 15000) {
  await page.locator('input[type=file]').first().setInputFiles(file);
  const reader = page.getByRole('dialog', { name: 'HWP 읽기', exact: true });
  await expect(reader.getByTestId('hwp-page')).toBeVisible({ timeout });
  await reader.getByRole('button', { name: 'Word 화면에서 편집', exact: true }).click();
  await expect(reader).not.toBeVisible({ timeout });
  await expect(page.getByRole('textbox', { name: '문서 제목', exact: true })).toHaveValue(path.basename(file).replace(/\.(hwp|hwpx)$/i, ''), { timeout });
}
for (const format of ['hwp', 'hwpx'] as const) {
  test(format + ': landscape repeats the header and keeps six intact rows on each sheet through two Word saves', async ({ page }, info) => {
    test.setTimeout(90000);
    await page.goto('/');
    await editFile(page, path.resolve('tests/fixtures/hwp/landscape-pagination.' + format), 30000);
    const expected = Array.from({ length: 4 }, (_, sheet) =>
      Array.from({ length: 6 }, (_, i) => 'ROW-' + String(sheet * 6 + i + 1).padStart(2, '0') + '-COLUMN-1'));
    const editor = page.getByRole('textbox', { name: '문서 편집 영역', exact: true });
    const title = page.getByRole('textbox', { name: '문서 제목', exact: true });
    for (let step = 0; step <= 2; step++) {
      await expect.poll(() => editor.evaluate(root => {
        const stack = root.closest<HTMLElement>('.document-stack')!;
        const stride = Number(stack.dataset.pageHeight) + 24;
        const pages: string[][] = [[], [], [], []];
        for (const cell of root.querySelectorAll('td')) {
          const label = cell.textContent?.trim();
          if (!label || !/^ROW-\d+-COLUMN-1$/.test(label)) continue;
          const y = cell.querySelector('p')!.getBoundingClientRect().top - root.getBoundingClientRect().top;
          pages[Math.floor((y + .5) / stride)]?.push(label);
        }
        return pages;
      }), { timeout: 12000 }).toEqual(expected);
      await page.locator('nav.tabs').getByRole('button', { name: '보기', exact: true }).click();
      await page.locator('.ribbon').getByRole('button', { name: '인쇄 미리보기', exact: true }).click();
      const sheets = page.locator('.print-layout.preview .print-page .print-content');
      await expect(sheets).toHaveCount(4);
      expect(await sheets.evaluateAll(items => items.map(s => s.textContent?.match(/ROW-\d+-COLUMN-1/g)))).toEqual(expected);
      expect(await sheets.evaluateAll(items => items.map(s => s.querySelectorAll('tr').length))).toEqual([7, 7, 7, 7]);
      await page.locator('.print-preview-controls').getByRole('button', { name: '편집으로 돌아가기' }).click();
      if (step === 2) break;
      const download = page.waitForEvent('download');
      await page.keyboard.press('ControlOrMeta+s');
      const name = 'landscape-' + step, file = info.outputPath(name + '.docx');
      await (await download).saveAs(file);
      await page.locator('input[type=file]').first().setInputFiles(file);
      await expect(title).toHaveValue(name, { timeout: 15000 });
    }
  });

  test(`${format}: edit in the existing Word UI, save as Word and reopen`, async ({ page }, testInfo) => {
    const errors: string[] = []; page.on('pageerror', error => errors.push(error.message));
    await page.goto('/');
    await editFile(page, path.resolve(`tests/fixtures/hwp/reader.${format}`));
    const editor = page.locator('.tiptap');
    await expect(editor.locator('table')).toHaveCount(1);
    await expect(editor).toContainText('테이블 속 한글');
    await expect(editor.locator('td p').first()).not.toHaveText(/^\s*\n/);
    const cell = editor.locator('td').filter({ hasText: '테이블 속 한글' }).first();
    await cell.locator('p').first().fill('편집한 표 EDITED 2026');
    const before = await editor.innerText();
    // Original view remains available and never replaces the edited copy.
    await page.getByRole('button', { name: '파일', exact: true }).click();
    await page.getByRole('button', { name: '한글 원본 보기', exact: true }).click();
    await expect(page.getByTestId('hwp-page')).toBeVisible();
    await page.getByRole('button', { name: 'HWP 읽기 닫기' }).click();
    expect(await editor.innerText()).toBe(before);
    await expect(page.locator('.toast')).toHaveCount(0);
    const docxDownload = page.waitForEvent('download');
    await page.keyboard.press('ControlOrMeta+s');
    const docx = await docxDownload, docxPath = testInfo.outputPath('converted.docx'); await docx.saveAs(docxPath);
    await page.locator('input[type=file]').first().setInputFiles(docxPath);
    await expect(page.getByRole('textbox', { name: '문서 제목', exact: true })).toHaveValue('converted');
    await expect(editor).toContainText('편집한 표 EDITED 2026');
    await expect(editor.locator('table')).toHaveCount(1);
    expect(docx.suggestedFilename()).toBe('reader.docx');
    expect(errors).toEqual([]);
  });

  test(`${format}: a 21 MB picture file expands past 24 MiB and still edits, saves and reopens without losing pictures`, async ({ page }, testInfo) => {
    test.setTimeout(180000);
    const fixture = await largeDocument(), file = fixture.files[format];
    expect(file.bytes).toBeGreaterThan(20 * 1000 * 1000);
    expect(file.bytes).toBeLessThan(23 * 1000 * 1000);
    expect(fixture.htmlBytes).toBeGreaterThan(24 * 1024 * 1024);
    const errors: string[] = []; page.on('pageerror', error => errors.push(error.message));
    await page.goto('/'); await editFile(page, file.file);
    const editor = page.locator('.tiptap');
    for (let i = 1; i <= 3; i++) await expect(editor).toContainText('LARGE-IMAGE-' + i);
    expect(await editorImageHashes(page)).toEqual(fixture.imageSHA256);
    await editor.locator('p').first().fill('EDITED LARGE DOCUMENT');
    const saved = page.waitForEvent('download'); await page.keyboard.press('ControlOrMeta+s');
    const outputFile = testInfo.outputPath('large-edited.docx'); await (await saved).saveAs(outputFile);
    await page.locator('input[type=file]').first().setInputFiles(outputFile);
    await expect(page.getByRole('textbox', { name: '문서 제목', exact: true })).toHaveValue('large-edited', { timeout: 30000 });
    await expect(editor).toContainText('EDITED LARGE DOCUMENT');
    expect(await editorImageHashes(page)).toEqual(fixture.imageSHA256);
    await page.screenshot({ path: testInfo.outputPath('large-edited.png') });
    await fs.writeFile(testInfo.outputPath('large-result.json'), JSON.stringify({ format, sourceBytes: file.bytes, expandedHtmlBytes: fixture.htmlBytes, savedBytes: (await fs.stat(outputFile)).size, images: 3, imageSHA256: fixture.imageSHA256, rendererErrors: errors }, null, 2));
    expect(errors).toEqual([]);
  });
}

test('a 21 MB individual picture is retained and a Word Studio backup above 40 MiB reopens intact', async ({ page }) => {
  test.setTimeout(90000);
  const fixture = await largeDocument();
  const data = 'data:image/png;base64,' + (await fs.readFile(fixture.largeImage)).toString('base64');
  await page.goto('/');
  const result = await page.evaluate(async src => {
    const { sanitizeImportedHtml } = await import('/src/document-html.ts');
    const { importEditableHwp } = await import('/src/hwp/editing.ts');
    const { validateDocument, importFile } = await import('/src/document-io.ts');
    const { defaultPage } = await import('/src/types.ts');
    const clean = sanitizeImportedHtml(`<p>KEEP LARGE PICTURE</p><p><img src="${src}" width="320" height="875"></p>`);
    const doc = validateDocument(importEditableHwp({ html: clean.html, page: defaultPage, warnings: [] }, 'picture.hwp'));
    // Two copies exceed the former 40 MiB native-file cap, with real PNG data.
    const image = doc.content.content!.find(node => node.type === 'image' || node.content?.some(n => n.type === 'inlineImage'))!;
    if (!image) throw Error('Large picture was discarded');
    doc.content.content!.push(structuredClone(image));
    const file = new File([JSON.stringify(doc)], 'large.wordstudio');
    const reopened = await importFile(file);
    let images = 0, intact = true;
    const walk = (node: any) => { if (node.type === 'image' || node.type === 'inlineImage') { images++; intact &&= node.attrs.src === src; } node.content?.forEach(walk); };
    walk(reopened.document.content);
    let compressedLimit = '';
    try { await importFile(new File([new Uint8Array(129 * 1024 * 1024)], 'too-large.docx')); }
    catch (error) { compressedLimit = String(error); }
    return { bytes: file.size, images, intact, warnings: clean.warnings, compressedLimit };
  }, data);
  expect(result.bytes).toBeGreaterThan(40 * 1024 * 1024);
  expect(result.images).toBe(2); expect(result.intact).toBe(true); expect(result.warnings).toEqual([]);
  expect(result.compressedLimit).toContain('128 MiB');
});

test('a source above 40 MiB expands past 100 MiB, edits and saves without dropping pictures', async ({ page }, testInfo) => {
  test.setTimeout(240000);
  const fixture = await temporaryLargeFixture('hwp-expanded-regression-', 4);
  expect(fixture.files.hwp.bytes).toBeGreaterThan(40 * 1024 * 1024);
  expect(fixture.htmlBytes).toBeGreaterThan(100 * 1024 * 1024);
  const errors: string[] = []; page.on('pageerror', error => errors.push(error.message));
  await page.goto('/'); await editFile(page, fixture.files.hwp.file, 120000);
  const editor = page.locator('.tiptap');
  await expect(editor.locator('img:not(.ProseMirror-separator)')).toHaveCount(12);
  expect(await editorImageHashes(page)).toEqual(fixture.imageSHA256);
  await editor.locator('p').first().fill('EXPANDED DOCUMENT EDITED');
  const downloaded = page.waitForEvent('download'); await page.keyboard.press('ControlOrMeta+s');
  const output = testInfo.outputPath('expanded.docx'); await (await downloaded).saveAs(output);
  await page.locator('input[type=file]').first().setInputFiles(output);
  await expect(page.getByRole('textbox', { name: '문서 제목', exact: true })).toHaveValue('expanded', { timeout: 90000 });
  await expect(editor).toContainText('EXPANDED DOCUMENT EDITED');
  await expect(editor).toContainText('LARGE-IMAGE-12');
  expect(await editorImageHashes(page)).toEqual(fixture.imageSHA256);
  await page.screenshot({ path: testInfo.outputPath('expanded-reader.png') });
  await fs.writeFile(testInfo.outputPath('expanded-result.json'), JSON.stringify({ sourceBytes: fixture.files.hwp.bytes, htmlBytes: fixture.htmlBytes,
    outputBytes: (await fs.stat(output)).size, imageSHA256: fixture.imageSHA256, rendererErrors: errors }, null, 2));
  expect(errors).toEqual([]);
});

test('a large web recovery record and its previous string snapshot both load after a restart', async ({ page }) => {
  test.setTimeout(90000);
  await page.goto('/');
  await page.locator('.tiptap').waitFor();
  const size = 16 * 1024 * 1024;
  const stored = await page.evaluate(async length => {
    const { saveRecovery } = await import('/src/recovery.ts');
    const { defaultPage } = await import('/src/types.ts');
    const { importEditableHwp } = await import('/src/hwp/editing.ts');
    const doc = importEditableHwp({ html: '<p>원본</p>', page: defaultPage, warnings: [] }, 'before.hwp');
    await saveRecovery(doc);
    const paragraphs = Array.from({ length: 16 }, (_, i) => ({
      type: 'paragraph', content: [{ type: 'text', text: 'A'.repeat(length / 16) + (i === 15 ? '한글' : '') }],
    }));
    await saveRecovery({ ...doc, title: 'after', content: { type: 'doc', content: paragraphs } });
    const db = await new Promise<IDBDatabase>((ok, fail) => {
      const req = indexedDB.open('word-studio-recovery');
      req.onsuccess = () => ok(req.result);
      req.onerror = () => fail(req.error);
    });
    try {
      return await new Promise<boolean>((ok, fail) => {
        const req = db.transaction('documents').objectStore('documents').get(doc.id!);
        req.onsuccess = () => ok(req.result.current instanceof Blob && typeof req.result.previous === 'string');
        req.onerror = () => fail(req.error);
      });
    } finally { db.close(); }
  }, size);
  expect(stored).toBe(true);
  await page.reload();
  await page.locator('.tiptap').waitFor();
  const result = await page.evaluate(async () => {
    const { readHistory, readPreviousVersions } = await import('/src/recovery.ts');
    const current = readHistory().find(d => d.title === 'after');
    const previous = readPreviousVersions().find(d => d.id === current?.id);
    const texts = current?.content.content?.map(p => p.content?.[0].text ?? '');
    return [texts?.reduce((n, t) => n + t.length, 0), texts?.at(-1)?.slice(-2),
      previous?.title, previous?.content.content?.[0].content?.[0].text];
  });
  expect(result).toEqual([size + 2, '한글', 'before', '원본']);
});

test('one-click conversion still protects the current document when recovery fails', async ({ page }) => {
  await page.addInitScript(() => {
    (window as any).diskFail = false;
    (window as any).wordDesktop = { platform: 'test', readRecovery: async () => [], setTheme: () => {}, onMenu: () => () => {},
      saveRecovery: async () => { if ((window as any).diskFail) throw Error('disk full'); return true; } };
  });
  await page.goto('/'); await page.locator('.tiptap').fill('PREVIOUS SAVED DOCUMENT');
  await expect(page.getByText('이 PC에 저장됨', { exact: true })).toBeVisible();
  await page.evaluate(() => { (window as any).diskFail = true; });
  await page.locator('.tiptap').fill('KEEP EDITS BEFORE CONVERSION');
  await expect(page.getByText('자동 저장 실패 · 파일로 저장하세요', { exact: true })).toBeVisible();
  await page.locator('input[type=file]').first().setInputFiles(path.resolve('tests/fixtures/hwp/manifest-relative.hwpx'));
  const reader = page.getByRole('dialog', { name: 'HWP 읽기', exact: true });
  await reader.getByRole('button', { name: 'Word 화면에서 편집', exact: true }).click();
  const failure = page.getByRole('dialog', { name: '현재 문서를 저장하지 못했습니다' });
  await expect(failure).toBeVisible();
  await failure.getByRole('button', { name: '취소', exact: true }).click();
  await expect(page.locator('.tiptap')).toHaveText('KEEP EDITS BEFORE CONVERSION');
});

test('native Word save cancellation and failure retain the edited document', async ({ page }) => {
  await page.addInitScript(() => {
    (window as any).saveMode = 'cancel'; (window as any).writes = [];
    (window as any).wordDesktop = { platform: 'test', readRecovery: async () => [], setTheme: () => {}, onMenu: () => () => {}, saveRecovery: async () => true,
      saveFile: async (file: any) => { (window as any).writes.push({ name: file.name, extension: file.extension, magic: [...file.data.slice(0, 8)] });
        if ((window as any).saveMode === 'fail') throw Error('disk full'); return (window as any).saveMode === 'save'; } };
  });
  await page.goto('/'); await page.locator('.tiptap').fill('NATIVE 한글 SAVE');
  const layoutSuspended = () => page.evaluate(async () =>
    (await import('/src/editor-layout-task.ts')).editorLayoutSuspended());
  for (const mode of ['cancel', 'fail', 'save']) {
    await page.evaluate(mode => { (window as any).saveMode = mode; }, mode);
    await page.keyboard.press('ControlOrMeta+s');
    await expect.poll(() => page.evaluate(() => (window as any).writes.length)).toBe(['cancel', 'fail', 'save'].indexOf(mode) + 1);
    if (mode === 'fail') await expect(page.getByRole('status').filter({ hasText: '저장 공간을 확보해 주세요.' })).toBeVisible();
    await expect.poll(layoutSuspended).toBe(false);
    await expect(page.locator('.tiptap')).toHaveText('NATIVE 한글 SAVE');
  }
  for (const file of await page.evaluate(() => (window as any).writes)) {
    expect(file.extension).toBe('docx');
    expect(file.magic.slice(0, 4)).toEqual([80, 75, 3, 4]);
  }
});

test('DOCX to Hancom bridge preserves heading appearance, image, merged cells, row sizes and explicit page break', async ({ page }) => {
  await page.goto('/');
  const result = await page.evaluate(async () => {
    const { parseDocumentHtml, editorExtensions } = await import('/src/extensions.ts');
    const { generateHTML } = await import('/node_modules/.vite/deps/@tiptap_react.js');
    const { exportDocx, importFile } = await import('/src/document-io.ts');
    const { exportEditableHwp, importEditableHwp } = await import('/src/hwp/editing.ts');
    const { HwpReaderSession } = await import('/src/hwp/reader.ts');
    const png = 'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR4nGP4z8DwHwAFAAH/iZk9HQAAAABJRU5ErkJggg==';
    const doc: any = { format: 'word-studio', version: 1, title: '양방향 변환', comments: [], updatedAt: new Date().toISOString(),
      page: { size: 'Letter', orientation: 'landscape', margin: 20, header: '', footer: '', pageNumbers: false },
      content: parseDocumentHtml(`<h2>서식 제목</h2><p style="text-align:center"><strong>굵게 😀</strong> BEFORE<img data-inline-image="true" src="data:image/png;base64,${png}" width="24" height="24">AFTER</p><table><tr style="height:60px"><td colspan="2" colwidth="120,180"><p>병합 셀</p></td></tr><tr style="height:70px"><td colwidth="120"><p>왼쪽</p></td><td colwidth="180"><p>오른쪽</p></td></tr></table><div data-page-break="true"></div><p>둘째 쪽</p>`) };
    const imported = await importFile(new File([await exportDocx(doc)], 'source.docx'));
    const source = imported.html ? { ...imported.document, content: parseDocumentHtml(imported.html) } : imported.document;
    const files: any[] = [];
    for (const format of ['hwp', 'hwpx'] as const) {
      const exported = await exportEditableHwp(source, format);
      const session = new HwpReaderSession();
      try {
        const info = await session.open(new File([exported.blob], 'converted.' + format));
        const back = importEditableHwp(await session.editable(), 'back.' + format);
        files.push({ format, pages: info.count, html: generateHTML(back.content, editorExtensions), page: back.page, warnings: exported.warnings });
      } finally { session.close(); }
    }
    return files;
  });
  for (const file of result) {
    expect(file.pages).toBe(2);
    for (const text of ['서식 제목', '굵게 😀', 'BEFORE', 'AFTER', '병합 셀', '왼쪽', '오른쪽', '둘째 쪽']) expect(file.html).toContain(text);
    expect(file.html).toMatch(/<strong>/); expect(file.html).toMatch(/font-size: 16pt;[^>]*><strong>서식 제목<\/strong>/);
    expect(file.html).not.toContain('&amp;quot');
    expect(file.html).toMatch(/data:image\/png;base64/); expect(file.html).toMatch(/colspan="2"/);
    expect(file.html).toMatch(/colwidth="120,180"/); expect(file.html).toMatch(/height: (?:60|70)px/);
    expect(file.html.indexOf('BEFORE')).toBeLessThan(file.html.indexOf('<img'));
    expect(file.html.indexOf('<img')).toBeLessThan(file.html.indexOf('AFTER'));
    expect(file.page.size).toBe('Letter'); expect(file.page.orientation).toBe('landscape');
    expect(file.warnings.some((warning: string) => warning.includes('쪽 수 비교'))).toBe(true);
  }
});

if (process.env.HWP_EDITING_PUBLIC_SAMPLES === '1') {
  test('public sample editing previews disclose Word Studio print pagination and retain tables and images', async ({ page }, testInfo) => {
    test.setTimeout(240000);
    await page.goto('/');
    const reports: any[] = [];
    for (const name of ['01-employment-contract.hwp', '02-work-rules.hwp', '03-health-duties.hwp', '04-language-plan.hwp', '05-complex-table.hwp', '06-image.hwp', '07-image.hwpx']) {
      await page.locator('input[type=file]').first().setInputFiles(path.resolve('analysis/hwp-validation/samples', name));
      const reader = page.getByRole('dialog', { name: 'HWP 읽기', exact: true });
      await expect(reader.getByTestId('hwp-page')).toBeVisible();
      await reader.getByRole('button', { name: 'Word 화면에서 편집', exact: true }).click();
      await expect(reader).not.toBeVisible({ timeout: 60000 });
      await page.getByRole('button', { name: '파일', exact: true }).click();
      const panel = page.getByRole('region', { name: '한글 편집 변환 안내' });
      await panel.locator('summary').click();
      await expect(panel).toContainText(/원본 보기 \d+쪽 → Word Studio 인쇄 \d+쪽/);
      const notice = await panel.innerText();
      await page.screenshot({ path: testInfo.outputPath(name + '.conversion.png') });
      await page.getByRole('button', { name: '← 문서로 돌아가기' }).click();
      const editor = page.locator('.tiptap');
      const count = { tables: await editor.locator('table').count(), images: await editor.locator('img:not(.ProseMirror-separator)').count(), text: (await editor.innerText()).length };
      await page.screenshot({ path: testInfo.outputPath(name + '.png') });
      const download = page.waitForEvent('download');
      await page.keyboard.press('ControlOrMeta+s');
      reports.push({ name, notice, ...count, output: (await download).suggestedFilename() });
    }
    await fs.writeFile(testInfo.outputPath('corpus-browser.json'), JSON.stringify(reports, null, 2));
  });
}
