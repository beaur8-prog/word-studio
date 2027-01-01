import { expect, test, type Page } from '@playwright/test';
import JSZip from 'jszip';
import { readFile } from 'node:fs/promises';

const editor = (page: Page) => page.locator('.document-stack .tiptap');

async function desktop(page: Page) {
  await page.addInitScript(() => {
    const io = (window as any).testIO = {
      requests: [] as { mode: string; name: string; bytes: number[] }[], records: [] as any[],
      pending: [] as ((result: boolean) => void)[], delayed: false, fail: false, recover: true,
      verify: null as null | (() => Promise<boolean>),
      menu: null as any, close: null as any, update: null as any, last: null as any,
    };
    (window as any).wordDesktop = {
      platform: 'win32', setTheme() {},
      verifyDocument: () => io.verify?.() ?? Promise.resolve(true),
      updateDocument: (value: unknown) => { io.last = value; },
      onMenu: (fn: unknown) => { io.menu = fn; return () => {}; },
      onSaveAndClose: (fn: unknown) => { io.close = fn; return () => {}; },
      onFileOperation: (fn: unknown) => { io.update = fn; return () => {}; },
      readRecovery: async () => [],
      saveRecovery: async (serialized: string) => {
        if (!io.recover) return false;
        io.records.push(JSON.parse(serialized)); return true;
      },
      saveFile: async (file: any) => {
        io.update('save');
        try {
          io.requests.push({ mode: file.mode, name: file.name, bytes: Array.from(file.data) });
          if (io.delayed && !await new Promise<boolean>(resolve => io.pending.push(resolve))) return false;
          if (io.fail) throw Error('ENOSPC');
          return { name: file.name };
        } finally { io.update(null); }
      },
    };
  });
  await page.goto('/');
  await expect(editor(page)).toBeVisible();
}

async function savedXml(page: Page, index: number) {
  const data = await page.evaluate(i => (window as any).testIO.requests[i].bytes, index);
  const zip = await JSZip.loadAsync(Buffer.from(data));
  return zip.file('word/document.xml')!.async('string');
}

const count = (page: Page) => page.evaluate(() => (window as any).testIO.requests.length);
const dirty = (page: Page) => page.evaluate(() => (window as any).testIO.last?.dirty);
const waitForWrite = (page: Page) => expect.poll(() =>
  page.evaluate(() => (window as any).testIO.pending.length)).toBe(1);
async function release(page: Page, accept = true) {
  await page.evaluate(ok => {
    const io = (window as any).testIO;
    io.delayed = false;
    io.pending.shift()(ok);
  }, accept);
}

test('the save in the same task as the last edit serializes the same body that clears dirty', async ({ page }) => {
  await desktop(page);
  await editor(page).fill('처음 본문');
  await expect.poll(() => dirty(page)).toBe(true);
  await editor(page).evaluate(el => {
    (el as any).editor.commands.setContent('<p>마지막 한글 입력 123</p>');
    (window as any).testIO.menu('save');
  });
  await expect.poll(() => dirty(page)).toBe(false);
  expect(await savedXml(page, 0)).toContain('마지막 한글 입력 123');
  await expect(editor(page)).toHaveText('마지막 한글 입력 123');
  // A new edit can be undone back to the saved body.
  await editor(page).evaluate(el => (el as any).editor.commands.insertContent('추가'));
  await expect.poll(() => dirty(page)).toBe(true);
  await page.keyboard.press('ControlOrMeta+z');
  await expect.poll(() => dirty(page)).toBe(false);
});

test('continuous typing and a pause create separate reversible edits above the saved revision', async ({ page }) => {
  await desktop(page);
  const doc = editor(page);
  await doc.fill('저장한 원문');
  await page.keyboard.press('ControlOrMeta+s');
  await expect.poll(() => count(page)).toBe(1);
  await expect.poll(() => dirty(page)).toBe(false);
  await doc.evaluate(el => {
    const ed = (el as any).editor;
    ed.commands.setTextSelection(ed.state.doc.content.size - 1);
    // Use transaction time so a busy test host cannot split a typing burst.
    const start = Date.now();
    for (const [elapsed, text] of [[0, ' 첫'], [80, '째'], [850, ' 둘'], [930, '째']] as const) {
      ed.view.dispatch(ed.state.tr.insertText(text).setTime(start + elapsed));
    }
  });
  await expect(doc).toHaveText('저장한 원문 첫째 둘째');
  for (const [shortcut, expected, modified] of [
    ['z', '저장한 원문 첫째', true], ['z', '저장한 원문', false],
    ['Shift+z', '저장한 원문 첫째', true], ['Shift+z', '저장한 원문 첫째 둘째', true],
  ] as const) {
    await page.keyboard.press('ControlOrMeta+' + shortcut);
    await expect(doc).toHaveText(expected);
    await expect.poll(() => dirty(page)).toBe(modified);
  }
  expect(await count(page)).toBe(1);
  expect(await savedXml(page, 0)).not.toContain('첫째');
});

for (const savedElsewhere of [false, true]) {
  test('verification of an unchanged file protects the right revision — ' +
    (savedElsewhere ? 'Save As completed first' : 'file no longer matches'), async ({ page }) => {
    await desktop(page);
    await editor(page).fill('저장한 마지막 원문');
    await page.keyboard.press('ControlOrMeta+s');
    await expect.poll(() => count(page)).toBe(1);
    await expect.poll(() => dirty(page)).toBe(false);
    await page.evaluate(() => {
      const io = (window as any).testIO;
      io.verify = () => new Promise(resolve => { io.resolveVerify = resolve; });
      io.menu('save');
    });
    await expect.poll(() => page.evaluate(() => typeof (window as any).testIO.resolveVerify)).toBe('function');
    const saveCopy = async () => {
      await page.keyboard.press('ControlOrMeta+Shift+s');
      await expect.poll(() => count(page)).toBe(2);
      await expect(page.locator('.busy-indicator')).toHaveCount(0);
      await expect.poll(() => dirty(page)).toBe(false);
      expect(await savedXml(page, 1)).toContain('저장한 마지막 원문');
    };
    if (savedElsewhere) await saveCopy();
    await page.evaluate(() => (window as any).testIO.resolveVerify(false));
    if (savedElsewhere) {
      await expect(page.locator('.toast')).not.toContainText('원본 파일이 변경');
      expect(await dirty(page)).toBe(false);
    } else {
      await expect(page.locator('.toast')).toContainText('원본 파일이 변경');
      await expect.poll(() => dirty(page)).toBe(true);
      expect(await count(page)).toBe(1);
      await saveCopy();
    }
    await expect(editor(page)).toHaveText('저장한 마지막 원문');
  });
}

test('another save during a slow write coalesces requests and preserves later unsaved typing', async ({ page }) => {
  await desktop(page);
  await editor(page).fill('1차 본문');
  await page.evaluate(() => { (window as any).testIO.delayed = true; });
  await page.keyboard.press('ControlOrMeta+Shift+s');
  await waitForWrite(page);
  await editor(page).fill('2차 본문');
  await page.keyboard.press('ControlOrMeta+s');
  await editor(page).fill('3차 본문');
  for (let i = 0; i < 4; i++) await page.keyboard.press('ControlOrMeta+s');
  await editor(page).fill('아직 저장을 요청하지 않은 입력');
  expect(await count(page)).toBe(1);
  await release(page);
  await expect.poll(() => count(page)).toBe(2);
  await expect(page.getByRole('status').filter({ hasText: '변경' })).toBeVisible();
  expect(await savedXml(page, 0)).toContain('1차 본문');
  expect(await savedXml(page, 1)).toContain('3차 본문');
  expect(await page.evaluate(() => (window as any).testIO.requests.map((r: any) => r.mode))).toEqual(['saveAs', 'save']);
  await expect.poll(() => dirty(page)).toBe(true);
  await page.keyboard.press('ControlOrMeta+s');
  await expect.poll(() => dirty(page)).toBe(false);
  expect(await savedXml(page, 2)).toContain('아직 저장을 요청하지 않은 입력');
});

for (const reason of ['cancel', 'no space']) {
  test('a queued save never repeats a cancelled or failed dialog — ' + reason, async ({ page }) => {
    const errors: string[] = [];
    page.on('pageerror', error => errors.push(error.message));
    await desktop(page);
    await editor(page).fill('첫 입력');
    await page.evaluate(() => { (window as any).testIO.delayed = true; });
    await page.keyboard.press('ControlOrMeta+s');
    await waitForWrite(page);
    await editor(page).fill('보존할 수정본');
    await page.keyboard.press('ControlOrMeta+s');
    await page.evaluate(() => (window as any).testIO.close());
    if (reason !== 'cancel') await page.evaluate(() => { (window as any).testIO.fail = true; });
    await release(page, reason !== 'cancel');
    if (reason !== 'cancel') await expect(page.getByText(/저장 공간을 확보/)).toBeVisible();
    await expect(page.locator('.busy-indicator')).toHaveCount(0);
    await expect.poll(() => dirty(page)).toBe(true);
    expect(await count(page)).toBe(1);
    await expect(editor(page)).toHaveText('보존할 수정본');
    await page.evaluate(() => { (window as any).testIO.fail = false; });
    await page.keyboard.press('ControlOrMeta+s');
    await expect.poll(() => dirty(page)).toBe(false);
    expect(await savedXml(page, 1)).toContain('보존할 수정본');
    expect(await count(page)).toBe(2);
    expect(errors).toEqual([]);
  });
}

for (const method of ['getItem', 'setItem']) {
  test('blocked theme storage still allows opening and saving a Word file — ' + method, async ({ page }) => {
    const errors: string[] = [];
    page.on('pageerror', err => errors.push(err.message));
    await page.addInitScript(key => {
      Object.defineProperty(Storage.prototype, key, { value: () => { throw new DOMException('No storage', 'QuotaExceededError'); } });
    }, method);
    await desktop(page);
    await editor(page).fill('테마 저장소와 독립적으로 저장');
    await page.getByRole('button', { name: '화면 테마 전환', exact: true }).click();
    await page.keyboard.press('ControlOrMeta+s');
    await expect.poll(() => count(page)).toBe(1);
    expect(await savedXml(page, 0)).toContain('테마 저장소와 독립적으로 저장');
    expect(errors).toEqual([]);
  });
}

test('continuous typing checkpoints and pagehide promptly flushes the last edit', async ({ page }) => {
  await desktop(page);
  await editor(page).click();
  await page.evaluate(async () => {
    const io = (window as any).testIO, ed = (document.querySelector('.tiptap') as any).editor;
    const end = performance.now() + 4500;
    let count = 0;
    do {
      ed.commands.insertContent('입력' + (++count) + ' ');
      await new Promise(resolve => setTimeout(resolve, 120));
    } while (!io.records.length && performance.now() < end);
    io.checkpoints = io.records.length;
    ed.commands.insertContent('마지막 단어');
    window.dispatchEvent(new Event('pagehide'));
  });
  expect(await page.evaluate(() => (window as any).testIO.checkpoints)).toBeGreaterThan(0);
  const stored = () => page.evaluate(() => JSON.stringify((window as any).testIO.records.at(-1)));
  await expect.poll(stored, { timeout: 500 }).toContain('마지막 단어');
  await expect.poll(() => dirty(page)).toBe(true);
});

test('repeated DOCX saves preserve mixed text, merged cells, picture bytes and the selected comment range', async ({ page }) => {
  await page.goto('/');
  const mixed = '한글 ABC 123,450원 金 😃';
  const bitmap = 'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO+a+rgAAAAASUVORK5CYII=';
  const html = `<p><strong>${mixed}</strong></p><p><img src="data:image/png;base64,${bitmap}" width="20" height="20"></p>
    <table><tr><th colspan="2">항목</th></tr><tr><td>갑</td><td>을</td></tr></table><p>끝 문단</p>`;
  const input = page.locator('input[type=file]').first();
  await input.setInputFiles({ name: 'start.html', mimeType: 'text/html', buffer: Buffer.from(html) });
  const doc = editor(page);
  await expect(doc).toContainText('끝 문단');
  await doc.locator('p').first().click();
  await page.keyboard.press(process.platform === 'darwin' ? 'Meta+ArrowLeft' : 'Home');
  await page.keyboard.press(process.platform === 'darwin' ? 'Meta+Shift+ArrowRight' : 'Shift+End');
  await page.locator('[data-ribbon-tab="검토"]').click();
  await page.locator('.ribbon').getByRole('button', { name: '새 메모', exact: true }).click();
  await page.getByLabel('메모 내용').fill('전체 문장 검토');
  await page.getByRole('button', { name: '메모 추가', exact: true }).click();
  await expect(doc.locator('[data-comment-ids]')).toHaveText(mixed);
  for (let i = 0; i < 3; i++) {
    const download = page.waitForEvent('download');
    await page.keyboard.press('ControlOrMeta+s');
    const file = await download;
    const zip = await JSZip.loadAsync(await readFile((await file.path())!));
    const media = zip.file(/^word\/media\/.+\.png$/i);
    expect(media).toHaveLength(1);
    expect(await media[0].async('base64')).toBe(bitmap);
    expect(await zip.file('word/comments.xml')!.async('string')).toContain('전체 문장 검토');
    const output = test.info().outputPath(`copy-${i}.docx`);
    await file.saveAs(output);
    await input.setInputFiles(output);
    await expect(page.getByLabel('문서 제목', { exact: true })).toHaveValue(`copy-${i}`);
    await expect(doc.locator('strong')).toHaveText(mixed);
    await expect(doc.locator('[data-comment-ids]')).toHaveText(mixed);
    await expect(doc.locator('table tr')).toHaveCount(2);
    await expect(doc.locator('table [colspan="2"]')).toHaveText('항목');
    await expect(doc.locator('table td')).toHaveText(['갑', '을']);
    await expect(doc.locator('img[src]')).toHaveCount(1);
    await expect(doc).toContainText('끝 문단');
  }
});

test('a negative recovery acknowledgement prevents a silent document switch', async ({ page }) => {
  await desktop(page);
  await page.evaluate(() => { (window as any).testIO.recover = false; });
  await editor(page).fill('자동 보관 실패 중');
  await expect(page.locator('.save-indicator')).toContainText('실패');
  await page.keyboard.press('ControlOrMeta+n');
  await page.getByRole('button', { name: /빈 문서 자유롭게/ }).click();
  await expect(page.locator('.save-failure-dialog')).toBeVisible();
  await page.locator('.save-failure-dialog').getByRole('button', { name: '취소' }).click();
  await expect(editor(page)).toHaveText('자동 보관 실패 중');
});

test('pasted controls and broken surrogates are visible before saving and survive DOCX reopening', async ({ page }) => {
  await page.goto('/');
  const doc = editor(page);
  await doc.click();
  await doc.evaluate(el => {
    (el as any).editor.view.pasteText('첫😃\u0000\u0001\u000b\u001e\uffff\ud834\ufffe끝👨‍👩‍👦');
  });
  const expected = '첫😃[U+0000][U+0001][U+000B][U+001E][U+FFFF][U+D834][U+FFFE]끝👨‍👩‍👦';
  await expect(doc).toHaveText(expected);
  await expect(page.locator('.toast')).toContainText('문자 코드');
  await page.keyboard.press('ControlOrMeta+z');
  await expect(doc).toHaveText('');
  await page.keyboard.press('ControlOrMeta+Shift+z');
  await expect(doc).toHaveText(expected);
  const saved = page.waitForEvent('download');
  await page.keyboard.press('ControlOrMeta+s');
  const output = test.info().outputPath('문자-재열기.docx');
  await (await saved).saveAs(output);
  await page.locator('input[type=file]').first().setInputFiles(output);
  await expect(page.getByLabel('문서 제목', { exact: true })).toHaveValue('문자-재열기');
  await expect(doc).toHaveText(expected);
});

test('text files and HTML with controls yield readable Word text while ordinary whitespace is unchanged', async ({ page }) => {
  await page.goto('/');
  const [plain, rich, valid] = await page.evaluate(async () => {
    const { importFile, exportDocx } = await import('/src/document-io.ts');
    const { parseDocumentHtml } = await import('/src/extensions.ts');
    const { wordInputText } = await import('/src/docx-package-text.ts');
    const results = [];
    for (const [name, source] of [['표.txt', '계약\u000b서 😃'], ['표.html', '<p><strong>계약&#11;서 😃</strong></p>']]) {
      const loaded = await importFile(new File([source], name));
      if (loaded.html) loaded.document.content = parseDocumentHtml(loaded.html);
      const data = await exportDocx(loaded.document);
      results.push((await importFile(new File([data], '왕복.docx'))).html);
    }
    return [...results, wordInputText('  \t\r\n한글，😃 \u200d')];
  });
  expect(plain).toContain('계약[U+000B]서 😃');
  expect(rich).toContain('계약[U+000B]서 😃');
  expect(valid).toBe('  \t\r\n한글，😃 \u200d');
});

test('a control in existing content cannot replace the saved file or allow a premature close', async ({ page }) => {
  await desktop(page);
  const doc = editor(page);
  await doc.fill('원문');
  await page.keyboard.press('ControlOrMeta+s');
  await expect.poll(() => count(page)).toBe(1);
  await expect.poll(() => dirty(page)).toBe(false);
  await doc.evaluate(el => {
    (el as any).editor.commands.insertContent('내용\u0001끝');
    (window as any).testIO.close();
  });
  await expect(page.locator('.toast')).toContainText('U+0001');
  expect(await dirty(page)).toBe(true);
  expect(await count(page)).toBe(1);
  expect(await savedXml(page, 0)).toContain('원문');
  await doc.fill('수정한 원문');
  await page.keyboard.press('ControlOrMeta+s');
  await expect.poll(() => count(page)).toBe(2);
  await expect.poll(() => dirty(page)).toBe(false);
  expect(await savedXml(page, 1)).toContain('수정한 원문');
});
