import { test, expect } from '@playwright/test';

// Delay only the native boundary; exercise the actual editor commands and UI.
async function desktop(page: import('@playwright/test').Page) {
  await page.addInitScript(() => {
    const state = { opens: 0, saves: 0, formats: [] as string[], writes: [] as string[], listener: null as any,
      finish: null as any, fail: null as any };
    (window as any).panels = state;
    const panel = (kind: string) => {
      state.listener?.(kind);
      return new Promise<any>((resolve, reject) => {
        state.finish = (value: any) => { state.listener?.(null); resolve(value); };
        state.fail = () => { state.listener?.(null); reject(Error('native panel failed')); };
      });
    };
    (window as any).wordDesktop = { platform: 'darwin', setTheme() {}, onMenu: () => () => {},
      readRecovery: async () => [], saveRecovery: async (raw: string) => { state.writes.push(raw); return true; },
      onFileOperation: (listener: any) => { state.listener = listener; listener(null); return () => { state.listener = null; }; },
      openFile: () => { state.opens++; return panel('open'); },
      saveFile: (file: any) => { state.formats.push(file.extension + '/' + file.mode); state.saves++; return panel('save'); } };
  });
  await page.goto('/'); await expect(page.locator('.tiptap')).toBeVisible();
}
test('open waits visibly, ignores duplicate commands, clears on cancel and permits another selection', async ({ page }) => {
  await desktop(page); await page.locator('.tiptap').fill('KEEP BEFORE NATIVE PANEL');
  await page.keyboard.press('ControlOrMeta+o');
  await expect(page.getByRole('status').filter({ hasText: '파일 선택창을 기다리는 중' })).toBeVisible();
  await page.keyboard.press('ControlOrMeta+o'); await page.keyboard.press('ControlOrMeta+s');
  expect(await page.evaluate(() => ({ opens: (window as any).panels.opens, saves: (window as any).panels.saves }))).toEqual({ opens: 1, saves: 0 });
  await page.evaluate(() => (window as any).panels.finish(null));
  await expect(page.getByRole('status').filter({ hasText: '파일 선택창을 기다리는 중' })).toHaveCount(0);
  await expect(page.locator('.tiptap')).toHaveText('KEEP BEFORE NATIVE PANEL');
  await page.keyboard.press('ControlOrMeta+o');
  await expect.poll(() => page.evaluate(() => (window as any).panels.opens)).toBe(2);
  await page.evaluate(() => (window as any).panels.finish({ name: '선택.txt', data: new TextEncoder().encode('SELECTED AFTER CANCEL') }));
  await expect(page.locator('.tiptap')).toHaveText('SELECTED AFTER CANCEL');
  expect(await page.evaluate(() => (window as any).panels.writes.some((raw: string) => raw.includes('KEEP BEFORE NATIVE PANEL')))).toBe(true);
});
test('Save As cancel and error clear waiting state and allow a later save without changing the document', async ({ page }) => {
  await desktop(page); await page.locator('.tiptap').fill('KEEP THROUGH SAVE PANELS');
  await page.keyboard.press('ControlOrMeta+Shift+s');
  await expect(page.getByRole('status').filter({ hasText: '저장 위치 선택창을 기다리는 중' })).toBeVisible();
  await page.keyboard.press('ControlOrMeta+o'); await page.keyboard.press('ControlOrMeta+s');
  expect(await page.evaluate(() => ({ opens: (window as any).panels.opens, saves: (window as any).panels.saves }))).toEqual({ opens: 0, saves: 1 });
  await page.evaluate(() => (window as any).panels.finish(false));
  await expect(page.locator('.busy-indicator')).toHaveCount(0);
  await expect(page.getByRole('button', { name: '취소선', exact: true })).toHaveAttribute('aria-pressed', 'false');
  await page.keyboard.press('ControlOrMeta+s');
  await expect.poll(() => page.evaluate(() => (window as any).panels.saves)).toBe(2);
  await page.evaluate(() => (window as any).panels.fail());
  await expect(page.getByRole('status').filter({ hasText: '다른 이름으로 저장해 주세요.' })).toBeVisible();
  await expect(page.locator('.busy-indicator')).toHaveCount(0);
  await page.keyboard.press('ControlOrMeta+s');
  await expect.poll(() => page.evaluate(() => (window as any).panels.saves)).toBe(3);
  expect(await page.evaluate(() => (window as any).panels.formats)).toEqual(['docx/saveAs', 'docx/save', 'docx/save']);
  await page.evaluate(() => (window as any).panels.finish(true));
  await expect(page.locator('.busy-indicator')).toHaveCount(0);
  await expect(page.locator('.tiptap')).toHaveText('KEEP THROUGH SAVE PANELS');
});

test('opening a legacy backup and saving creates only an editable Word file', async ({ page }) => {
  await page.goto('/');
  const legacy = await page.evaluate(async () => {
    const { defaultPage } = await import('/src/types.ts');
    return { format: 'word-studio', version: 1, title: 'legacy', page: defaultPage,
      comments: [], updatedAt: new Date().toISOString(),
      content: { type: 'doc', content: [{ type: 'paragraph', content: [{ type: 'text', text: 'legacy content' }] }] } };
  });
  await page.locator('input[type=file]').first().setInputFiles({
    name: 'legacy.wordstudio', mimeType: 'application/json', buffer: Buffer.from(JSON.stringify(legacy)),
  });
  await expect(page.locator('.tiptap')).toHaveText('legacy content');
  for (const key of ['ControlOrMeta+s', 'ControlOrMeta+Shift+s']) {
    const download = page.waitForEvent('download');
    await page.keyboard.press(key);
    const file = await download;
    expect(file.suggestedFilename()).toBe('legacy.docx');
    const { default: JSZip } = await import('jszip');
    const { readFile } = await import('node:fs/promises');
    const zip = await JSZip.loadAsync(await readFile((await file.path())!));
    expect(await zip.file('word/document.xml')!.async('string')).toContain('legacy content');
  }
});

test('an immediate save captures the new document and its name together', async ({ page }) => {
  await page.goto('/');
  const model = await page.locator('.document-stack .ProseMirror').evaluate(async root => {
    const { defaultPage } = await import('/src/types.ts');
    const observer = new MutationObserver(() => {
      if (!root.textContent?.includes('newly opened')) return;
      observer.disconnect();
      // A key can arrive after the editor content changed but before
      // the next React render installs the new title in the toolbar.
      window.dispatchEvent(new KeyboardEvent('keydown', { key: 's', ctrlKey: true, cancelable: true }));
    });
    observer.observe(root, { childList: true, subtree: true, characterData: true });
    return { format: 'word-studio', version: 1, title: 'next document', page: defaultPage,
      comments: [], updatedAt: new Date().toISOString(),
      content: { type: 'doc', content: [{ type: 'paragraph', content: [{ type: 'text', text: 'newly opened' }] }] } };
  });
  const saved = page.waitForEvent('download');
  await page.locator('input[type=file]').first().setInputFiles({
    name: 'next document.wordstudio', mimeType: 'application/json', buffer: Buffer.from(JSON.stringify(model)),
  });
  const file = await saved;
  try {
    expect(file.suggestedFilename()).toBe('next document.docx');
    const { default: JSZip } = await import('jszip');
    const { readFile } = await import('node:fs/promises');
    const zip = await JSZip.loadAsync(await readFile((await file.path())!));
    expect(await zip.file('word/document.xml')!.async('string')).toContain('newly opened');
  } finally {
    await file.delete();
  }
});
