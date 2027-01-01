import { test, expect } from '@playwright/test';
import { defaultPage, type StudioDocument } from '../src/types';
const prior: StudioDocument = { id: 'previous-work', format: 'word-studio', version: 1, title: '이전 작업',
  content: { type: 'doc', content: [{ type: 'paragraph', content: [{ type: 'text', text: 'KEEP PREVIOUS WORK', marks: [{ type: 'bold' }] }] }] },
  page: { ...defaultPage, orientation: 'landscape', header: 'PREVIOUS HEADER' }, comments: [], updatedAt: '2026-10-30T00:00:00.000Z' };
const editor = (page: any) => page.locator('.tiptap[role="textbox"]');

test('fresh launches and relaunches start blank without adding unused documents to recent work', async ({ page }) => {
  await page.goto('/');
  for (let i = 0; i < 3; i++) {
    await expect(editor(page)).toHaveText('');
    await expect(page.getByRole('textbox', { name: '문서 제목' })).toHaveValue('문서1');
    await expect(page.getByText('새 문서', { exact: true }).first()).toBeVisible();
    // Give a mistakenly scheduled recovery debounce time to write a record.
    await page.waitForTimeout(800);
    await page.getByRole('button', { name: '파일', exact: true }).click();
    await expect(page.locator('.recent-document')).toHaveCount(0);
    await page.keyboard.press('Escape');
    await page.reload();
  }
});

test('a saved prior document remains available with formatting while a fresh page uses default settings', async ({ page }) => {
  await page.goto('/');
  await page.locator('input[type=file]').first().setInputFiles({ name: 'prior.wordstudio', mimeType: 'application/json', buffer: Buffer.from(JSON.stringify(prior)) });
  await expect(editor(page)).toHaveText('KEEP PREVIOUS WORK');
  await expect(page.getByText('이 PC에 저장됨', { exact: true })).toBeVisible();
  await page.reload();
  await expect(editor(page)).toHaveText('');
  await expect(page.getByRole('textbox', { name: '문서 제목' })).toHaveValue('문서1');
  await expect(page.locator('.document-stack')).toHaveAttribute('data-page-height', '1122.52');
  await expect(page.locator('.paper-header').first()).toHaveText('');
  await expect(page.getByRole('button', { name: process.platform === 'darwin' ? '실행 취소 (⌘Z)' : '실행 취소 (Ctrl+Z)', exact: true })).toBeDisabled();
  await page.getByRole('button', { name: '파일', exact: true }).click();
  await expect(page.locator('.recent-document')).toHaveCount(1);
  await page.locator('.recent-document').filter({ hasText: '이전 작업' }).click();
  await expect(editor(page).locator('strong')).toHaveText('KEEP PREVIOUS WORK');
  await expect(page.locator('.paper-header').first()).toHaveText('PREVIOUS HEADER');
  await expect(page.locator('.document-stack')).toHaveAttribute('data-page-height', '793.7');
});

test('legacy current-document storage is migrated without opening it automatically', async ({ page }) => {
  await page.addInitScript(doc => localStorage.setItem('word-studio-current', JSON.stringify(doc)), prior);
  await page.goto('/');
  await expect(editor(page)).toHaveText('');
  await page.getByRole('button', { name: '파일', exact: true }).click();
  await page.locator('.recent-document').filter({ hasText: '이전 작업' }).click();
  await expect(editor(page)).toHaveText('KEEP PREVIOUS WORK');
});

test('a damaged browser record cannot hide other documents or replace the last valid generation', async ({ page }) => {
  await page.goto('/');
  await expect(editor(page)).toBeVisible();
  await page.evaluate(async doc => {
    const db = await new Promise<IDBDatabase>((resolve, reject) => {
      const req = indexedDB.open('word-studio-recovery');
      req.onsuccess = () => resolve(req.result);
      req.onerror = () => reject(req.error);
    });
    await new Promise<void>((resolve, reject) => {
      const tx = db.transaction('documents', 'readwrite');
      const store = tx.objectStore('documents');
      store.put(null, 'empty');
      store.put({ current: '{', previous: JSON.stringify(doc), savedAt: doc.updatedAt }, doc.id!);
      store.put({ current: JSON.stringify({ ...doc, id: 'other', title: '다른 문서' }) }, 'other');
      tx.oncomplete = () => resolve();
      tx.onerror = () => reject(tx.error);
    });
    db.close();
  }, prior);
  await page.reload();
  await expect(editor(page)).toHaveText('');
  await page.getByRole('button', { name: '파일', exact: true }).click();
  await expect(page.locator('.recent-document')).toHaveCount(2);
  await page.locator('.recent-document').filter({ hasText: '이전 작업' }).click();
  await expect(editor(page)).toHaveText('KEEP PREVIOUS WORK');
  await editor(page).fill('새로운 편집');
  await expect(page.getByText('이 PC에 저장됨', { exact: true })).toBeVisible();
  const versions = await page.evaluate(() => new Promise<string[]>((resolve, reject) => {
    const req = indexedDB.open('word-studio-recovery');
    req.onerror = () => reject(req.error);
    req.onsuccess = () => {
      const read = req.result.transaction('documents').objectStore('documents').get('previous-work');
      read.onsuccess = () => {
        resolve([read.result.current, read.result.previous]);
        req.result.close();
      };
      read.onerror = () => reject(read.error);
    };
  }));
  expect(versions[0]).toContain('새로운 편집');
  expect(versions[1]).toContain('KEEP PREVIOUS WORK');
});

test('browser recovery reconnects after an abnormal IndexedDB close', async ({ page }) => {
  await page.addInitScript(() => {
    const open = IDBFactory.prototype.open;
    IDBFactory.prototype.open = function (name, version) {
      const request = open.call(this, name, version);
      if (name === 'word-studio-recovery') request.addEventListener('success', () => {
        (window as any).disconnectRecovery = () => {
          request.result.close();
          request.result.dispatchEvent(new Event('close'));
        };
      });
      return request;
    };
  });
  await page.goto('/');
  await editor(page).fill('첫 번째 복구 기록');
  await expect(page.locator('.save-indicator')).toContainText('이 PC에 저장됨');
  await page.evaluate(() => (window as any).disconnectRecovery());
  await editor(page).fill('다시 연결한 후의 기록');
  await expect(page.locator('.save-indicator')).toContainText('이 PC에 저장됨');
  await page.reload();
  await page.getByRole('button', { name: '파일', exact: true }).click();
  await page.locator('.recent-document').click();
  await expect(editor(page)).toHaveText('다시 연결한 후의 기록');
});

test('a valid JSON recovery with a changed number falls back and preserves its predecessor on the next edit', async ({ page }) => {
  await page.goto('/');
  for (const text of ['유효한 이전 기록', '수량 3400']) {
    await editor(page).fill(text);
    await expect(page.locator('.save-indicator')).toContainText('이 PC에 저장됨');
  }
  const versions = (alter: boolean) => page.evaluate(alter => new Promise<string[]>((resolve, reject) => {
    const req = indexedDB.open('word-studio-recovery');
    req.onerror = () => reject(req.error);
    req.onsuccess = () => {
      const tx = req.result.transaction('documents', 'readwrite');
      const cursor = tx.objectStore('documents').openCursor();
      let result: string[] = [];
      cursor.onsuccess = () => {
        const entry = cursor.result!;
        const record = entry.value;
        result = [record.current, record.previous];
        if (alter) entry.update({ ...record, current: record.current.replace('3400', '9400') });
      };
      tx.oncomplete = () => { req.result.close(); resolve(result); };
      tx.onabort = () => reject(tx.error);
    };
  }), alter);
  const original = await versions(true);
  expect(original[0]).toContain('3400');
  expect(original[1]).toContain('유효한 이전 기록');
  await page.reload();
  await page.getByRole('button', { name: '파일', exact: true }).click();
  await page.locator('.recent-document').click();
  await expect(editor(page)).toHaveText('유효한 이전 기록');
  await editor(page).fill('다시 시작한 작업');
  await expect(page.locator('.save-indicator')).toContainText('이 PC에 저장됨');
  const result = await versions(false);
  expect(result[0]).toContain('다시 시작한 작업');
  expect(result[1]).toBe(original[1]);
});

test('native recovery falls back to the previous valid version without replacing the blank startup', async ({ page }) => {
  await page.addInitScript(doc => {
    (window as any).wordDesktop = { platform: 'test', setTheme() {}, onMenu: () => () => {},
      readRecovery: async () => [{ current: '{', previous: JSON.stringify(doc), savedAt: doc.updatedAt }],
      saveRecovery: async () => true };
  }, prior);
  await page.goto('/');
  await expect(editor(page)).toHaveText('');
  await expect(page.getByText('최근 복구본을 읽지 못했습니다. 파일 메뉴의 최근 작업한 문서에서 이전 정상 버전을 열 수 있습니다.', { exact: true })).toBeVisible();
  await page.getByRole('button', { name: '파일', exact: true }).click();
  await page.locator('.recent-document').filter({ hasText: '이전 작업' }).click();
  await expect(editor(page).locator('strong')).toHaveText('KEEP PREVIOUS WORK');
});

test('editing and undoing back to blank still saves the latest intentional state', async ({ page }) => {
  await page.goto('/');
  await editor(page).fill('TEXT TO UNDO');
  await expect(page.getByText('이 PC에 저장됨', { exact: true })).toBeVisible();
  await page.getByRole('button', { name: process.platform === 'darwin' ? '실행 취소 (⌘Z)' : '실행 취소 (Ctrl+Z)', exact: true }).click();
  await expect(editor(page)).toHaveText('');
  await expect(page.getByText('이 PC에 저장됨', { exact: true })).toBeVisible();
  await page.reload();
  await page.getByRole('button', { name: '파일', exact: true }).click();
  await expect(page.locator('.recent-document')).toHaveCount(1);
  await page.locator('.recent-document').click();
  await expect(editor(page)).toHaveText('');
});

test('an explicitly saved blank document remains in recent work', async ({ page }) => {
  await page.goto('/');
  await expect(editor(page)).toHaveText('');
  const download = page.waitForEvent('download');
  await page.keyboard.press('ControlOrMeta+s'); await download;
  await expect(page.getByText('이 PC에 저장됨', { exact: true })).toBeVisible();
  await page.reload();
  await page.getByRole('button', { name: '파일', exact: true }).click();
  await expect(page.locator('.recent-document')).toHaveCount(1);
});
