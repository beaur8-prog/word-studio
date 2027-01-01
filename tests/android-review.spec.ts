import { expect, test, type Page } from '@playwright/test';
import JSZip from 'jszip';

function phone(page: Page) {
  const button = (name: string) => page.getByRole('button', { name, exact: true });
  const editor = page.getByLabel('Android 문서 편집 영역', { exact: true });
  const menu = async (name: string) => {
    await button('문서 메뉴').tap();
    await button(name).tap();
  };
  const save = async () => {
    await button('공유·저장').tap();
    await button('Word 문서 사본 저장 (.docx)').tap();
    await expect(page.getByText('Word 문서 사본 저장 완료', { exact: true })).toBeVisible();
    await button('공유·사본 저장 닫기').tap();
    const buffer = Buffer.from(await page.evaluate(() => (window as any).phoneDoc));
    const archive = await JSZip.loadAsync(buffer);
    return { buffer, part: (file: string) => archive.file('word/' + file + '.xml')!.async('string') };
  };
  return { button, editor, menu, save };
}
test.beforeEach(async ({ page }) => {
  await page.setViewportSize({ width: 320, height: 600 });
  await page.addInitScript(() => {
    (window as any).wordAndroid = {
      saveFile: async (file: any) => {
        (window as any).phoneDoc = Array.from(new Uint8Array(file.data));
        return 'completed';
      },
    };
  });
  await page.goto('/');
  await phone(page).button('새 문서').tap();
  await expect(phone(page).editor).toBeVisible();
});

test('phone keeps overlapping comments through resolution, deletion, undo and Word reopen', async ({ page }) => {
  const { button, editor, menu, save } = phone(page);
  await editor.tap();
  await page.keyboard.type('abcdef');
  async function annotate(from: number, to: number, body: string) {
    await editor.focus();
    await editor.evaluate(
      (el, { from, to }) => {
        const walk = document.createTreeWalker(el.querySelector('p')!, NodeFilter.SHOW_TEXT);
        const range = document.createRange();
        let offset = 0;
        for (let n = walk.nextNode(); n; n = walk.nextNode()) {
          const end = offset + n.textContent!.length;
          if (offset <= from && end > from) range.setStart(n, from - offset);
          if (offset < to && end >= to) {
            range.setEnd(n, to - offset);
            break;
          }
          offset = end;
        }
        window.getSelection()!.removeAllRanges();
        window.getSelection()!.addRange(range);
      },
      { from, to },
    );
    await expect.poll(() => page.evaluate(() => getSelection()?.toString())).toBe('abcdef'.slice(from, to));
    await menu('메모');
    const dialog = page.getByRole('dialog', { name: '메모', exact: true });
    await expect(dialog.locator('form blockquote')).toHaveText('abcdef'.slice(from, to));
    await dialog.getByLabel('메모 내용').fill(body);
    await button('메모 추가').tap();
    await expect(dialog.locator('article').filter({ hasText: body })).toBeVisible();
    expect(await dialog.evaluate((el) => el.scrollWidth - el.clientWidth)).toBeLessThanOrEqual(1);
    await button('메모 닫기').tap();
  }
  await annotate(0, 4, '첫 번째 검토');
  await annotate(2, 6, '두 번째 검토');
  const marks = editor.locator('[data-comment-ids]');
  await expect(marks).toHaveText(['ab', 'cd', 'ef']);
  const original = await save();
  expect(await original.part('comments')).toContain('두 번째 검토');
  expect((await original.part('document')).match(/<w:commentRangeStart\b/g)).toHaveLength(2);
  await menu('메모');
  await button('해결').first().tap();
  await button('메모 닫기').tap();
  await menu('새 문서');
  await expect(page.getByRole('dialog', { name: '변경 내용 보관' })).toBeVisible();
  await button('계속 편집').tap();
  await menu('메모');
  await button('메모 삭제').first().tap();
  await button('메모 닫기').tap();
  await expect(marks).toHaveText(['cdef']);
  await button('실행 취소').tap();
  await expect(marks).toHaveText(['ab', 'cd', 'ef']);
  const changed = await save();
  expect(await changed.part('commentsExtended')).toMatch(/:done="(1|true)"/);
  await page.locator('input[type=file]').first().setInputFiles({
    name: 'review.docx',
    mimeType: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
    buffer: changed.buffer,
  });
  await expect(page.locator('.android-operation')).toHaveCount(0);
  await expect(page.getByText('review', { exact: true }).first()).toBeVisible();
  await menu('메모');
  const articles = page.getByRole('dialog').locator('article');
  await expect(articles).toHaveCount(2);
  await expect(articles.first()).toContainText('해결됨');
  await expect(articles.locator('blockquote')).toHaveText(['abcd', 'cdef']);
  await expect(button('메모 삭제')).toHaveCount(0);
});

test('tracking on its own is an unsaved change and rejected inserts stay out of the Word body', async ({
  page,
}) => {
  const { button, editor, menu, save } = phone(page);
  await editor.tap();
  await page.keyboard.type('original');
  await save();
  await menu('변경 내용 추적');
  await menu('새 문서');
  await button('계속 편집').tap();
  const tracked = await save();
  expect(await tracked.part('settings')).toContain('w:trackRevisions');
  await editor.focus();
  await page.keyboard.press('End');
  await page.keyboard.type('EXTRA');
  await menu('변경 검토');
  await button('모두 거절').tap();
  await button('변경 검토 닫기').tap();
  await expect(editor).toHaveText('original');
  const rejected = await save();
  expect(await rejected.part('document')).not.toContain('EXTRA');
});
