import { test, expect } from '@playwright/test';

test('the search panel replaces only the chosen table match and undo restores it', async ({ page }) => {
  await page.goto('/');
  const body = page.locator('.tiptap').first();
  await body.evaluate((el: any) => el.editor.commands.setContent(
    '<p>장소 강당</p><table><tbody><tr><td><p>오전 강당</p></td><td><p>오후 강당</p></td></tr></tbody></table>',
  ));
  await page.getByRole('button', { name: '바꾸기', exact: true }).click();
  await page.getByRole('textbox', { name: '문서에서 찾기' }).fill('강당');
  await page.getByRole('textbox', { name: '바꿀 내용' }).fill('도서관');
  await page.locator('.search-result').filter({ hasText: '오후' }).click();
  await page.locator('.replace-actions').getByRole('button', { name: '바꾸기', exact: true }).click();
  await expect(body.locator('td')).toHaveText(['오전 강당', '오후 도서관']);
  await expect(body.locator('p').first()).toHaveText('장소 강당');
  await page.getByRole('button', { name: process.platform === 'darwin' ? '실행 취소 (⌘Z)' : '실행 취소 (Ctrl+Z)' }).click();
  await expect(body.locator('td')).toHaveText(['오전 강당', '오후 강당']);
});

test('word API previews explicit matches, commits once and uses the editor undo history', async ({ page }) => {
  await page.goto('/');
  const body = page.locator('.tiptap').first();
  await body.fill('오전 15명 · 오후 15명');
  const result = await body.evaluate(async (el: any) => {
    // @ts-expect-error Vite serves the same module used by App.
    const { createWordApi } = await import('/src/api/index.ts') as typeof import('../src/api');
    const editor = el.editor;
    const api = createWordApi(editor);
    const results = api.read.find('15명');
    const plan = api.edits.plan([
      { op: 'word.replaceText', results, index: 0, expectedText: '15명', text: '100명' },
      { op: 'word.replaceText', results, index: 1, expectedText: '15명', text: '8명' },
    ]);
    if (!plan.ok) throw Error(plan.code);
    const before = editor.getText();
    editor.commands.setTextSelection(1);
    return {
      before, diff: plan.value.changes.map(change => [change.match.text, change.after]),
      commit: api.edits.commit(plan.value), retry: api.edits.commit(plan.value),
    };
  });
  expect(result).toEqual({
    before: '오전 15명 · 오후 15명',
    diff: [['15명', '100명'], ['15명', '8명']],
    commit: { ok: true, value: { applied: true, changedCount: 2 } },
    retry: { ok: false, code: 'INVALID_PLAN' },
  });
  await expect(body).toHaveText('오전 100명 · 오후 8명');
  await page.keyboard.press('ControlOrMeta+z');
  await expect(body).toHaveText('오전 15명 · 오후 15명');
});

test('word API rejects mismatched, overlapping, foreign, read-only and stale edits without partial changes', async ({ page }) => {
  await page.goto('/');
  const body = page.locator('.tiptap').first();
  await body.fill('검토 검토');
  const result = await body.evaluate(async (el: any) => {
    // @ts-expect-error Vite module.
    const { createWordApi } = await import('/src/api/index.ts') as typeof import('../src/api');
    const editor = el.editor;
    const api = createWordApi(editor);
    const other = createWordApi(editor);
    const results = api.read.find('검토');
    const all = { op: 'word.replaceMatches', results, expectedCount: 2, text: '완료' } as const;
    const plan = api.edits.plan([all]);
    if (!plan.ok) throw Error(plan.code);
    const invalid = [
      api.edits.plan([{ ...all, text: undefined as unknown as string }]),
      api.edits.plan([{ ...all, expectedCount: 1 }]),
      api.edits.plan([{ op: 'word.replaceText', results, index: 1, expectedText: '오류', text: '' }]),
      api.edits.plan([all, all]),
      other.edits.plan([all]),
      other.edits.commit(plan.value),
      api.edits.commit({ ...plan.value }),
    ];
    editor.setEditable(false);
    invalid.push(api.edits.commit(plan.value));
    editor.setEditable(true);
    editor.commands.setContent('<p>사용자 수정 · 검토 검토</p>');
    invalid.push(api.edits.commit(plan.value), api.edits.plan([all]));
    return invalid.map(r => r.ok ? 'unexpected success' : r.code);
  });
  expect(result).toEqual([
    'INVALID_ARGUMENT', 'TARGET_CHANGED', 'TARGET_CHANGED', 'OVERLAPPING_EDITS', 'REVISION_CONFLICT',
    'INVALID_PLAN', 'INVALID_PLAN', 'READ_ONLY', 'REVISION_CONFLICT', 'REVISION_CONFLICT',
  ]);
  await expect(body).toHaveText('사용자 수정 · 검토 검토');
});

test('literal search uses original offsets, protects graphemes and leaves identical replacements out of history', async ({ page }) => {
  await page.goto('/');
  const body = page.locator('.tiptap').first();
  await body.fill('İ [a+b] 👩‍💻 끝');
  const result = await body.evaluate(async (el: any) => {
    // @ts-expect-error Vite module.
    const { createWordApi } = await import('/src/api/index.ts') as typeof import('../src/api');
    const editor = el.editor;
    const api = createWordApi(editor);
    const results = api.read.find('[A+B]');
    const operation = { op: 'word.replaceMatches', results, expectedCount: 1, text: '[a+b]' } as const;
    const same = api.edits.plan([operation]);
    if (!same.ok) throw Error(same.code);
    const noop = api.edits.commit(same.value);
    const partial = api.read.find('👩').length;
    const change = api.edits.plan([{ ...operation, text: '변경' }]);
    if (!change.ok) throw Error(change.code);
    return { partial, noop, applied: api.edits.commit(change.value).ok };
  });
  expect(result).toEqual({ partial: 0, noop: { ok: true, value: { applied: false, changedCount: 0 } }, applied: true });
  await expect(body).toHaveText('İ 변경 👩‍💻 끝');
});
