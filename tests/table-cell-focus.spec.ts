import { test, expect } from '@playwright/test';

test('pagination preserves a native cell caret while its selectionchange is pending', async ({ page }) => {
  await page.goto('/');
  await page.locator('input[type=file]').first().setInputFiles({ name: 'pending-caret.html', mimeType: 'text/html',
    buffer: Buffer.from('<p>LEAD</p><table><tr><td><p>FIRST</p></td><td><p>TARGET</p></td></tr></table>') });
  const field = page.getByRole('textbox', { name: '문서 편집 영역', exact: true });
  const target = field.locator('td').nth(1);
  await expect(target).toHaveText('TARGET');
  await field.evaluate(async el => {
    const editor = (el as any).editor;
    editor.commands.setTextSelection(1);
    editor.view.focus();
    const frame = () => new Promise<void>(resolve => requestAnimationFrame(() => resolve()));
    await frame();
    await frame();
    const text = document.createTreeWalker(el.querySelectorAll('td')[1], NodeFilter.SHOW_TEXT).nextNode()!;
    // Deliver the browser caret just before the queued document layout. The
    // browser reports selectionchange after both same-frame callbacks.
    requestAnimationFrame(() => document.getSelection()!.collapse(text, 1));
    editor.view.dispatch(editor.state.tr.insert(editor.state.doc.content.size, editor.schema.nodes.pageBreak.create()));
    await frame();
    await frame();
    await frame();
  });
  await page.keyboard.insertText('!');
  await expect(target).toHaveText('T!ARGET');
  await expect(field.locator('p').first()).toHaveText('LEAD');
});

test('layout decorations keep a model range and ignore carets outside editable cell text', async ({ page }) => {
  await page.goto('/');
  await page.locator('input[type=file]').first().setInputFiles({ name: 'cell-caret-controls.html', mimeType: 'text/html',
    buffer: Buffer.from('<p>START</p><table><tr><td><p>CELL</p></td></tr></table>') });
  const field = page.getByRole('textbox', { name: '문서 편집 영역', exact: true });
  await expect(field.locator('td')).toHaveText('CELL');
  const selections = await field.evaluate(async el => {
    // @ts-expect-error Vite source module.
    const { dispatchLayoutDecorations } = await import('/src/editor-layout-decorations.ts');
    const editor = (el as any).editor;
    const plugin = editor.state.plugins.find((p: { key: string }) => p.key.startsWith('studioPagination'));
    const result = [];
    const cell = el.querySelector('td p')!;
    for (const mode of ['model range', 'body caret', 'noneditable cell child']) {
      editor.commands.setTextSelection(mode === 'model range' ? { from: 1, to: 4 } : 1);
      editor.view.focus();
      const target = mode === 'body caret' ? el.querySelector('p')! : cell;
      if (mode === 'noneditable cell child') cell.setAttribute('contenteditable', 'false');
      document.getSelection()!.collapse(target.firstChild!, 2);
      dispatchLayoutDecorations(editor.view, plugin.spec.key, plugin.getState(editor.state));
      result.push([editor.state.selection.from, editor.state.selection.to]);
      cell.removeAttribute('contenteditable');
    }
    return result;
  });
  expect(selections).toEqual([[1, 4], [1, 1], [1, 1]]);
});

for (const control of ['slider', 'title'] as const) test(`cell selection takes keyboard focus back from the ${control}`, async ({ page }) => {
  await page.goto('/');
  await page.locator('input[type=file]').first().setInputFiles({ name: 'table-focus.html', mimeType: 'text/html',
    buffer: Buffer.from('<p>LEAD</p><table><tr><td><p>FIRST CELL</p></td><td><p>TARGET CELL</p></td></tr></table><p>TAIL</p>') });
  const editor = page.getByRole('textbox', { name: '문서 편집 영역', exact: true });
  const target = editor.locator('td p').filter({ hasText: 'TARGET CELL' });
  const other = control === 'slider' ? page.getByRole('slider', { name: '확대 축소' }) : page.getByRole('textbox', { name: '문서 제목', exact: true });
  const before = await editor.evaluate(el => (el as any).editor.getJSON());
  // A toolbar interaction between clicks must not leave a selected cell with
  // keyboard focus on that toolbar. ProseMirror counts nearby clicks itself.
  const box = (await target.boundingBox())!;
  for (let click = 0; click < 3; click++) {
    await other.focus();
    await page.mouse.click(box.x + box.width / 2, box.y + box.height / 2);
  }
  await expect(editor.locator('td').nth(1)).toHaveClass(/selectedCell/);
  await expect(editor).toBeFocused();
  expect(await editor.evaluate(el => (el as any).editor.view.hasFocus())).toBe(true);
  expect(await editor.evaluate(el => (el as any).editor.getJSON())).toEqual(before);
  await page.keyboard.insertText('REPLACED');
  await expect(editor.locator('td').nth(1)).toHaveText('REPLACED');
  await expect(editor.locator('p').first()).toHaveText('LEAD');
  await page.keyboard.press('ControlOrMeta+z');
  await expect.poll(() => editor.evaluate(el => (el as any).editor.getJSON())).toEqual(before);
  await page.keyboard.press('ControlOrMeta+Shift+z');
  await expect(editor.locator('td').nth(1)).toHaveText('REPLACED');
  if (control === 'slider') await expect(other).toHaveValue('100');
});
