import { test, expect } from '@playwright/test';

test('pagination preserves a native cell caret while its selectionchange is pending', async ({ page }) => {
  page.on('console', m => { if(m.text().startsWith('trace ')) console.log(m.text()); });
  await page.goto('/');
  await page.locator('input[type=file]').first().setInputFiles({ name: 'pending-caret.html', mimeType: 'text/html',
    buffer: Buffer.from('<p>LEAD</p><table><tr><td><p>FIRST</p></td><td><p>TARGET</p></td></tr></table>') });
  const field = page.getByRole('textbox', { name: '문서 편집 영역', exact: true });
  const target = field.locator('td').nth(1);
  await expect(target).toHaveText('TARGET');
  await field.evaluate(async el => {
    const editor = (el as any).editor;
    const trace=(name:string)=>{
      const sel=document.getSelection()!, target=sel.focusNode;
      const current=target&&el.contains(target)?editor.view.posAtDOM(target,sel.focusOffset):null;
      console.log('trace '+JSON.stringify({name,current,model:editor.state.selection.head,time:performance.now(),focused:editor.view.hasFocus()}));
    };
    document.addEventListener('selectionchange',()=>trace('selectionchange'));
    editor.on('transaction',({transaction}:any)=>trace('transaction '+Object.keys(transaction.meta).join(',')));
    editor.commands.setTextSelection(1);
    editor.view.focus();
    const frame = () => new Promise<void>(resolve => requestAnimationFrame(() => resolve()));
    await frame();
    await frame();
    const text = document.createTreeWalker(el.querySelectorAll('td')[1], NodeFilter.SHOW_TEXT).nextNode()!;
    // Deliver the browser caret just before the queued document layout. The
    // browser reports selectionchange after both same-frame callbacks.
    requestAnimationFrame(() => {document.getSelection()!.collapse(text, 1);trace('collapsed');});
    editor.view.dispatch(editor.state.tr.insert(editor.state.doc.content.size, editor.schema.nodes.pageBreak.create()));
    await frame();trace('frame1');
    await frame();trace('frame2');
    await frame();trace('frame3');
  });
  await page.keyboard.insertText('!');
  await expect(target).toHaveText('T!ARGET');
  await expect(field.locator('p').first()).toHaveText('LEAD');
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
