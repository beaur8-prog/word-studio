import {test,expect} from '@playwright/test';
import {GROUP_PNG} from './helpers/grouped-drawing';

test('typing immediately after collapsing Select All does not replace the previous document', async ({ page }) => {
  await page.goto('/');
  const editor = page.getByRole('textbox', { name: '문서 편집 영역', exact: true });
  await editor.fill('남겨야 하는 제목');
  await page.keyboard.press('ControlOrMeta+a');
  await page.keyboard.press('ControlOrMeta+b');
  // Chrome defers selectionchange. Reproduce a native arrow collapse and
  // the next key in the same task without assuming a frame or a key delay.
  const afterCollapse = await editor.evaluate(el => {
    const ed = (el as any).editor;
    const text = el.querySelector('strong')!.firstChild!;
    const before = ed.state.selection.toJSON().type;
    document.getSelection()!.collapse(text, text.textContent!.length);
    el.dispatchEvent(new KeyboardEvent('keydown', { key: 'Enter', code: 'Enter', keyCode: 13, bubbles: true, cancelable: true }));
    return { before, paragraphs: el.querySelectorAll('p').length };
  });
  expect(afterCollapse).toEqual({ before: 'all', paragraphs: 2 });
  await page.keyboard.press('ControlOrMeta+b');
  await page.keyboard.type('- ');
  await page.keyboard.insertText('새 목록 항목');
  await expect(editor.locator('strong')).toHaveText('남겨야 하는 제목');
  await expect(editor.locator('li')).toHaveText('새 목록 항목');

  // Conversely, an intact Select All must still allow intentional replacement.
  await page.keyboard.press('ControlOrMeta+a');
  await page.keyboard.type('A');
  await expect(editor).toHaveText('A');
});

test('a printable key after a collapsed range sees the native caret before selectionchange', async ({ page }) => {
  await page.goto('/');
  const editor = page.getByRole('textbox', { name: '문서 편집 영역', exact: true });
  await editor.fill('본문 보존');
  await page.keyboard.press('ControlOrMeta+a');
  const result = await editor.evaluate(el => {
    const text = el.querySelector('p')!.firstChild!;
    const ed = (el as any).editor;
    document.getSelection()!.collapse(text, 0);
    el.dispatchEvent(new KeyboardEvent('keydown', { key: 'x', code: 'KeyX', keyCode: 88, bubbles: true }));
    ed.commands.insertContent('X');
    return el.textContent;
  });
  expect(result).toBe('X본문 보존');
});

for(const kind of ['table','floating']as const)for(const direction of ['Right','Left']as const)test(`find then Arrow${direction} collapses an LTR ${kind} text selection before typing`,async({page})=>{
 await page.goto('/');const target=kind==='table'?'가나다 selected cell text':'Selected words across several wrapped lines for a real text caret';
 const doc=await page.evaluate(async({kind,target,png})=>{
  const{defaultPage}=await import('/src/types.ts'),{parseDocumentHtml}=await import('/src/extensions.ts');
  const g=JSON.stringify({horizontalPosition:{relative:'page',offset:276*9525},verticalPosition:{relative:'page',offset:96*9525},wrap:{type:1}});
  const html=kind==='table'?`<table><tbody><tr><td><p>${target}</p></td><td><p>NEIGHBOR CELL</p></td></tr></tbody></table>`:`<p style="font-family:Arial;font-size:12pt;line-height:1;margin:0"><img data-inline-image="true" data-image-floating='${g}' src="data:image/png;base64,${png}" width="160" height="140">${target} ${'Following body text wraps around the same picture. '.repeat(18)}</p>`;
  return{format:'word-studio',version:1,id:'selection-navigation',title:'Selection navigation',updatedAt:new Date().toISOString(),page:defaultPage,comments:[],content:parseDocumentHtml(html)};
 },{kind,target,png:GROUP_PNG});
 await page.locator('input[type=file]').first().setInputFiles({name:'selection-navigation.wordstudio',mimeType:'application/json',buffer:Buffer.from(JSON.stringify(doc))});
 const editor=page.getByRole('textbox',{name:'문서 편집 영역',exact:true});await expect(editor).toContainText(target);if(kind==='floating')await expect(editor.locator('[data-flow-widget]').first()).toBeAttached();
 const before=await editor.evaluate((el:any)=>el.editor.getJSON());await page.keyboard.press('ControlOrMeta+f');const find=page.getByRole('textbox',{name:'문서에서 찾기',exact:true});await find.fill(target);await find.press('Enter');await expect(find).toBeFocused();await find.press('Escape');await expect(editor).toBeFocused();
 await expect.poll(()=>editor.evaluate((el:any)=>{const s=el.editor.state.selection;return el.editor.state.doc.textBetween(s.from,s.to,'','\ufffc');})).toBe(target);
 await page.keyboard.press('Arrow'+direction);
 await expect.poll(()=>editor.evaluate((el:any)=>{const s=el.editor.state.selection;return s.empty?el.editor.state.doc.textBetween(s.$from.start(),s.from,'','\ufffc').replace(/\ufffc/g,''):null;})).toBe(direction==='Right'?target:'');
 await page.keyboard.insertText('X');const p=kind==='table'?editor.locator('td p').first():editor.locator('p').first();await expect(p).toContainText(direction==='Right'?target+'X':'X'+target);if(kind==='table')await expect(editor.locator('td').nth(1)).toHaveText('NEIGHBOR CELL');
 await page.keyboard.press('ControlOrMeta+z');expect(await editor.evaluate((el:any)=>el.editor.getJSON())).toEqual(before);await page.keyboard.press('ControlOrMeta+Shift+z');await expect(p).toContainText(direction==='Right'?target+'X':'X'+target);
});
