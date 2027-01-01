import { expect, test, type Page } from '@playwright/test';

const settings = {
  size:'A4',orientation:'portrait',margin:20, header:'odd',footer:'count', differentOddEven:true,
  evenHeader:'even',evenFooter:'count',pageNumbers:true,evenPageNumbers:true,pageNumberStart:9,
  headerHtml:'<p>odd <span data-page-number="PAGE">1</span>/<span data-page-number="NUMPAGES">1</span></p>',
};
const literal = (text:string) => ({ type:'text', text });
const field = (kind:string) => ({type:'documentField',attrs:{kind}});
const paragraph = (text:string) => ({type:'paragraph',content:[literal(text)]});
const pages = (n:number) => Array.from({length:n},(_,i)=>[
  ...(i?[{type:'pageBreak'}]:[]),paragraph('Sheet '+(i+1)+' sample'),
  {type:'paragraph',content:[literal('Body '),field('PAGE'),literal(' / '),field('NUMPAGES')]},
]).flat();
const editor = (page:Page) => page.getByRole('textbox',{name:'문서 편집 영역',exact:true});
async function open(page:Page,content:unknown[]) {
  await page.goto('/');
  const doc={format:'word-studio',version:1,title:'Long',comments:[],content:{type:'doc',content},
    page:settings,updatedAt:new Date().toISOString()};
  await page.locator('input[type=file]').first().setInputFiles({name:'long.wordstudio',mimeType:'application/json',
    buffer:Buffer.from(JSON.stringify(doc))});
  await expect(page.locator('.busy-indicator')).toBeHidden();
}
async function preview(page:Page) {
  await page.getByRole('button',{name:'보기',exact:true}).click();
  await page.getByRole('button',{name:'인쇄 미리보기',exact:true}).click();
}

for (const frame of [false,true]) test('large '+(frame?'section':'document')+' mounts nearby sheets without losing editable text or numbered stories', async ({page}) => {
  const content=pages(128);
  await open(page,frame?[{type:'sectionContent',attrs:{page:JSON.stringify(settings)},content}]:content);
  const root=editor(page);
  const stack=page.locator('.document-stack'), papers=frame?'.section-paper':'.paper';
  await expect(stack).toHaveAttribute('data-pages','128');
  const mounted=page.locator(papers);
  await expect.poll(()=>mounted.count()).toBeLessThan(15);
  await expect(mounted.first()).toContainText('odd 9/128');
  await expect(mounted.last()).toContainText('136');
  await expect(root.locator('.document-page-field').last()).toHaveText('128');
  await expect(root.locator('.document-page-field').nth(254)).toHaveText('136');
  const visibleSheet=page.locator(papers+'[data-sheet-index="64"]');
  await expect(visibleSheet).toHaveCount(0);
  const middle=root.locator('p').filter({hasText:'Sheet 65 sample'}).first();
  await middle.evaluate(el=>el.scrollIntoView({block:'center'}));
  await expect(visibleSheet).toContainText('odd 73/128');
  await expect.poll(()=>page.evaluate(async()=>{
    const {editorPaperRects}=await import('/src/editor-visible-pages.ts');
    const stack=document.querySelector('.document-stack');
    const rects=editorPaperRects(stack);
    const sheet=document.querySelector('[data-sheet-index="64"]')!.getBoundingClientRect();
    return rects.length===128 && Math.abs(rects[64].top-sheet.top)<.1;
  })).toBe(true);
  await middle.click();
  await page.keyboard.press('End');
  await page.keyboard.insertText(' edited');
  await expect(middle).toHaveText('Sheet 65 sample edited');
  await page.keyboard.press('ControlOrMeta+z');
  await expect(middle).toHaveText('Sheet 65 sample');
  const zoom=page.getByRole('slider',{name:'확대 축소'});
  await zoom.fill('75');await zoom.dispatchEvent('input');await zoom.dispatchEvent('change');
  await root.locator('p').filter({hasText:'Sheet 128 sample'}).first().evaluate(el=>el.scrollIntoView({block:'center'}));
  await expect(visibleSheet).toHaveCount(0);
  await expect(mounted.last()).toContainText('136');
  await expect(stack).toHaveAttribute('data-pages','128');
  if (!frame) {
    await preview(page);
    await expect(page.locator('.print-page')).toHaveCount(128);
    await expect(page.locator('.print-page').nth(64)).toContainText('Sheet 65 sample');
    await expect(page.locator('.print-page').nth(64)).toContainText('Body 73 / 128');
    await expect(page.locator('.print-page').last()).toHaveCSS('content-visibility','auto');
    await page.emulateMedia({media:'print'});
    await expect(page.locator('.print-page').last()).toHaveCSS('content-visibility','visible');
  }
});

test('one-width section restarts update live PAGE and PAGEREF, leaving NUMPAGES physical',async({page})=>{
  const after={...settings,breakType:'nextPage',pageNumberStart:31};
  const ref={type:'referenceField',attrs:{code:'PAGEREF refTarget \\h',display:'12'}};
  const paragraphWithFields=(label:string)=>({type:'paragraph',content:[literal(label),field('PAGE'),literal(' of '),field('NUMPAGES')]});
  await open(page,[paragraphWithFields('First '),{type:'paragraph',content:[literal('See '),ref]},
    {type:'sectionBreak',attrs:{page:JSON.stringify(after)}},
    {type:'paragraph',content:[{type:'documentBookmark',attrs:{name:'refTarget'}},literal('Target')]},
    paragraphWithFields('Next ')]);
  await expect(page.locator('.document-stack')).toHaveAttribute('data-pages','2');
  await expect(editor(page)).toContainText('First 9 of 2');
  await expect(editor(page)).toContainText('Next 31 of 2');
  await expect(editor(page)).toContainText('See 31');
  await preview(page);
  await expect(page.locator('.print-content').first()).toContainText('See 31');
  await expect(page.locator('.print-content').last()).toContainText('Next 31 of 2');
});
