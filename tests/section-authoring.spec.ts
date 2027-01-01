import { test, expect } from '@playwright/test';

test('author the next section in the ribbon, save it, and undo it without losing text', async ({page}) => {
  await page.addInitScript(() => {
    Object.assign(window, { wordDesktop: {
      platform: 'linux', readRecovery: async () => [], saveRecovery: async () => true,
      onMenu: () => () => {}, setTheme() {},
      saveFile: async (file: any) => { (window as any).savedDoc = file; return true; },
    } });
  });
  await page.goto('/');
  const editor = page.getByLabel('문서 편집 영역', { exact:true });
  await editor.fill('FIRSTSECOND');
  await page.keyboard.press('End');
  for(let i=0;i<6;i++) await page.keyboard.press('ArrowLeft');
  await page.locator('[data-ribbon-tab="레이아웃"]').click();
  await page.getByRole('button',{name:'구역 설정',exact:true}).click();
  const form = page.getByRole('dialog');
  await form.getByLabel('적용 대상').selectOption('new');
  await form.getByLabel('구역 방향').selectOption('landscape');
  await form.getByLabel('단 수').selectOption('2');
  await form.getByLabel('홀수와 짝수 쪽 구분').check();
  await form.getByLabel('홀수 머리글').fill('ODD-B');
  await form.getByLabel('짝수 머리글').fill('EVEN-B');
  await form.getByLabel('쪽 번호 시작값').fill('12');
  await form.getByRole('button',{name:'적용',exact:true}).click();
  await expect(editor.locator('[data-section-page]')).toHaveCount(1);
  await expect(editor.locator('[data-column-count="2"]')).toContainText('SECOND');
  await page.keyboard.press('Control+s');
  await expect.poll(()=>page.evaluate(()=>(window as any).savedDoc?.extension)).toBe('docx');
  const state = await page.evaluate(async()=>{
    const { importFile } = await import('/src/document-io.ts');
    const doc = await importFile(new File([(window as any).savedDoc.data],'test.docx'));
    const root = document.createElement('div');
    root.innerHTML=doc.html;
    const props=JSON.parse(root.querySelector('[data-section-page]')!.getAttribute('data-section-page')!);
    return {text:root.textContent,orientation:props.orientation,count:props.columns?.count, number:props.pageNumberStart,header:props.header,even:props.evenHeader};
  });
  expect(state).toMatchObject({orientation:'landscape',count:2,number:12,header:'ODD-B',even:'EVEN-B'});
  await editor.focus();
  await page.keyboard.press('ControlOrMeta+z');
  await expect(editor.locator('[data-section-page]')).toHaveCount(0);
  await expect(editor).toHaveText('FIRSTSECOND');
});

test('section page restarts, odd/even stories, and spacing survive HWP and HWPX twice', async ({page})=>{
  await page.goto('/');
  const rows = await page.evaluate(async()=>{
    const { parseDocumentHtml } = await import('/src/extensions.ts');
    const { exportDocx,importFile } = await import('/src/document-io.ts');
    const { exportEditableHwp, importEditableHwp } = await import('/src/hwp/editing.ts');
    const { HwpReaderSession } = await import('/src/hwp/reader.ts');
    const page = {size:'A4', orientation:'portrait', margin:20,pageNumberStart:7, pageNumbers:true, header:'ODD-A',
      differentOddEven:true,evenHeader:'EVEN-A',footer:'FOOT-A',evenFooter:'FOOT-E',evenPageNumbers:true};
    const second = {...page,orientation:'landscape',pageNumberStart:3,header:'ODD-B',evenHeader:'EVEN-B',breakType:'nextPage'};
    const content=parseDocumentHtml('<p>ONE</p><div data-page-break="true"></div><p>TWO</p><div data-section-page="'+
      JSON.stringify(second).replaceAll('"','&quot;')+'"></div><p>THREE</p><div data-page-break="true"></div><p>FOUR</p>');
    const word=async(d:any)=>{
      const back=await importFile(new File([await exportDocx(d)],'test.docx'));
      return {...back.document,content:parseDocumentHtml(back.html)};
    };
    const start=await word({format:'word-studio',version:1,title:'section',comments:[],updatedAt:new Date().toISOString(),page,content});
    const result=[];
    for(const format of ['hwpx','hwp']){
      let d=start;
      for(let i=0;i<2;i++){
        const saved=await exportEditableHwp(d,format);
        const session=new HwpReaderSession();
        try {
          const info=await session.open(new File([saved.blob],'test.'+format));
          const sheets=[];
          for(let j=0;j<info.count;j++) {
            const paint=await session.page(j,'print');
            const xml=new DOMParser().parseFromString(paint.svg,'image/svg+xml');
            sheets.push([...xml.querySelectorAll('text')].map(t=>t.textContent).join(''));
          }
          d=await word(importEditableHwp(await session.editable(),'test.'+format));
          const pages=[d.page,...d.content.content.filter((n:any)=>n.type==='sectionBreak').map((n:any)=>JSON.parse(n.attrs.page))];
          result.push({pages:info.count, sheets, settings:pages.map(p=>[p.orientation,p.pageNumberStart,p.header,p.evenHeader,p.footer,p.evenFooter])});
        }finally{session.close();}
      }
    }
    return result;
  });
  expect(rows).toHaveLength(4);
  for(const row of rows){
    expect(row.settings).toEqual([['portrait',7,'ODD-A','EVEN-A','FOOT-A','FOOT-E'],['landscape',3,'ODD-B','EVEN-B','FOOT-A','FOOT-E']]);
    expect(row.pages).toBe(4);
    ['ODD-A','EVEN-A','ODD-B','EVEN-B'].forEach((label,i)=>expect(row.sheets[i]).toContain(label));
    ['7','8','3','4'].forEach((num,i)=>expect(row.sheets[i]).toContain(num));
  }
});
