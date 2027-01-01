import { test, expect } from '@playwright/test';
import { Document, Paragraph, TextRun, InsertedTextRun, DeletedTextRun, Packer, Table, TableRow, TableCell } from 'docx';
import JSZip from 'jszip';

test.beforeEach(async({page})=>{
  await page.addInitScript(()=>{
    Object.assign(window,{wordDesktop:{platform:'linux', readRecovery:async()=>[], saveRecovery:async()=>true,
      onMenu:()=>()=>{}, setTheme(){}, saveFile:async({data}:any)=>{ (window as any).revFile=Array.from(new Uint8Array(data));return true;}}});
  });
  await page.goto('/');
});

test('type and remove text in the review ribbon, save real OOXML, undo, reject and accept',async({page})=>{
  const body=page.getByLabel('문서 편집 영역',{exact:true});
  await body.fill('Start XYZ');
  await page.keyboard.press('End');
  await page.locator('[data-ribbon-tab="검토"]').click();
  const track=page.getByRole('button',{name:'변경 내용 추적',exact:true});
  await track.click();
  await expect(track).toHaveAttribute('aria-pressed','true');
  await body.focus();
  await page.keyboard.press('End');
  await page.keyboard.press('Backspace');
  await page.keyboard.press('Backspace');
  await page.keyboard.insertText('AB');
  await expect(body).toHaveText('Start XAB');
  await expect(body.locator('[data-word-deletion]')).toHaveCount(2);
  await expect(body.locator('[data-word-insertion]')).toHaveText('AB');
  await page.keyboard.press('Control+s');
  await expect.poll(()=>page.evaluate(()=>!!(window as any).revFile)).toBeTruthy();
  const zip=await JSZip.loadAsync(Buffer.from(await page.evaluate(()=>(window as any).revFile)));
  const xml=await zip.file('word/document.xml')!.async('string');
  expect(xml).toContain('<w:del ');
  expect(xml).toMatch(/<w:delText[^>]*>Y<\/w:delText>.*<w:delText[^>]*>Z<\/w:delText>/s);
  expect(xml).toMatch(/<w:ins [^>]*>.*>AB<\/w:t>.*<\/w:ins>/s);
  expect(await zip.file('word/settings.xml')!.async('string')).toMatch(/<w:trackRevisions[\s/]/);
  const review=page.getByRole('button',{name:'변경 검토',exact:true});
  const dialog=page.getByRole('dialog',{name:'변경 검토'});
  await review.click();
  await expect(dialog).toContainText('YZ');
  await dialog.getByText('모두 거절').click();
  await dialog.getByRole('button',{name:'닫기',exact:true}).click();
  await expect(body).toHaveText('Start XYZ');
  await expect(body.locator('[data-word-insertion],[data-word-deletion]')).toHaveCount(0);
  await body.focus();
  await page.keyboard.press('ControlOrMeta+z');
  await expect(body).toHaveText('Start XAB');
  await review.click();
  await dialog.getByText('모두 수락').click();
  await dialog.getByRole('button',{name:'닫기',exact:true}).click();
  await expect(body).toHaveText('Start XAB');
  await expect(body.locator('[data-word-insertion],[data-word-deletion]')).toHaveCount(0);
});

test('Word author and date, styled mixed script deletions and changes in tables survive two save cycles',async({page})=>{
  const date='2026-12-30T11:02:03.000Z';
  const original=await Packer.toBuffer(new Document({features:{trackRevisions:true},sections:[{children:[
    new Paragraph({children:[new TextRun('Before '),new DeletedTextRun({id:21,date,author:'Kim',bold:true,text:'삭제 Old '}),
      new InsertedTextRun({id:22,date,author:'Lee',italics:true,text:'추가 New'}),new TextRun(' end')]}),
    new Table({rows:[new TableRow({children:[new TableCell({children:[new Paragraph({children:[
      new TextRun('Cell '),new DeletedTextRun({id:23,date,author:'Kim',text:'old'}),new InsertedTextRun({id:24,date,author:'Lee',text:'new'})]})]})]})]}),
  ]}]}));
  const saved=await page.evaluate(async data=>{
    const {editorExtensions,parseDocumentHtml}=await import('/src/extensions.ts');
    const {importFile,exportDocx,validateDocument}=await import('/src/document-io.ts');
    const {Editor}=await import('/node_modules/.vite/deps/@tiptap_react.js');
    const {changeRanges,resolveChanges}=await import('/src/revisions.ts');
    const {exportEditableHwp,importEditableHwp}=await import('/src/hwp/editing.ts');
    const {HwpReaderSession}=await import('/src/hwp/reader.ts');
    const rounds=[];
    let blob:Blob=new Blob([new Uint8Array(data)]);
    for(let i=0;i<=2;i++){
      const result=await importFile(new File([blob],'review.docx'));
      const doc=validateDocument({...result.document,content:parseDocumentHtml(result.html!)});
      const editor=new Editor({extensions:editorExtensions,content:doc.content});
      try {
        const ranges=changeRanges(editor.state.doc);
        const pending=ranges.map((c:any)=>[c.kind,c.text,c.author,c.date]);
        const final=editor.state.doc.textContent;
        resolveChanges(editor,false);
        const original=editor.state.doc.textContent;
        const bold=editor.getHTML().includes('<strong>');
        rounds.push({pending,original,final,bold,setting:doc.wordTrackRevisions});
        if (i<2) blob=await exportDocx(doc);
        else {
          const native=await exportEditableHwp(doc,'hwpx');
          const reader=new HwpReaderSession();
          try {
            await reader.open(new File([native.blob],'final.hwpx'));
            const text=JSON.stringify(importEditableHwp(await reader.editable(),'final.hwpx').content);
            return {rounds,text,warning:native.warnings.some((s:string)=>s.includes('추적'))};
          } finally {reader.close();}
        }
      } finally {editor.destroy();}
    }
  },[...original]);
  for(const r of saved!.rounds){
    expect(r.setting).toBe(true);
    expect(r.pending).toEqual([['delete','삭제 Old ','Kim',date],['insert','추가 New','Lee',date],['delete','old','Kim',date],['insert','new','Lee',date]]);
    expect(r.original).toBe('Before 삭제 Old  endCell old');
    expect(r.final).toBe('Before 추가 New endCell new');
    expect(r.bold).toBe(true);
  }
  expect(saved!.warning).toBe(true);
  expect(saved!.text).not.toContain('삭제');
  expect(saved!.text).toContain('추가');
});

test('previously inserted text can be cancelled without a spurious deletion, and undo never tracks itself', async({page})=>{
  const body=page.getByLabel('문서 편집 영역',{exact:true});
  await body.fill('원본');
  await page.locator('[data-ribbon-tab="검토"]').click();
  await page.getByRole('button',{name:'변경 내용 추적',exact:true}).click();
  await body.focus();
  await page.keyboard.press('End');
  await page.keyboard.insertText('새 글');
  await expect(body.locator('[data-word-insertion]')).toHaveText('새 글');
  await page.keyboard.press('Backspace');
  await expect(body).toHaveText('원본새 ');
  await expect(body.locator('[data-word-deletion]')).toHaveCount(0);
  await page.keyboard.press('ControlOrMeta+z');
  await expect(body.locator('[data-word-deletion]')).toHaveCount(0);
});
