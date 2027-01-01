import { expect, test, type Page } from '@playwright/test';
import { writeFile } from 'node:fs/promises';

async function positions(page:Page, editor:boolean) {
  return page.evaluate(async editor=>{
    const {documentScale}=await import('/src/document-scale.ts');
    await document.fonts.ready;
    await new Promise(resolve=>requestAnimationFrame(()=>requestAnimationFrame(resolve)));
    const papers=Array.from(document.querySelectorAll<HTMLElement>(editor?'.paper':'.print-page'));
    const boxes=papers.map(p=>p.getBoundingClientRect()), zoom=documentScale(papers[0]);
    const root=document.querySelector(editor?'.document-stack':'.print-layout')!;
    const walker=document.createTreeWalker(root,NodeFilter.SHOW_TEXT);
    const tokens:{id:string;x:number;y:number;w:number;h:number;sheet:number}[]=[];
    const range=document.createRange();
    for(let text=walker.nextNode();text;text=walker.nextNode()){
      for(const token of (text.textContent??'').matchAll(/[A-Z]\d{3}\b/g)){
        range.setStart(text,token.index!);range.setEnd(text,token.index!+4);
        const box=range.getBoundingClientRect();
        if(!box.width)continue;
        const index=boxes.findIndex(b=>b.top<=box.top && b.bottom>box.top);
        if(index<0)throw new Error('Outside paper: '+token[0]);
        const origin=boxes[index];
        tokens.push({id:token[0],x:(box.left-origin.left)/zoom,y:(box.top-origin.top)/zoom,
          w:box.width/zoom,h:box.height/zoom,sheet:index+1});
      }
    }
    return tokens.sort((a,b)=>a.id.localeCompare(b.id)||a.sheet-b.sheet);
  },editor);
}

for(const compact of [false,true])test('editor, preview and PDF geometry for '+(compact?'deep header':'ordinary')+' pages',async({page},info)=>{
  await page.goto('/');
  const doc=await page.evaluate(async compact=>{
    const {parseDocumentHtml}=await import('/src/extensions.ts');
    const tokens=(c:string,n:number)=>Array.from({length:n},(_,i)=>c+String(i).padStart(3,'0')+
      (i%2?' word': ' 한글')).join(' ');
    const paragraph=(c:string)=>'<p style="margin-left:25px;text-indent:-11px;line-height:23px;font-family:Arial;font-size:11pt;">'+tokens(c,68)+'</p>';
    const html=paragraph('A')+'<table><tr><th colwidth="235"><p>B000</p></th><th colwidth="210"><p>B001</p></th></tr>'+
      '<tr><td colwidth="235"><p>'+tokens('C',10)+'</p></td><td colwidth="210"><p>'+tokens('D',12)+'</p></td></tr></table>'+
      '<p>E000</p><div data-page-break="true"></div>'+paragraph('F')+'<p>G000</p>';
    return {format:'word-studio',version:1,title:'Geometry',comments:[],updatedAt:new Date().toISOString(),
      content:parseDocumentHtml(html),page:{size:'A4',orientation:'portrait',margin:20,
        margins:{left:18,right:26,top:compact?9:20,bottom:compact?9:24},header:'',footer:'',
        headerHtml:'<p>'+tokens('H',compact?28:3)+'</p>',footerHtml:'<p>'+tokens('Z',compact?22:3)+'</p>',
        pageNumbers:true}};
  },compact);
  await page.locator('input[type=file]').first().setInputFiles({name:'geometry.wordstudio',mimeType:'application/json',
    buffer:Buffer.from(JSON.stringify(doc))});
  await expect(page.locator('.document-stack')).toHaveAttribute('data-pages','2');
  await expect(page.locator('.paper-header').first()).toContainText('H000');
  const editor=await positions(page,true);
  await page.getByRole('button',{name:'보기',exact:true}).click();
  await page.getByRole('button',{name:'인쇄 미리보기',exact:true}).click();
  await expect(page.locator('.print-page')).toHaveCount(2);
  const preview=await positions(page,false);
  await page.emulateMedia({media:'print'});
  const print=await positions(page,false);
  await page.pdf({path:info.outputPath('output.pdf'),printBackground:true,preferCSSPageSize:true});
  await writeFile(info.outputPath('coordinates.json'),JSON.stringify({editor,preview,print}));
  const ids=(values:typeof editor)=>values.map(v=>v.id+'/'+v.sheet);
  expect(editor.length).toBeGreaterThan(165);
  expect(ids(preview)).toEqual(ids(editor));
  expect(ids(print)).toEqual(ids(editor));
  for (const [name, values] of Object.entries({editor,print})) {
    const differences=values.map((v,i)=>({id:v.id,sheet:v.sheet,dx:Math.abs(v.x-preview[i].x),dy:Math.abs(v.y-preview[i].y)}));
    expect(differences.filter(d=>d.dx>.5||d.dy>.5).slice(0,5),name).toEqual([]);
  }
});
