import { test, expect } from '@playwright/test';
import { Document, Paragraph, Packer, Table, TableCell, TableRow } from 'docx';
import { compareParagraphs, snapshotParagraphs, inlineDifferences } from '../src/document-diff';
import { defaultPage, type StudioDocument } from '../src/types';

const row=(text:string)=>({label:'문단',kind:'paragraph',text,format:''});

test('long documents retain common anchors after a new paragraph, a replacement and a deleted line',()=>{
  const before=Array.from({length:25000},(_,i)=>row(i%5?'문단 '+i:'공통'));
  const after=before.slice();
  after[117]=row('변경한 문단');
  after.splice(21536,1);
  after.splice(1,0,row('새로 쓴 문단'));
  const result=compareParagraphs(before,after,true);
  expect(result.changes.map(r=>r.kind)).toEqual(['insert','replace','delete']);
  expect(result.equal).toBe(24998);
  const [a,b]=inlineDifferences('오늘은 맑음🌞','오늘은 흐림🌦');
  expect(a.filter(g=>g.changed).map(g=>g.text).join('')).toBe('맑음🌞');
  expect(b.filter(g=>g.changed).map(g=>g.text).join('')).toBe('흐림🌦');
});

test('equal lines never hide a different hyperlink, cell padding or page direction in formatting mode',()=>{
  const doc=(newer:boolean):StudioDocument=>({format:'word-studio',version:1,title:'form',comments:[],updatedAt:'2026-01-01',
    page:{...defaultPage,orientation:newer?'landscape':'portrait'},content:{type:'doc',content:[
      {type:'paragraph',content:[{type:'text',text:'Site',marks:[{type:'link',attrs:{href:newer?'https://two.test':'https://one.test'}}]}]},
      {type:'table',content:[{type:'tableRow',content:[{type:'tableCell',attrs:{paddingLeft:newer?'12px':'6px'},content:[{type:'paragraph'}]}]}]},
    ]}});
  const left=snapshotParagraphs(doc(false)),right=snapshotParagraphs(doc(true));
  expect(compareParagraphs(left,right,false).changes).toEqual([]);
  expect(compareParagraphs(left,right,true).changes.map(r=>r.kind)).toEqual(['format','format','format']);
});

test('compare two local Word files, highlight only a cell edit, recover from a damaged selection and preserve editor',async({page})=>{
  const remote:string[]=[];
  page.on('request',r=>{if(/^https?:/.test(r.url())&&!['localhost','127.0.0.1'].includes(new URL(r.url()).hostname))remote.push(r.url());});
  await page.goto('/');
  const editor=page.getByLabel('문서 편집 영역',{exact:true});
  await editor.fill('열려 있는 편집본');
  await page.locator('[data-ribbon-tab="검토"]').click();
  await page.getByRole('button',{name:'문서 비교',exact:true}).click();
  const dialog=page.getByRole('dialog',{name:'두 문서 비교'});
  const file=async(text:string)=>({name:text+'.docx',mimeType:'application/octet-stream',buffer:await Packer.toBuffer(new Document({sections:[{children:[
    new Paragraph('같은 문장'),new Table({rows:[new TableRow({children:[new TableCell({children:[new Paragraph('시설 '+text)]})]})]}),
    new Paragraph('같은 꼬리')]}]}))});
  await dialog.getByLabel('기준 문서',{exact:true}).setInputFiles(await file('영업'));
  const second=dialog.getByLabel('비교 문서',{exact:true});
  await second.setInputFiles({name:'bad.docx',mimeType:'application/octet-stream',buffer:Buffer.from('bad')});
  await dialog.getByText('비교하기').click();
  await expect(dialog.getByRole('alert')).toBeVisible();
  await second.setInputFiles(await file('휴업'));
  await dialog.getByText('비교하기').click();
  await expect(dialog.getByText('차이 1건')).toBeVisible();
  await expect(dialog.locator('article')).toContainText('1행 1열');
  await expect(dialog.locator('del')).toHaveText('영');
  await expect(dialog.locator('ins')).toHaveText('휴');
  await dialog.getByText('닫기',{exact:true}).click();
  await expect(editor).toHaveText('열려 있는 편집본');
  expect(remote).toEqual([]);
});
