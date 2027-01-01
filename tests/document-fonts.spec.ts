import { test, expect } from '@playwright/test';
import { Document, Header, Paragraph, Packer, Table, TableCell, TableRow, TextRun } from 'docx';
import JSZip from 'jszip';

const absent = ['Uninstalled Serif 84721', 'Uninstalled Regular 84721', 'Uninstalled Header 84721'];
const para = (text:string, font:string) => new Paragraph({children:[new TextRun({text,font,size:24})], spacing:{line:300}});
const fixture = async () => Packer.toBuffer(new Document({ sections:[{
  headers: {default:new Header({ children:[para('HEADER-ABC',absent[2])] })},
  children:[
    para('Spacing & Width · 12345 ABCDEFGHIJ',absent[0]),
    new Table({rows:[new TableRow({children:[new TableCell({children:[para('Cell sample',absent[1])]})]})]}),
  ],
}]}));

test('opening a Word file lists missing fonts, bulk substitution is local, validated and undoable', async ({page}) => {
  const remote:string[]=[];
  page.on('request', r=>{ if (/^https?:/.test(r.url()) && !['127.0.0.1','localhost'].includes(new URL(r.url()).hostname)) remote.push(r.url()); });
  await page.addInitScript(() => {
    Object.assign(window, { wordDesktop:{
      platform:'linux', readRecovery:async()=>[], saveRecovery:async()=>true, onMenu:()=>()=>{}, setTheme(){},
      saveFile:async({data}:any)=>{(window as any).fontBytes=Array.from(new Uint8Array(data)); return true;},
    }});
  });
  await page.goto('/');
  const editor=page.getByLabel('문서 편집 영역',{exact:true});
  await page.locator('input[accept^=".wordstudio"]').setInputFiles({name:'sample.docx',mimeType:'application/octet-stream',buffer:await fixture()});
  await expect(editor).toContainText('Cell sample');
  const notice = page.locator('button.font-notice');
  await expect(notice).toBeVisible();
  const title = await notice.getAttribute('title');
  for (const name of absent) expect(title).toContain(name);
  await notice.click();
  const dialog=page.getByRole('dialog',{name:'누락 글꼴 확인 및 치환'});
  await expect(dialog).toBeVisible();
  await dialog.getByLabel('공통 대체 글꼴').fill('fake src url(https://invalid.invalid/p.woff)');
  await dialog.getByText('모두 지정').click();
  await dialog.getByText('일괄 치환').click();
  await expect(dialog.getByRole('alert')).toContainText('사용할 수 없습니다');
  await dialog.getByLabel('공통 대체 글꼴').fill('Noto Sans KR');
  await dialog.getByText('모두 지정').click();
  await dialog.getByText('미세 조정').click();
  await dialog.getByLabel('글자 폭 (%)').fill('-4');
  await dialog.getByLabel('줄 간격 (%)').fill('3');
  await dialog.getByText('일괄 치환').click();
  await expect(dialog).toBeHidden();
  await expect(notice).toHaveCount(0);
  const savedXml = async () => {
    await page.evaluate(()=>delete (window as any).fontBytes);
    await page.keyboard.press('Control+s');
    await expect.poll(()=>page.evaluate(()=>!!(window as any).fontBytes)).toBe(true);
    const zip = await JSZip.loadAsync(Buffer.from(await page.evaluate(()=>(window as any).fontBytes)));
    return Promise.all(['word/document.xml','word/header1.xml'].map(path=>zip.file(path)!.async('string')));
  };
  const changed = await savedXml();
  for (const name of absent) expect(changed.join('')).not.toContain(name);
  for (const xml of changed) expect(xml).toContain('Noto Sans KR');
  expect(changed[0]).toMatch(/<w:spacing w:val="-?\d+"/);
  await editor.focus();
  await page.keyboard.press('ControlOrMeta+z');
  await expect(notice).toBeVisible();
  const before = await savedXml();
  for (const name of absent) expect(before.join('')).toContain(name);
  expect(remote).toEqual([]);
});

test('a single font pass retains exact leading, authored scale, inactive names and section boundaries', async ({page})=>{
  await page.goto('/');
  const result=await page.evaluate(async () => {
    const {editorExtensions,parseDocumentHtml}=await import('/src/extensions.ts');
    const {Editor} = await import('/node_modules/.vite/deps/@tiptap_react.js');
    const {replaceDocumentFonts,auditDocumentFonts}=await import('/src/document-fonts.ts');
    const assigned = {size:'A4',orientation:'portrait',header:'',footer:'',margin:20,pageNumbers:false};
    const page2 = {...assigned,evenFooterHtml:'<p style="font-family:MissingStory">Second</p>'};
    const html='<p style="line-height:23px;font-family:MissingBase"><span style="font-family:MissingTest;--word-character-scale:89;letter-spacing:1pt;">Scale1</span>After</p>' +
      '<div data-section-page="' + JSON.stringify(page2).replaceAll('"','&quot;') + '"></div>' +
      '<p style="line-height:1.5"><span style="font-family:MissingTest">Next page 1234</span><span style="font-family:KeepTest;">Keep</span></p>';
    const editor=new Editor({extensions:editorExtensions, content:parseDocumentHtml(html)});
    const pairs = new Map(['MissingBase','MissingStory','MissingTest'].map(k=>[k,'Noto Serif KR']));
    const source = await auditDocumentFonts(editor.state.doc,assigned);
    const fit = {measure:true,width:4,leading:0};
    const result = replaceDocumentFonts(editor,assigned,pairs,fit);
    editor.view.dispatch(result.tr);
    const once = editor.getJSON();
    const second = replaceDocumentFonts(editor,assigned,pairs,fit);
    editor.destroy();
    return {once, names:source.missing.map((f:any)=>f.name), again:second.tr.docChanged, runs:result.runs};
  });
  expect(result.names).toEqual(expect.arrayContaining(['MissingBase','MissingStory','MissingTest','KeepTest']));
  const blocks=result.once.content;
  expect(blocks[0].attrs.lineSpacing).toBe('23px');
  expect(blocks[0].content[0].marks[0].attrs).toMatchObject({characterScale:89,letterSpacing:'1pt',fontFamily:'Noto Serif KR'});
  expect(blocks[1].attrs.page).toContain('Noto Serif KR');
  expect(JSON.stringify(blocks)).toContain('KeepTest');
  expect(JSON.stringify(blocks)).not.toContain('Missing');
  expect(result.again).toBe(false);
});

test('measured substitution reduces advance error on an authored line without changing characters',async({page})=>{
  await page.goto('/');
  const data=await page.evaluate(async()=>{
    const {editorExtensions,parseDocumentHtml}=await import('/src/extensions.ts');
    const {Editor} = await import('/node_modules/.vite/deps/@tiptap_react.js');
    const {replaceDocumentFonts}=await import('/src/document-fonts.ts');
    const sample='The quick brown fox jumps over the lazy dog. Testing 12345.';
    const source = await new FontFace('MissingSourceTest','url("/src/assets/fonts/texgyreadventor-regular.otf")').load();
    document.fonts.add(source);
    await document.fonts.load('16px "Noto Sans KR"',sample);
    const editor=new Editor({extensions:editorExtensions, content:parseDocumentHtml('<p><span style="font-family:MissingSourceTest;font-size:16px">'+sample+'</span></p>')});
    const probe = document.createElement('div');
    probe.style.cssText = 'position:absolute;white-space:pre;width:max-content;font-variant-ligatures:none;font-feature-settings:\"liga\" 0';
    document.body.append(probe);
    const measure = () => {
      probe.innerHTML=editor.getHTML();
      const span=probe.querySelector('span')!;
      return span.getBoundingClientRect().width;
    };
    try {
      const paper={size:'A4',orientation:'portrait',header:'',footer:'',margin:20,pageNumbers:false};
      const input=editor.getJSON(), original=measure(), values=[];
      for (const auto of [false,true]){
        editor.commands.setContent(input);
        const result=replaceDocumentFonts(editor,paper,new Map([['MissingSourceTest','Noto Sans KR']]),{measure:auto,width:0,leading:0});
        editor.view.dispatch(result.tr);
        values.push(measure());
      }
      return {original,unadjusted:values[0],adjusted:values[1],same:probe.textContent===sample};
    } finally { probe.remove(); editor.destroy(); document.fonts.delete(source); }
  });
  console.log('local width (px)',data);
  expect(data.same).toBeTruthy();
  expect(Math.abs(data.adjusted-data.original)).toBeLessThan(Math.abs(data.unadjusted-data.original));
  expect(Math.abs(data.adjusted-data.original)).toBeLessThan(2.5);
});
