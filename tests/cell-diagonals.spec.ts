import { expect, test } from '@playwright/test';
import { Document, Packer, Paragraph } from 'docx';
import JSZip from 'jszip';
import { writeFile } from 'node:fs/promises';
import { hwpCellDiagonals } from '../src/hwp/cell-diagonals';

test('a Hangul stroke must paint the requested opposite corners of one complete cell', () => {
  const box = { cellIdx: 1, pageIndex: 0, x: 10, y: 30, w: 80, h: 20 };
  const src = { index: 1, diagonalLine: 1, diagonalSlash: 2, diagonalBackSlash: 0, diagonalColor: '#aabbcc' };
  let renders = 0;
  const reader = {renderPageSvg() { renders++; return '<svg><line x1="10" y1="50" x2="90" y2="30" stroke="#AABBCC" stroke-width="0.48"/></svg>'; }};
  const get = hwpCellDiagonals(reader as any, [box]);
  expect(get({...src, diagonalLine: 0})).toBe('');
  expect(renders).toBe(0);
  expect(get(src)).toBe(' data-cell-tr2bl="3 aabbcc"');
  expect(get({...src,diagonalSlash: 0,diagonalBackSlash: 2})).toBe('');
  expect(renders).toBe(1);
  expect(hwpCellDiagonals(reader as any, [{...box, w: 79}])(src)).toBe('');
  expect(hwpCellDiagonals(reader as any, [box, {...box, pageIndex: 1}])(src)).toBe('');
});

test('both standard DOCX diagonal borders remain editable through two saves', async ({page}, info) => {
  const ns = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
  const pkg = await JSZip.loadAsync(await Packer.toBuffer(new Document({sections:[{children:[new Paragraph('fixture')]}]})));
  const cell = (text: string, props: string) => '<w:tc><w:tcPr><w:tcW w:w="2100" w:type="dxa"/><w:tcBorders>' + props + '</w:tcBorders><w:shd w:fill="EEEECC"/></w:tcPr><w:p><w:r><w:t>' + text + '</w:t></w:r></w:p></w:tc>';
  const down='<w:tl2br w:val="single" w:sz="6" w:color="123456"/>';
  const up='<w:tr2bl w:val="single" w:sz="3" w:color="auto"/>';
  pkg.file('word/document.xml', '<w:document xmlns:w="'+ns+'"><w:body><w:tbl><w:tblPr><w:tblLayout w:type="fixed"/></w:tblPr><w:tblGrid><w:gridCol w:w="2100"/><w:gridCol w:w="2100"/></w:tblGrid><w:tr>'+cell('first',down+up)+cell('second','<w:tl2br w:val="nil"/>')+'</w:tr></w:tbl><w:sectPr/></w:body></w:document>');
  await page.goto('/');
  await page.getByRole('textbox',{name:'문서 편집 영역',exact:true}).waitFor();
  const files=await page.evaluate(async bytes=>{
    const {importFile, exportDocx}=await import('/src/document-io.ts');
    const {parseDocumentHtml,editorExtensions}=await import('/src/extensions.ts');
    const {generateHTML}=await import('/node_modules/@tiptap/core/dist/index.js');
    const {createPrintLayout}=await import('/src/print-layout.ts');
    const {wordLayoutOptions}=await import('/src/word-trailing-spaces.ts');
    const files=[];
    let input=new Uint8Array(bytes);
    for(let i=0;i<3;i++){
      const loaded=await importFile(new File([input],'grid.docx'));
      const doc={...loaded.document,content:parseDocumentHtml(loaded.html)};
      const layout=await createPrintLayout(generateHTML(doc.content,editorExtensions),doc.page,undefined,undefined,wordLayoutOptions(doc));
      try {
        const [first,second]=layout.element.querySelectorAll('.print-content td');
        const paint=getComputedStyle(first,'::before').backgroundImage;
        if(!paint.includes('rgb(18, 52, 86)')||!/(to right top|to top right)/.test(paint)||!/(to right bottom|to bottom right)/.test(paint)||
            getComputedStyle(first).backgroundColor!=='rgb(238, 238, 204)'||getComputedStyle(second,'::before').content!=='none')
          throw Error('Wrong physical cell decoration: '+paint);
      } finally {layout.dispose();}
      if(i===2)break;
      if(i===0){
        const table=doc.content.content.find(n=>n.type==='table');
        table.content[0].content[0].content[0].content[0].text='edited cell';
      }
      input=new Uint8Array(await (await exportDocx(doc)).arrayBuffer());
      files.push([...input]);
    }
    return files;
  },[...await pkg.generateAsync({type:'uint8array'})]);
  for(const [n,bytes] of files.entries()){
    const data=Buffer.from(bytes);
    await writeFile(info.outputPath('editable-diagonals-'+(n+1)+'.docx'),data);
    const file=await JSZip.loadAsync(data), xml=await file.file('word/document.xml')!.async('string');
    expect(xml.match(/<w:tl2br\b/g)).toHaveLength(1);
    expect(xml.match(/<w:tr2bl\b/g)).toHaveLength(1);
    expect(xml).toContain('edited cell');
    expect(xml).toContain('second');
  }
});

test('PDF print media anchors diagonal ink to its own cell on every printed page', async ({page}) => {
  await page.goto('/');
  await page.getByRole('textbox',{name:'문서 편집 영역',exact:true}).waitFor();
  await page.emulateMedia({media:'print'});
  const dimensions = await page.evaluate(() => {
    const host = document.createElement('div');
    host.className = 'print-layout preview';
    document.body.classList.add('studio-printing');
    document.body.append(host);
    try {
      host.innerHTML = ['td','th'].map(tag => `<div class="print-page"><div class="print-content tiptap" style="width:500px;height:650px">
        <table style="table-layout:fixed;width:200px"><tbody><tr><${tag} data-cell-tl2br="6 123456">Label</${tag}><td>Control</td></tr></tbody></table>
        </div></div>`).join('');
      return [...host.querySelectorAll('[data-cell-tl2br]')].map(cell => {
        const pseudo = getComputedStyle(cell, '::before');
        return { widthError: Math.abs(parseFloat(pseudo.width)-cell.clientWidth),
          heightError: Math.abs(parseFloat(pseudo.height)-cell.clientHeight),
          control: getComputedStyle(cell.nextElementSibling!).position };
      });
    } finally { host.remove(); document.body.classList.remove('studio-printing'); }
  });
  expect(dimensions).toHaveLength(2);
  for(const cell of dimensions) {
    expect(cell.widthError).toBeLessThanOrEqual(1);
    expect(cell.heightError).toBeLessThanOrEqual(1);
    expect(cell.control).toBe('static');
  }
});
