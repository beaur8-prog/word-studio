import { expect, test, type Locator } from '@playwright/test';

async function lineEvidence(root: Locator) {
  return root.evaluate(async root => {
    const { paintedLineCount } = await import('/src/cell-character-scale.ts');
    return [...root.querySelectorAll<HTMLElement>('td > p')].map(p => ({
      text: p.textContent, lines: paintedLineCount(p), transform: p.style.transform || '',
      fold: getComputedStyle(p).whiteSpace === 'normal',
    }));
  });
}

test('compressed labels in an HWP grid retain their own line, inset, and literal decimal pad on a second save', async ({ page }, info) => {
  await page.goto('/');
  const input = page.locator('input[type=file]').first();
  const bytes = await page.evaluate(async () => {
    const { hwpWrapFingerprint } = await import('/src/hwp-text-advances.ts');
    const { parseDocumentHtml } = await import('/src/extensions.ts');
    const { exportDocx } = await import('/src/document-io.ts');
    const label = '분기·시범근로자', words = '현금자산 처분 및 퇴직(연)금';
    const source = (text:string, ends:number[], outer:number, width:number) => 'data-hwp-source-wrap="' +
      JSON.stringify({fingerprint:hwpWrapFingerprint(text),ends,cellWidth:{outer,text:width}}).replaceAll('"','&quot;') + '"';
    const style = 'text-align:center;font-family:한양중고딕;font-size:10.5pt;line-height:14pt;word-break:keep-all';
    const scaled = (v:string,spacing:string) => '<span style="font-family:한양중고딕;font-size:10.5pt;--word-character-scale:90;letter-spacing:' + spacing + '">' + v + '</span>';
    const parts = scaled('분기','-0.1pt') + '<span style="font-family:휴먼명조;font-size:13pt">·</span>' + scaled('시범근로자','-0.1pt');
    const html = '<table data-word-table-layout="fixed"><tr><td colwidth="107" style="padding:2px 6.8px">' +
      '<p data-exact-line-height="true" ' + source(label,[8],107,93.4) + ' style="' + style + '">' + parts + '</p></td>' +
      '<td colwidth="84" style="padding:1px 1.1333px">' +
      '<p data-hwp-source-spaces="true" data-exact-line-height="true" ' + source(words,[6,13],84,74.74) + ' style="' + style + ';margin:0 2.7333px">' +
      scaled(words,'-0.6pt') + '</p><p>다음</p></td>' +
      '<td colwidth="37" style="padding:2px 3.8px"><p data-hwp-cell-line="1 Percent 14 22.4 14 14" ' +
      'style="line-height:14px;font-size:14px;text-align:right">' + scaled('13.5 ','0') + '</p></td></tr></table>';
    const blob = await exportDocx({format:'word-studio',version:1,title:'시험',comments:[],updatedAt:new Date().toISOString(),
      page:{size:'A4',orientation:'portrait',margin:20,header:'',footer:'',pageNumbers:false},content:parseDocumentHtml(html)});
    return [...new Uint8Array(await blob.arrayBuffer())];
  });
  const editor = page.getByRole('textbox', {name:'문서 편집 영역'});
  await input.setInputFiles({name:'measured.docx',mimeType:'application/vnd.openxmlformats-officedocument.wordprocessingml.document',buffer:Buffer.from(bytes)});
  const expected = [
    expect.objectContaining({text:'분기·시범근로자',lines:1,transform:'scaleX(0.9)'}),
    expect.objectContaining({text:'현금자산 처분 및 퇴직(연)금',lines:2,transform:'scaleX(0.9)'}),
    expect.objectContaining({text:'다음',lines:1,transform:''}),
    expect.objectContaining({text:'13.5 ',lines:1,fold:true}),
  ];
  for (let save = 0; save <= 2; save++) {
    await expect.poll(() => lineEvidence(editor)).toEqual(expected);
    if (!save) {
      const label = editor.locator('td > p').first();
      await label.click();
      await page.keyboard.insertText('추가');
      await expect.poll(() => label.evaluate(p => p.style.transform)).toBe('');
      await page.keyboard.press('ControlOrMeta+z');
      await expect.poll(() => lineEvidence(editor)).toEqual(expected);
    }
    if (save === 2) break;
    const download = page.waitForEvent('download');
    await page.keyboard.press('ControlOrMeta+s');
    const title = 'labels-' + (save + 1), file = info.outputPath(title + '.docx');
    await (await download).saveAs(file);
    await input.setInputFiles(file);
    await expect(page.getByRole('textbox',{name:'문서 제목'})).toHaveValue(title);
  }
  await page.getByRole('button',{name:'파일',exact:true}).click();
  await page.locator('.backstage-nav button').filter({hasText:'인쇄 미리보기'}).click();
  await expect.poll(() => lineEvidence(page.locator('.print-page .print-content').first())).toEqual(expected);
});
