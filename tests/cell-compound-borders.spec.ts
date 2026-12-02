import { expect, test } from '@playwright/test';
import { Document, Packer, Paragraph } from 'docx';
import JSZip from 'jszip';
import { hwpCompoundBorderAttributes } from '../src/hwp/cell-borders';

test('Hangul unequal double edges retain their order independently on each side', () => {
  expect(hwpCompoundBorderAttributes({
    borderTop: {type:10}, borderRight: {type:9}, borderBottom: {type:8}, borderLeft: {type:0},
  })).toBe(' data-word-compound-top="thinThickMediumGap" data-word-compound-right="thickThinMediumGap"');
});

test('both standard medium-gap border widths and an edited ordinary edge survive two DOCX saves', async ({page}) => {
  const ns = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
  const pkg = await JSZip.loadAsync(await Packer.toBuffer(new Document({sections:[{children:[new Paragraph('Table')]}]})));
  const borders = '<w:top w:val="thinThickMediumGap" w:sz="9" w:color="345678"/>' +
    '<w:right w:val="thickThinMediumGap" w:sz="12" w:color="AB1212"/>' +
    '<w:bottom w:val="double" w:sz="6" w:color="000000"/>';
  pkg.file('word/document.xml','<w:document xmlns:w="'+ns+'"><w:body><w:tbl><w:tblGrid><w:gridCol w:w="1800"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcBorders>'+borders+'</w:tcBorders></w:tcPr><w:p><w:r><w:t>Editable cell</w:t></w:r></w:p></w:tc></w:tr></w:tbl><w:sectPr/></w:body></w:document>');
  await page.goto('/');
  const scans = await page.evaluate(async ({bytes,ns}) => {
    const {importFile,exportDocx} = await import('/src/document-io.ts');
    const {parseDocumentHtml} = await import('/src/extensions.ts');
    const {unzipSync,strFromU8} = await import('/node_modules/fflate/esm/browser.js');
    let input = new Uint8Array(bytes); const scans = [];
    for (let stage=0;stage<3;stage++) {
      const opened = await importFile(new File([input],'test.docx'));
      const doc = {...opened.document,content:parseDocumentHtml(opened.html)};
      const cell = doc.content.content.find(n => n.type==='table').content[0].content[0];
      if (stage === 2) cell.attrs.borderTop = '1pt solid #112233';
      input = new Uint8Array(await (await exportDocx(doc)).arrayBuffer());
      const xml = new DOMParser().parseFromString(strFromU8(unzipSync(input)['word/document.xml']),'application/xml');
      const props = xml.getElementsByTagNameNS(ns,'tcBorders')[0];
      scans.push(['top','right','bottom'].map(side => {
        const e = props.getElementsByTagNameNS(ns,side)[0];
        return ['val','sz','color'].map(a => e.getAttributeNS(ns,a));
      }));
    }
    return scans;
  }, {bytes:[...await pkg.generateAsync({type:'uint8array'})],ns});
  const expected = [['thinThickMediumGap','9','345678'],['thickThinMediumGap','12','AB1212'],['double','6','000000']];
  expect(scans[0]).toEqual(expected);
  expect(scans[1]).toEqual(expected);
  expect(scans[2]).toEqual([['single','8','112233'],...expected.slice(1)]);
});
