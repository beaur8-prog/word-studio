import { test, expect } from '@playwright/test';
import JSZip from 'jszip';

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
async function fixture() {
  const zip = new JSZip();
  zip.file('[Content_Types].xml', '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/><Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/></Types>');
  zip.file('_rels/.rels', '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="doc" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>');
  zip.file('word/_rels/document.xml.rels', '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="styles" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>');
  const shade = (fill: string) => `<w:shd w:val="clear" w:fill="${fill}"/>`;
  const area = (type: string, fill: string, run = '') => `<w:tblStylePr w:type="${type}">${run}
    <w:tcPr>${shade(fill)}</w:tcPr></w:tblStylePr>`;
  zip.file('word/styles.xml', `<w:styles xmlns:w="${W}">
    <w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>
    <w:style w:type="table" w:styleId="Base"><w:name w:val="Base"/>
      <w:tcPr>${shade('FFEEDD')}</w:tcPr>
      ${area('firstRow', '112233', '<w:rPr><w:b/><w:color w:val="FFFFFF"/></w:rPr>')}
      ${area('lastRow', '332211')}${area('firstCol', '887766')}${area('nwCell', '554433')}
      ${area('band1Horz', 'AABBCC')}${area('band2Horz', 'BBCCDD')}${area('band1Vert', '123456')}
    </w:style>
    <w:style w:type="table" w:styleId="Derived"><w:name w:val="Derived"/><w:basedOn w:val="Base"/>
      ${area('firstRow', '224466')}${area('lastCol', '663344')}
    </w:style>
  </w:styles>`);
  const cell = (text: string, properties = '', run = '', inner = '') =>
    `<w:tc><w:tcPr>${properties}</w:tcPr><w:p><w:r>${run}<w:t>${text}</w:t></w:r></w:p>${inner}</w:tc>`;
  const row = (...cells: string[]) => '<w:tr>' + cells.join('') + '</w:tr>';
  const table = (look: string, content: string, cols = 2) => `<w:tbl>
    <w:tblPr>${look ? '<w:tblStyle w:val="Derived"/>' : ''}<w:tblW w:w="0" w:type="auto"/>
      <w:tblLayout w:type="fixed"/>${look ? '<w:tblLook ' + look + '/>' : ''}</w:tblPr>
    <w:tblGrid>${'<w:gridCol w:w="1800"/>'.repeat(cols)}</w:tblGrid>${content}</w:tbl>`;
  const nested = table('', row(cell('Nested')), 1);
  const body = table('w:val="0660"', row(cell('Header'), cell('Override', shade('auto'),
    '<w:rPr><w:b w:val="0"/><w:color w:val="FF0000"/></w:rPr>')) +
    row(cell('Body', '', '', nested + '<w:p/>'), cell('Local', shade('EEDDAA'))) +
    row(cell('Total', '<w:gridSpan w:val="2"/>'))) +
    '<w:p/>' + table('w:val="0600" w:firstRow="1" w:firstColumn="1" w:lastColumn="1" w:noHBand="0" w:noVBand="0"',
      row(cell('Corner'), cell('Row wins'), cell('Right header')) +
      row(cell('First'), cell('Column band'), cell('Last')) +
      row(cell('Wide', '<w:gridSpan w:val="2"/>'), cell('Right edge')), 3) +
    '<w:p/>' + table('w:val="0420" w:firstRow="0"', row(cell('Odd'), cell('Odd two')) +
      row(cell('Even'), cell('Even two')));
  zip.file('word/document.xml', `<w:document xmlns:w="${W}"><w:body>${body}<w:sectPr/></w:body></w:document>`);
  return zip.generateAsync({ type: 'nodebuffer' });
}

test('Word conditional cell styles and direct overrides agree on screen, in print and after two saves', async ({ page }) => {
  await page.goto('/');
  const input = await fixture();
  await page.locator('input[type=file]').first().setInputFiles({ name: 'cell-styles.docx', buffer: input,
    mimeType: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document' });
  const editor = page.getByRole('textbox', { name: '문서 편집 영역', exact: true });
  const header = editor.locator('td,th').filter({ hasText: /^Header$/ }).first();
  await expect(header).toHaveCSS('background-color', 'rgb(34, 68, 102)');
  await expect(header.locator('strong')).toContainText('Header');
  const result = await page.evaluate(async bytes => {
    const { importFile, exportDocx } = await import('/src/document-io.ts');
    const { parseDocumentHtml, editorExtensions } = await import('/src/extensions.ts');
    const { generateHTML } = await import('/node_modules/.vite/deps/@tiptap_react.js');
    const { createPrintLayout } = await import('/src/print-layout.ts');
    let file = new File([new Uint8Array(bytes)], 'cell-styles.docx');
    const states = [];
    for (let stage = 0; stage < 3; stage++) {
      const loaded = await importFile(file);
      const doc = { ...loaded.document, content: parseDocumentHtml(loaded.html!) };
      const html = generateHTML(doc.content, editorExtensions);
      const layout = await createPrintLayout(html, doc.page);
      try {
        const cells = [...layout.element.querySelectorAll('td,th')].map(td => {
          const p = td.querySelector('p')!;
          const run = p.querySelector('span') ?? p;
          return [p.textContent, { fill: getComputedStyle(td).backgroundColor, color: getComputedStyle(run).color,
            bold: !!p.querySelector('strong') || Number(getComputedStyle(run).fontWeight) >= 600 }];
        });
        states.push({ pages: layout.pages, cells: Object.fromEntries(cells) });
      } finally { layout.dispose(); }
      if (stage < 2) file = new File([await exportDocx(doc)], 'saved.docx');
    }
    return states;
  }, [...input]);
  for (const [index, { cells, pages }] of result.entries()) {
    expect(pages).toBe(1);
    const fills = {
      Header: '224466', Body: 'FFEEDD', Local: 'EEDDAA', Total: '332211',
      Corner: '554433', 'Row wins': '224466', 'Right header': '224466', First: '887766',
      'Column band': '123456', Last: '663344', Wide: '887766', 'Right edge': '663344',
      Odd: 'AABBCC', Even: 'BBCCDD',
    };
    for (const [label, value] of Object.entries(fills)) {
      const rgb = value.match(/../g)!.map(c => parseInt(c, 16)).join(', ');
      expect(cells[label].fill, label + ' save ' + index).toBe('rgb(' + rgb + ')');
    }
    expect(cells.Header).toMatchObject({ color: 'rgb(255, 255, 255)', bold: true });
    expect(cells.Override).toEqual({ fill: 'rgba(0, 0, 0, 0)', color: 'rgb(255, 0, 0)', bold: false });
    expect(cells.Nested).toMatchObject({ fill: 'rgba(0, 0, 0, 0)', bold: false });
  }
});
