import { test, expect } from '@playwright/test';

for (const format of ['hwpx', 'hwp'] as const) {
  test(`${format}: asymmetric grids, merged cells and quoted fonts in odd/even stories survive two Word round trips`, async ({
    page,
  }) => {
    await page.goto('/');
    const states = await page.evaluate(async (format) => {
      const { exportDocx, importFile } = await import('/src/document-io.ts');
      const { exportEditableHwp, importEditableHwp } = await import('/src/hwp/editing.ts');
      const { HwpReaderSession } = await import('/src/hwp/reader.ts');
      const { parseDocumentHtml } = await import('/src/extensions.ts');
      const story = `<table data-word-table-layout="fixed" data-hwp-inline-table-top="35" data-hwp-inline-table-bottom="62" style="width:420px"><tbody>
<tr style="height:35px"><td colwidth="246" style="padding:0"><p style="font-size:10pt;line-height:15px;margin:0"><span style="font-family:&quot;맑은 고딕&quot;;font-size:10pt;">업무 매뉴얼</span></p></td><td colwidth="71" style="padding:0"><p>2</p></td><td colwidth="103" style="padding:0"><p>3</p></td></tr>
<tr style="height:30px"><td colspan="2" colwidth="246,71" style="padding:0"><p>가나</p></td><td colwidth="103" style="padding:0"><p>4</p></td></tr></tbody></table>`;
      const inspect = (value: string) => {
        const root = document.createElement('div');
        root.innerHTML = value;
        const table = root.querySelector('table')!;
        return {
          breaks: [...table.querySelectorAll('td')].map((td) => td.querySelectorAll('br').length),
          widths: Array.from(table.querySelectorAll('td'), (cell) => cell.getAttribute('colwidth')),
          heights: Array.from(table.rows, (tr) => parseFloat(tr.style.height)),
          insets: [table.dataset.hwpInlineTableTop, table.dataset.hwpInlineTableBottom],
          font: table.rows[0].cells[0].innerHTML.includes('맑은 고딕'),
          name: table.rows[0].cells[0].textContent?.trim(),
        };
      };
      let doc: any = {
        format: 'word-studio',
        version: 1,
        id: crypto.randomUUID(),
        title: '행정',
        comments: [],
        updatedAt: new Date().toISOString(),
        page: {
          size: 'A4',
          orientation: 'portrait',
          margin: 35,
          headerDistance: 6,
          footerDistance: 6,
          header: '',
          footer: '',
          pageNumbers: false,
          differentOddEven: true,
          headerHtml: story,
          evenFooterHtml: story.replace('업무 매뉴얼', '행정 매뉴얼'),
        },
        content: parseDocumentHtml('<p>첫 쪽</p><div data-page-break="true"></div><p>둘째 쪽</p>'),
      };
      const result = [];
      for (let n = 0; n < 2; n++) {
        const word = await importFile(new File([await exportDocx(doc)], 'test.docx'));
        doc = word.html ? { ...word.document, content: parseDocumentHtml(word.html) } : word.document;
        const saved = await exportEditableHwp(doc, format);
        const reader = new HwpReaderSession();
        try {
          const info = await reader.open(new File([saved.blob], 'test.' + format));
          doc = importEditableHwp(await reader.editable(), 'test.' + format);
          result.push({
            pages: info.count,
            header: inspect(doc.page.headerHtml),
            footer: inspect(doc.page.evenFooterHtml),
          });
        } finally {
          reader.close();
        }
      }
      return result;
    }, format);
    const grid = {
      breaks: [0, 0, 0, 0, 0],
      widths: ['246', '71', '103', '246,71', '103'],
      heights: [35, 30],
      insets: ['35', '62'],
      font: true,
    };
    for (const state of states)
      expect(state).toEqual({
        pages: 2,
        header: { ...grid, name: '업무 매뉴얼' },
        footer: { ...grid, name: '행정 매뉴얼' },
      });
  });
}

test('native clipboard indentation stays outside runs and intentional breaks on both sides of a section', async ({
  page,
}) => {
  await page.goto('/');
  const result = await page.evaluate(async () => {
    const { importEditableHwp } = await import('/src/hwp/editing.ts');
    const page = { size: 'A4', orientation: 'portrait', margin: 25, header: '', footer: '', pageNumbers: false };
    const story = '<p>\r\n <span>A </span>\n<span> B<br> C</span>\n</p>';
    const marker = document.createElement('div');
    marker.dataset.sectionPage = JSON.stringify({ ...page, breakType: 'nextPage', footerHtml: story });
    const doc = importEditableHwp(
      {
        page: { ...page, firstHeaderHtml: story, differentFirstPage: true },
        html: '<p>One</p>' + marker.outerHTML + '<p>Two</p>',
        warnings: [],
      },
      'stories.hwpx',
    );
    const second = doc.content.content!.find((node) => node.type === 'sectionBreak')!;
    return [doc.page.firstHeaderHtml, JSON.parse(second.attrs!.page).footerHtml];
  });
  expect(result).toEqual(Array(2).fill('<p><span>A </span><span> B<br> C</span></p>'));
});
