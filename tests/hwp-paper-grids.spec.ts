import { expect, test } from '@playwright/test';

test('a single form grid keeps its printed offset, authored cells and an edit across both native saves', async ({
  page,
}) => {
  await page.goto('/');
  const reports = await page.evaluate(async () => {
    const { parseDocumentHtml, editorExtensions } = await import('/src/extensions.ts');
    const { generateHTML } = await import('/node_modules/.vite/deps/@tiptap_react.js');
    const { defaultPage } = await import('/src/types.ts');
    const { exportDocx, importFile } = await import('/src/document-io.ts');
    const { exportEditableHwp, importEditableHwp } = await import('/src/hwp/editing.ts');
    const { HwpReaderSession } = await import('/src/hwp/reader.ts');
    const { default: init, HwpDocument } = await import('/node_modules/@rhwp/core/rhwp.js');
    await init({ module_or_path: new URL('/node_modules/@rhwp/core/rhwp_bg.wasm', location.origin) });
    const word = async (input: any) => {
      const blob = await exportDocx(input);
      const result = await importFile(new File([blob], 'form.docx'));
      return result.html ? { ...result.document, content: parseDocumentHtml(result.html) } : result.document;
    };
    const grid =
      '<table data-table-anchor="{&quot;x&quot;:96,&quot;y&quot;:180,&quot;bottom&quot;:0}"><tbody>' +
      ['First', 'Second', 'Last']
        .map(
          (label, i) =>
            '<tr style="height:47px"><td colwidth="300"><p>' +
            label +
            '</p></td><td colwidth="300"><p>Value ' +
            i +
            '</p></td></tr>',
        )
        .join('') +
      '</tbody></table>';
    const input = await word({
      format: 'word-studio',
      version: 1,
      title: 'Form',
      updatedAt: new Date().toISOString(),
      page: defaultPage,
      comments: [],
      content: parseDocumentHtml(grid),
    });
    const results = [];
    for (const format of ['hwpx', 'hwp']) {
      let doc = input;
      for (const pass of [1, 2]) {
        if (pass === 2)
          doc = {
            ...doc,
            content: parseDocumentHtml(generateHTML(doc.content, editorExtensions).replace('Value 2', 'Changed')),
          };
        const { blob } = await exportEditableHwp(doc, format);
        const native = new HwpDocument(new Uint8Array(await blob.arrayBuffer()));
        const reader = new HwpReaderSession();
        try {
          const tables = JSON.parse(native.getPageControlLayout(0)).controls.filter((c) => c.type === 'table');
          const info = await reader.open(new File([blob], 'form.' + format));
          doc = await word(importEditableHwp(await reader.editable(), 'form.' + format));
          const root = document.createElement('div');
          root.innerHTML = generateHTML(doc.content, editorExtensions);
          results.push({
            pass,
            pages: info.count,
            boxes: tables.map((t) => [t.x, t.y, t.rowCount, t.colCount]),
            cells: Array.from(root.querySelectorAll('td'), (c) => c.textContent),
            anchor: JSON.parse(root.querySelector('table')?.dataset.tableAnchor || 'null'),
          });
        } finally {
          reader.close();
          native.free();
        }
      }
    }
    return results;
  });
  for (const result of reports) {
    expect(result.pages).toBe(1);
    expect(result.boxes).toEqual([[96, 180, 3, 2]]);
    expect(result.anchor).toMatchObject({ x: 96, y: 180 });
    expect(result.cells).toEqual([
      'First',
      'Value 0',
      'Second',
      'Value 1',
      'Last',
      result.pass === 1 ? 'Value 2' : 'Changed',
    ]);
  }
});

for (const cover of [false, true])
  test(
    'page-relative running tables with a live field in two columns' +
      (cover ? ', title page and opposite headings' : ''),
    async ({ page }) => {
      await page.goto('/');
      const results = await page.evaluate(async (cover) => {
        const { parseDocumentHtml } = await import('/src/extensions.ts');
        const { defaultPage } = await import('/src/types.ts');
        const { exportDocx, importFile } = await import('/src/document-io.ts');
        const { exportEditableHwp, importEditableHwp } = await import('/src/hwp/editing.ts');
        const { HwpReaderSession } = await import('/src/hwp/reader.ts');
        const { default: init, HwpDocument } = await import('/node_modules/@rhwp/core/rhwp.js');
        await init({ module_or_path: new URL('/node_modules/@rhwp/core/rhwp_bg.wasm', location.origin) });
        const word = async (input: any) => {
          const result = await importFile(new File([await exportDocx(input)], 'labels.docx'));
          return result.html ? { ...result.document, content: parseDocumentHtml(result.html) } : result.document;
        };
        const headerHtml =
          '<table data-table-anchor="{&quot;x&quot;:96,&quot;y&quot;:40,&quot;bottom&quot;:0}"><tbody>' +
          '<tr style="height:32px"><td colwidth="300"><p>Index</p></td>' +
          '<td colwidth="300"><p><span data-page-number="PAGE">1</span></p></td></tr></tbody></table>';
        const footer =
          '<table><tbody><tr><td colwidth="70"><p><span data-page-number="NUMPAGES">1</span></p></td></tr></tbody></table>';
        const stories = cover
          ? {
              differentOddEven: true,
              differentFirstPage: true,
              firstHeader: '',
              firstHeaderHtml: '',
              evenHeaderHtml: headerHtml.replace('Index', 'Left'),
              footerHtml: footer,
              firstFooterHtml: footer,
              evenFooterHtml: footer,
            }
          : {};
        const source = await word({
          format: 'word-studio',
          version: 1,
          title: 'Labels',
          updatedAt: new Date().toISOString(),
          comments: [],
          page: {
            ...defaultPage,
            headerHtml,
            headerDistance: (40 * 25.4) / 96,
            columns: { count: 2, space: 24 },
            ...stories,
          },
          content: parseDocumentHtml(
            '<p>Opening</p><div data-page-break="true"></div><p>Closing</p>' +
              (cover ? '<div data-page-break="true"></div><p>End</p>' : ''),
          ),
        });
        const results = [];
        for (const format of ['hwpx', 'hwp']) {
          let doc = source;
          for (const pass of [1, 2]) {
            if (pass === 2)
              doc = { ...doc, page: { ...doc.page, headerHtml: doc.page.headerHtml.replace('Index', 'Revised') } };
            const { blob } = await exportEditableHwp(doc, format);
            const native = new HwpDocument(new Uint8Array(await blob.arrayBuffer()));
            const reader = new HwpReaderSession();
            try {
              const info = await reader.open(new File([blob], 'labels.' + format));
              const boxes = Array.from({ length: info.count }, (_, i) =>
                JSON.parse(native.getPageControlLayout(i))
                  .controls.filter((c) => c.type === 'table' && !c.headerFooter)
                  .map((c) => [c.x, c.y, c.w]),
              );
              doc = await word(importEditableHwp(await reader.editable(), 'labels.' + format));
              const root = document.createElement('div');
              root.innerHTML = doc.page.headerHtml || '';
              const foot = document.createElement('div');
              foot.innerHTML = doc.page.firstFooterHtml || '';
              results.push({
                format,
                pass,
                boxes,
                first: doc.page.differentFirstPage,
                even: doc.page.evenHeaderHtml,
                footer: foot.textContent,
                fields: root.querySelectorAll('[data-page-number="PAGE"]').length,
                cells: Array.from(root.querySelectorAll('td'), (c) => c.textContent?.trim()),
                anchor: JSON.parse(root.querySelector('table')?.dataset.tableAnchor || 'null'),
              });
            } finally {
              reader.close();
              native.free();
            }
          }
        }
        return results;
      }, cover);
      for (const result of results) {
        expect(result.boxes, result.format + ' pass ' + result.pass).toEqual([
          ...(cover ? [[]] : []),
          [[96, 40, 600]],
          [[96, 40, 600]],
        ]);
        if (cover) {
          expect(result.first).toBe(true);
          expect(result.even).toContain('Left');
          expect(result.footer).toBe('1');
        }
        expect(result.anchor).toMatchObject({ x: 96, y: 40 });
        expect(result.cells).toEqual([result.pass === 1 ? 'Index' : 'Revised', '1']);
        expect(result.fields).toBe(1);
      }
    },
  );
