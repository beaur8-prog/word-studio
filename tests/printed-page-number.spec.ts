import { expect, test } from '@playwright/test';
import { Document, Footer, Packer, PageNumber, Paragraph, SectionType, TextRun } from 'docx';
import JSZip from 'jszip';

test('a restarted decimal PAGE selects odd and even stories and survives two saves', async ({ page }) => {
  const story = (name: string) => new Footer({ children: [new Paragraph({
    children: [new TextRun(name), new TextRun({ children: [PageNumber.CURRENT, '/', PageNumber.TOTAL_PAGES] })],
  })] });
  const footers = { default: story('odd '), even: story('even ') };
  const original = await Packer.toBuffer(new Document({ evenAndOddHeaderAndFooters: true, sections: [
    { footers, children: [new Paragraph('Cover')] },
    { properties: { type: SectionType.NEXT_PAGE, page: { pageNumbers: { start: 7 } } }, footers,
      children: [new Paragraph('Chapter'), new Paragraph({ pageBreakBefore: true, text: 'Second page' })] },
    { properties: { type: SectionType.NEXT_PAGE }, footers, children: [new Paragraph('Final chapter')] },
  ] }));
  await page.goto('/');
  const input = page.locator('input[type=file]').first();
  let bytes = original;
  for (let stage = 0; stage < 3; stage++) {
    const name = 'numbered-section-' + stage;
    await input.setInputFiles({ name: name + '.docx', mimeType: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document', buffer: bytes });
    await expect(page.getByRole('textbox', { name: '문서 제목', exact: true })).toHaveValue(name);
    const printed = await page.evaluate(async data => {
      const { importFile, exportDocx } = await import('/src/document-io.ts');
      const { parseDocumentHtml, editorExtensions } = await import('/src/extensions.ts');
      const { generateHTML } = await import('/node_modules/@tiptap/core/dist/index.js');
      const { createPrintLayout } = await import('/src/print-layout.ts');
      const result = await importFile(new File([new Uint8Array(data)], 'folios.docx'));
      const model = { ...result.document, content: parseDocumentHtml(result.html!) };
      const layout = await createPrintLayout(generateHTML(model.content, editorExtensions), model.page);
      try {
        const footers = [...layout.element.querySelectorAll('.print-footer')].map(el => el.textContent?.trim());
        const saved = await exportDocx(model);
        return { footers, bytes: [...new Uint8Array(await saved.arrayBuffer())] };
      } finally { layout.dispose(); }
    }, [...bytes]);
    expect(printed.footers).toEqual(['odd 1/4', 'odd 7/4', 'even 8/4', 'odd 9/4']);
    await expect.poll(() => page.locator('.paper-footer .document-furniture').allTextContents())
      .toEqual(printed.footers);
    bytes = Buffer.from(printed.bytes);
    const xml = await (await JSZip.loadAsync(bytes)).file('word/document.xml')!.async('string');
    expect([...xml.matchAll(/<w:pgNumType\b[^>]*\bw:start="(\d+)"/g)].map(m => m[1])).toEqual(['7']);
  }
});

test('a HWP page-number control starts a section only at the matching authored page boundary', async () => {
  const { sourcePageNumberRestarts } = await import('../src/hwp/header-stories');
  const { parseHwpxSection } = await import('../src/hwp/layout-metadata');
  const xml = '<hs:sec><hp:p pageBreak="0"/><hp:p pageBreak="1"><hp:run><hp:ctrl><hp:newNum num="2" numType="PAGE"/></hp:ctrl></hp:run></hp:p></hs:sec>';
  const files = { 'Contents/section0.xml': new TextEncoder().encode(xml) };
  const metadata = { paragraphs: parseHwpxSection(xml, 0), warnings: [] };
  const controls = [{ list: 0, para: 1, ctrlId: 'nwno' }];
  let start = 2, ownerPage = 3;
  const reader = {
    getSectionCount: () => 1, getParagraphCount: () => 2, pageCount: () => 6,
    getPageOfPosition: (_section: number, para: number) => JSON.stringify({ ok: true, page: para ? ownerPage : 2 }),
    getPageInfo: (index: number) => JSON.stringify({ sectionIndex: 0, pageNumber: index === 3 ? start : index + 1 }),
    getParaPropertiesAt: () => JSON.stringify({ pageBreakBefore: false }),
  } as unknown as import('@rhwp/core').HwpDocument;
  const result = () => [...sourcePageNumberRestarts(reader, controls, files, metadata)];
  expect(result()).toEqual([['0:1', 2]]);
  start = 1;
  expect(result()).toEqual([]);
  start = 2; ownerPage = 2;
  expect(result()).toEqual([]);
  ownerPage = 3; metadata.paragraphs['0:1'].pageBreak = false;
  expect(result()).toEqual([]);
  expect(parseHwpxSection('<hs:sec><hp:p><hp:tbl><hp:p><hp:newNum num="1" numType="PAGE"/></hp:p></hp:tbl></hp:p></hs:sec>', 0)['0:0'].pageNumberStart).toBeUndefined();
});

test('a section restart preserves the explicit blank sheet before it', async ({ page }) => {
  await page.goto('/');
  const result = await page.evaluate(async () => {
    const { createPrintLayout } = await import('/src/print-layout.ts');
    const { defaultPage } = await import('/src/types.ts');
    const section = document.createElement('div');
    section.dataset.sectionPage = JSON.stringify({ ...defaultPage, pageNumberStart: 1, breakType: 'nextPage' });
    const doc = '<p>Cover</p><div data-page-break="true"></div><p></p>' + section.outerHTML + '<p>Chapter</p>';
    const layout = await createPrintLayout(doc, defaultPage);
    try {
      return [...layout.element.querySelectorAll<HTMLElement>('.print-page')].map(s => [
        s.querySelector('.print-content')?.textContent, s.querySelector('.print-automatic-number')?.textContent,
      ]);
    } finally { layout.dispose(); }
  });
  expect(result).toEqual([['Cover', '1'], ['', '2'], ['Chapter', '1']]);
});

test('an authored blank before a numbered next-page section remains a separate DOCX paragraph', async ({ page }) => {
  await page.goto('/');
  const create = async (blank: string, advance: boolean, restart: boolean) => page.evaluate(async options => {
    const { defaultPage } = await import('/src/types.ts');
    const { exportDocx } = await import('/src/document-io.ts');
    const paragraph = (text: string) => ({ type: 'paragraph', ...(text ? { content: [{ type: 'text', text }] } : {}) });
    const nextPage = { ...defaultPage, breakType: 'nextPage', ...(options.restart ? { pageNumberStart: 1 } : {}) };
    const content = { type: 'doc', content: [
      paragraph('Cover'), ...(options.advance ? [{ type: 'pageBreak' }] : []), paragraph(options.blank),
      { type: 'sectionBreak', attrs: { page: JSON.stringify(nextPage) } }, paragraph('Chapter'),
    ] };
    const file = await exportDocx({ format: 'word-studio', version: 1, page: defaultPage, title: 'Blank page',
      comments: [], updatedAt: new Date().toISOString(), content });
    return [...new Uint8Array(await file.arrayBuffer())];
  }, { blank, advance, restart });
  const xmlOf = async (bytes: number[]) => (await JSZip.loadAsync(new Uint8Array(bytes))).file('word/document.xml')!.async('string');
  let bytes = await create('', true, true);
  for (let stage = 0; stage < 2; stage++) {
    const xml = await xmlOf(bytes);
    const structure = await page.evaluate(raw => {
      const w = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
      const doc = new DOMParser().parseFromString(raw, 'application/xml');
      const section = doc.getElementsByTagNameNS(w, 'sectPr')[0].parentElement!.parentElement!;
      const blank = section.previousElementSibling!;
      return { carrier: section.getElementsByTagNameNS(w, 'pStyle')[0]?.getAttributeNS(w, 'val'),
        blankTag: blank.localName, blankText: blank.textContent,
        breakType: blank.previousElementSibling?.getElementsByTagNameNS(w, 'br')[0]?.getAttributeNS(w, 'type') };
    }, xml);
    expect(structure).toEqual({ carrier: 'WordStudioSectionBoundary', blankTag: 'p', blankText: '', breakType: 'page' });
    const result = await page.evaluate(async data => {
      const { importFile, exportDocx } = await import('/src/document-io.ts');
      const { parseDocumentHtml, editorExtensions } = await import('/src/extensions.ts');
      const { generateHTML } = await import('/node_modules/@tiptap/core/dist/index.js');
      const { createPrintLayout } = await import('/src/print-layout.ts');
      const imported = await importFile(new File([new Uint8Array(data)], 'authored-blank.docx'));
      const model = { ...imported.document, content: parseDocumentHtml(imported.html!) };
      const print = await createPrintLayout(generateHTML(model.content, editorExtensions), model.page);
      try {
        const texts = Array.from(print.element.querySelectorAll('.print-page .print-content'), item => item.textContent?.trim());
        return { texts, bytes: [...new Uint8Array(await (await exportDocx(model)).arrayBuffer())] };
      } finally { print.dispose(); }
    }, bytes);
    expect(result.texts).toEqual(['Cover', '', 'Chapter']);
    bytes = result.bytes;
  }
  for (const args of [['Edited',true,true],['',false,true],['',true,false]] as const) {
    expect(await xmlOf(await create(args[0], args[1], args[2]))).not.toContain('WordStudioSectionBoundary');
  }
});
