import { test, expect } from '@playwright/test';
import { strFromU8, unzipSync } from 'fflate';
import { readFile } from 'node:fs/promises';
import { createRequire } from 'node:module';
import path from 'node:path';
import { pathToFileURL } from 'node:url';

for (const format of ['hwp', 'hwpx'] as const) test(`${format}: edited section paper, margins and plain furniture survive two saves`, async ({ page }) => {
  await page.goto('/');
  const states = await page.evaluate(async format => {
    const { exportEditableHwp, importEditableHwp } = await import('/src/hwp/editing.ts');
    const { HwpReaderSession } = await import('/src/hwp/reader.ts');
    const { parseDocumentHtml, editorExtensions } = await import('/src/extensions.ts');
    const { generateHTML } = await import('/node_modules/.vite/deps/@tiptap_react.js');
    const { createPrintLayout } = await import('/src/print-layout.ts');
    const initial = { size: 'A4', orientation: 'portrait', margin: 20, header: 'FIRST HEADER', footer: 'FIRST FOOTER', pageNumbers: false };
    const second = { ...initial, size: 'Letter', orientation: 'landscape', margins: { top: 25, right: 15, bottom: 23, left: 17 }, header: 'SECOND HEADER', footer: 'SECOND FOOTER' };
    const third = { ...initial, size: 'Custom', width: 180, height: 240, margin: 18, header: '', footer: '' };
    const section = settings => `<div data-section-page="${JSON.stringify(settings).replaceAll('"', '&quot;')}"></div>`;
    let doc: any = { format: 'word-studio', version: 1, id: crypto.randomUUID(), title: 'Sections', comments: [], updatedAt: new Date().toISOString(), page: initial,
      content: parseDocumentHtml('<p>FIRST BODY</p>' + section(second) + '<p>SECOND BODY</p><div data-page-break="true"></div><p>SECOND NEXT PAGE</p>' + section(third) + '<p>THIRD BODY</p>') };
    const states = [];
    for (let round = 0; round < 3; round++) {
      const html = generateHTML(doc.content, editorExtensions), layout = await createPrintLayout(html, doc.page);
      try { states.push({ pages: [...layout.element.querySelectorAll<HTMLElement>('.print-page')].map(sheet => ({ width: parseFloat(sheet.style.width) * 25.4 / 96, height: parseFloat(sheet.style.height) * 25.4 / 96, body: sheet.querySelector('.print-content')!.textContent, header: sheet.querySelector('.print-header')!.textContent, footer: sheet.querySelector('.print-footer')!.textContent, left: parseFloat((sheet.querySelector('.print-content') as HTMLElement).style.left) * 25.4 / 96 })) }); }
      finally { layout.dispose(); }
      if (round === 2) break;
      const out = await exportEditableHwp(doc, format), session = new HwpReaderSession();
      if (out.warnings.some(w => /첫 용지 설정으로 통합|내용 손실/.test(w))) throw Error(out.warnings.join('\n'));
      try { await session.open(new File([out.blob], 'sections.' + format)); doc = importEditableHwp(await session.editable(), 'sections.' + format); }
      finally { session.close(); }
    }
    return states;
  }, format);
  for (const state of states) {
    expect(state.pages.map(p => p.body)).toEqual(['FIRST BODY', 'SECOND BODY', 'SECOND NEXT PAGE', 'THIRD BODY']);
    expect(state.pages.map(p => p.header)).toEqual(['FIRST HEADER', 'SECOND HEADER', 'SECOND HEADER', '']);
    expect(state.pages.map(p => p.footer)).toEqual(['FIRST FOOTER', 'SECOND FOOTER', 'SECOND FOOTER', '']);
    for (const [index, [width, height, left]] of [[210, 297, 20], [279.4, 215.9, 17], [279.4, 215.9, 17], [180, 240, 18]].entries()) {
      expect(Math.abs(state.pages[index].width - width)).toBeLessThan(.02);
      expect(Math.abs(state.pages[index].height - height)).toBeLessThan(.02);
      expect(Math.abs(state.pages[index].left - left)).toBeLessThan(.02);
    }
  }
});

for (const format of ['hwp', 'hwpx'] as const) test(`${format}: retains the paper definition on a blank leading paragraph`, async ({ page }) => {
  await page.goto('/');
  const bytes = await page.evaluate(async format => {
    const { HwpReaderSession } = await import('/src/hwp/reader.ts');
    const { defaultPage } = await import('/src/types.ts');
    const first = { ...defaultPage, margin: 14, header: 'FIRST HEADER', pageNumbers: false };
    const second = { ...first, size: 'Letter', orientation: 'landscape', margin: 19, header: 'SECOND HEADER' };
    const boundary = JSON.stringify(second).replaceAll('"', '&quot;');
    const html = `<p>FIRST BODY</p><div data-section-page="${boundary}"></div><p></p><p>SECOND BODY</p>`;
    const session = new HwpReaderSession();
    try {
      const saved = await session.export(html, first, format);
      return [...saved.bytes];
    } finally { session.close(); }
  }, format);
  const require = createRequire(import.meta.url), core = path.dirname(require.resolve('@rhwp/core'));
  const { default: init, HwpDocument } = await import(pathToFileURL(path.join(core, 'rhwp.js')).href);
  await init({ module_or_path: await readFile(path.join(core, 'rhwp_bg.wasm')) });
  const doc = new HwpDocument(Uint8Array.from(bytes));
  try {
    expect(doc.getSectionCount()).toBe(2);
    expect(doc.pageCount()).toBe(2);
    expect(doc.getParagraphLength(1, 0)).toBe(0);
    expect(doc.getTextRange(1, 1, 0, 100)).toBe('SECOND BODY');
    expect(JSON.parse(doc.getPageDef(1))).toMatchObject({
      width: 61200, height: 79200, landscape: true,
      marginLeft: Math.round(19 * 7200 / 25.4), marginRight: Math.round(19 * 7200 / 25.4),
    });
    const section = strFromU8(unzipSync(doc.exportHwpx())['Contents/section1.xml']);
    expect(section.match(/<hp:secPr\b/g)).toHaveLength(1);
    expect(section.match(/<hp:p\b[^>]*>[\s\S]*?<\/hp:p>/)?.[0]).toContain('<hp:secPr');
  } finally { doc.free(); }
});

for (const format of ['hwp', 'hwpx'] as const) test(`${format}: a new section keeps an explicit two-column group after its full-width heading`, async ({ page }) => {
  await page.goto('/');
  const bytes = await page.evaluate(async format => {
    const { HwpReaderSession } = await import('/src/hwp/reader.ts');
    const { defaultPage } = await import('/src/types.ts');
    const first = { ...defaultPage, pageNumbers: false, columns: { count: 2, space: 18 } };
    const next = { ...first, columns: { count: 1, space: 0 } };
    const boundary = JSON.stringify(next).replaceAll('"', '&quot;');
    const html = '<p>COVER</p><div data-section-page="' + boundary + '"></div>' +
      '<p>FULL WIDTH</p><div data-column-count="2" data-column-space="24" data-column-balance="false">' +
      '<p>LEFT COLUMN</p><div data-column-break="true"></div><p>RIGHT COLUMN</p></div><p>WIDE TAIL</p>';
    const session = new HwpReaderSession();
    try { return [...(await session.export(html, first, format)).bytes]; }
    finally { session.close(); }
  }, format);
  const require = createRequire(import.meta.url), core = path.dirname(require.resolve('@rhwp/core'));
  const { default: init, HwpDocument } = await import(pathToFileURL(path.join(core, 'rhwp.js')).href);
  await init({ module_or_path: await readFile(path.join(core, 'rhwp_bg.wasm')) });
  const doc = new HwpDocument(Uint8Array.from(bytes));
  try {
    expect(doc.getSectionCount()).toBe(2);
    expect(doc.pageCount()).toBe(2);
    const { runs } = JSON.parse(doc.getPageTextLayout(1));
    expect(runs.map(run => run.text).join('')).toBe('FULL WIDTHLEFT COLUMNRIGHT COLUMNWIDE TAIL');
    const left = runs.find(run => run.text === 'LEFT COLUMN'), right = runs.find(run => run.text === 'RIGHT COLUMN');
    expect(right.x - left.x).toBeGreaterThan(200);
    expect(right.y).toBeCloseTo(left.y, 0);
    const section = strFromU8(unzipSync(doc.exportHwpx())['Contents/section1.xml']);
    expect([...section.matchAll(/<hp:colPr\b[^>]*\bcolCount="(\d+)"/g)].map(match => Number(match[1]))).toEqual([1, 2, 1]);
  } finally { doc.free(); }
});

test('HWP conversion uses the same section margins before preview, after preview and on DOCX reopen', async ({ page }) => {
  await page.goto('/');
  const stages = await page.evaluate(async () => {
    const { importEditableHwp, previewEditableHwp } = await import('/src/hwp/editing.ts');
    const { validateDocument, exportDocx, importFile } = await import('/src/document-io.ts');
    const { parseDocumentHtml } = await import('/src/extensions.ts');
    const { defaultPage } = await import('/src/types.ts');
    const cover = { ...defaultPage, margin: 30, pageNumbers: false };
    const body = { ...cover, margins: { top: 25, right: 18, bottom: 20, left: 18 } };
    const mark = (settings: object) => '<div data-section-page="' + JSON.stringify(settings).replaceAll('"', '&quot;') + '"></div>';
    const source = { html: '<p>표지</p>' + mark(body) + '<p>본문</p>' +
      mark({ ...body, breakType: 'continuous' }) + '<p>이어서</p>', page: cover, warnings: [] };
    const first = validateDocument(importEditableHwp(source, 'sections.hwpx'));
    const conversion = await previewEditableHwp(source, 'sections.hwpx');
    const editor = validateDocument(importEditableHwp(conversion, 'sections.hwpx'));
    const file = await exportDocx(editor);
    const loaded = await importFile(new File([file], 'sections.docx'));
    const reopened = validateDocument({ ...loaded.document, content: parseDocumentHtml(loaded.html!) });
    const states = [first, editor, reopened].map(doc => {
      const blocks = doc.content.content!;
      return { top: blocks.map(b => b.type), content: blocks[2].content?.map(b => b.type),
        margin: JSON.parse(blocks[2].attrs!.page).margins.top };
    });
    const grouped = '<div data-column-count="2" data-column-space="12"><p>두 단</p></div>';
    const columns = importEditableHwp({ ...source, html: '<p>표지</p>' +
      mark({ ...body, columns: { count: 2, space: 12 } }) + grouped }, 'columns.hwp').content.content![2];
    const flat = importEditableHwp({ ...source, html: '<p>표지</p>' + mark(cover) + '<p>본문</p>' }, 'flat.hwp');
    return { states, pages: conversion.editorPages, column: columns.content![0].type,
      child: columns.content![0].content![0].type, flat: flat.content.content!.map(b => b.type) };
  });
  for (const state of stages.states) {
    expect(state.top).toEqual(['sectionContent', 'sectionBreak', 'sectionContent']);
    expect(state.content).toEqual(['paragraph', 'sectionBreak', 'paragraph']);
    expect(state.margin).toBeCloseTo(25, 1);
  }
  expect(stages.pages).toBe(2);
  expect(stages.flat).toEqual(['paragraph', 'sectionBreak', 'paragraph']);
  expect(stages.column).toBe('columnGroup');
  expect(stages.child).toBe('paragraph');
});
test('an empty final paragraph with its own break occupies one sheet before a section change', async ({ page }) => {
  await page.goto('/');
  const result = await page.evaluate(async () => {
    const { HwpReaderSession } = await import('/src/hwp/reader.ts');
    const { defaultPage } = await import('/src/types.ts');
    const { default: init, HwpDocument } = await import('/node_modules/@rhwp/core/rhwp.js');
    await init({ module_or_path: new URL('/node_modules/@rhwp/core/rhwp_bg.wasm', location.origin) });
    const first = { ...defaultPage, pageNumbers: false };
    const section = JSON.stringify({...first, orientation: 'landscape'}).replaceAll('"', '&quot;');
    const data = [];
    const session = new HwpReaderSession();
    try {
      for (const format of ['hwpx','hwp']) for (const hard of [true, false]) {
        const html = '<p>FIRST</p>' + (hard ? '<div data-page-break="true"></div>' : '') +
          '<p></p><div data-section-page="' + section + '"></div><p>LAST</p>';
        const saved = await session.export(html, first, format);
        const d = new HwpDocument(saved.bytes);
        try {
          data.push(Array.from({ length:d.pageCount() },(_,i) => JSON.parse(d.getPageTextLayout(i)).runs
            .filter(r => !r.headerFooter && r.paraIdx < 1000).map(r=>r.text).join('').trim()));
        } finally { d.free(); }
      }
    } finally { session.close(); }
    return data;
  });
  const withBreak = ['FIRST', '', 'LAST'], plain = ['FIRST', 'LAST'];
  expect(result).toEqual([withBreak, plain, withBreak, plain]);
});
