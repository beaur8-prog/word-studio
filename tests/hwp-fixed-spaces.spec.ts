import { test, expect } from '@playwright/test';
import fs from 'node:fs/promises';
import { createRequire } from 'node:module';
import { dirname, join } from 'node:path';
import { pathToFileURL } from 'node:url';
const fixture = createRequire(import.meta.url)('./hwp-fixed-spaces-fixture.cjs');
for (const placement of ['body', 'cell', 'nested']) for (const format of ['hwp', 'hwpx']) test(`${format} ${placement} fwSpace keeps native quarter-em width without deleting spaces through two DOCX saves`, async ({ page }, info) => {
  const input = (await fixture())[`${format}-${placement}`];
  await page.goto('/');
  await page.getByRole('textbox', { name: '문서 편집 영역', exact: true }).waitFor();
  const result = await page.evaluate(async ({ bytes, format }) => {
    const { HwpReaderSession } = await import('/src/hwp/reader.ts');
    const { importEditableHwp, exportEditableHwp } = await import('/src/hwp/editing.ts');
    const { exportDocx, importFile } = await import('/src/document-io.ts');
    const { parseDocumentHtml, editorExtensions } = await import('/src/extensions.ts');
    const { generateHTML } = await import('/node_modules/.vite/deps/@tiptap_react.js');
    const { createPrintLayout } = await import('/src/print-layout.ts');
    const session = new HwpReaderSession(), states = [], files = [];
    try {
      await session.open(new File([new Uint8Array(bytes)], 'fixed.' + format));
      let doc = importEditableHwp(await session.editable(), 'fixed.' + format);
      for (let save = 0; save < 3; save++) {
        const layout = await createPrintLayout(generateHTML(doc.content, editorExtensions), doc.page);
        try {
          const p = [...layout.element.querySelectorAll('p')].find(p => p.textContent?.includes('본문'))!;
          const spans = document.createTreeWalker(p, NodeFilter.SHOW_TEXT), widths = [];
          while (spans.nextNode()) { const n = spans.currentNode; for (let i = 0; i < n.textContent!.length; i++) if (n.textContent![i] === '\u2005') { const range = document.createRange(); range.setStart(n, i); range.setEnd(n, i + 1); widths.push({ width: range.getBoundingClientRect().width, font: parseFloat(getComputedStyle(n.parentElement!).fontSize) }); } }
          states.push({ text: p.textContent, pages: layout.pages, widths });
        } finally { layout.dispose(); }
        if (save === 2) break;
        const blob = await exportDocx(doc); files.push([...new Uint8Array(await blob.arrayBuffer())]);
        const opened = await importFile(new File([blob], 'fixed.docx')); doc = { ...opened.document, content: parseDocumentHtml(opened.html!) };
      }
      // An ordinary Word/HTML figure space is not an HWP fwSpace control.
      const literal = await importFile(new File(['<p><span style="font-family:Arial;font-size:15pt">LITERAL END</span></p>'], 'literal.html'));
      const model = { ...literal.document, content: parseDocumentHtml(literal.html!) };
      const blob = await exportDocx(model), back = await importFile(new File([blob], 'literal.docx'));
      const holder = document.createElement('div'); holder.innerHTML = back.html!;
      const native = await exportEditableHwp(doc, format);
      const reopened = new HwpReaderSession();
      try {
        await reopened.open(new File([native.blob], 'again.' + format));
        const edited = importEditableHwp(await reopened.editable(), 'again.' + format);
        const root = document.createElement('div');
        root.innerHTML = generateHTML(edited.content, editorExtensions);
        const restored = [...root.querySelectorAll('p')].find(p => p.textContent?.includes('본문'))?.textContent;
        return { states, files, restored, literal: holder.textContent, native: [...new Uint8Array(await native.blob.arrayBuffer())] };
      } finally { reopened.close(); }
    } finally { session.close(); }
  }, { bytes: [...input.bytes], format });
  await fs.writeFile(info.outputPath('fixed-space-states.json'), JSON.stringify({ native: input.widths, states: result.states }, null, 2));
  for (const [i, bytes] of result.files.entries()) await fs.writeFile(info.outputPath(`textbox-save-fw-space-${format}-${placement}-${i + 1}.docx`), Buffer.from(bytes));
  for (const state of result.states) {
    expect(state.text).toBe(input.text.replaceAll('\u2007', '\u2005')); expect(state.pages).toBe(1);
    expect(state.widths).toHaveLength(4);
    for (const space of state.widths) { expect(space.font).toBeCloseTo(20, 2); expect(space.width).toBeCloseTo(space.font / 4, 1); }
  }
  expect(result.restored).toBe(input.text.replaceAll('\u2007', '\u2005'));
  const core = dirname(createRequire(import.meta.url).resolve('@rhwp/core'));
  const { default: init, HwpDocument } = await import(pathToFileURL(join(core, 'rhwp.js')).href);
  await init({ module_or_path: await fs.readFile(join(core, 'rhwp_bg.wasm')) });
  const native = new HwpDocument(Uint8Array.from(result.native));
  try {
    let controls = 0;
    for (const run of JSON.parse(native.getPageTextLayout(0)).runs)
      for (const [i, ch] of [...run.text].entries()) if (ch === '\u2007') {
        controls++;
        expect(Math.abs(run.charX[i + 1] - run.charX[i] - run.fontSize / 4)).toBeLessThan(.11);
      }
    expect(controls).toBe(4);
  } finally { native.free(); }
  expect(result.literal).toBe('LITERAL END');
});

test('native HWP and HWPX preserve a no-break space without changing adjacent ordinary spaces', async ({ page }) => {
  await page.goto('/');
  await page.getByRole('textbox', { name: '문서 편집 영역', exact: true }).waitFor();
  const saved = await page.evaluate(async () => {
    const { importFile } = await import('/src/document-io.ts');
    const { exportEditableHwp } = await import('/src/hwp/editing.ts');
    const { HwpReaderSession } = await import('/src/hwp/reader.ts');
    const { parseDocumentHtml } = await import('/src/extensions.ts');
    const source = '<p>ordinary space, A&nbsp;B and C D</p><table><tbody><tr><td><p>cell No&nbsp;break</p></td></tr></tbody></table>';
    const opened = await importFile(new File([source], 'spaces.html'));
    const model = { ...opened.document, content: parseDocumentHtml(opened.html!) };
    const outputs = [];
    for (const extension of ['hwp', 'hwpx'] as const) {
      const { blob } = await exportEditableHwp(model, extension);
      const reader = new HwpReaderSession();
      try {
        await reader.open(new File([blob], 'spaces.' + extension));
        const holder = document.createElement('div');
        holder.innerHTML = (await reader.editable()).html;
        outputs.push({
          body: holder.querySelector('p')?.textContent,
          cell: holder.querySelector('td p')?.textContent?.trim(),
        });
      } finally { reader.close(); }
    }
    return outputs;
  });
  expect(saved).toEqual(Array.from({ length: 2 }, () => ({
    body: 'ordinary space, A\u00a0B and C D',
    cell: 'cell No\u00a0break',
  })));
});
