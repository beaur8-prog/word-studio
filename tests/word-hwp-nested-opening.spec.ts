import { expect, test } from '@playwright/test';
import { Document, HeightRule, LineRuleType, Packer, Table, TableCell, TableRow, TextRun, VerticalAlign, WidthType } from 'docx';
import { HwpCellParagraph } from '../src/docx-hwp-cell-line';

type Variant = 'measured' | 'oversized' | 'plain' | 'top' | 'allow' | 'space' | 'short';
async function frame(variant: Variant, emptyEnd = false) {
  const p = (text: string, height = 20, measured = false) => new HwpCellParagraph({
    run: { size: 18 },
    children: [new TextRun({ text, font: 'Arial', size: 18 })],
    spacing: { lineRule: LineRuleType.EXACT, line: height * 15, before: 0, after: 0 },
    widowControl: false,
  }, measured ? JSON.stringify({ policy: '1 Fixed 12 20 20 20', font: 12, line: 300 }) : undefined);
  const nested = new Table({
    width: { size: 3850, type: WidthType.DXA }, columnWidths: [3850],
    rows: [new TableRow({ children: [new TableCell({ children: [p('Inside', 20, variant !== 'plain')] })] })],
  });
  const start = emptyEnd || variant === 'short' ? 'OPEN' : 'OPEN ' + 'alpha beta gamma '.repeat(5);
  const body = Array.from({ length: emptyEnd ? 12 : variant === 'oversized' ? 16 : 4 }, (_, i) => p('Body' + i));
  const outer = new Table({
    width: { size: 4440, type: WidthType.DXA }, columnWidths: [4440],
    rows: [new TableRow({
      height: { value: 1800, rule: HeightRule.ATLEAST },
      ...(variant === 'allow' ? { cantSplit: false } : {}),
      children: [new TableCell({
        verticalAlign: variant === 'top' ? VerticalAlign.TOP : VerticalAlign.CENTER, margins: { top: 15, bottom: 15, left: 30, right: 30 },
        shading: emptyEnd ? { fill: 'FFEEDD' } : undefined,
        children: [p(start), ...body, nested, emptyEnd ? p('', 20, variant !== 'plain') : p('END')],
      })],
    })],
  });
  const doc = new Document({ sections: [{
    properties: { page: { size: { width: 6000, height: 6000 }, margin: { top: 750, bottom: 750, left: 750, right: 750 } } },
    children: emptyEnd ? [outer] : [p('Lead', variant === 'space' ? 228 : 270), outer],
  }] });
  return Packer.toBuffer(doc);
}

for (const variant of ['measured', 'oversized', 'plain', 'top', 'allow', 'space', 'short'] as const)
  test(`Opening of nested Word frame, ${variant}`, async ({ page }) => {
    const input = await frame(variant);
    await page.goto('/');
    const result = await page.evaluate(async bytes => {
      const { importFile, exportDocx } = await import('/src/document-io.ts');
      const { parseDocumentHtml, editorExtensions } = await import('/src/extensions.ts');
      const { generateHTML } = await import('/node_modules/.vite/deps/@tiptap_react.js');
      const { createPrintLayout } = await import('/src/print-layout.ts');
      const stages = [];
      let file = new File([new Uint8Array(bytes)], 'frame.docx');
      for (let i = 0; i < 2; i++) {
        const loaded = await importFile(file);
        const doc = { ...loaded.document, content: parseDocumentHtml(loaded.html!) };
        const layout = await createPrintLayout(generateHTML(doc.content, editorExtensions), doc.page);
        try {
          const pages = [...layout.element.querySelectorAll('.print-content')].map(p => p.textContent!.replace(/\s+/g, ''));
          const row = layout.element.querySelector('tr')!;
          stages.push({ pages, measured: !!layout.element.querySelector('table table p[data-hwp-cell-line]'),
            split: row.dataset.rowSplit, zoom: [...layout.element.querySelectorAll<HTMLElement>('table')].map(t => t.style.zoom) });
        } finally { layout.dispose(); }
        if (!i) file = new File([await exportDocx(doc)], 'reopen.docx');
      }
      return stages;
    }, [...input]);
    expect(result[1].pages).toEqual(result[0].pages);
    const defer = variant === 'measured' || variant === 'oversized';
    for (const { pages, measured, zoom, split } of result) {
      expect(measured).toBe(variant !== 'plain');
      expect(split).toBe(variant === 'allow' ? 'allow' : undefined);
      expect(pages[0].includes('OPEN')).toBe(!defer);
      expect(pages).toHaveLength(variant === 'oversized' ? 3 : 2);
      expect(pages.join('').match(/OPEN|Inside|END/g)).toEqual(['OPEN', 'Inside', 'END']);
      expect(pages.join('').match(/Body\d+/g)).toEqual(Array.from({ length: variant === 'oversized' ? 16 : 4 }, (_, i) => 'Body' + i));
      expect(zoom.every(s => !s)).toBe(true);
    }
    await page.locator('input[type=file]').first().setInputFiles({
      name: 'frame.docx', mimeType: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document', buffer: input,
    });
    const editor = page.getByRole('textbox', { name: '문서 편집 영역', exact: true });
    const opening = editor.locator('td p').filter({ hasText: 'OPEN' }).first();
    await expect(opening).toBeVisible();
    for (const zoom of [100, 50, 125, 100]) {
      const slider = page.getByRole('slider', { name: '확대 축소' });
      await slider.fill(String(zoom));
      await slider.dispatchEvent('input');
      await slider.dispatchEvent('change');
      await expect.poll(() => opening.evaluate((p, zoom) => {
        const root = p.closest<HTMLElement>('.tiptap')!;
        const height = Number(root.closest<HTMLElement>('.document-stack')!.dataset.pageHeight);
        const y = (p.getBoundingClientRect().top - root.getBoundingClientRect().top) / (zoom / 100);
        return Math.floor((y + .5) / (height + 24)) + 1;
      }, zoom)).toBe(defer ? 2 : 1);
    }
  });

test('only an empty measured continuation of a shaded frame keeps its source minimum on the last page', async ({ page }) => {
  await page.goto('/');
  for (const variant of ['measured', 'allow', 'plain'] as const) {
    const bytes = await frame(variant, true);
    const stages = await page.evaluate(async bytes => {
      const { importFile, exportDocx } = await import('/src/document-io.ts');
      const { parseDocumentHtml, editorExtensions } = await import('/src/extensions.ts');
      const { generateHTML } = await import('/node_modules/.vite/deps/@tiptap_react.js');
      const { createPrintLayout } = await import('/src/print-layout.ts');
      let file = new File([new Uint8Array(bytes)], 'frame.docx');
      const stages = [];
      for (let i = 0; i < 2; i++) {
        const loaded = await importFile(file);
        const doc = { ...loaded.document, content: parseDocumentHtml(loaded.html!) };
        const layout = await createPrintLayout(generateHTML(doc.content, editorExtensions), doc.page);
        try {
          const pages = [...layout.element.querySelectorAll('.print-content')];
          const tail = pages[1]?.querySelector('tr');
          stages.push({ pages: pages.length, height: tail?.getBoundingClientRect().height ?? 0,
            last: pages.at(-1)?.textContent?.trim(), head: pages[0].textContent?.includes('Inside') });
        } finally { layout.dispose(); }
        if (!i) file = new File([await exportDocx(doc)], 'again.docx');
      }
      return stages;
    }, [...bytes]);
    // 1800 twips + two 15-twip margins and the half-point bottom border.
    const minimum = 120 + 2 + 2 / 3;
    for (const stage of stages) {
      expect(stage).toMatchObject({ pages: 2, last: '', head: true });
      if (variant === 'measured') expect(Math.abs(stage.height - minimum)).toBeLessThan(1);
      else expect(stage.height).toBeLessThan(40);
    }
    if (variant !== 'measured') continue;
    await page.locator('input[type=file]').first().setInputFiles({
      name: 'frame.docx', mimeType: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document', buffer: bytes,
    });
    const editor = page.getByRole('textbox', { name: '문서 편집 영역', exact: true });
    await expect.poll(() => editor.locator('tr.pagination-split-row').first().evaluate((row, minimum) => {
      const root = row.closest<HTMLElement>('.tiptap')!;
      const stride = Number(root.closest<HTMLElement>('.document-stack')!.dataset.pageHeight) + 24;
      const box = row.getBoundingClientRect();
      return Math.abs(box.height - stride - minimum);
    }, minimum)).toBeLessThan(2);
  }
});
