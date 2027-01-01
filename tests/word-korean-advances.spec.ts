import { expect, test } from '@playwright/test';
import { Document, LineRuleType, Packer, Paragraph, TextRun } from 'docx';
import JSZip from 'jszip';

test('Windows Batang design widths expand a fitting Word line and leave other faces and platforms alone', async ({ page }) => {
  await page.goto('/');
  const result = await page.evaluate(async () => {
    const { layoutKoreanWordAdvances, wordKoreanAdvances } = await import('/src/word-korean-advances.ts');
    const bridge = Object.getOwnPropertyDescriptor(window, 'wordDesktop');
    const platform = (name: string) => Object.defineProperty(window, 'wordDesktop', { configurable: true, value: { platform: name } });
    const measure = CanvasRenderingContext2D.prototype.measureText;
    const host = document.createElement('div');
    host.style.cssText = 'position:fixed;left:-3000px;width:600px';
    // Preserve the exact line on hosts without Batang. The font
    // shorthand would otherwise reset its inline runs to normal leading.
    host.innerHTML = `<div class="print-content">
      <p data-word-paragraph-style="Normal" data-word-line-rule="exact" data-exact-line-height="true"
        style="font:13pt/22px Batang;white-space:pre-wrap;direction:ltr;text-align:left"><span style="font:13pt/22px Batang">한글 문서</span><span style="font:13pt/22px Batang"><u>    </u></span></p></div>`;
    document.body.append(host);
    const p = host.querySelector('p')!;
    const label = p.querySelector('span')!;
    let different = false, fractional = false;
    // Exercise the same Windows strike on machines where Batang is absent.
    CanvasRenderingContext2D.prototype.measureText = function (s: string) {
      if (!this.font.includes('Batang')) return measure.call(this, s);
      const design = { '가': 1024, '한': 1024, ' ': 341, A: 754, i: different ? 297 : 296, '-': 640 };
      if (this.font.startsWith('1024px')) return { width: design[s as keyof typeof design] } as TextMetrics;
      return { width: [...s].reduce((w,c) => w + (c === ' ' ? 5 : fractional ? 17.333 : 17), 0) } as TextMetrics;
    };
    const active = () => !!wordKoreanAdvances(p);
    try {
      const excluded = ['darwin', 'linux', 'android'].map(name => { platform(name); return active(); });
      platform('win32');
      different = true; excluded.push(active()); different = false;
      fractional = true; excluded.push(active()); fractional = false;
      p.dataset.hwpSourceWrap = 'stored'; excluded.push(active()); delete p.dataset.hwpSourceWrap;
      p.style.width = '30px'; excluded.push(active()); p.style.removeProperty('width');
      label.style.fontWeight = 'bold'; excluded.push(active()); label.style.removeProperty('font-weight');
      const before = [p.textContent, p.clientHeight, p.clientWidth];
      layoutKoreanWordAdvances(host);
      layoutKoreanWordAdvances(host);
      const projected = [...host.querySelectorAll<HTMLElement>('[data-word-serif-advance]')];
      const css = projected[0]?.style;
      return { excluded, count: projected.length, before, after: [p.textContent, p.clientHeight, p.clientWidth],
        underline: p.querySelector('u')?.textContent, letter: parseFloat(css?.letterSpacing), gap: parseFloat(css?.wordSpacing) };
    } finally {
      host.remove();
      CanvasRenderingContext2D.prototype.measureText = measure;
      if (bridge) Object.defineProperty(window, 'wordDesktop', bridge); else Reflect.deleteProperty(window, 'wordDesktop');
    }
  });
  expect(result.excluded).toEqual(Array(8).fill(false));
  expect(result.count).toBe(2);
  expect(result.before).toEqual(result.after);
  expect(result.underline).toBe('    ');
  expect(17 + result.letter).toBeCloseTo(13 * 4 / 3, 3);
  expect(5 + result.letter + result.gap).toBeCloseTo(13 * 4 / 3 * 341 / 1024, 3);
});

test('an exact Korean Word line keeps its source text and run spacing on save', async ({ page }) => {
  const text = '한글 문서    년   월   일';
  const bytes = await Packer.toBuffer(new Document({ sections: [{ children: [
    new Paragraph({ spacing: { line: 360, lineRule: LineRuleType.EXACT }, children: [
      new TextRun({ text, font: 'Batang', size: 26, characterSpacing: -7 }),
    ] }),
  ] }] }));
  await page.goto('/');
  const result = await page.evaluate(async input => {
    const { importFile, exportDocx } = await import('/src/document-io.ts');
    const { parseDocumentHtml, editorExtensions } = await import('/src/extensions.ts');
    const { generateHTML } = await import('/node_modules/.vite/deps/@tiptap_react.js');
    const { createPrintLayout } = await import('/src/print-layout.ts');
    const file = new File([new Uint8Array(input)], 'sample.docx');
    const loaded = await importFile(file);
    const doc = { ...loaded.document, content: parseDocumentHtml(loaded.html!) };
    const layout = await createPrintLayout(generateHTML(doc.content, editorExtensions), doc.page);
    try {
      return { text: layout.element.querySelector('.print-content p')?.textContent,
        pages: layout.pages, bytes: [...new Uint8Array(await (await exportDocx(doc)).arrayBuffer())] };
    } finally { layout.dispose(); }
  }, [...bytes]);
  expect(result.text).toBe(text);
  expect(result.pages).toBe(1);
  const zip = await JSZip.loadAsync(Buffer.from(result.bytes));
  const xml = await zip.file('word/document.xml')!.async('string');
  expect(xml).toContain(text);
  expect(xml).toContain('<w:spacing w:val="-7"');
  expect(xml).not.toMatch(/word-serif-advance|word-spacing|letter-spacing/);
});
