import { test, expect } from '@playwright/test';
import { Document, ImageRun, Packer, Paragraph, TextWrappingType } from 'docx';
import JSZip from 'jszip';

const png = Buffer.from('iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR4nGP4z8DwHwAFAAH/iZk9HQAAAABJRU5ErkJggg==', 'base64');

test('wrapped pictures behind text keep the Word paint order across two DOCX saves', async ({ page }) => {
  const heights = [251660288, 251660287];
  const pictures = heights.map((zIndex, i) => new ImageRun({
    type: 'png', data: png, transformation: { width: 96, height: 96 },
    altText: { name: 'Layer ' + i, title: 'Layer ' + i, description: 'Layer ' + i },
    floating: {
      horizontalPosition: { relative: 'column', offset: i * 24 * 9525 },
      verticalPosition: { relative: 'paragraph', offset: i * 24 * 9525 },
      wrap: { type: TextWrappingType.SQUARE }, behindDocument: true, zIndex,
    },
  }));
  const bytes = await Packer.toBuffer(new Document({ sections: [{ children: [
    new Paragraph({ children: pictures }), new Paragraph('Text on top'),
  ] }] }));
  await page.goto('/');
  const result = await page.evaluate(async input => {
    const { importFile, exportDocx } = await import('/src/document-io.ts');
    const { parseDocumentHtml } = await import('/src/extensions.ts');
    const { createPrintLayout } = await import('/src/print-layout.ts');
    const { imageFloating, floatingLayer } = await import('/src/image-floating.ts');
    let file = new File([new Uint8Array(input)], 'layers.docx');
    const states = [], saves = [];
    for (let pass = 0; pass < 3; pass++) {
      const loaded = await importFile(file);
      const model = { ...loaded.document, content: parseDocumentHtml(loaded.html!) };
      const layout = await createPrintLayout(loaded.html!, model.page);
      try {
        const images = [...layout.element.querySelectorAll<HTMLImageElement>('.print-content img')];
        const first = JSON.parse(images[0].dataset.imageFloating!);
        const invalid = [-1, 2147483648, 2.5, '4', null].map(behindHeight =>
          floatingLayer(imageFloating(JSON.stringify({ ...first, behindHeight }))!));
        states.push({ layers: images.map(image => Number(getComputedStyle(image).zIndex)), invalid });
      } finally { layout.dispose(); }
      if (pass < 2) {
        const blob = await exportDocx(model);
        saves.push([...new Uint8Array(await blob.arrayBuffer())]);
        file = new File([blob], 'again.docx');
      }
    }
    return { states, saves };
  }, [...bytes]);
  for (const { layers, invalid } of result.states) {
    expect(layers).toHaveLength(2);
    expect(layers[0]).toBeLessThan(0);
    expect(layers[1]).toBeLessThan(layers[0]);
    expect(invalid).toEqual([-1, -1, -1, -1, -1]);
  }
  for (const output of result.saves) {
    const xml = await (await JSZip.loadAsync(new Uint8Array(output))).file('word/document.xml')!.async('string');
    expect([...xml.matchAll(/relativeHeight="(\d+)"/g)].map(x => Number(x[1]))).toEqual(heights);
    expect(xml).not.toContain('wspf:ordered');
  }
});
