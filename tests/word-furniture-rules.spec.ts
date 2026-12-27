import { test, expect } from '@playwright/test';
import { Document, Footer, Packer, Paragraph } from 'docx';
import JSZip from 'jszip';

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const WP = 'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing';
const WPS = 'http://schemas.microsoft.com/office/word/2010/wordprocessingShape';
const A = 'http://schemas.openxmlformats.org/drawingml/2006/main';

async function fixture() {
  const zip = await JSZip.loadAsync(await Packer.toBuffer(new Document({ sections: [{
    properties: { page: { size: { width: 11700, height: 15840 }, margin: { left: 1350, right: 1350 } } },
    footers: { default: new Footer({ children: [new Paragraph('Footer')] }) },
    children: [new Paragraph('First page'), new Paragraph({ text: 'Second page', pageBreakBefore: true })],
  }] })));
  const part = Object.keys(zip.files).find(path => /^word\/footer\d+\.xml$/.test(path))!;
  zip.file(part, `<w:ftr xmlns:w="${W}" xmlns:wp="${WP}" xmlns:a="${A}" xmlns:wps="${WPS}">
    <w:p><w:pPr><w:tabs><w:tab w:val="center" w:pos="4500"/><w:tab w:val="right" w:pos="9000"/></w:tabs>
      <w:spacing w:before="0" w:after="0" w:line="240" w:lineRule="auto"/><w:jc w:val="center"/></w:pPr>
      <w:r><w:drawing><wp:anchor simplePos="0" relativeHeight="21" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1">
        <wp:simplePos x="0" y="0"/><wp:positionH relativeFrom="column"><wp:posOffset>0</wp:posOffset></wp:positionH>
        <wp:positionV relativeFrom="paragraph"><wp:posOffset>-95250</wp:posOffset></wp:positionV>
        <wp:extent cx="5715000" cy="0"/><wp:wrapSquare wrapText="bothSides"/><wp:docPr id="21" name="Rule"/>
        <a:graphic><a:graphicData uri="${WPS}"><wps:wsp><wps:cNvCnPr/><wps:spPr>
          <a:prstGeom prst="line"><a:avLst/></a:prstGeom><a:ln w="19050"><a:gradFill><a:gsLst>
            <a:gs pos="90000"><a:srgbClr val="FF7700"/></a:gs><a:gs pos="10000"><a:srgbClr val="1278AF"/></a:gs>
          </a:gsLst><a:lin ang="10800000" scaled="1"/></a:gradFill></a:ln>
        </wps:spPr><wps:bodyPr/></wps:wsp></a:graphicData></a:graphic>
      </wp:anchor></w:drawing></w:r><w:r><w:tab/></w:r><w:r><w:t>Centre</w:t></w:r><w:r><w:tab/></w:r>
    </w:p></w:ftr>`);
  return zip.generateAsync({ type: 'nodebuffer' });
}

test('a paragraph-anchored gradient above a centred footer survives two Word saves without clipping', async ({ page }) => {
  await page.goto('/');
  const result = await page.evaluate(async bytes => {
    const { importFile, exportDocx } = await import('/src/document-io.ts');
    const { parseDocumentHtml, editorExtensions } = await import('/src/extensions.ts');
    const { generateHTML } = await import('/node_modules/.vite/deps/@tiptap_react.js');
    const { createPrintLayout } = await import('/src/print-layout.ts');
    let file = new File([new Uint8Array(bytes)], 'footer.docx');
    const seen = [];
    for (let i = 0; i < 3; i++) {
      const input = await importFile(file);
      const doc = { ...input.document, content: parseDocumentHtml(input.html!) };
      const layout = await createPrintLayout(generateHTML(doc.content, editorExtensions), doc.page);
      try {
        const p = layout.element.querySelector<HTMLElement>('.print-footer p[data-word-story-rule]')!;
        const style = getComputedStyle(p, '::before');
        const tabs = [...p.querySelectorAll('[data-docx-tab]')];
        const range = document.createRange();
        range.setStartAfter(tabs[0]); range.setEndBefore(tabs[1]);
        const box = p.getBoundingClientRect(), label = range.getBoundingClientRect();
        seen.push({ pages: layout.pages, overflow: getComputedStyle(p.closest('.print-footer')!).overflowY,
          width: style.width, height: style.height, top: style.top, fill: style.backgroundImage,
          align: getComputedStyle(p).textAlign, centre: (label.left + label.right - box.left - box.right) / 2 });
      } finally { layout.dispose(); }
      if (i < 2) file = new File([await exportDocx(doc)], 'reopen.docx');
    }
    return { seen, output: [...new Uint8Array(await file.arrayBuffer())] };
  }, [...await fixture()]);
  for (const step of result.seen) {
    expect(step).toMatchObject({ pages: 2, overflow: 'visible', width: '600px', height: '2px', top: '-11px', align: 'center' });
    expect(step.fill).toMatch(/to left.*18, 120, 175.*10%.*255, 119, 0.*90%/);
    expect(Math.abs(step.centre)).toBeLessThan(.5);
  }
  const zip = await JSZip.loadAsync(Buffer.from(result.output));
  const parts = Object.keys(zip.files).filter(name => /^word\/footer\d+\.xml$/.test(name));
  const xml = (await Promise.all(parts.map(part => zip.file(part)!.async('string')))).join('');
  expect(xml.match(/<a:gradFill/g)).toHaveLength(1);
  expect(xml).toContain('<wp:posOffset>-95250</wp:posOffset>');
  expect(xml).not.toContain('data-word-story-rule');
});

test('Word title scaling and page-field tabs use the text margin at all editor zoom levels', async ({ page }) => {
  await page.goto('/');
  const states = await page.evaluate(async () => {
    const { layoutFurnitureImages } = await import('/src/furniture-layout.ts');
    const result = [];
    const paper = document.createElement('div');
    paper.style.cssText = 'position:fixed;left:-2000px;width:600px;transform-origin:left top';
    document.body.append(paper);
    try {
      for (const ratio of [1, .5, 1.25]) {
        paper.style.transform = 'scale(' + ratio + ')';
        for (const title of [true, false]) {
          paper.innerHTML = `<div class="paper-header document-furniture" style="inset:0 auto auto 0;width:600px">
            <p data-word-paragraph-style="Header" data-tab-stops='[{"position":600,"type":"right"}]'
              style="font:16pt Arial;text-align:${title ? 'left' : 'center'}"><span data-docx-tab="true">\t</span>` +
              (title ? '<span style="--word-character-scale:80;letter-spacing:-.5pt">Scaled heading</span>' :
                '<span>Sheet </span><span data-page-number="PAGE">11</span>') + '</p></div>';
          for (let i = 0; i < 2; i++) {
            layoutFurnitureImages(paper);
            const p = paper.querySelector('p')!, end = p.lastElementChild!;
            result.push({ title, x: (end.getBoundingClientRect().right - p.getBoundingClientRect().left) / ratio,
              spacing: parseFloat(getComputedStyle(end).letterSpacing), align: p.style.textAlign });
          }
        }
      }
    } finally { paper.remove(); }
    return result;
  });
  for (const item of states) {
    expect(Math.abs(item.x - 600)).toBeLessThan(.5);
    expect(item.align).toBe(item.title ? 'left' : 'center');
    if (item.title) expect(item.spacing * .8).toBeCloseTo(-2 / 3, 3);
  }
});

test('invalid drawing coordinates and colours cannot enter story styling', async ({ page }) => {
  await page.goto('/');
  const rejected = await page.evaluate(async () => {
    const { parseStoryRule } = await import('/src/word-story-rule.ts');
    const { sanitizeImportedHtml } = await import('/src/document-html.ts');
    const rule = { x: 0, y: 0, width: 95250, stroke: 9525, behind: false, angle: 0, wrap: 'none', stops: [{ pos: 0, color: '#ffeeaa' }] };
    return [{ width: -1 }, { x: 1e20 }, { angle: 1 }, { stops: [] }, { stops: [{ pos: 0, color: 'var(--css)' }] }]
      .map(bad => {
        const value = JSON.stringify({ ...rule, ...bad });
        const html = sanitizeImportedHtml(`<p data-word-story-rule='${value}'>Header</p>`).html;
        return !parseStoryRule(value) && !html.includes('data-word-story-rule');
      });
  });
  expect(rejected.every(Boolean)).toBe(true);
});

// A forced renderer scale exercises Blink's fractional inline widths. Merely
// changing devicePixelRatio through viewport emulation leaves them unchanged.
test('a right tab keeps both page fields on one line at 150% density', async ({ playwright, baseURL, channel }) => {
  const browser = await playwright.chromium.launch({ channel, args: ['--force-device-scale-factor=1.5'] });
  try {
    const page = await browser.newPage({ baseURL, viewport: null });
    await page.goto('/');
    const result = await page.evaluate(async () => {
      const { layoutStoryTabs } = await import('/src/furniture-layout.ts');
      const story = document.body.appendChild(document.createElement('div'));
      story.className = 'document-furniture print-header';
      story.style.cssText = 'position:absolute;inset:0 auto auto 0;width:672px';
      story.innerHTML = `<p data-word-paragraph-style="Header" data-tab-stops='[{"position":672,"type":"right"}]'
        style="width:672px;margin:0;font:10pt/16.276px Candara;text-align:center"><span>     </span>` +
        '<span data-docx-tab="true">\t</span><span>Page </span><span data-page-number="PAGE">2</span>' +
        '<span> of </span><span data-page-number="NUMPAGES">2</span></p>';
      try {
        const p = story.querySelector('p')!, original = p.dataset.tabStops;
        const [start, end] = p.querySelectorAll<HTMLElement>('[data-page-number]');
        const measure = () => {
          layoutStoryTabs(story);
          const a = start.getBoundingClientRect(), b = end.getBoundingClientRect();
          return { dy: b.top - a.top, right: p.getBoundingClientRect().right - b.right,
            height: p.getBoundingClientRect().height, width: p.querySelector<HTMLElement>('[data-docx-tab]')!.style.width };
        };
        await document.fonts.ready;
        const first = measure(), repeated = measure();
        start.textContent = '17';
        end.textContent = '23';
        const updated = measure();
        end.previousElementSibling!.textContent = ' of a very long running title'.repeat(15);
        const overflow = measure();
        return { first, repeated, updated, overflow, preserved: p.dataset.tabStops === original && p.style.textAlign === 'center',
          scale: devicePixelRatio };
      } finally { story.remove(); }
    });
    if (process.platform === 'win32') expect(result.scale).toBeCloseTo(1.5, 3);
    for (const row of [result.first, result.updated]) {
      expect(Math.abs(row.dy)).toBeLessThan(.1);
      expect(Math.abs(row.right)).toBeLessThan(.1);
    }
    expect(result.repeated).toEqual(result.first);
    expect(result.overflow.height).toBeGreaterThan(result.first.height * 2);
    expect(result.overflow.width).toBe('0px');
    expect(result.preserved).toBe(true);
  } finally { await browser.close(); }
});
