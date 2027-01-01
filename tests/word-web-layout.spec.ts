import { test, expect, type Page, type Locator } from '@playwright/test';
import { Document, Packer, Paragraph } from 'docx';
import JSZip from 'jszip';
import { readFile } from 'node:fs/promises';

const mimeType = 'application/vnd.openxmlformats-officedocument.wordprocessingml.document';
const message = "We're comparing international instruments, mountain scenery, information and extraordinary examples. " +
  "There's a narrow paragraph in this document. Several illustrations demonstrate automatic hyphenation and presentation.";
const font = 'Century Gothic';

async function useBundledFace(page: Page) {
  // Exercise the measured fallback even on a development PC with Office.
  await page.addInitScript(() => {
    const Native = window.FontFace;
    window.FontFace = class extends Native {
      constructor(family: string, source: string | BufferSource, options?: FontFaceDescriptors) {
        if (family === 'Century Gothic' && typeof source === 'string' && source.startsWith('local('))
          source = 'local("Word Studio deliberately unavailable Gothic")';
        super(family, source, options);
      }
    };
  });
}

async function prose(auto: boolean) {
  const zip = await JSZip.loadAsync(await Packer.toBuffer(new Document({
    sections: [{ properties: { page: { margin: { left: 3402, right: 3402 } } }, children: [new Paragraph(message)] }],
  })));
  const part = 'word/document.xml';
  const story = await zip.file(part)!.async('string');
  const fonts = '<w:rFonts w:ascii="' + font + '" w:hAnsi="' + font + '"/><w:sz w:val="24"/>';
  zip.file(part, story.replace(/<w:p>[\s\S]*?<\/w:p>/, '<w:p><w:pPr><w:pStyle w:val="Normal"/>' +
    '<w:spacing w:line="240" w:lineRule="auto"/><w:jc w:val="both"/><w:rPr>' + fonts +
    '</w:rPr></w:pPr><w:r><w:rPr>' + fonts + '</w:rPr><w:t>' + message + '</w:t></w:r></w:p>'));
  const ns = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
  zip.file('word/styles.xml', '<w:styles xmlns:w="' + ns + '"><w:docDefaults><w:rPrDefault><w:rPr>' +
    fonts + '<w:lang w:val="en-US"/></w:rPr></w:rPrDefault></w:docDefaults>' +
    '<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style></w:styles>');
  zip.file('word/settings.xml', '<w:settings xmlns:w="' + ns + '"><w:autoHyphenation w:val="' + auto +
    '"/><w:compat><w:wrapTrailSpaces w:val="false"/></w:compat></w:settings>');
  return zip.generateAsync({ type: 'nodebuffer' });
}

async function open(page: Page, buffer: Buffer) {
  await page.locator('input[type=file]').first().setInputFiles({ name: 'word-layout.docx', mimeType, buffer });
  const editor = page.getByRole('textbox', { name: '문서 편집 영역', exact: true });
  await expect(editor.locator('p[data-word-line-rule]').first()).toBeVisible();
  return editor;
}

async function observed(root: Locator) {
  return root.evaluate((el) => {
    const p = el.querySelector('p[data-word-line-rule]')!;
    const walker = document.createTreeWalker(p, NodeFilter.SHOW_TEXT);
    const starts: number[] = [];
    let offset = 0, prev: number | undefined;
    while (walker.nextNode()) {
      const node = walker.currentNode as Text;
      if (node.parentElement?.closest('[data-flow-widget],.pagination-gap')) continue;
      for (let i = 0; i < node.length; i++, offset++) {
        if (/\s/.test(node.data[i])) continue;
        const range = document.createRange();
        range.setStart(node, i); range.setEnd(node, i + 1);
        const top = range.getBoundingClientRect().top;
        if (prev != null && Math.abs(top - prev) > 3) starts.push(offset);
        prev = top;
      }
    }
    return { starts, text: p.textContent, hyphens: p.querySelectorAll('[data-flow-hyphen]').length,
      fitted: p.hasAttribute('data-word-spacing-fit') };
  });
}

for (const scale of [1, 1.25, 1.5]) {
  test.describe('Word at ' + scale + 'x', () => {
    test.use({ deviceScaleFactor: scale });
    test('justifies at word boundaries without writing display hyphens into DOCX', async ({ page }) => {
      await useBundledFace(page);
      await page.goto('/');
      const editor = await open(page, await prose(true));
      await expect(editor.locator('p').first()).toHaveText(message);
      await expect.poll(async () => (await observed(editor)).hyphens).toBeGreaterThan(0);
      const state = await observed(editor);
      expect(state.fitted).toBe(true);
      expect(state.starts.length).toBeGreaterThan(2);
      expect(state.text).toBe(message);
      const pending = page.waitForEvent('download');
      await page.keyboard.press('ControlOrMeta+s');
      const file = await pending;
      expect(file.suggestedFilename()).toMatch(/\.docx$/i);
      const bytes = await readFile(await file.path());
      const zip = await JSZip.loadAsync(bytes);
      const xml = await zip.file('word/document.xml')!.async('string');
      expect(xml).not.toMatch(/word-space-run|word-spacing-fit|flow-hyphen|\u00ad|<w:br\b/);
      await page.getByRole('button', { name: '보기', exact: true }).click();
      await page.getByRole('button', { name: '인쇄 미리보기', exact: true }).click();
      const sheet = page.locator('.print-layout .print-content').first();
      await expect(sheet).toBeVisible();
      expect(await observed(sheet)).toEqual(state);
      await page.reload();
      const reopened = await open(page, bytes);
      await expect.poll(() => observed(reopened)).toEqual(state);
      const paragraph = reopened.locator('p').first();
      await paragraph.click();
      await page.keyboard.press(process.platform === 'darwin' ? 'Meta+ArrowDown' : 'Control+End');
      await page.keyboard.insertText(' Edited.');
      await expect(paragraph).toHaveText(message + ' Edited.');
      await expect.poll(async () => (await observed(reopened)).fitted).toBe(true);
    });
  });
}

test('automatic hyphenation needs both the source setting and a supported language', async ({ page }) => {
  await useBundledFace(page);
  await page.goto('/');
  const editor = await open(page, await prose(false));
  await expect(editor.locator('p').first()).toHaveText(message);
  await expect(editor.locator('p').first()).toHaveAttribute('data-word-justify', 'latin');
  expect((await observed(editor)).hyphens).toBe(0);
  const result = await page.evaluate(async () => {
    const { englishBreaks, justifiedLine } = await import('/src/word-justification.ts');
    const { wordLayoutOptions } = await import('/src/word-trailing-spaces.ts');
    const enabled = (value: string, eastAsia?: string) => !!wordLayoutOptions({
      wordAutoHyphenation: true, wordDefaultLanguage: { value, eastAsia },
    } as any).wordHyphenateEnglish;
    return {
      enabled: [enabled('en-US'), enabled('en-GB'), enabled('en-US', 'ko-KR'), enabled('ko-KR')],
      boundaries: englishBreaks('instruments'),
      invalid: ['SHORT', '한글단어시험', 'a', 'one_two', 'abcd1234', 's'.repeat(1000)].flatMap(englishBreaks),
      apostrophe: justifiedLine("a b you'll continue", 0, 8, { space: 1 }, (a, b) => b - a, true)?.next,
    };
  });
  expect(result).toEqual({ enabled: [true, false, false, false], boundaries: [2, 6], invalid: [], apostrophe: 4 });
});

test('AutoFit protects dxa width without breaking numbers or changing explicit noWrap on save', async ({ page }) => {
  const base = await JSZip.loadAsync(await Packer.toBuffer(new Document({ sections: [{ children: [new Paragraph('TABLE')] }] })));
  const part = 'word/document.xml';
  const story = await base.file(part)!.async('string');
  const phrase = 'One two three four five six seven';
  const table = (mode: string) => '<w:tbl><w:tblPr><w:tblW w:type="dxa" w:w="4620"/><w:tblLayout w:type="' + mode +
    '"/></w:tblPr><w:tblGrid>' + '<w:gridCol w:w="1540"/>'.repeat(3) + '</w:tblGrid><w:tr>' +
    ['dxa', 'auto', 'pct'].map(type => '<w:tc><w:tcPr><w:tcW w:type="' + type + '" w:w="' +
      (type === 'auto' ? 0 : 1540) + '"/><w:noWrap/></w:tcPr><w:p><w:r><w:t>' + phrase +
      '</w:t></w:r></w:p></w:tc>').join('') + '</w:tr></w:tbl>';
  base.file(part, story.replace(/<w:p>[\s\S]*?<\/w:p>/, table('autofit') + '<w:p/>' + table('fixed')));
  await page.goto('/');
  const editor = await open(page, await base.generateAsync({ type: 'nodebuffer' }));
  const check = async (root: Locator) => {
    const cells = root.locator('td > p').filter({ hasText: phrase });
    await expect(cells).toHaveCount(6);
    await expect(cells.first()).toHaveCSS('white-space', 'pre-wrap');
    await expect(cells.first()).toHaveCSS('overflow-wrap', 'normal');
    await expect(cells.first()).toHaveCSS('word-break', 'normal');
    for (let i = 1; i < 6; i++) await expect(cells.nth(i)).toHaveCSS('white-space', 'nowrap');
  };
  await check(editor);
  const pending = page.waitForEvent('download');
  await page.keyboard.press('ControlOrMeta+s');
  const zip = await JSZip.loadAsync(await readFile(await (await pending).path()));
  const saved = await zip.file(part)!.async('string');
  expect(saved.match(/<w:noWrap\b/g)).toHaveLength(6);
  expect(saved.match(/<w:tcW\b(?=[^>]*w:type="dxa")(?=[^>]*w:w="1540")/g)).toHaveLength(2);
  await page.getByRole('button', { name: '보기', exact: true }).click();
  await page.getByRole('button', { name: '인쇄 미리보기', exact: true }).click();
  await check(page.locator('.print-layout'));
});

test('only verified native automatic Latin lines receive fractional leading', async ({ page }) => {
  await page.goto('/');
  const values = await page.evaluate(async () => {
    const { nativeWordAutoHeight, resetWordNativeMetrics } = await import('/src/word-native-metrics.ts');
    const { wordLineHeight } = await import('/src/word-line-metrics.ts');
    const measure = CanvasRenderingContext2D.prototype.measureText;
    const host = document.createElement('div');
    host.className = 'tiptap'; document.body.append(host);
    let advance = 444;
    try {
      CanvasRenderingContext2D.prototype.measureText = function (text) {
        if (/2048px.*Candara/i.test(this.font)) return {
          fontBoundingBoxAscent: 1950, fontBoundingBoxDescent: 550, width: advance,
        } as TextMetrics;
        return measure.call(this, text);
      };
      resetWordNativeMetrics();
      const p = document.createElement('p');
      p.dataset.wordParagraphStyle = 'Normal';
      p.dataset.wordLineRule = 'auto';
      p.dataset.wordLine = '1.15';
      p.style.cssText = 'font:16px Candara';
      p.textContent = 'Pitch control'; host.append(p);
      const auto = wordLineHeight(p);
      p.dataset.wordLineRule = 'exact';
      const exact = wordLineHeight(p);
      p.dataset.wordLineRule = 'auto'; p.dataset.wordLine = 'normal';
      const normal = wordLineHeight(p);
      p.dataset.hwpSourceWrap = '{}';
      const hwp = wordLineHeight(p);
      delete p.dataset.hwpSourceWrap;
      p.textContent = '한글 문서';
      const korean = wordLineHeight(p);
      p.innerHTML = 'Pitch <span style="font-family:serif">control</span>';
      const mixed = wordLineHeight(p);
      advance = 450; resetWordNativeMetrics();
      p.textContent = 'Pitch control';
      const unknown = nativeWordAutoHeight(p, getComputedStyle(p));
      return { auto, normal, exact, hwp, korean, mixed, unknown };
    } finally {
      host.remove(); CanvasRenderingContext2D.prototype.measureText = measure;
      resetWordNativeMetrics();
    }
  });
  const height = 16 * 2500 / 2048;
  expect(values).toEqual({ auto: 1.15 * height, normal: height, exact: null, hwp: null, korean: null, mixed: null, unknown: null });
});

test('reserve only a uniform downward heading reflection and preserve its original border', async ({ page }) => {
  await page.goto('/');
  const result = await page.evaluate(async () => {
    const { reflectionReserve } = await import('/src/word-reflection.ts');
    const title = document.createElement('h1');
    const span = document.createElement('span');
    title.append(span);
    const effect = JSON.stringify({ dir: '5400000', fadeDir: '5400000', sy: '-100000', stA: '26000',
      endA: '0', endPos: '50000', dist: '9525' });
    title.dataset.wordParagraphReflection = effect;
    title.dataset.wordLineRule = 'auto'; span.dataset.wordReflection = effect;
    const empty = reflectionReserve(title, 32) ?? null;
    span.textContent = 'Test title';
    const full = reflectionReserve(title, 32);
    title.dataset.wordLineRule = 'exact';
    const exact = reflectionReserve(title, 32) ?? null;
    title.dataset.wordLineRule = 'auto'; title.append(' Extra');
    const mixed = reflectionReserve(title, 32) ?? null;
    return [empty, full, exact, mixed];
  });
  expect(result).toEqual([null, 17, null, null]);
});

test('a height-constrained final fragment keeps the earlier AutoFit row border corrections', async ({ page }) => {
  await page.goto('/');
  const results = await page.evaluate(async () => {
    const { layoutWordLines } = await import('/src/word-line-metrics.ts');
    const host = document.body.appendChild(document.createElement('div'));
    host.className = 'tiptap print-content';
    const row = '<tr><td style="border:.5pt solid black">' +
      '<p data-word-paragraph-style="Normal" data-word-line-rule="auto" data-word-line="1" style="margin:0">A</p></td></tr>';
    host.innerHTML = '<table data-word-table-layout="autofit" style="border-collapse:collapse"><tbody>' +
      row.repeat(3) + '</tbody></table>';
    try {
      const table = host.querySelector('table')!;
      const rows = table.rows;
      const delta = 2 / 3 - parseFloat(getComputedStyle(rows[0].cells[0]).borderTopWidth);
      const read = () => {
        layoutWordLines(host);
        return [...host.querySelectorAll('p')].map(p => parseFloat(p.style.getPropertyValue('--word-row-border-adjustment')) || 0);
      };
      const initial = read();
      rows[2].style.height = '28px';
      rows[2].dataset.wordRowSplit = 'allow';
      const split = read();
      rows[1].cells[0].style.borderTopWidth = '2pt';
      const mixed = read();
      return { delta, initial, split, mixed };
    } finally { host.remove(); }
  });
  const { delta } = results;
  expect(results.initial).toEqual([delta, delta, delta]);
  expect(results.split).toEqual([delta, delta, 0]);
  expect(results.mixed).toEqual([0, 0, 0]);
});

test('an adjoining smaller suffix is one line while the next row and hard break stay distinct', async ({ page }) => {
  await page.goto('/');
  const result = await page.evaluate(async () => {
    const { paragraphLineOffsets } = await import('/src/paragraph-fragments.ts');
    const p = document.body.appendChild(document.createElement('p'));
    p.style.cssText = 'position:absolute;top:10px;left:10px;white-space:pre;width:500px';
    try {
      p.innerHTML = '<span style="font:32px monospace">BIG</span>' +
        '<span style="position:relative;font:10px monospace">tiny</span>';
      const small = p.lastElementChild as HTMLElement;
      const bounds = (node: Element) => {
        const range = document.createRange();
        range.selectNodeContents(node);
        return range.getBoundingClientRect();
      };
      const big = bounds(p.firstElementChild!);
      small.style.top = big.bottom - bounds(small).bottom + 'px';
      const suffix = bounds(small);
      const same = paragraphLineOffsets(p);
      small.style.top = '0px';
      small.style.display = 'block';
      const next = paragraphLineOffsets(p);
      small.style.display = 'inline';
      small.before(document.createElement('br'));
      return { same, next, manual: paragraphLineOffsets(p), drop: (suffix.top - big.top) / suffix.height };
    } finally { p.remove(); }
  });
  expect(result.drop).toBeGreaterThan(.5);
  expect(result.same).toEqual([]);
  expect(result.next).toEqual([3]);
  expect(result.manual).toEqual([4]);
});

test('leading tab glyphs are on the first text line unless the word actually wraps', async ({ page }) => {
  await page.goto('/');
  const offsets = await page.evaluate(async () => {
    const { paragraphLineOffsets } = await import('/src/paragraph-fragments.ts');
    const p = document.body.appendChild(document.createElement('p'));
    p.style.cssText = 'position:absolute;top:10px;left:10px;white-space:pre-wrap;font:16px/24px monospace;width:250px';
    const tab = '<span data-docx-tab="true" class="document-tab" style="width:24px">\t</span>';
    try {
      p.innerHTML = tab + tab + '<span style="display:inline-block">word</span>';
      const first = paragraphLineOffsets(p);
      p.style.width = '56px';
      const wrapped = paragraphLineOffsets(p);
      p.style.width = '250px';
      p.innerHTML = 'A<br>' + tab + 'word';
      return { first, wrapped, hard: paragraphLineOffsets(p) };
    } finally { p.remove(); }
  });
  expect(offsets).toEqual({ first: [], wrapped: [2], hard: [2] });
});
