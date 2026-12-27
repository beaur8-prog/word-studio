import { Document, Packer, Table, TableCell, TableRow } from 'docx';
import JSZip from 'jszip';
import { HwpCellParagraph } from '../src/docx-hwp-cell-line';
import { expect, test } from '@playwright/test';
import { parseHwpSourceWrap, hwpWrapFingerprint } from '../src/hwp-text-advances';
import { sourceCellInk } from '../src/hwp/source-cell-ink';
import { sourceMergedTailHeight } from '../src/hwp/source-merge-tail';
import type { HwpDocument } from '@rhwp/core';

test('only complete in-cell ink and stored literal offsets supply editable word advances', () => {
  const literal = 'Ab 작업';
  const doc = {
    getTextInCellByPath: () => literal,
    getParagraphLineMetrics: () => JSON.stringify({ stored: true, lines: [{ textStart: 0 }] }),
  } as unknown as HwpDocument;
  const box = { x: 20, y: 70, w: 90, h: 25, pageIndex: 3 };
  const line = { page: 3, x: 24, y: 75, h: 12, w: 40, charStart: 0 };
  const common = { secIdx: 0, parentParaIdx: 2, y: 75, h: 12, ratio: .9, fontSize: 12, letterSpacing: -.6,
    cellPath: [{ controlIndex: 0, cellIndex: 1, cellParaIndex: 0 }] };
  const runs = [
    { ...common, charStart: 0, x: 24, w: 15, text: 'Ab ', fontFamily: 'Arial', charX: [0, 7, 13, 15] },
    { ...common, charStart: 3, x: 39, w: 25, text: '작업', fontFamily: 'Gulim', charX: [0, 13, 25] },
  ];
  const result = (paint = runs) => sourceCellInk(doc, [0, 2, 0, 1, 0], [box], [line], 4, 0, () => paint);
  const proof = result();
  expect(proof?.fingerprint).toBe(hwpWrapFingerprint(literal));
  expect(proof?.cellInk.words).toEqual([[2, 130], [3, 20], [5, 250]]);
  expect(parseHwpSourceWrap(JSON.stringify(proof))).toEqual(proof);
  expect(result([{ ...runs[0], charStart: 1 }, runs[1]])).toBeUndefined();
  expect(result([runs[0], { ...runs[1], text: '변경' }])).toBeUndefined();
  expect(result([runs[0], { ...runs[1], x: 105 }])).toBeUndefined();
  expect(result([runs[0], { ...runs[1], ratio: .85 }])).toBeUndefined();
  expect(parseHwpSourceWrap(JSON.stringify({ ...proof, cellInk: { ...proof?.cellInk, words: [[4, 20], [5, 1]] } }))).toBeUndefined();
});

test('distinguishes a complete paragraph beside a witnessed continued-cell edge', () => {
  const doc = {
    getTextInCellByPath: () => 'abcd',
    getParagraphLineMetrics: () => JSON.stringify({ stored: true, lines: [{ textStart: 0 }, { textStart: 2 }] }),
  } as unknown as HwpDocument;
  const boxes = [{ pageIndex: 3, x: 10, y: 50, w: 40, h: 35 }, { pageIndex: 4, x: 10, y: 15, w: 40, h: 20 }];
  const visible = [{ page: 3, y: 54, h: 12, charStart: 0 }, { page: 3, y: 70, h: 12, charStart: 2 }];
  const runs = visible.map((line, i) => ({ ...line, secIdx: 0, parentParaIdx: 1, x: 14, w: 14,
    text: i ? 'cd' : 'ab', ratio: .9, fontSize: 12, fontFamily: 'Arial', letterSpacing: 0,
    charX: [0, 7, 14], cellPath: [{ controlIndex: 0, cellIndex: 1, cellParaIndex: 0 }] }));
  const proof = (nextPage: number, bottomPadding: number) => sourceCellInk(doc, [0, 1, 0, 1, 0],
    boxes, visible, 4, 0, () => runs, { nextPage, pitch: 16, bottomPadding })?.cellInk;
  expect(proof(4, 2)?.endsOnSplit).toBe(true);
  expect(proof(3, 2)?.endsOnSplit).toBeUndefined();
  expect(proof(4, 5)?.endsOnSplit).toBeUndefined();
});

test('an empty merged tail retains only shared, centered clearance beyond the last row padding', () => {
  const doc = {
    getCellParagraphCount: () => 1, getTextInCellByPath: () => '',
    getParagraphLineMetrics: () => JSON.stringify({ stored: true, controlCount: 0, lines: [{}] }),
  } as unknown as HwpDocument;
  const box = { x: 0, y: 20, w: 40, h: 40, pageIndex: 4 };
  const owner = { index: 1, row: 1, rowSpan: 2, colSpan: 1, verticalAlign: 1, paddingTop: 150,
    paddingBottom: 150, textDirection: 0, diagonalSlash: 0, diagonalBackSlash: 0 };
  const peers = [2, 3].map(index => ({ ...owner, row: 2, rowSpan: 1, index }));
  const boxes = peers.map((c, i) => ({ ...box, cellIdx: c.index, x: 40 * (i + 1) }));
  const tail = { ...box, cellIdx: 1, y: 0, h: 60 };
  const line = { page: 4, y: 35, h: 10, charStart: 0 };
  const painted = new Map(peers.map(c => ['0:7:0:' + c.index + ':0', [line]]));
  const measure = (end = tail, cells = boxes) => sourceMergedTailHeight(doc, [0, 7, 0], owner, peers, end, cells, 24, painted);
  expect(measure()).toBe(40);
  expect(measure({ ...tail, h: 58 })).toBeUndefined();
  expect(measure(tail, [boxes[0], { ...boxes[1], pageIndex: 3 }])).toBeUndefined();
  painted.set('0:7:0:2:0', [{ ...line, y: 33 }]);
  expect(measure()).toBeUndefined();
});

test('only a Windows split cell may recover two intact hanging lines from a measured extra wrap', async ({ page }) => {
  await page.goto('/');
  const result = await page.evaluate(async () => {
    const { fitWindowsSplitInk, windowsSplitInkCandidate } = await import('/src/hwp-cell-ink-layout.ts');
    const { hwpWrapFingerprint } = await import('/src/hwp-text-advances.ts');
    const { paragraphLineOffsets } = await import('/src/paragraph-fragments.ts');
    const metric = document.createElement('canvas').getContext('2d')!;
    metric.font = '16px monospace';
    const advance = metric.measureText('M').width, text = 'M'.repeat(37);
    const previous = Object.getOwnPropertyDescriptor(window, 'wordDesktop');
    try {
      return ['win32', 'darwin', 'linux', 'android', 'edited', 'resized', 'already fits', 'too narrow'].map(mode => {
        const platform = ['darwin', 'linux', 'android'].includes(mode) ? mode : 'win32';
        Object.defineProperty(window, 'wordDesktop', { configurable: true, value: { platform } });
        const width = 18 * advance + (mode === 'already fits' ? 1 : mode === 'too narrow' ? -14 : -3);
        const left = advance * .95, outer = width * .95 + left;
        const table = document.createElement('table');
        table.dataset.hwpHeaderEdge = 'true';
        table.dataset.hwpCenteredBorders = 'continuation';
        table.style.cssText = 'table-layout:fixed;border-collapse:collapse;width:' + outer + 'px';
        const row = table.insertRow(), cell = row.insertCell();
        row.dataset.hwpGridRow = 'true';
        row.dataset.rowSplit = 'allow';
        cell.style.cssText = 'padding:0;border:0';
        const p = document.createElement('p');
        p.dataset.wordCellScaleHanging = 'true';
        p.style.cssText = 'text-align:justify;word-break:break-all;font:16px/21px monospace;transform:scaleX(.95);transform-origin:left';
        p.style.margin = '0 0 0 ' + left + 'px';
        p.style.width = width + 'px';
        p.style.textIndent = -advance + 'px';
        const span = document.createElement('span');
        span.style.setProperty('--word-character-scale', '95');
        span.textContent = mode === 'edited' ? 'N' + text.slice(1) : text;
        p.append(span);
        p.dataset.hwpSourceWrap = JSON.stringify({ fingerprint: hwpWrapFingerprint(text), ends: [19, 37],
          cellInk: { outer: outer + (mode === 'resized' ? 5 : 0), textWidth: outer, scale: 95, indent: -left,
            fonts: ['monospace'], styles: [[37,0,24,0]], words: [[19,1700],[37,1600]], lines: [19,37] } });
        cell.append(p);
        document.body.append(table);
        const before = paragraphLineOffsets(p);
        const fit = windowsSplitInkCandidate(p, 1) && fitWindowsSplitInk(p);
        const after = paragraphLineOffsets(p);
        table.remove();
        return { fit: !!fit, before, after };
      });
    } finally {
      if (previous) Object.defineProperty(window, 'wordDesktop', previous);
      else Reflect.deleteProperty(window, 'wordDesktop');
    }
  });
  expect(result[0].before).toHaveLength(2);
  expect(result[0].after).toEqual([19]);
  expect(result.map(x => x.fit)).toEqual([true, false, false, false, false, false, false, false]);
});

test('a native word can cross two editable runs and still fit an unchanged table cell', async ({ page }) => {
  await page.goto('/');
  const result = await page.evaluate(async () => {
    const { layoutHwpCellInk } = await import('/src/hwp-cell-ink-layout.ts');
    const { hwpWrapFingerprint } = await import('/src/hwp-text-advances.ts');
    const output = [];
    for (const mode of ['source', 'text edit', 'resize', 'font edit', 'already fits']) {
      const t = document.createElement('table');
      t.style.cssText = 'table-layout:fixed;width:72px;border:0;border-spacing:0';
      const cell = t.insertRow().insertCell();
      cell.style.cssText = 'border:0;padding:0';
      const p = document.createElement('p');
      p.style.cssText = 'margin:0;text-align:justify;line-height:20px;font:16px Arial;word-break:break-all';
      const text = 'MMMM MMMM';
      for (const part of ['MM', 'MM ', 'MMMM']) {
        const span = document.createElement('span');
        span.textContent = part;
        span.style.setProperty('--word-character-scale', '80');
        p.append(span);
      }
      cell.append(p);
      document.body.append(t);
      const width = cell.getBoundingClientRect().width;
      const proof = { fingerprint: hwpWrapFingerprint(text), ends: [8], cellInk: { outer: width, textWidth: width,
        scale: 80, indent: 0, fonts: ['Arial'], styles: [[9, 0, 24, 0]], words: [[4, 335], [5, 32], [9, 335]], lines: [9] } };
      p.dataset.hwpSourceWrap = JSON.stringify(proof);
      if (mode === 'text edit') p.firstElementChild!.textContent = 'NN';
      if (mode === 'resize') t.style.width = '80px';
      if (mode === 'font edit') (p.firstElementChild as HTMLElement).style.fontFamily = 'Georgia';
      if (mode === 'already fits') p.style.whiteSpace = 'nowrap';
      const before = p.getBoundingClientRect().height;
      layoutHwpCellInk(t);
      const current = cell.firstElementChild as HTMLElement;
      output.push({ mode, applied: p !== current, text: current.textContent, before, after: current.getBoundingClientRect().height });
      t.remove();
    }
    return output;
  });
  expect(result.map(r => r.applied)).toEqual([true, false, false, false, false]);
  expect(result[0].after).toBeLessThan(result[0].before);
  expect(result[0].text).toBe('MMMM MMMM');
});

test('formatting a measured merge tail retires its original clearance and undo restores it', async ({ page }) => {
  await page.goto('/');
  const values = await page.evaluate(async () => {
    const { Editor } = await import('/node_modules/@tiptap/core/dist/index.js');
    const { editorExtensions } = await import('/src/extensions.ts');
    const proof = '5 30 50 1234567890abcdef';
    const row = { type: 'tableRow', attrs: { hwpRowReserve: proof }, content: [
      { type: 'tableCell', content: [{ type: 'paragraph', content: [{ type: 'text', text: 'sample' }] }] },
    ] };
    const editor = new Editor({ extensions: editorExtensions, content: { type: 'doc', content: [{ type: 'table', content: [row] }] } });
    try {
      let start = 0;
      editor.state.doc.descendants((node, pos) => { if (node.isText) start = pos; });
      const read = () => editor.state.doc.firstChild.firstChild.attrs.hwpRowReserve;
      const states = [read()];
      editor.commands.setTextSelection({ from: start, to: start + 2 });
      editor.commands.toggleBold();
      states.push(read());
      editor.commands.undo();
      states.push(read());
      editor.commands.redo();
      states.push(read());
      return states;
    } finally { editor.destroy(); }
  });
  expect(values).toEqual(['5 30 50 1234567890abcdef', null, '5 30 50 1234567890abcdef', null]);
});

test('both measured lines survive a DOCX save without introducing hard breaks', async () => {
  const literal = 'Alpha Beta';
  const proof = { fingerprint: hwpWrapFingerprint(literal), ends: [5, 9],
    cellInk: { outer: 90, textWidth: 80, scale: 95, indent: 0, fonts: ['Arial'],
      styles: [[10, 0, 22, 0]], words: [[5, 330], [6, 35], [10, 271]], lines: [6, 10] } };
  const paragraph = new HwpCellParagraph({ text: literal }, undefined, undefined, undefined, undefined, undefined, false, JSON.stringify(proof));
  const table = new Table({ rows: [new TableRow({ children: [new TableCell({ children: [paragraph] })] })] });
  const file = await Packer.toBuffer(new Document({ sections: [{ children: [table] }] }));
  const xml = await (await JSZip.loadAsync(file)).file('word/document.xml')!.async('text');
  expect(xml).toContain('wsa:wrap=');
  expect(xml).toContain('cellInk');
  expect(xml).toContain(literal);
  expect(xml).not.toContain('<w:br');
});

test('a live cell can scale its measured paragraph without scaling the heading or keeping stale formatting', async ({ page }) => {
  await page.goto('/');
  const surface = page.getByRole('textbox', { name: '문서 편집 영역', exact: true });
  await surface.waitFor();
  const result = await surface.evaluate(async element => {
    const editor = (element as HTMLElement & { editor: import('@tiptap/core').Editor }).editor;
    const { hwpWrapFingerprint } = await import('/src/hwp-text-advances.ts');
    const text = 'Alpha Beta';
    const proof = { fingerprint: hwpWrapFingerprint(text), ends: [5, 9],
      cellInk: { outer: 90.4, textWidth: 80, scale: 95, indent: -12, fonts: ['Arial'],
        styles: [[10, 0, 24, 0]], words: [[5, 360], [6, 42], [10, 300]], lines: [6, 10] } };
    const values = [];
    for (const mode of ['source', 'text', 'resize', 'indent', 'size', 'scale']) {
      const paragraph = { type: 'paragraph', attrs: { hwpSourceWrap: JSON.stringify(proof), indent: 12,
        firstLineIndent: mode === 'indent' ? '-10px' : '-12px', textAlign: 'justify' }, content: [
        { type: 'text', text: mode === 'text' ? 'Alpha Zeta' : text, marks: [{ type: 'textStyle', attrs: {
          characterScale: mode === 'scale' ? 90 : 95, fontFamily: 'Arial', fontSize: mode === 'size' ? '14px' : '16px' } }] },
      ] };
      const row = { type: 'tableRow', content: [{ type: 'tableCell', attrs: { colwidth: [mode === 'resize' ? 98 : 90] },
        content: [{ type: 'paragraph', content: [{ type: 'text', text: 'heading' }] }, paragraph] }] };
      editor.commands.setContent({ type: 'doc', content: [{ type: 'table', content: [row] }] });
      const read = () => [...element.querySelectorAll<HTMLParagraphElement>('td > p')].map(p => p.style.transform);
      const before = read();
      let start = 0;
      editor.state.doc.descendants((node, pos) => { if (node.isText) start = pos; });
      editor.view.dispatch(editor.state.tr.insertText('!', start + 1));
      values.push([before, read()]);
    }
    return values;
  });
  expect(result).toEqual([[['', 'scaleX(0.95)'], ['', '']], ...Array(5).fill([['', ''], ['', '']])]);
});

test('a measured cell drops only the live scale that collapses a source line', async ({ page }) => {
  await page.goto('/');
  const surface = page.getByRole('textbox', { name: '문서 편집 영역', exact: true });
  const result = await surface.evaluate(async element => {
    const editor = (element as HTMLElement & { editor: import('@tiptap/core').Editor }).editor;
    const { hwpWrapFingerprint } = await import('/src/hwp-text-advances.ts');
    const text = 'Alpha Beta';
    const cells = [130, 66].map(width => {
      const proof = { fingerprint: hwpWrapFingerprint(text), ends: [5, 9],
        cellInk: { outer: width, textWidth: width - 10, scale: 95, indent: -12, fonts: ['Arial'],
          styles: [[10, 0, 24, 0]], words: [[5, 360], [6, 42], [10, 300]], lines: [6, 10] } };
      return { type: 'tableCell', attrs: { colwidth: [width] }, content: [
        { type: 'paragraph', content: [{ type: 'text', text: 'Title' }] },
        { type: 'paragraph', attrs: { hwpSourceWrap: JSON.stringify(proof), indent: 12,
          firstLineIndent: '-12px', textAlign: 'justify' }, content: [
          { type: 'text', text, marks: [{ type: 'textStyle', attrs: {
            characterScale: 95, fontFamily: 'Arial', fontSize: '16px' } }] },
        ] },
      ] };
    });
    editor.commands.setContent({ type: 'doc', content: [
      { type: 'table', content: [{ type: 'tableRow', content: cells }] },
    ] });
    const read = () => [...element.querySelectorAll<HTMLParagraphElement>('td > p:last-child')].map(p => p.style.transform);
    const before = read(), doc = editor.state.doc;
    await document.fonts.ready;
    for (let i = 0; i < 4; i++) await new Promise(requestAnimationFrame);
    return { before, after: read(), unchanged: doc.eq(editor.state.doc) };
  });
  expect(result).toEqual({ before: ['scaleX(0.95)', 'scaleX(0.95)'], after: ['', 'scaleX(0.95)'], unchanged: true });
});

test('a split scaled paragraph hangs only its first visual line', async ({ page }) => {
  await page.goto('/');
  const result = await page.evaluate(async () => {
    const { splitText } = await import('/src/paragraph-fragments');
    const root = document.createElement('div');
    root.className = 'tiptap';
    const paragraph = document.createElement('p');
    paragraph.dataset.wordCellScaleHanging = 'true';
    paragraph.style.cssText = 'transform:scaleX(.95);text-indent:-19px;--word-cell-scale-indent:-20px';
    paragraph.textContent = '1) 첫째 줄 둘째 줄 셋째 줄';
    const [first, rest] = splitText(paragraph, 8);
    const [middle, last] = splitText(rest, 5);
    root.append(first, middle, last, paragraph);
    document.body.append(root);
    try {
      return { indents: [first, middle, last, paragraph].map(p => getComputedStyle(p).textIndent),
        scales: [first, middle, last].map(p => p.style.transform),
        text: [first, middle, last].map(p => p.textContent).join('') };
    } finally { root.remove(); }
  });
  expect(result.indents).toEqual(['-20px', '0px', '0px', '-20px']);
  expect(result.scales).toEqual(Array(3).fill('scaleX(0.95)'));
  expect(result.text).toBe('1) 첫째 줄 둘째 줄 셋째 줄');
});

test('one Windows tracking step requires the entire measured grid and identical runs', async ({ page }) => {
  await page.goto('/');
  const result = await page.evaluate(async () => {
    const { layoutHwpCellInk } = await import('/src/hwp-cell-ink-layout.ts');
    const { hwpWrapFingerprint } = await import('/src/hwp-text-advances.ts');
    const prior = Object.getOwnPropertyDescriptor(window, 'wordDesktop');
    const attempt = (platform: string, mode = '') => {
      Object.defineProperty(window, 'wordDesktop', { value: { platform }, configurable: true });
      const table = document.createElement('table');
      table.style.cssText = 'table-layout:fixed;width:72px;border:0;border-spacing:0';
      table.dataset.hwpCenteredBorders = 'continuation';
      if (mode !== 'missing') table.dataset.hwpHeaderEdge = 'true';
      if (mode === 'fixed') table.dataset.hwpTableContinuation = '{}';
      const cell = table.insertRow().insertCell();
      cell.style.cssText = 'padding:0;border:0';
      const p = document.createElement('p');
      p.style.cssText = 'margin:0;font:16px Arial;text-align:justify;word-break:break-all';
      const text = 'MMMM MMMM';
      for (const part of ['MMMM ', 'MMMM']) {
        const span = document.createElement('span');
        span.textContent = part;
        const twips = mode === 'larger' ? -3 : mode === 'mixed' && part.length === 4 ? -1 : -2;
        span.style.letterSpacing = (twips / 15) + 'px';
        span.style.setProperty('--word-character-scale', '80');
        p.append(span);
      }
      cell.append(p);
      document.body.append(table);
      const width = cell.getBoundingClientRect().width;
      p.dataset.hwpSourceWrap = JSON.stringify({ fingerprint: hwpWrapFingerprint(text), ends: [8], cellInk: {
        outer: width, textWidth: width, scale: 80, indent: 0, fonts: ['Arial'],
        styles: [[9, 0, 24, 0]], words: [[4, 335], [5, 32], [9, 335]], lines: [9],
      } });
      if (mode === 'edited') p.firstElementChild!.textContent = 'NNNN ';
      layoutHwpCellInk(table);
      const fitted = p !== cell.firstElementChild;
      table.remove();
      return fitted;
    };
    try {
      return [...['win32', 'darwin', 'android', 'linux'].map(os => attempt(os)),
        ...['fixed', 'missing', 'mixed', 'larger', 'edited'].map(mode => attempt('win32', mode))];
    } finally {
      if (prior) Object.defineProperty(window, 'wordDesktop', prior);
      else Reflect.deleteProperty(window, 'wordDesktop');
    }
  });
  expect(result).toEqual([true, ...Array(8).fill(false)]);
});

test('measured cell baselines may differ by at most one physical Windows pixel', async ({ page }) => {
  await page.goto('/');
  const result = await page.evaluate(async () => {
    const { hwpCellTerminalLayout } = await import('/src/hwp-cell-terminal.ts');
    const { hwpWrapFingerprint } = await import('/src/hwp-text-advances.ts');
    const desktop = Object.getOwnPropertyDescriptor(window, 'wordDesktop');
    const ratio = Object.getOwnPropertyDescriptor(window, 'devicePixelRatio');
    const original = Element.prototype.getBoundingClientRect;
    const table = document.createElement('table');
    table.dataset.hwpCenteredBorders = 'continuation';
    table.dataset.hwpHeaderEdge = 'true';
    const cell = table.insertRow().insertCell();
    const p = document.createElement('p');
    p.style.cssText = 'margin:0;font:16px/20px Arial;width:64px';
    p.innerHTML = '<span>MMMM MMMM</span>';
    p.dataset.hwpSourceWrap = JSON.stringify({ fingerprint: hwpWrapFingerprint('MMMM MMMM'), ends: [4, 8],
      cellInk: { outer: 64, textWidth: 64, scale: 80, indent: 0, fonts: ['Arial'],
        styles: [[9, 0, 24, 0]], words: [[4, 422], [5, 32], [9, 422]], lines: [5, 9] } });
    cell.append(p);
    document.body.append(table);
    let probes = 0;
    Element.prototype.getBoundingClientRect = function () {
      const box = original.call(this);
      if (!(this instanceof HTMLParagraphElement && this.style.position === 'fixed' &&
          (this.firstElementChild as HTMLElement)?.style.lineHeight === '16px' && this.textContent?.startsWith('MMMM'))) return box;
      probes++;
      return new DOMRect(box.x, box.y, box.width, 16.78);
    };
    const allowed = (platform: string, dpi: number) => {
      Object.defineProperty(window, 'wordDesktop', { value: { platform }, configurable: true });
      Object.defineProperty(window, 'devicePixelRatio', { value: dpi, configurable: true });
      return !!hwpCellTerminalLayout(p, 16, 20, 16);
    };
    try {
      const values = [allowed('win32', 1.25), allowed('darwin', 1.25), allowed('linux', 1.25),
        allowed('win32', 1.5), allowed('win32', 1.25)];
      table.dataset.hwpTableContinuation = '{}';
      values.push(allowed('win32', 1.25));
      delete table.dataset.hwpTableContinuation;
      // The editor can keep the split rule on the table node alone.
      values.push(!!hwpCellTerminalLayout(p, 16, 20, 16, document.createRange(), true));
      p.firstElementChild!.textContent = 'MMMM NNNN';
      values.push(allowed('win32', 1.25));
      return { probes, values };
    } finally {
      Element.prototype.getBoundingClientRect = original;
      if (desktop) Object.defineProperty(window, 'wordDesktop', desktop);
      else Reflect.deleteProperty(window, 'wordDesktop');
      if (ratio) Object.defineProperty(window, 'devicePixelRatio', ratio);
      else Reflect.deleteProperty(window, 'devicePixelRatio');
      table.remove();
    }
  });
  expect(result.probes).toBeGreaterThan(1);
  expect(result.values).toEqual([true, false, false, false, true, false, false, false]);
});

test('a tall labelled cell recovers its lost line only while the measured text and width still match', async ({ page }) => {
  await page.goto('/');
  const result = await page.evaluate(async () => {
    const { hwpWrapFingerprint } = await import('/src/hwp-text-advances');
    const { layoutTallCellBreaks } = await import('/src/hwp-tall-cell-lines');
    const text = '가나다라 마바사아';
    return ['original', 'edit', 'width', 'exact', 'short', 'nested', 'manual', 'single', 'split'].map(mode => {
      const t = document.createElement('table');
      t.style.cssText = 'width:400px;table-layout:fixed;border:0;border-spacing:0';
      const row = t.insertRow();
      row.dataset.rowSplit = 'allow';
      row.dataset.hwpGridRow = 'true';
      row.style.height = mode === 'short' ? '200px' : '1600px';
      if (mode === 'exact') row.dataset.wordRowRule = 'exact';
      if (mode === 'split') row.dataset.hwpSplitRowMinimum = JSON.stringify({
        height: 1600, fragment: 230, widths: [200, 200], fingerprint: 'a'.repeat(16),
      });
      if (mode !== 'single') row.insertCell().textContent = '구분';
      const cell = row.insertCell();
      cell.style.cssText = 'border:0;padding:2px';
      const p = document.createElement('p');
      p.style.cssText = 'font:16px/24px sans-serif;margin:0';
      p.textContent = text;
      cell.append(p);
      document.body.append(t);
      p.dataset.hwpSourceWrap = JSON.stringify({
        ends: [4, 8], fingerprint: hwpWrapFingerprint(text),
        cellWidth: { outer: cell.getBoundingClientRect().width, text: p.getBoundingClientRect().width },
      });
      if (mode === 'edit') p.textContent = '가나다라 마바사자';
      if (mode === 'width') t.style.width = '420px';
      if (mode === 'manual') p.append(document.createElement('br'));
      if (mode === 'nested') cell.append(document.createElement('table'));
      layoutTallCellBreaks(t, 900);
      const value = [p.textContent, p.querySelectorAll('br').length, p.offsetHeight];
      t.remove();
      return value;
    });
  });
  expect(result[0]).toEqual(['가나다라 마바사아', 1, 48]);
  expect(result.slice(1).map(v => v[1])).toEqual([0, 0, 0, 0, 0, 1, 0, 0]);
});

test('an editor-only line in a tall HWP cell follows zoom, typing and undo', async ({ page }) => {
  await page.goto('/');
  const result = await page.locator('.document-stack .ProseMirror').evaluate(async root => {
    const { hwpWrapFingerprint } = await import('/src/hwp-text-advances.ts');
    const editor = (root as HTMLElement & { editor: import('@tiptap/core').Editor }).editor;
    const text = '가나다라 마바사아';
    const wait = async () => { for (let i = 0; i < 8; i++) await new Promise(requestAnimationFrame); };
    const frame = root.closest<HTMLElement>('[data-page-height]')!.dataset;
    const height = Number(frame.pageHeight) - Number(frame.bottomMargin) / 2;
    const load = (wrap = '') => {
      const content = '<table><tr data-hwp-grid-row="true" data-row-split="allow" style="height:' + height + 'px">' +
        '<td colwidth="120"><p>구분</p></td><td colwidth="240"><p data-hwp-source-wrap="' + wrap.replaceAll('"', '&quot;') +
        '" style="line-height:24px;font-size:12pt;margin:0">' + text + '</p></td></tr></table><p></p>';
      editor.chain().setMeta('addToHistory', false).setContent(content).run();
    };
    const target = () => root.querySelector<HTMLElement>('td:last-child p')!;
    load();
    await document.fonts.ready;
    await wait();
    const first = target();
    const proof = { ends: [4, 8], fingerprint: hwpWrapFingerprint(text),
      cellWidth: { outer: first.parentElement!.getBoundingClientRect().width, text: first.getBoundingClientRect().width } };
    load(JSON.stringify(proof));
    await wait();
    const count = () => target().querySelectorAll('br[data-hwp-editor-break]').length;
    const values = [count()];
    const stack = root.closest<HTMLElement>('.document-stack')!;
    const transform = stack.style.transform;
    try {
      stack.style.transform = 'scale(1.25)';
      editor.view.dispatch(editor.state.tr.setMeta('addToHistory', false));
      await wait();
      values.push(count());
      const at = editor.view.posAtDOM(target(), 0);
      editor.view.dispatch(editor.state.tr.insertText('나', at, at + 1));
      values.push(count());
      await wait();
      values.push(count());
      editor.commands.undo();
      await wait();
      values.push(count());
      return { values, plain: target().textContent, html: editor.getHTML().includes('<br') };
    } finally { stack.style.transform = transform; }
  });
  expect(result.values).toEqual([1, 1, 0, 0, 1]);
  expect(result.plain).toBe('가나다라 마바사아');
  expect(result.html).toBe(false);
});

test('a multi-page anchored cell restores an unchanged two-line hanging item even with a small row minimum', async ({ page }) => {
  await page.goto('/');
  const result = await page.evaluate(async () => {
    const { hwpWrapFingerprint } = await import('/src/hwp-text-advances');
    const { layoutTallCellBreaks } = await import('/src/hwp-tall-cell-lines');
    return ['original', 'text', 'width', 'indent', 'anchor', 'short', 'rows'].map(mode => {
      const t = document.createElement('table');
      t.style.cssText = 'width:400px;table-layout:fixed;border:0;border-spacing:0';
      if (mode !== 'anchor') t.dataset.tableAnchor = JSON.stringify({
        reference: 'paragraph', horizontal: 'margin', x: 2, y: 8, bottom: 2,
      });
      const row = t.insertRow();
      row.dataset.rowSplit = 'allow';
      row.style.height = '4px';
      const cell = row.insertCell();
      cell.style.cssText = 'border:0;padding:2px;vertical-align:top';
      cell.innerHTML = '<p style="font:16px/24px sans-serif;margin:0 0 0 24px;text-indent:-24px">가나다라 마바사아</p>';
      if (mode !== 'short') cell.appendChild(document.createElement('p')).style.height = '1200px';
      if (mode === 'rows') t.insertRow().insertCell().textContent = '다음 행';
      const p = cell.firstElementChild as HTMLParagraphElement;
      document.body.append(t);
      p.dataset.hwpSourceWrap = JSON.stringify({
        ends: [4, 8], fingerprint: hwpWrapFingerprint(p.textContent!),
        cellWidth: { outer: cell.getBoundingClientRect().width, text: p.getBoundingClientRect().width },
      });
      if (mode === 'text') p.textContent = '가나다라 마바사자';
      if (mode === 'width') t.style.width = '420px';
      if (mode === 'indent') p.style.textIndent = '0';
      layoutTallCellBreaks(t, 900);
      const value = p.querySelectorAll('br').length;
      t.remove();
      return value;
    });
  });
  expect(result).toEqual([1, 0, 0, 0, 0, 0, 0]);
});
