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
