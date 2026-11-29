import { expect, test } from '@playwright/test';
import { writeFile } from 'node:fs/promises';
import { sourceColumnRuns } from '../src/hwp/source-column-runs';
import { parseHwpSourceWrap } from '../src/hwp-text-advances';

test('only one stored native line with two contiguous body runs supplies column widths', () => {
  const label = 'A\u00a0', answer = 'First choice';
  const first = { secIdx: 0, paraIdx: 4, charStart: 0, x: 10, y: 40, h: 16, w: 20,
    fontFamily: 'Arial', fontSize: 16, ratio: .9, letterSpacing: 0, text: label };
  const second = { ...first, charStart: label.length, x: 30, w: 90, fontFamily: 'Georgia', text: answer };
  const metrics = { stored: true, controlCount: 0, lines: [{ textStart: 0, width: 115 }] };
  function read(parts = [first, second], line = metrics, count = 2, literal = label + answer) {
    const reader = { getPageInfo: () => JSON.stringify({ columns: Array(count).fill({}) }),
      getPageTextLayout: () => JSON.stringify({ runs: parts }), getParagraphLineMetrics: () => JSON.stringify(line) };
    return sourceColumnRuns(reader as never)(0, 0, 4, literal, -12);
  }
  const valid = read();
  expect(valid?.authoredColumnRuns?.runs.map(r => r.width)).toEqual([20, 90]);
  expect(parseHwpSourceWrap(JSON.stringify(valid))).toEqual(valid);
  expect(read([first, { ...second, x: 32 }])).toBeUndefined();
  expect(read([first, { ...second, charStart: 4 }])).toBeUndefined();
  expect(read([first, { ...second, y: 55 }])).toBeUndefined();
  expect(read([first, { ...second, fontFamily: first.fontFamily }])).toBeUndefined();
  expect(read([first, second], { ...metrics, stored: false })).toBeUndefined();
  expect(read([first, second], { ...metrics, controlCount: 1 })).toBeUndefined();
  expect(read([first, second], metrics, 1)).toBeUndefined();
  expect(read([first, second], metrics, 2, 'Different text')).toBeUndefined();
  expect(parseHwpSourceWrap(JSON.stringify({ ...valid, cellWidth: { outer: 115, text: 110 } }))).toBeUndefined();
});

test('two-column line tracking follows the source text and current column width across two DOCX saves', async ({ page }, info) => {
  await page.goto('/');
  const data = await page.evaluate(async () => {
    const { fitHwpColumnRuns } = await import('/src/hwp-column-run-layout.ts');
    const { hwpWrapFingerprint, normalizeHwpWrapText } = await import('/src/hwp-text-advances.ts');
    const { defaultPage } = await import('/src/types.ts');
    const { generateHTML } = await import('/node_modules/@tiptap/core/dist/index.js');
    const { editorExtensions, parseDocumentHtml } = await import('/src/extensions.ts');
    const { exportDocx, importFile } = await import('/src/document-io.ts');
    const host = document.createElement('div');
    host.className = 'tiptap';
    host.style.cssText = 'position:absolute;left:-10000px;top:0;visibility:hidden';
    document.body.append(host);
    try {
      const group = document.createElement('div');
      group.dataset.columnCount = '2';
      group.dataset.columnSpace = '24';
      group.style.cssText = 'column-count:2;column-fill:auto;column-gap:24px';
      const p = document.createElement('p');
      p.style.cssText = 'margin:0;text-indent:-12px;text-align:justify';
      const labels = ['A\u00a0', 'First choice and last word.'];
      labels.forEach((text, i) => {
        const span = document.createElement('span');
        span.style.cssText = 'font-family:' + (i ? 'Georgia' : 'Arial') +
          ';font-size:12pt;letter-spacing:0pt;--word-character-scale:95';
        span.textContent = text;
        p.append(span);
      });
      group.append(p);
      host.append(group);
      host.style.width = '1600px';
      const range = document.createRange();
      const natural = Array.from(p.children).map(el => {
        range.selectNodeContents(el);
        return range.getBoundingClientRect().width;
      });
      const targets = natural.map(w => w * .95);
      const width = targets[0] + targets[1] + .3;
      host.style.width = (2 * (width - 12) + 24) + 'px';
      const literal = labels.join('');
      const proof = { fingerprint: hwpWrapFingerprint(literal), ends: [normalizeHwpWrapText(literal).length],
        authoredColumnRuns: { width, indent: -12, scale: 95,
          runs: labels.map((s, i) => ({length:s.length, width:targets[i], font:i ? 'Georgia' : 'Arial', size:24, spacing:0})) } };
      p.dataset.hwpSourceWrap = JSON.stringify(proof);
      const initial = host.innerHTML;
      function receipt(change = '') {
        host.innerHTML = initial;
        const g = host.firstElementChild, subject = g.firstElementChild;
        if (change === 'text') subject.lastElementChild.append(' added');
        if (change === 'size') subject.lastElementChild.style.fontSize = '13pt';
        if (change === 'scale') subject.lastElementChild.style.setProperty('--word-character-scale', '90');
        if (change === 'width') g.style.width = '260px';
        if (['tail', 'restored-tail', 'styled-tail'].includes(change)) {
          const tail = document.createElement('span');
          tail.dataset.hwpColumnTail = 'true';
          tail.textContent = ' ';
          if (change === 'restored-tail') tail.setAttribute('style', '');
          if (change === 'styled-tail') tail.style.fontSize = '20pt';
          subject.lastElementChild.append(tail);
          const withTail = JSON.parse(subject.dataset.hwpSourceWrap);
          withTail.fingerprint = hwpWrapFingerprint(subject.textContent);
          withTail.ends = [normalizeHwpWrapText(subject.textContent).length];
          withTail.authoredColumnRuns.runs[1].length++;
          subject.dataset.hwpSourceWrap = JSON.stringify(withTail);
        }
        const tracking = () => Array.from(subject.children).map(s => s.style.letterSpacing);
        const lines = () => {
          const lines: number[] = [];
          for (const child of subject.children) {
            range.selectNodeContents(child);
            for (const box of range.getClientRects()) if (box.width > .01 && !lines.some(y => Math.abs(y - box.top) < box.height / 2)) lines.push(box.top);
          }
          return lines.length;
        };
        const before = tracking(), oldLines = lines();
        fitHwpColumnRuns(g);
        return { before, after: tracking(), oldLines, lines: lines(), available:subject.getClientRects()[0].width + 12, width, natural, targets };
      }
      const fit = receipt(), tail = receipt('tail'), restored = receipt('restored-tail');
      const changed = ['text', 'size', 'scale', 'width', 'styled-tail'].map(receipt);
      let doc = { format:'word-studio', version:1, comments:[], updatedAt:new Date().toISOString(),
        title:'Editable columns', page:defaultPage, content:parseDocumentHtml(initial) };
      const saved = [], proofs = [];
      for (let i = 0; i < 2; i++) {
        const blob = await exportDocx(doc);
        saved.push(Array.from(new Uint8Array(await blob.arrayBuffer())));
        const opened = await importFile(new File([blob], 'columns.docx'));
        doc = {...opened.document,content:parseDocumentHtml(opened.html)};
        const holder = document.createElement('div');
        holder.innerHTML = generateHTML(doc.content, editorExtensions);
        const round = holder.querySelector('p[data-hwp-source-wrap]');
        proofs.push(round && { text:round.textContent, proof:JSON.parse(round.dataset.hwpSourceWrap) });
      }
      return { fit, tail, restored, changed, literal, proof, proofs, saved };
    } finally { host.remove(); }
  });
  expect(data.fit.oldLines).toBeGreaterThan(1);
  expect(data.fit.lines, JSON.stringify(data.fit)).toBe(1);
  expect(data.fit.after).not.toEqual(data.fit.before);
  expect(data.tail.after).not.toEqual(data.tail.before);
  expect(data.restored.after).toEqual(data.tail.after);
  for (const edited of data.changed) expect(edited.after).toEqual(edited.before);
  for (const [i, output] of data.saved.entries()) {
    expect(data.proofs[i]).toEqual({text:data.literal,proof:data.proof});
    await writeFile(info.outputPath('textbox-save-column-lines-' + (i + 1) + '.docx'), Buffer.from(output));
  }
});
