import { expect, test } from '@playwright/test';
import { writeFile } from 'node:fs/promises';
import { rowInsidePaintedMerge, sourceColumnRuns, sourceJustifiedCellRuns } from '../src/hwp/source-column-runs';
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

test('a mixed script label uses native widths only for contiguous, matching, one-line runs', () => {
  const first = { secIdx: 0, paraIdx: 4, charStart: 0, x: 10, y: 40, h: 16, w: 20,
    fontFamily: 'Arial', fontSize: 16, ratio: .9, letterSpacing: 0, text: 'A\u00a0' };
  const second = { ...first, fontFamily: 'Georgia', charStart: 2, x: 30, w: 45, text: '기간 ' };
  const third = { ...first, ratio: 1, fontFamily: 'Times New Roman', charStart: 5, x: 75, w: 15, text: '30' };
  const last = { ...second, charStart: 7, x: 90, w: 30, text: '일' };
  function read(number = third, end = last) {
    const reader = { getPageInfo: () => JSON.stringify({ columns: [{},{}] }),
      getPageTextLayout: () => JSON.stringify({ runs: [first, second, number, end] }),
      getParagraphLineMetrics: () => JSON.stringify({ stored: true, controlCount: 0, lines: [{ textStart: 0, width: 110 }] }) };
    return sourceColumnRuns(reader as never)(0, 0, 4, 'A\u00a0기간 30일', -12);
  }
  const valid = read();
  expect(valid?.authoredColumnRuns?.runs.map(run => run.scale ?? valid.authoredColumnRuns!.scale)).toEqual([90,90,100,90]);
  expect(parseHwpSourceWrap(JSON.stringify(valid))).toEqual(valid);
  expect(read({ ...third, y: 41 })).toBeUndefined();
  expect(read({ ...third, charStart: 4 })).toBeUndefined();
  expect(read({ ...third, ratio: 1.2 })).toBeUndefined();
  expect(read(third, { ...last, w: 31 })).toBeUndefined();
});

test('two-column line tracking follows the source text and current column width across two DOCX saves', async ({ page }, info) => {
  await page.goto('/');
  const data = await page.evaluate(async () => {
    const { fitHwpColumnRuns } = await import('/src/hwp-column-run-layout.ts');
    const { hwpWrapFingerprint, normalizeHwpWrapText } = await import('/src/hwp-text-advances.ts');
    const { defaultPage } = await import('/src/types.ts');
    const { generateHTML } = await import('/node_modules/.vite/deps/@tiptap_react.js');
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

test('single-line neighbours must touch a physically spanning cell on the same sheet', () => {
  const merge = { pageIndex: 2, x: 10, y: 40, w: 30, h: 100 };
  const near = { pageIndex: 2, x: 40, y: 66, w: 42, h: 24 };
  const far = { ...near, x: 82, w: 18 };
  expect(rowInsidePaintedMerge(merge, [near, far])).toBe(true);
  expect(rowInsidePaintedMerge(merge, [far])).toBe(false);
  for (const changed of [{ pageIndex: 3 }, { y: 40 }, { y: 116 }, { x: 36 }, { w: 0 }, { h: 0 }])
    expect(rowInsidePaintedMerge(merge, [{ ...near, ...changed }])).toBe(false);
  expect(rowInsidePaintedMerge(merge, [near, { ...far, h: 25 }])).toBe(false);
});

test('a justified table line retains the painted widths only when both native cell edges are witnessed', () => {
  const parts = [
    { x: 18, w: 21, charStart: 0, text: 'A. ', fontFamily: 'Arial' },
    { x: 39, w: 79, charStart: 3, text: 'Second face', fontFamily: 'Georgia' },
  ].map(run => ({ ...run, secIdx: 0, parentParaIdx: 4, cellPath: [{ controlIndex: 0, cellIndex: 1, cellParaIndex: 0 }],
    y: 22, h: 16, ratio: .95, fontSize: 16, letterSpacing: 0, bold: false, italic: false }));
  const doc = { getParagraphLineMetrics: () => JSON.stringify({ stored: true, controlCount: 0, lines: [{ textStart: 0, width: 100 }] }),
    getTextInCellByPath: () => 'A. Second face' };
  const prove = (runs = parts, outer = 116, indent = 0, alignedLeft = false) => sourceJustifiedCellRuns(doc as never, [0,4,0,1,0],
    { x: 10, y: 12, w: outer, h: 40 }, 8, 8, runs, indent, alignedLeft);
  const proof = prove();
  expect(proof?.authoredCellRuns?.runs.map(run => run.width)).toEqual([21,79]);
  expect(parseHwpSourceWrap(JSON.stringify(proof))).toEqual(proof);
  expect(prove(parts,116,-16)?.authoredCellRuns?.indent).toBe(-16);
  expect(prove(parts,116,16)).toBeUndefined();
  expect(prove(parts.map(run => ({ ...run, y: 3 })))).toBeUndefined();
  expect(prove(parts,118)).toBeUndefined();
  expect(prove([parts[0],{...parts[1],charStart:4}])).toBeUndefined();
  expect(prove([parts[0],{...parts[1],bold:true}])).toBeUndefined();
  expect(prove([parts[0],{...parts[1],y:44}])).toBeUndefined();
  expect(parseHwpSourceWrap(JSON.stringify({ ...proof, cellWidth: { outer:116,text:99 } }))).toBeUndefined();
  const insetRuns = [{ ...parts[0], x: 17, w: 22 }, { ...parts[1], w: 80 }];
  const inset = prove(insetRuns, 116, 0, true);
  expect(inset?.authoredCellRuns?.leftInset).toBe(7);
  expect(inset?.authoredCellRuns?.width).toBe(102);
  expect(inset?.cellWidth?.text).toBe(100);
  expect(parseHwpSourceWrap(JSON.stringify(inset))).toEqual(inset);
  expect(prove(insetRuns)).toBeUndefined();
  expect(prove(parts, 116, 0, true)).toBeUndefined();
  expect(prove([{ ...insetRuns[0], x: 16, w: 23 }, insetRuns[1]], 116, 0, true)).toBeUndefined();
  expect(parseHwpSourceWrap(JSON.stringify({ ...inset, authoredCellRuns: { ...inset?.authoredCellRuns, leftInset: 4 } }))).toBeUndefined();
});

for (const hanging of [0,16]) test(`editable table run widths preserve horizontal scale with a ${hanging}px hanging indent`, async ({page}) => {
  await page.goto('/');
  const result = await page.evaluate(async (hanging) => {
    const { fitJustifiedCellRuns, justifiedCellRunWidth } = await import('/src/hwp-column-run-layout.ts');
    const { paragraphLineOffsets } = await import('/src/paragraph-fragments.ts');
    const { hwpWrapFingerprint, normalizeHwpWrapText } = await import('/src/hwp-text-advances.ts');
    const host = document.createElement('div');
    host.style.cssText = 'position:absolute;left:-5000px;top:0;visibility:hidden';
    host.className = 'tiptap';
    document.body.append(host);
    try {
      host.innerHTML = '<table style="table-layout:fixed;border-collapse:collapse"><colgroup><col></colgroup><tbody><tr><td style="padding:4px 8px;border:1px solid black"><p style="text-align:justify;line-height:22px;text-indent:0;width:105.2631579%;transform:scaleX(.95);transform-origin:left center"><span style="font:16px Arial;--word-character-scale:95">Q. </span><span style="font:16px Georgia;--word-character-scale:95">An editable example</span></p></td></tr></tbody></table>';
      const table=host.querySelector('table')!, col=host.querySelector('col')!, cell=host.querySelector('td')!, p=cell.querySelector('p')!;
      if (hanging) {
        p.style.marginLeft = hanging + 'px';
        p.style.textIndent = -hanging / .95 + 'px';
        p.style.width = `calc(105.2631579% - ${hanging / .95}px)`;
      }
      table.style.width = '500px'; col.style.width = '499px';
      const range = document.createRange();
      const widths = Array.from(p.children, span => { range.selectNodeContents(span); return range.getBoundingClientRect().width; });
      const width = Math.floor(widths[0] + widths[1]) - 8;
      table.style.width = (width + 16) + 'px'; col.style.width = (width + 16) + 'px';
      const outer = cell.getBoundingClientRect().width;
      const source = {width, indent:-hanging, scale:95, runs:Array.from(p.children, (span,i) => ({
        length:span.textContent!.length, font:i?'Georgia':'Arial', size:24, spacing:0,
        width:i ? width-widths[0] : widths[0]
      }))};
      const text=p.textContent!;
      const proof={fingerprint:hwpWrapFingerprint(text),ends:[normalizeHwpWrapText(text).length],
        authoredCellRuns:source,cellWidth:{outer,text:width}};
      p.dataset.hwpSourceWrap = JSON.stringify(proof);
      const initial = paragraphLineOffsets(p).length + 1;
      const delta = justifiedCellRunWidth(p,1);
      const untouched = p.outerHTML;
      const values = delta === undefined ? null : fitJustifiedCellRuns(p,delta);
      const lines = paragraphLineOffsets(p).length + 1;
      range.selectNodeContents(p);
      const ink = [...range.getClientRects()].every(b => b.right<=cell.getBoundingClientRect().right);
      cell.innerHTML=untouched;
      const edited=cell.querySelector('p')!;edited.firstElementChild!.textContent='Z. ';
      const stale=fitJustifiedCellRuns(edited,delta ?? 0);
      col.style.width='220px';table.style.width='221px';
      return {initial, lines, fitted:!!values, ink, stale:!!stale, resized:justifiedCellRunWidth(edited,1)!==undefined};
    } finally {host.remove();}
  },hanging);
  expect(result).toEqual({initial:2,lines:1,fitted:true,ink:true,stale:false,resized:false});
});
