import { expect, test } from '@playwright/test';
import { hwpWrapFingerprint, normalizeHwpWrapText, parseHwpSourceWrap } from '../src/hwp-text-advances';

const text = 'ABCD EFGH IJKLMN';

test('a stored scaled cell line requires one line, a real width, and an authored scale', () => {
  const label = '결산 보고';
  const proof = {
    fingerprint: hwpWrapFingerprint(label), ends: [normalizeHwpWrapText(label).length],
    cellWidth: { outer: 100, text: 98 }, scaledCellLine: { scale: 97, size: 16, rowHeight: 30 },
  };
  const parse = (value: unknown) => parseHwpSourceWrap(JSON.stringify(value));
  expect(parse(proof)).toEqual(proof);
  expect(parse({ ...proof, ends: [2, 4] })).toBeUndefined();
  expect(parse({ ...proof, cellWidth: undefined })).toBeUndefined();
  expect(parse({ ...proof, scaledCellLine: { ...proof.scaledCellLine, scale: 100 } })).toBeUndefined();
  expect(parse({ ...proof, scaledCellLine: { ...proof.scaledCellLine, rowHeight: 14 } })).toBeUndefined();
  expect(parse({ ...proof, singleCellLine: true })).toBeUndefined();
});

test('a compressed hanging cell line keeps its own width and releases it after edits', async ({ page }) => {
  await page.goto('/');
  const result = await page.evaluate(async () => {
    const {layoutCellCharacterScale} = await import('/src/cell-character-scale.ts');
    const {hwpWrapFingerprint} = await import('/src/hwp-text-advances.ts');
    const root = document.createElement('div'), label = 'Two editable runs';
    return ['original', 'text', 'cell width', 'indent', 'scale', 'no proof'].map(mode => {
      root.innerHTML = `<table><colgroup><col style="width:120px"></colgroup><tbody><tr>
        <td colwidth="${mode === 'cell width' ? 140 : 120}"><p>Intro</p><p>
        </p></td></tr></tbody></table>`;
      const paragraph = root.querySelectorAll('p')[1];
      paragraph.style.marginLeft = '12px';
      paragraph.style.textIndent = mode === 'indent' ? '-8px' : '-12px';
      paragraph.innerHTML = '<span style="--word-character-scale:97">Two </span>' +
        '<span style="--word-character-scale:' + (mode === 'scale' ? 93 : 97) + '">editable runs</span>';
      if (mode === 'text') paragraph.lastElementChild!.textContent += '!';
      if (mode !== 'no proof') paragraph.dataset.hwpSourceWrap = JSON.stringify({
        fingerprint: hwpWrapFingerprint(label), ends: [15], cellWidth: {outer: 120, text: 117},
        scaledCellLine: {scale: 97, size: 12, rowHeight: 36, hanging: 12},
      });
      layoutCellCharacterScale(root);
      return paragraph.style.transform;
    });
  });
  expect(result).toEqual(['scaleX(0.97)', '', '', '', '', '']);
});

test('recover a source line only in a fixed cell with room for the painted glyphs', async ({ page }) => {
  await page.goto('/');
  await page.getByRole('textbox', { name: '문서 편집 영역', exact: true }).waitFor();
  const rows = await page.evaluate(async ({ text, fingerprint, end }) => {
    const { layoutHwpSingleCellLines } = await import('/src/hwp-source-cell-lines.ts');
    const root = document.createElement('div');
    root.className = 'tiptap';
    document.body.append(root);
    try {
      return ['native', 'stored', 'change-text', 'change-width', 'overflows', 'autofit'].map(mode => {
        const width = mode === 'overflows' ? 116 : 125;
        root.innerHTML = `<table style="width:${width}px; table-layout:fixed; border-collapse:collapse; margin:0">
          <colgroup><col style="width:${width}px"></colgroup>
          <tbody><tr><td style="border:0;padding:0 7px 0 5px">
            <p style="margin:0;line-height:16px">heading</p>
            <p style="margin:0;line-height:16px;font-family:'Courier New',monospace;font-size:12px">${text}</p>
          </td></tr></tbody>
        </table>`;
        const table = root.querySelector('table')!;
        const caption = table.querySelector('td > p:last-child') as HTMLParagraphElement;
        if (mode === 'stored') table.dataset.wordTableLayout = 'fixed';
        if (mode === 'autofit') table.dataset.wordTableLayout = 'autofit';
        if (mode === 'change-text') caption.append('!');
        caption.dataset.hwpSourceWrap = JSON.stringify({ fingerprint, ends: [end], singleCellLine: true,
          cellWidth: { outer: width + (mode === 'change-width' ? 3 : 0), text: width - 12 } });
        const before = caption.getBoundingClientRect();
        layoutHwpSingleCellLines(table);
        const after = caption.getBoundingClientRect();
        return { mode, literal: caption.textContent, width: after.width, beforeWidth: before.width,
          applied: caption.style.whiteSpace === 'pre', before: before.height, after: after.height };
      });
    } finally { root.remove(); }
  }, { text, fingerprint: hwpWrapFingerprint(text), end: normalizeHwpWrapText(text).length });
  expect(rows.every(row => row.width === row.beforeWidth && row.literal === (row.mode === 'change-text' ? text + '!' : text))).toBe(true);
  expect(rows.filter(row => row.applied).map(row => row.mode)).toEqual(['native', 'stored']);
  expect(rows.filter(row => row.applied).every(row => row.after < row.before)).toBe(true);
  expect(rows.filter(row => !row.applied).every(row => row.after === row.before)).toBe(true);
});

for (const header of [false, true]) test(`an editable source ${header ? 'header' : 'caption'} keeps its click target and releases the line on edit`, async ({ page }) => {
  await page.goto('/');
  const editor = page.getByRole('textbox', { name: '문서 편집 영역', exact: true });
  await editor.waitFor();
  const literal = header ? 'A B' : 'ABCD EFGH IJKLMN XY';
  await page.evaluate(text => document.fonts.load('12px "Studio Text"', text).then(() => {}), literal);
  await editor.evaluate((root, { literal, fingerprint, end, header }) => {
    const view = (root as HTMLElement & { editor: import('@tiptap/core').Editor }).editor;
    const tag = header ? 'th' : 'td', width = header ? 47 : 139;
    const proof = JSON.stringify({ fingerprint, ends: [end], [header ? 'singleHeaderLine' : 'singleCellLine']: true,
      cellWidth: { outer: width, text: width - 7 } }).replace(/"/g, '&quot;');
    view.chain().setMeta("addToHistory", false).setContent(`<table data-word-table-layout="fixed" style="width:${width}px;table-layout:fixed">
      <tbody><tr><${tag} colwidth="${width}" style="padding:0 3.5px;">
        ${header ? '' : '<p style="margin:0;line-height:18px">heading</p>'}
        <p data-hwp-source-wrap="${proof}" style="margin:0;text-align:center;line-height:${header ? '31' : '18'}px;font-family:Studio Text;font-size:${header ? '24' : '12'}px">${literal}</p>
      </${tag}></tr></tbody></table>`).run();
  }, { literal, fingerprint: hwpWrapFingerprint(literal), end: normalizeHwpWrapText(literal).length, header });
  const caption = editor.locator('p[data-hwp-source-wrap]');
  await expect(caption).toHaveAttribute('data-hwp-editor-single-cell-line', 'true');
  await expect(caption).toHaveText(literal);
  await caption.scrollIntoViewIfNeeded();
  const head = await caption.evaluate(node => {
    const tiptap = node.closest('.tiptap') as HTMLElement & { editor: import('@tiptap/core').Editor };
    const range = document.createRange();
    const last = node.lastChild as Text;
    range.setStart(last, last.length - 1);
    range.setEnd(last, last.length);
    const box = range.getBoundingClientRect();
    const edge = node.parentElement!.getBoundingClientRect().right;
    return { pen: tiptap.editor.view.posAtDOM(last, last.length),
      x: box.right - Math.min(2, box.width * .3), y: (box.top + box.bottom) / 2, edge };
  });
  expect(head.edge - head.x).toBeLessThan(5);
  await page.mouse.move(head.x, head.y);
  await page.mouse.click(head.x, head.y);
  const selection = () => editor.evaluate(root =>
    (root as HTMLElement & { editor: import('@tiptap/core').Editor }).editor.state.selection.from);
  if (await selection() === head.pen - 1) await page.keyboard.press('ArrowRight');
  await expect.poll(selection).toBe(head.pen);
  await page.keyboard.insertText(' added');
  await expect(caption).toHaveText(`${literal} added`);
  await expect(caption).not.toHaveAttribute('data-hwp-editor-single-cell-line', 'true');
  await page.keyboard.press('ControlOrMeta+z');
  await expect(caption).toHaveText(literal);
  await expect(caption).toHaveAttribute('data-hwp-editor-single-cell-line', 'true');
});

test('a centered caption fits a fractional print cell and releases its temporary indent', async ({ page }) => {
  await page.goto('/');
  await page.getByRole('textbox', { name: '문서 편집 영역', exact: true }).waitFor();
  const result = await page.evaluate(async ({ text, fingerprint, end }) => {
    const { layoutHwpSingleCellLines, clearHwpSingleCellLineProjection } = await import('/src/hwp-source-cell-lines.ts');
    const root = document.createElement('div');
    root.className = 'tiptap';
    document.body.append(root);
    try {
      root.innerHTML = '<table data-word-table-layout="fixed" style="table-layout:fixed;border-collapse:collapse;margin:0"><colgroup><col></colgroup><tbody><tr><td style="border:0;padding:0 6px"><p>Label</p><p style="text-align:center;font:12px/18px monospace;margin:0"></p></td></tr></tbody></table>';
      const table = root.querySelector('table')!;
      const cell = table.rows[0].cells[0];
      const caption = cell.lastElementChild as HTMLParagraphElement;
      caption.textContent = text;
      const range = document.createRange();
      range.selectNodeContents(caption);
      caption.style.whiteSpace = 'pre';
      const cellWidth = Math.ceil(range.getBoundingClientRect().width) + 0.25;
      const width = cellWidth + 'px';
      table.style.width = width;
      table.querySelector('col')!.style.width = width;
      caption.style.whiteSpace = '';
      caption.dataset.hwpSourceWrap = JSON.stringify({ fingerprint, ends: [end], singleCellLine: true,
        cellWidth: { outer: cellWidth, text: cellWidth - 12 } });
      const before = caption.getBoundingClientRect();
      layoutHwpSingleCellLines(table, true);
      range.selectNodeContents(caption);
      const line = range.getBoundingClientRect(), box = cell.getBoundingClientRect();
      const fits = line.left >= box.left && line.right <= box.right;
      const indent = parseFloat(caption.style.textIndent), projected = caption.getBoundingClientRect();
      clearHwpSingleCellLineProjection(root);
      return { fits, indent, single: projected.height < before.height, literal: caption.textContent,
        sameWidth: before.width === projected.width, restored: caption.getBoundingClientRect().height === before.height &&
          caption.style.whiteSpace === '' && caption.style.textIndent === '' };
    } finally { root.remove(); }
  }, { text, fingerprint: hwpWrapFingerprint(text), end: normalizeHwpWrapText(text).length });
  expect(result.indent).toBeLessThan(0);
  expect(result).toMatchObject({ fits: true, single: true, literal: text, sameWidth: true, restored: true });
});

test('a multiline hanging cell restores the painted ends only while the text and dimensions match', async ({page}) => {
  await page.goto('/');
  const results = await page.evaluate(async () => {
    const {layoutHwpPaintedHangingLines} = await import('/src/hwp-source-cell-lines.ts');
    const {paragraphLineOffsets} = await import('/src/paragraph-fragments.ts');
    const {hwpWrapFingerprint} = await import('/src/hwp-text-advances.ts');
    const root = document.createElement('div');
    document.body.append(root);
    const label = 'ABCDEFGH IJKLMNOP QRSTUVWX YZabcdef';
    // Windows and macOS use different default monospace faces. Set the
    // test column between the natural and the 80% two-line widths.
    const metric = document.createElement('canvas').getContext('2d')!;
    metric.font = '16px monospace';
    const line = metric.measureText('ABCDEFGH IJKLMNOP').width;
    try {
      return ['source', 'edited', 'width', 'ends', 'indent', 'already fits', 'fixed height'].map(mode => {
        const width = Math.round(line * (mode === 'already fits' ? 1.12 : .9)) + 12;
        root.innerHTML = '<table style="table-layout:fixed;border-collapse:collapse"><colgroup><col></colgroup>' +
          '<tbody><tr><td style="padding:1px 2px;border:0;height:64px"><p style="margin:0;height:14px">A</p>' +
          '<p style="margin:0 0 0 8px;text-indent:-8px;text-align:left;font:16px/20px monospace">' +
          '<span style="--word-character-scale:80"></span></p></td></tr></tbody></table>';
        const table = root.querySelector('table')!;
        table.style.width = width + 'px';
        table.querySelector('col')!.style.width = width + 'px';
        if (mode === 'fixed height') table.rows[0].dataset.wordRowRule = 'exact';
        const target = () => table.querySelector<HTMLParagraphElement>('p:last-child')!;
        const before = target();
        before.firstElementChild!.textContent = mode === 'edited' ? label + '!' : label;
        if (mode === 'indent') before.style.textIndent = '-5px';
        before.dataset.hwpSourceWrap = JSON.stringify({fingerprint: hwpWrapFingerprint(label),
          ends: [mode === 'ends' ? 15 : 16, 32], cellWidth: {outer: width + (mode === 'width' ? 4 : 0), text: width - 12},
          scaledCellLine: {scale: 80, size: 16, rowHeight: 60, hanging: 8}});
        const lines = paragraphLineOffsets(before).length + 1;
        layoutHwpPaintedHangingLines(table);
        return {lines, after: paragraphLineOffsets(target()).length + 1, applied: target().style.transform,
          preserved: target().textContent === before.textContent};
      });
    } finally { root.remove(); }
  });
  expect(results[0].lines).toBeGreaterThan(2);
  expect(results[0]).toMatchObject({after: 2, applied: 'scaleX(0.8)', preserved: true});
  expect(results[5].lines).toBe(2);
  for (const control of results.slice(1)) expect(control).toMatchObject({after: control.lines, applied: '', preserved: true});
});

test('both DOCX saves retain multiline hanging cell geometry without fixed-space metadata', async ({page}) => {
  await page.goto('/');
  const stored = await page.evaluate(async () => {
    const {exportDocx, importFile} = await import('/src/document-io.ts');
    const {parseDocumentHtml} = await import('/src/extensions.ts');
    const {hwpWrapFingerprint} = await import('/src/hwp-text-advances.ts');
    const text = 'Editable cell text';
    const proof = {fingerprint: hwpWrapFingerprint(text), ends: [8, 16], cellWidth: {outer: 140, text: 124},
      scaledCellLine: {scale: 97, size: 14, rowHeight: 80, hanging: 12}};
    const root = document.createElement('div');
    root.innerHTML = '<table><tbody><tr><td><p>Label</p><p></p></td></tr></tbody></table>';
    const target = root.querySelectorAll('p')[1];
    target.textContent = text;
    target.dataset.hwpSourceWrap = JSON.stringify(proof);
    const base = await importFile(new File(['Label'], 'layout.txt'));
    let doc = {...base.document, content: parseDocumentHtml(root.innerHTML)};
    const observations = [];
    for (let i = 0; i < 2; i++) {
      const file = new File([await exportDocx(doc)], 'hanging-cell.docx');
      const imported = await importFile(file);
      root.innerHTML = imported.html!;
      const restored = [...root.querySelectorAll('td p')].find(p => p.textContent === text);
      observations.push(restored?.getAttribute('data-hwp-source-wrap') ? JSON.parse(restored.getAttribute('data-hwp-source-wrap')!) : null);
      doc = {...imported.document, content: parseDocumentHtml(root.innerHTML)};
    }
    return {proof, observations};
  });
  expect(stored.observations).toEqual([stored.proof, stored.proof]);
});

test('nested script spans retain the HWP screen distance and write the authored DOCX twip through two saves', async ({page}) => {
  await page.goto('/');
  const stages = await page.evaluate(async () => {
    const { exportDocx, importFile } = await import('/src/document-io.ts');
    const { parseDocumentHtml } = await import('/src/extensions.ts');
    const { sanitizeImportedHtml } = await import('/src/document-html.ts');
    const outer = '<span data-hwp-source-tracking="1100:-11" style="font-size:11pt;letter-spacing:-0.7px">';
    const samples = ['<span style="font-family:serif">원문</span>', '<span style="font-size:12pt">크기 변경</span>',
      '<span style="letter-spacing:-0.6px">자간 변경</span>'];
    const html = samples.map(run => '<p>' + outer + run + '</span></p>').join('');
    const base = await importFile(new File(['sample'], 'sample.txt'));
    let doc = {...base.document, content:parseDocumentHtml(sanitizeImportedHtml(html).html)};
    const result = [];
    for (let stage = 0; stage <= 2; stage++) {
      result.push(doc.content.content?.map(paragraph =>
        paragraph.content?.[0]?.marks?.find(mark => mark.type === 'textStyle')?.attrs?.letterSpacing));
      if (stage === 2) break;
      const reopened = await importFile(new File([await exportDocx(doc)], 'spacing.docx'));
      doc = {...reopened.document, content:parseDocumentHtml(reopened.html!)};
    }
    return result;
  });
  expect(stages).toEqual([
    ['-0.7px', '-0.7px', '-0.6px'],
    ['-0.55pt', '-0.5pt', '-0.45pt'],
    ['-0.55pt', '-0.5pt', '-0.45pt'],
  ]);
});
