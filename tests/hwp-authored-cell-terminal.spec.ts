import { expect, test } from '@playwright/test';
import { encodeHwpCellLine, parseHwpCellLine, type HwpCellLine } from '../src/hwp-cell-line';

test('the authored terminal policy is bounded and round-trips with its original height', () => {
  const quantity: HwpCellLine = { rule:'Percent', font:14.7, advance:19.1, end:14.7, base:14.7 };
  const terminal = { ...quantity, authoredTerminal:{ text:'a789ab89532bbb23',width:191,row:26.5 } };
  expect(parseHwpCellLine(encodeHwpCellLine(quantity))).toEqual(quantity);
  expect(parseHwpCellLine(encodeHwpCellLine(terminal))).toEqual(terminal);
  const centered: HwpCellLine = { ...terminal, authoredTerminal:{ ...terminal.authoredTerminal,middle:true } };
  expect(parseHwpCellLine(encodeHwpCellLine(centered))).toEqual(centered);
  expect(parseHwpCellLine(encodeHwpCellLine(terminal) + ' center')).toBeNull();
  expect(parseHwpCellLine(encodeHwpCellLine({ ...terminal, base:19.1 }))).toBeNull();
  expect(parseHwpCellLine(encodeHwpCellLine({ ...terminal, authoredTerminal:{ ...terminal.authoredTerminal, width:Infinity } }))).toBeNull();
});

test('a witnessed terminal reserves one line without changing the painted characters', async ({ page }) => {
  await page.goto('/');
  const result = await page.evaluate(async () => {
    const { hwpWrapFingerprint } = await import('/src/hwp-text-advances.ts');
    const { layoutHwpAuthoredCellTerminals } = await import('/src/hwp-authored-cell-terminal.ts');
    const body = document.createElement('div');
    body.className = 'tiptap';
    document.body.append(body);
    try {
      const source = 'Sample body text', fingerprint = hwpWrapFingerprint(source);
      return ['match','changed-text','changed-width','changed-height','two-lines','legacy','moved-top','moved-middle','middle'].map(mode => {
        const centered = mode === 'middle' || mode === 'moved-top';
        const provedCenter = mode === 'middle' || mode === 'moved-middle';
        const minimum = centered ? 25 : 26;
        body.innerHTML = `<table style="table-layout:fixed;width:200px;border-collapse:collapse"><colgroup><col style="width:200px"></colgroup>
          <tbody><tr style="height:${minimum}px"><td style="padding:5px 0 6px;vertical-align:${centered ? 'middle' : 'top'};border:0"><p style="font-size:14px;line-height:14px;margin:0"><span style="line-height:21px">${mode === 'changed-text' ? 'Sample edited text' : source}${mode === 'two-lines' ? '<br>next' : ''}</span></p></td></tr></tbody></table>`;
        const table = body.querySelector('table')!, p = table.querySelector('p')!;
        p.dataset.hwpCellLine = mode === 'legacy' ? '1 Percent 14 20 14 14' :
          `2 Percent 14 20 14 14 ${fingerprint} ${mode === 'changed-width' ? 170 : 200} ${mode === 'changed-height' ? 42 : minimum}${provedCenter ? ' middle' : ''}`;
        const range = document.createRange();
        range.selectNodeContents(p);
        const original = range.getBoundingClientRect();
        layoutHwpAuthoredCellTerminals(table);
        const painted = range.getBoundingClientRect();
        return { hasTerminal:p.style.height === '14px', text:p.textContent, inkChanged:Math.abs(original.width - painted.width) > .12 };
      });
    } finally { body.remove(); }
  });
  expect(result.map(row => row.hasTerminal)).toEqual([true,false,false,false,false,false,false,false,true]);
  expect(result[0]).toEqual({ hasTerminal:true,text:'Sample body text',inkChanged:false });
});

test('DOCX half-twip tracking keeps a witnessed two-run line editable at its wrap boundary', async ({ page }) => {
  await page.goto('/');
  const variants = await page.evaluate(async () => {
    const { fitCellRunTracking } = await import('/src/hwp-cell-line-export.ts');
    const { hwpWrapFingerprint } = await import('/src/hwp-text-advances.ts');
    const root = document.createElement('div');
    root.style.cssText = 'position:absolute;left:0;top:0;width:700px';
    document.body.append(root);
    try {
      const texts = ['Measured text ends ', 'Editable text follows'];
      root.innerHTML = '<table style="border-collapse:collapse;table-layout:fixed;width:500px"><tbody><tr><td style="padding:0;border:0"><p style="margin:0;white-space:nowrap;line-height:18px"></p></td></tr></tbody></table>';
      const p = root.querySelector('p')!, cell = root.querySelector('td')!;
      const spans = texts.map((text, index) => {
        const span = p.appendChild(document.createElement('span'));
        span.style.cssText = 'font:16px ' + (index ? 'sans-serif' : 'monospace');
        span.style.letterSpacing = '-0.9px'; span.textContent = text;
        return span;
      });
      const range = document.createRange();
      range.selectNodeContents(p);
      const originalWidth = range.getBoundingClientRect().width;
      for (const span of spans) span.style.letterSpacing = '-0.65pt';
      const roundedWidth = range.getBoundingClientRect().width;
      const limit = originalWidth + (roundedWidth - originalWidth) * .72;
      p.style.whiteSpace = 'normal';
      const width = cell.getBoundingClientRect().width;
      return ['boundary', 'plenty of room', 'already wrapped', 'edited text', 'resized cell', 'integer twips'].map(mode => {
        p.style.width = (mode === 'plenty of room' ? roundedWidth + 5 : mode === 'already wrapped' ? originalWidth - 8 : limit) + 'px';
        const tracking = mode === 'integer twips' ? '-1px' : '-0.9px';
        for (const span of spans) span.style.letterSpacing = tracking;
        const node = { type: 'paragraph', content: texts.map(text => ({
          type: 'text', text, marks: [{ type: 'textStyle', attrs: { letterSpacing: tracking } }],
        })) };
        const proof = { text: hwpWrapFingerprint(texts.join('') + (mode === 'edited text' ? '!' : '')),
          width: width + (mode === 'resized cell' ? 3 : 0), row: 32 };
        const overrides = new WeakMap();
        const before = p.outerHTML;
        fitCellRunTracking(node, p, proof, overrides);
        return { tracking: node.content.map(run => overrides.get(run) ?? null), sourceRestored: p.outerHTML === before };
      });
    } finally { root.remove(); }
  });
  expect(variants.map(x => x.tracking)).toEqual([[-14,null], [null,null], [null,null], [null,null], [null,null], [null,null]]);
  expect(variants.every(x => x.sourceRestored)).toBe(true);
});

test('a scaled one-line cell sheds only mixed-font leading in the editor and releases its height on edit', async ({ page }) => {
  await page.goto('/');
  const result = await page.locator('.document-stack .ProseMirror').evaluate(async element => {
    const { hwpWrapFingerprint } = await import('/src/hwp-text-advances.ts');
    const { documentScale } = await import('/src/document-scale.ts');
    const editor = (element as HTMLElement & { editor: import('@tiptap/core').Editor }).editor;
    const file = 'url("/src/assets/fonts/texgyreadventor-regular.otf")';
    const high = new FontFace('Cell High', file, { ascentOverride: '115%', descentOverride: '30%', lineGapOverride: '0%' });
    const low = new FontFace('Cell Low', file, { ascentOverride: '78%', descentOverride: '22%', lineGapOverride: '0%' });
    try {
      for (const font of [high, low]) { document.fonts.add(font); await font.load(); }
      const p = () => element.querySelector('td > p')!;
      const write = async (width: number, minimum = 32) => {
        const proof = '2 Percent 14 20 14 14 ' + hwpWrapFingerprint('649 Test') + ' ' + width + ' ' + minimum;
        const html = '<table style="table-layout:fixed;width:200px"><tbody><tr style="height:32px">' +
          '<td colwidth="200" style="padding:8px 1px;vertical-align:top;border:0">' +
          '<p data-exact-line-height="true" data-hwp-cell-line="' + proof + '" style="font-size:14px;line-height:14px;margin:0">' +
          '<span style="font-family:Cell High;font-size:14px;--word-character-scale:95">649 </span>' +
          '<span style="font-family:Cell Low;font-size:14px;--word-character-scale:95">Test</span></p></td></tr></tbody></table>';
        editor.chain().setMeta('addToHistory', false).setContent(html).run();
        for (let i = 0; i < 7; i++) await new Promise(requestAnimationFrame);
        return p().hasAttribute('data-hwp-editor-terminal');
      };
      const resized = await write(140);
      const cell = p().parentElement!, width = cell.getBoundingClientRect().width / documentScale(cell);
      const tooShort = await write(width, 38);
      const present = await write(width);
      const height = (p() as HTMLElement).style.height;
      const saved = document.createElement('div');
      saved.innerHTML = editor.getHTML();
      const stored = saved.querySelector('td > p')!.getAttribute('data-hwp-cell-line');
      const savedHeight = saved.querySelector<HTMLElement>('td > p')!.style.height;
      const start = editor.view.posAtDOM(p().firstChild!, 0);
      editor.view.dispatch(editor.state.tr.insertText('x', start));
      const released = (p() as HTMLElement).style.height;
      for (let i = 0; i < 4; i++) await new Promise(requestAnimationFrame);
      return { resized, tooShort, present, height, savedHeight, stored, released, after: (p() as HTMLElement).style.height };
    } finally {
      document.fonts.delete(high);
      document.fonts.delete(low);
    }
  });
  expect(result).toMatchObject({ resized: false, tooShort: false, present: true,
    height: '14px', savedHeight: '', released: '', after: '' });
  expect(result.stored).toMatch(/^2 Percent /);
});
