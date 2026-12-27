import { expect, test } from '@playwright/test';

test('authored HWP line ends keep the literal and following position without adding a hard break', async ({ page }) => {
  await page.goto('/');
  const measured = await page.evaluate(async () => {
    const { layoutHwpAuthoredBodyLines } = await import('/src/hwp-body-line-metrics.ts');
    const { hwpWrapFingerprint, normalizeHwpWrapText } = await import('/src/hwp-text-advances.ts');
    const { paragraphLineOffsets } = await import('/src/paragraph-fragments.ts');
    const literal = 'AAAA BBBB CCCC DDDD EEEE FFFF';
    const paper = document.createElement('div');
    paper.className = 'print-page'; paper.dataset.page = '1';
    paper.style.cssText = 'position:fixed;top:0;left:0;width:400px;height:300px';
    paper.innerHTML = '<div class="tiptap print-content" style="position:absolute;top:10px;left:10px;width:222px;height:280px;padding:0 1px;min-height:0;box-sizing:border-box"></div>';
    document.body.append(paper);
    try {
      const body = paper.firstElementChild!;
      return ['source', 'later split', 'nonterminal split', 'split with note', 'overlapping split',
        'edited space', 'changed width', 'different sheet', 'ink outside'].map(mode => {
        (body as HTMLElement).style.width = mode === 'ink outside' ? '220px' : '222px';
        (body as HTMLElement).style.paddingInline = mode === 'ink outside' ? '0' : '1px';
        body.innerHTML = '<p style="font-family:monospace;font-size:16px;line-height:24px;min-height:0;margin:24px 0 0 30px;text-indent:-30px;text-align:justify"></p><p>FOLLOWING</p>';
        const p = body.querySelector('p')!;
        // Keep the negative case outside the body even with narrower system fonts.
        if (mode === 'ink outside') p.style.cssText += ';position:relative;left:-4px';
        const following = p.nextElementSibling!;
        if (mode.includes('split')) {
          following.setAttribute('data-print-soft-end', 'true');
          following.setAttribute('data-print-paragraph-fragment', 'true');
          if (mode === 'nonterminal split') body.append(document.createElement('p'));
          if (mode === 'split with note') following.setAttribute('data-note-reference', 'n');
          if (mode === 'overlapping split') (following as HTMLElement).style.marginTop = '-20px';
        }
        p.textContent = mode === 'edited space' ? literal.replace('CCCC DDDD', 'CCCC  DDDD') : literal;
        const originalText = p.textContent;
        const box = p.getBoundingClientRect();
        const ordinary = paragraphLineOffsets(p).map(offset => normalizeHwpWrapText(originalText.slice(0, offset)).length);
        p.dataset.hwpSourceWrap = JSON.stringify({ fingerprint: hwpWrapFingerprint(literal), ends: [12, 24],
          authoredBodyLines: { width: mode === 'changed width' ? 222 : 220, hanging: 30, size: 16, pitch: 24,
            origin: { page: mode === 'different sheet' ? 2 : 1, x: box.left - 30, y: box.top } } });
        const before = following.getBoundingClientRect().top;
        layoutHwpAuthoredBodyLines(paper);
        const final = paragraphLineOffsets(p).map(offset => normalizeHwpWrapText(p.textContent!.slice(0, offset)).length);
        return { mode, ordinary, final, sameText: p.textContent === originalText,
          followingMoves: following.getBoundingClientRect().top !== before, hardBreaks: p.querySelectorAll('br').length };
      });
    } finally { paper.remove(); }
  });
  const { ordinary, ...source } = measured[0];
  expect(ordinary).toHaveLength(1);
  expect(ordinary[0]).toBeGreaterThan(12);
  expect(source).toEqual({ mode: 'source', final: [12], sameText: true, followingMoves: false, hardBreaks: 0 });
  expect(measured[1]).toEqual({ ...measured[0], mode: 'later split' });
  for (const rejected of measured.slice(2)) {
    expect(rejected.final).toEqual(rejected.ordinary);
    expect(rejected.sameText).toBe(true);
    expect(rejected.followingMoves).toBe(false);
    expect(rejected.hardBreaks).toBe(0);
  }
});

test('a taller Windows serif wrapper can drop its own strut only if the original runs keep their bands', async ({ page }) => {
  await page.goto('/');
  const result = await page.evaluate(async () => {
    const { layoutHwpAuthoredBodyLines } = await import('/src/hwp-body-line-metrics.ts');
    const { hwpWrapFingerprint, normalizeHwpWrapText } = await import('/src/hwp-text-advances.ts');
    const { paragraphLineOffsets } = await import('/src/paragraph-fragments.ts');
    const bridge = Object.getOwnPropertyDescriptor(window, 'wordDesktop');
    const paper = document.body.appendChild(document.createElement('div'));
    paper.className = 'print-page';
    paper.dataset.page = '1';
    paper.style.cssText = 'position:fixed;top:0;left:0;width:400px;height:300px';
    // Model the extra line height from the fallback font pair independently
    // of which fonts this computer has. The original run has its own font.
    paper.innerHTML = '<style>.probe-serif > p > span:not(.original) {line-height:40px}</style>' +
      '<div class="tiptap print-content probe-serif" style="position:absolute;top:10px;left:10px;width:222px;' +
      'height:280px;padding:0 1px;min-height:0;box-sizing:border-box"></div>';
    const body = paper.querySelector('.print-content')!;
    const literal = 'AAAA BBBB CCCC DDDD EEEE FFFF';
    try {
      return ['win32', 'darwin', 'linux', 'android', 'edited', 'resized', 'different font'].map(mode => {
        Object.defineProperty(window, 'wordDesktop', { configurable: true, value: {
          platform: ['darwin', 'linux', 'android'].includes(mode) ? mode : 'win32',
        } });
        body.innerHTML = '<p style="font-size:16px;line-height:24px;min-height:0;margin:24px 0 0 30px;text-indent:-30px;' +
          'text-align:justify"><span class="original" style="font:16px/24px monospace"></span></p><p>FOLLOWING</p>';
        const p = body.querySelector('p')!;
        p.style.fontFamily = mode === 'different font' ? 'monospace' : '휴먼명조, "Palatino Linotype"';
        p.firstElementChild!.textContent = mode === 'edited' ? literal.replace('CCCC', 'HHHH') : literal;
        const content = p.textContent!, following = p.nextElementSibling!;
        const geometry = () => [p, following].map(n => n.getBoundingClientRect().toJSON());
        const before = geometry();
        p.dataset.hwpSourceWrap = JSON.stringify({ fingerprint: hwpWrapFingerprint(literal), ends: [12, 24],
          authoredBodyLines: { width: mode === 'resized' ? 224 : 220, hanging: 30, size: 16, pitch: 24,
            origin: { page: 1, x: before[0].left - 30, y: before[0].top } } });
        const starts = () => paragraphLineOffsets(p).map(i => normalizeHwpWrapText(content.slice(0, i)).length);
        const natural = starts();
        layoutHwpAuthoredBodyLines(paper);
        return { natural, starts: starts(), intact: p.textContent === content && !p.querySelector('br'),
          stable: JSON.stringify(before) === JSON.stringify(geometry()) };
      });
    } finally {
      paper.remove();
      if (bridge) Object.defineProperty(window, 'wordDesktop', bridge);
      else Reflect.deleteProperty(window, 'wordDesktop');
    }
  });
  expect(result.every(r => r.stable && r.intact)).toBe(true);
  expect(result[0].natural).not.toEqual([12]);
  expect(result[0].starts).toEqual([12]);
  for (const rejected of result.slice(1)) expect(rejected.starts).toEqual(rejected.natural);
});

test('verified HWP hanging text recovers a source line before later paragraphs are placed', async ({ page }) => {
  await page.goto('/');
  const states = await page.evaluate(async () => {
    const { restoreHwpHangingBodyFlow } = await import('/src/hwp-body-line-metrics.ts');
    const { hwpWrapFingerprint, normalizeHwpWrapText } = await import('/src/hwp-text-advances.ts');
    const sheet = document.createElement('div');
    sheet.className = 'print-page';
    sheet.dataset.page = '1';
    sheet.style.cssText = 'position:fixed;top:0;left:0;width:300px;height:300px';
    sheet.innerHTML = '<div class="tiptap print-content" style="position:absolute;top:10px;left:10px;width:240px;height:200px;padding:0;min-height:0"></div>';
    const body = sheet.firstElementChild as HTMLElement;
    document.body.append(sheet);
    try {
      return ['source', 'other marker', 'earlier on sheet', 'earlier reserved footnote',
        'serif', 'serif bullet', 'serif uniform', 'serif installed', 'serif no script', 'serif changed', 'edited', 'other font', 'different sheet', 'fragment', 'note', 'missing earlier footnote', 'overlapping earlier footnote'].map(mode => {
        const p = document.createElement('p'), following = document.createElement('p');
        const literal = (mode === 'other marker' ? '  - ' : '  • ') + 'AAAA BBBB CCCC DDDD';
        p.textContent = mode === 'edited' ? literal.replace('BBBB', 'BBB') : literal;
        p.style.cssText = 'font:16px/24px monospace;min-height:0;margin:0 0 0 30px;text-indent:-30px;text-align:justify;position:relative;left:4px';
        p.style.fontFamily = mode === 'other font' ? 'monospace' : '"KoPub바탕체 Light", monospace';
        if (mode.startsWith('serif')) {
          p.style.fontFamily = mode === 'serif bullet' ? '한양신명조' : '휴먼명조, "Palatino Linotype"';
          const span = document.createElement('span');
          span.style.fontFamily = '휴먼명조';
          if (mode !== 'serif no script') span.dataset.hwpLatinFont = JSON.stringify(['휴먼명조', 'HCI Poppy']);
          span.textContent = literal.slice(4);
          p.replaceChildren(literal.slice(0, 4), span);
          if (mode === 'serif uniform' || mode === 'serif changed') {
            p.style.fontFamily = '휴먼명조';
            delete span.dataset.hwpLatinFont;
            const run = document.createElement('span');
            if (mode === 'serif uniform') run.dataset.hwpBodyRun = 'true';
            else run.style.fontFamily = 'monospace';
            run.textContent = literal;
            span.replaceChildren(run);
            p.replaceChildren(span);
          }
        }
        following.textContent = 'Following editable paragraph';
        if (mode === 'fragment') p.dataset.printParagraphFragment = 'first';
        if (mode === 'note') following.dataset.noteReference = 'n';
        body.replaceChildren(p, following);
        sheet.querySelector('.print-footnotes')?.remove();
        if (mode.includes('earlier') && mode.includes('footnote')) {
          const earlier = document.createElement('p');
          earlier.innerHTML = '<span data-note-reference="n" data-hwp-footnote-mark="1" data-note-kind="footnote">1)</span>';
          body.prepend(earlier);
          const area = document.createElement('div');
          area.className = 'print-footnotes';
          area.style.cssText = 'position:absolute;left:0;top:' + (mode.startsWith('overlapping') ? 80 : 250) + 'px';
          if (!mode.startsWith('missing')) area.innerHTML = '<div data-document-note="n" data-note-kind="footnote">Note</div>';
          sheet.append(area);
        }
        const box = p.getBoundingClientRect(), oldTop = following.getBoundingClientRect().top;
        p.dataset.hwpSourceWrap = JSON.stringify({ fingerprint: hwpWrapFingerprint(literal),
          ends: [9, normalizeHwpWrapText(literal).length],
          authoredBodyLines: { width: 240, hanging: 30, size: 16, pitch: 24,
            origin: { page: mode === 'different sheet' ? 2 : 1, x: box.left - 30,
              y: box.top + (mode === 'earlier on sheet' ? 48 : 0) } } });
        const before = p.textContent;
        const undo = restoreHwpHangingBodyFlow(p, !mode.startsWith('serif'), mode !== 'serif installed');
        const advance = following.getBoundingClientRect().top - oldTop;
        const breaks = p.querySelectorAll('br').length;
        undo?.();
        return { advance, breaks, restored: p.textContent === before && !p.querySelector('br') &&
          following.getBoundingClientRect().top === oldTop };
      });
    } finally { sheet.remove(); }
  });
  expect(states[0]).toEqual({ advance: 24, breaks: 1, restored: true });
  for (const state of states.slice(1, 7)) expect(state).toEqual(states[0]);
  for (const state of states.slice(7)) expect(state).toEqual({ advance: 0, breaks: 0, restored: true });
});

test('a completed HWP sheet uses its recorded last baseline while keeping every ink band inside the body', async ({ page }) => {
  await page.goto('/');
  const results = await page.evaluate(async () => {
    const { restoreHwpAuthoredBodyLines } = await import('/src/hwp-body-line-metrics.ts');
    const { hwpWrapFingerprint } = await import('/src/hwp-text-advances.ts');
    const sheet = document.createElement('div');
    sheet.className = 'print-page';
    sheet.dataset.page = '1';
    sheet.style.cssText = 'position:fixed;top:0;left:0;width:300px;height:200px';
    const body = document.createElement('div');
    body.className = 'tiptap print-content';
    body.style.cssText = 'position:absolute;top:10px;left:10px;width:240px;height:72px;padding:0;min-height:0';
    sheet.append(body);
    document.body.append(sheet);
    try {
      return ['source', 'following text', 'different font', 'edited', 'different bottom'].map(mode => {
        const spacer = document.createElement('p'), p = document.createElement('p');
        spacer.style.cssText = 'margin:0;height:30px;min-height:0';
        p.style.cssText = 'font:16px/24px monospace;min-height:0;margin:0 0 0 30px;text-indent:-30px;text-align:justify;position:relative;left:4px';
        p.style.fontFamily = mode === 'different font' ? 'serif' : '"KoPub바탕체 Light", monospace';
        const literal = 'AAAA BBBB CCCC';
        p.textContent = mode === 'edited' ? 'AAAA BBBB DCCC' : literal;
        body.replaceChildren(spacer, p);
        if (mode === 'following text') body.append(document.createElement('p'));
        const frame = p.getBoundingClientRect(), bottom = body.getBoundingClientRect().bottom;
        p.dataset.hwpSourceWrap = JSON.stringify({ fingerprint: hwpWrapFingerprint(literal), ends: [8,12],
          authoredBodyLines: { origin: { page: 1, x: frame.left - 30, y: frame.top }, width: 240,
            hanging: 30, size: 16, pitch: 24, terminalInk: { baseline: 14, bodyBottom: bottom + (mode === 'different bottom' ? 5 : 0) } } });
        const before = p.innerHTML, undo = restoreHwpAuthoredBodyLines(p, 'printedTail');
        const breaks = p.querySelectorAll('br').length;
        undo?.();
        return { breaks, retained: p.innerHTML === before };
      });
    } finally { sheet.remove(); }
  });
  expect(results).toEqual([1, 0, 0, 0, 0].map(breaks => ({ breaks, retained: true })));
});

test('a verified HWP page cut moves only the editor gutter and matching print split', async ({ page }) => {
  await page.goto('/');
  const results = await page.evaluate(async () => {
    const { createPrintLayout } = await import('/src/print-layout.ts');
    const { defaultPage } = await import('/src/types.ts');
    const { paragraphLineOffsets } = await import('/src/paragraph-fragments.ts');
    const { hwpWrapFingerprint } = await import('/src/hwp-text-advances.ts');
    const { paginateParagraph } = await import('/src/editor-paragraph-pagination.ts');
    const sample = await createPrintLayout('<p>probe</p>', defaultPage);
    const body = sample.element.querySelector('.print-content')!.getBoundingClientRect();
    const sheet = sample.element.querySelector('.print-page')!.getBoundingClientRect();
    sample.dispose();
    const root = document.createElement('div');
    root.className = 'tiptap';
    root.style.cssText = 'position:fixed;top:0;left:0;padding:0;min-height:0;width:' + body.width + 'px';
    document.body.append(root);
    try {
      const paragraph = document.createElement('p');
      paragraph.style.cssText = 'margin:0 0 0 24px;text-indent:-24px;text-align:justify;word-break:break-all;' +
        'font-family:monospace;font-size:16px;line-height:24px';
      root.append(paragraph);
      paragraph.textContent = 'M'.repeat(200);
      const natural = paragraphLineOffsets(paragraph)[0];
      const text = 'M'.repeat(natural + 10);
      const outcomes = [];
      for (const mode of ['earlier', 'scaled', 'narrower fallback', 'edited', 'wrong page', 'moved width', 'tail too long']) {
        const scaled = mode === 'scaled' || mode === 'narrower fallback';
        const offset = mode === 'scaled' ? natural + 1 : mode === 'tail too long' ? 2 : natural - 3;
        const proof = { fingerprint: hwpWrapFingerprint(text), ends: [offset, text.length],
          authoredBodyLines: { origin: { page: mode === 'wrong page' ? 2 : 1, x: body.left - sheet.left, y: body.bottom - sheet.top - 26 },
            size: 16, pitch: 24, hanging: 24, width: body.width + (mode === 'moved width' ? 4 : 0), pageCut: { head: 1, offset } } };
        paragraph.dataset.hwpSourceWrap = JSON.stringify(proof);
        const literal = mode === 'edited' ? text.replace('M', 'N') : text;
        paragraph.innerHTML = scaled ? '<span style="--word-character-scale:95">' + literal + '</span>' : literal;
        const initial = paragraph.innerHTML;
        const start = 1;
        const view = { posAtDOM: (_: Node, index: number) => start + index,
          state: { doc: { nodeAt: () => ({ nodeSize: literal.length + 2 }) } } } as unknown as import('@tiptap/pm/view').EditorView;
        const flow = paginateParagraph(view, paragraph, { origin: paragraph.getBoundingClientRect().top - 124,
          scale: 1, top: 10, bottom: 10, height: 160, extra: 0, removed: [], wrappingAnchors: true })!;
        const widget = flow.decorations.find(d => d.from === d.to)!;
        const before = '<p style="height:' + (body.height - 26) + 'px;margin:0;line-height:24px">위</p>';
        const printed = await createPrintLayout(before + paragraph.outerHTML, defaultPage);
        try {
          const fragments = [...printed.element.querySelectorAll('p[data-hwp-source-wrap]')];
          outcomes.push({ mode, natural, offset, editor: widget.from - start, print: fragments[0]?.textContent?.length,
            scaled: !!fragments[0]?.hasAttribute('data-word-cell-scale-hanging'), pages: printed.pages,
            unchanged: fragments.map(p => p.textContent).join('') === literal && paragraph.innerHTML === initial });
        } finally { printed.dispose(); }
      }
      return outcomes;
    } finally { root.remove(); }
  });
  for (const r of results) {
    const offset = ['earlier', 'scaled', 'narrower fallback'].includes(r.mode) ? r.offset : r.natural;
    expect(r, r.mode).toMatchObject({ editor: offset, print: offset, scaled: r.mode === 'scaled', pages: 2, unchanged: true });
  }
});

test('a left-aligned circled item recovers a missing source line only for the original list and paper', async ({ page }) => {
  await page.goto('/');
  const values = await page.evaluate(async () => {
    const { restoreHwpHangingBodyFlow } = await import('/src/hwp-body-line-metrics');
    const { hwpWrapFingerprint, normalizeHwpWrapText, parseHwpSourceWrap } = await import('/src/hwp-text-advances');
    const sheet = document.createElement('div');
    sheet.className = 'print-page';
    sheet.dataset.page = '1';
    sheet.style.cssText = 'position:fixed;top:0;left:0;width:300px;height:300px';
    sheet.innerHTML = '<div class="tiptap print-content" style="position:absolute;top:10px;left:10px;width:240px;height:200px;padding:0;min-height:0"></div>';
    const body = sheet.firstElementChild as HTMLElement;
    document.body.append(sheet);
    try {
      return ['original', 'heading', 'edited', 'alignment', 'width', 'indent', 'wrong type', 'unmarked',
        'late', 'partial shift', 'whole line early', 'fractional rounding'].map(mode => {
        const p = document.createElement('p');
        const text = (mode === 'heading' ? '제1조 ' : '  ④ ') + 'AAAA BBBB CCCC DDDD';
        p.style.cssText = 'font:16px/24px monospace;min-height:0;margin:0 0 0 16px;text-indent:-16px;text-align:left';
        p.textContent = mode === 'edited' ? text + 'x' : text;
        body.replaceChildren(p);
        const box = p.getBoundingClientRect();
        p.dataset.hwpSourceWrap = JSON.stringify({ fingerprint: hwpWrapFingerprint(text),
          ends: [9, normalizeHwpWrapText(text).length],
          authoredBodyLines: { width: mode === 'width' ? 244 : 240, hanging: mode === 'indent' ? 12 : 16,
            alignment: mode === 'unmarked' ? undefined : mode === 'wrong type' ? 'right' : 'left',
            size: 16, pitch: 24, origin: { page: 1, x: box.left - 16,
              y: box.top + (mode === 'late' ? -3 : mode === 'partial shift' ? 2 :
                mode === 'whole line early' ? 24 : mode === 'fractional rounding' ? -.25 : 0) } } });
        if (mode === 'alignment') p.style.textAlign = 'justify';
        const undo = restoreHwpHangingBodyFlow(p, false, false);
        const lines = p.querySelectorAll('br').length;
        undo?.();
        return { lines, valid: !!parseHwpSourceWrap(p.dataset.hwpSourceWrap), restored: !p.querySelector('br') };
      });
    } finally { sheet.remove(); }
  });
  expect(values.map(value => value.lines)).toEqual([1, 0, 0, 0, 0, 0, 0, 0, 0, 0, 1, 1]);
  expect(values.map(value => value.valid)).toEqual([true, true, true, true, true, false, false, true, true, true, true, true]);
  expect(values.every(value => value.restored)).toBe(true);
});

test('soft HWP cuts use the DOCX spacing unit only for the verified original paragraph', async ({ page }) => {
  await page.goto('/');
  const results = await page.evaluate(async () => {
    const { defaultPage } = await import('/src/types');
    const { importEditableHwp } = await import('/src/hwp/editing');
    const { hwpWrapFingerprint } = await import('/src/hwp-text-advances');
    const { generateHTML } = await import('/node_modules/@tiptap/core/dist/index.js');
    const { editorExtensions } = await import('/src/extensions');
    const first = '작업 범위', second = '공시액 등';
    const result = [];
    for (const platform of ['win32', 'linux', 'darwin', 'android']) {
      Object.defineProperty(window, 'wordDesktop', { value: { platform }, configurable: true });
      const root = document.createElement('div');
      for (const mode of ['original', 'edited', 'stale', 'normal']) {
        const p = document.createElement('p');
        p.style.cssText = 'margin-left:20px;text-indent:-20px;line-height:24px;text-align:justify';
        p.dataset.hwpSourceWrap = JSON.stringify({
          fingerprint: hwpWrapFingerprint(first + second), ends: [4, 8],
          authoredBodyLines: { origin: { page: 1, x: 75, y: 990 }, width: 600, hanging: 20, size: 16, pitch: 24,
            pageCut: mode === 'normal' ? undefined : { head: 1, offset: first.length - Number(mode === 'stale') } },
        });
        p.innerHTML = '<span>' + first + '</span><span style="letter-spacing:-0.7px;--word-character-scale:95">' +
          (mode === 'edited' ? '금액 수정' : second) + '</span>';
        root.append(p);
      }
      const raw = root.textContent;
      const doc = importEditableHwp({ html: root.innerHTML, page: defaultPage, warnings: [] }, '문단.hwp');
      root.innerHTML = generateHTML(doc.content, editorExtensions);
      const runs = [...root.querySelectorAll<HTMLElement>('p > span:last-child')];
      result.push([root.textContent === raw, runs.every(r => r.style.getPropertyValue('--word-character-scale').trim() === '95'),
        ...runs.map(r => Math.round(parseFloat(r.style.letterSpacing) * 150))]);
    }
    return result;
  });
  expect(results).toEqual(Array(4).fill([true, true, -100, -105, -105, -105]));
});
