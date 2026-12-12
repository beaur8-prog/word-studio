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
      return ['source', 'other marker', 'earlier on sheet', 'earlier reserved footnote', 'edited', 'other font', 'different sheet', 'fragment', 'note', 'missing earlier footnote', 'overlapping earlier footnote'].map(mode => {
        const p = document.createElement('p'), following = document.createElement('p');
        const literal = (mode === 'other marker' ? '  - ' : '  • ') + 'AAAA BBBB CCCC DDDD';
        p.textContent = mode === 'edited' ? literal.replace('BBBB', 'BBB') : literal;
        p.style.cssText = 'font:16px/24px monospace;min-height:0;margin:0 0 0 30px;text-indent:-30px;text-align:justify;position:relative;left:4px';
        p.style.fontFamily = mode === 'other font' ? 'monospace' : '"KoPub바탕체 Light", monospace';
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
        const undo = restoreHwpHangingBodyFlow(p);
        const advance = following.getBoundingClientRect().top - oldTop;
        const breaks = p.querySelectorAll('br').length;
        undo?.();
        return { advance, breaks, restored: p.textContent === before && !p.querySelector('br') &&
          following.getBoundingClientRect().top === oldTop };
      });
    } finally { sheet.remove(); }
  });
  expect(states[0]).toEqual({ advance: 24, breaks: 1, restored: true });
  expect(states[1]).toEqual(states[0]);
  expect(states[2]).toEqual(states[0]);
  expect(states[3]).toEqual(states[0]);
  for (const state of states.slice(4)) expect(state).toEqual({ advance: 0, breaks: 0, restored: true });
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
