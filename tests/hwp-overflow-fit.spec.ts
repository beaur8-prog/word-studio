import { test, expect } from '@playwright/test';

test('a second HWP layout is conditional on overflow, identical source blocks and an exact page count', async ({ page }) => {
  await page.goto('/');
  const result = await page.evaluate(async () => {
    const { measuredFit, overflowFits } = await import('/src/hwp/measured-flow');
    const { previewEditableHwp } = await import('/src/hwp/editing');
    const { defaultPage } = await import('/src/types');
    const root = document.createElement('template');
    root.innerHTML = Array.from({ length: 25 }, (_, i) =>
      '<p style="font-size:12pt;line-height:40px;margin:0">항목 ' + i + '</p>').join('');
    const pending = new Map();
    for (const el of root.content.querySelectorAll('p')) measuredFit(el, { lineHeight: 37 }, pending);
    const suggestions = overflowFits(root.content, pending);
    const source = { page: { ...defaultPage, margin: 20, margins: undefined }, html: root.innerHTML,
      originalPages: 1, warnings: [], overflowFits: suggestions };
    const values = [];
    for (const mode of ['darwin', 'linux', 'android', 'win32', 'fits', 'changed', 'insufficient']) {
      Object.defineProperty(window, 'wordDesktop', { value: mode === 'android' ? undefined :
        { platform: mode === 'win32' || mode === 'linux' ? mode : 'darwin' }, configurable: true });
      Object.defineProperty(navigator, 'userAgent', {
        value: mode === 'android' ? 'Android 14' : 'Mozilla/5.0', configurable: true,
      });
      const preview = await previewEditableHwp({ ...source, originalPages: mode === 'fits' ? 2 : 1,
        html: mode === 'changed' ? source.html.replace('항목 23', '수정 23') : source.html,
        overflowFits: mode === 'insufficient' ? suggestions.slice(0, 1) : suggestions,
      }, 'sample.hwp');
      const doc = document.createElement('div');
      doc.innerHTML = preview.html;
      values.push([preview.editorPages, doc.querySelector('p')?.style.lineHeight, !!preview.overflowFits,
        doc.querySelectorAll('p').length, doc.textContent?.includes('수정')]);
    }
    return values;
  });
  expect(result.slice(0, 3)).toEqual(Array(3).fill([1, '37px', false, 25, false]));
  expect(result.slice(3)).toEqual([false, false, true, false].map(edited => [2, '40px', false, 25, edited]));
});

test('a witnessed page end records portable spacing without applying a Windows font substitution', async ({ page }) => {
  await page.goto('/');
  const results = await page.evaluate(async () => {
    const { fitMeasuredEnd, overflowFits, applyOverflowFits } = await import('/src/hwp/measured-flow');
    const root = document.createElement('template');
    root.innerHTML = Array.from({ length: 6 }, (_, i) =>
      '<p style="line-height:24px;margin:12px 0 0 0">표본 ' + i + '</p>').join('') +
      '<div data-page-break="true"></div>';
    const blocks = [...root.content.children] as HTMLElement[];
    const boxes = blocks.slice(0, 6).map((_, i) => ({ page: 0, top: 0, bottom: 211,
      lines: 1, y: i * 36 + 12, width: 560, height: 16, body: 600 }));
    const pending = new Map();
    fitMeasuredEnd(blocks, boxes, 5, pending);
    const hints = overflowFits(root.content, pending);
    const initial = root.innerHTML;
    const proposed = applyOverflowFits(initial, hints);
    const changed = applyOverflowFits(initial.replace('표본 4', '추가 4'), hints);
    fitMeasuredEnd(blocks, boxes, 5);
    return [hints.length, proposed !== initial, proposed === root.innerHTML, changed === undefined,
      blocks.every(p => !p.style.fontFamily), root.content.querySelectorAll('[data-page-break]').length];
  });
  expect(results).toEqual([6, true, true, true, true, 1]);
});

test('a split paragraph uses only spare leading from an adjacent empty source line', async ({ page }) => {
  await page.goto('/');
  const result = await page.evaluate(async () => {
    const { fitMeasuredEnd, overflowFits, applyOverflowFits } = await import('/src/hwp/measured-flow');
    const run = (mode: string) => {
      const template = document.createElement('template');
      template.innerHTML = '<p style="line-height:24px">' + (mode === 'filled' ? '서명' : '') + '</p>' +
        '<p style="line-height:24px" data-hwp-split-line="0 24 48 16 10">이어지는 문단</p><p>다음 쪽</p>';
      const blocks = [...template.content.children] as HTMLElement[];
      const before = { page: 0, y: 0, top: 0, bottom: mode === 'ink' ? 63 : 69, height: mode === 'tall' ? 21 : 14,
        lines: 0, width: 600, body: 600 };
      const after = { ...before, page: 1, top: mode === 'moved' ? 11 : 10, y: 10, lines: 1 };
      const pending = new Map();
      fitMeasuredEnd(blocks, [before, undefined, after], 1, pending);
      const initial = template.innerHTML;
      const hints = overflowFits(template.content, pending);
      template.innerHTML = applyOverflowFits(initial, hints)!;
      const first = template.content.querySelector('p')!;
      return [hints.length, !initial.includes('data-hwp-split-line'), blocks[0].style.lineHeight,
        first.style.lineHeight, first.textContent, first.nextElementSibling!.textContent];
    };
    return ['unchanged', 'filled', 'moved', 'tall', 'ink'].map(run);
  });
  expect(result[0]).toEqual([1, true, '24px', '20px', '', '이어지는 문단']);
  expect(result.slice(1)).toEqual(['서명', '', '', ''].map(text => [0, true, '24px', '24px', text, '이어지는 문단']));
});

test('inline grid spacers keep all source blanks and require the next page origin', async ({ page }) => {
  await page.goto('/');
  const result = await page.evaluate(async () => {
    const { fitMeasuredGrid, overflowFits, applyOverflowFits } = await import('/src/hwp/measured-flow');
    function run(mode: string) {
      const root = document.createElement('template');
      root.innerHTML = '<table data-hwp-inline-table-top="150"><tr><td>표</td></tr></table>' +
        '<p style="line-height:0.1px"></p>' + [0, 1, 2].map(i =>
          '<p style="line-height:24px;--hwp-body-line:2 150 16 24"><span>' +
          (i === 2 && mode === 'content' ? '끝' : ' ') + '</span></p>').join('') + '<p>본문</p>';
      const blocks = [...root.content.children] as HTMLElement[];
      const table = blocks[0] as HTMLTableElement;
      const box = { page: 1, top: 0, bottom: 700, y: 450, width: 590, body: 600, height: 180, lines: 0 };
      const blanks = [633, 657, 681].map(y => ({ ...box, y, height: 16 }));
      const head = { ...box, page: 2, lines: 1, y: mode === 'moved' ? 20 : 0 };
      const pending = new Map();
      fitMeasuredGrid(table, box, blocks, [box, undefined, ...blanks, head], 0, pending);
      const hints = overflowFits(root.content, pending);
      root.innerHTML = applyOverflowFits(root.innerHTML, hints)!;
      return [hints.length, blocks[3].style.lineHeight, root.content.querySelectorAll('p').length,
        [...root.content.querySelectorAll('p')].slice(0, 4).map(p => p.style.lineHeight), root.content.textContent!.trimEnd()];
    }
    return ['matching', 'moved', 'content'].map(run);
  });
  expect(result).toEqual([
    [3, '24px', 5, ['0.1px', '16px', '16px', '16px'], '표   본문'],
    [0, '24px', 5, ['0.1px', '24px', '24px', '24px'], '표   본문'],
    [0, '24px', 5, ['0.1px', '24px', '24px', '24px'], '표  끝본문'],
  ]);
});

test('scaled labels in terminal grids use the confirmed source width without changing the run', async ({ page }) => {
  await page.goto('/');
  const result = await page.evaluate(async () => {
    const { fitMeasuredGrid, overflowFits, applyOverflowFits } = await import('/src/hwp/measured-flow');
    const { hwpWrapFingerprint } = await import('/src/hwp-text-advances');
    const text = '이자 또는 원금 상환 부담 상승';
    const cases = ['matching', 'new text', 'wrong width', 'wrong lines', 'unscaled', 'no cut', 'hwpx', 'wide padding'];
    return cases.map(mode => {
      const root = document.createElement('template');
      const padding = mode === 'wide padding' ? 8 : 6.8;
      root.innerHTML = '<table data-hwp-inline-table-top="150"><tr data-hwp-grid-row="1">' +
        '<td colwidth="70" style="padding:0 ' + padding + 'px"><p style="text-align:center;--hwp-cell-line:1 Percent 16 20 16 20" ' +
        'data-hwp-fit-line="56.4 3"><span><span style="--word-character-scale:' + (mode === 'unscaled' ? 100 : 90) + '">' +
        text + (mode === 'new text' ? ' 변경' : '') + '</span></span></p></td></tr>' +
        '<tr data-hwp-grid-row="1"><td><p>항목</p></td></tr>'.repeat(4) + '</table>' +
        (mode === 'no cut' ? '<p>본문</p>' : '<div data-page-break="true"></div>');
      const p = root.content.querySelector('p')!;
      if (mode !== 'hwpx' && mode !== 'wide padding') p.dataset.hwpSourceWrap = JSON.stringify({
        fingerprint: hwpWrapFingerprint(text), ends: mode === 'wrong lines' ? [6, 12] : [4, 8, 12],
        cellWidth: { outer: mode === 'wrong width' ? 80 : 70, text: 56.4 },
      });
      const blocks = [...root.content.children] as HTMLElement[];
      const table = blocks[0] as HTMLTableElement;
      const box = { page: 1, top: 0, bottom: 700, y: 535, width: 590, body: 600, height: 165, lines: 0 };
      const pending = new Map();
      fitMeasuredGrid(table, box, blocks, [box], 0, pending);
      const initial = root.innerHTML;
      const retry = applyOverflowFits(initial, overflowFits(root.content, pending));
      const spacing = p.dataset.hwpFitLine;
      const runs = p.innerHTML;
      fitMeasuredGrid(table, box, blocks, [box], 0);
      return [mode, initial !== retry, retry === root.innerHTML, spacing, parseFloat(p.dataset.hwpFitLine!), p.innerHTML === runs];
    });
  });
  for (const [mode, fitted, same, spacing, width, runs] of result) {
    expect([fitted, same, spacing, runs], String(mode)).toEqual([mode !== 'no cut', true, '56.4 3', true]);
    expect(width).toBeCloseTo(mode === 'matching' || mode === 'hwpx' ? 56.4 / .9 : 56.4, 5);
  }
});

test('a deferred border allowance is consumed once and affects only top-level source grids', async ({ page }) => {
  await page.goto('/');
  const result = await page.evaluate(async () => {
    const { applyHwpFlow } = await import('/src/hwp/import-flow');
    const { overflowFits, applyOverflowFits } = await import('/src/hwp/measured-flow');
    const root = document.createElement('template');
    const row = '<tr><td style="padding:2px 4px .5px">칸</td></tr>';
    const grid = '<table data-hwp-grid-inset="1">' + row.repeat(5) + '</table>';
    root.innerHTML = grid + '<table><tr><td>' + grid + '</td></tr></table>';
    const pending = new Map();
    applyHwpFlow(root.content, false, pending);
    const before = root.content.querySelector('td')!.style.paddingTop;
    const hints = overflowFits(root.content, pending);
    root.innerHTML = applyOverflowFits(root.innerHTML, hints)!;
    const first = root.content.querySelector('td')!, nested = root.content.querySelector<HTMLElement>('table table td')!;
    return [hints.length, root.innerHTML.includes('data-hwp-grid-inset'), before, first.style.paddingTop,
      first.style.paddingRight, first.style.paddingBottom, nested.style.paddingTop];
  });
  expect(result).toEqual([1, false, '2px', '1px', '4px', '0px', '2px']);
});

test('short inline diagrams and floating labels require consistent sibling measurements', async ({ page }) => {
  await page.goto('/');
  const values = await page.evaluate(async () => {
    const { fitMeasuredGrid, overflowFits, applyOverflowFits } = await import('/src/hwp/measured-flow');
    return ['diagram', 'shifted', 'label', 'new line'].map(mode => {
      const root = document.createElement('template');
      const diagram = mode === 'diagram' || mode === 'shifted';
      root.innerHTML = '<table><tr style="height:23.7px"><td style="height:23.7px">' + (diagram
        ? '<table style="width:590px;margin-bottom:8px">' + '<tr><td>항목</td></tr>'.repeat(3) + '</table>'
        : '적용') + '</td></tr></table><p style="line-height:24px">두 줄 제목</p><p>본문</p>';
      const blocks = [...root.content.children] as HTMLElement[];
      const table = blocks[0] as HTMLTableElement;
      if (!diagram) table.dataset.tableAnchor = JSON.stringify({
        x: 0, y: 0, bottom: 0, reference: 'paragraph', horizontal: 'margin', wrap: 'right', right: 0,
      });
      const box = { page: 1, y: 50, top: 0, bottom: 700, lines: 0, body: 600,
        height: diagram ? 110 : 23.7, width: diagram ? 590 : 75 };
      const next = { ...box, y: diagram ? (mode === 'shifted' ? 140 : 160) : (mode === 'new line' ? 74 : 50),
        lines: 2, width: 590 };
      const after = { ...next, y: next.y + 52 };
      const pending = new Map();
      fitMeasuredGrid(table, box, blocks, [box, next, after], 0, pending);
      const hints = overflowFits(root.content, pending);
      const original = table.rows[0].style.height;
      root.innerHTML = applyOverflowFits(root.innerHTML, hints)!;
      const applied = root.content.querySelector('table')!;
      return [original, hints.length, applied.rows[0].style.height, applied.dataset.hwpFitTable || '',
        applied.querySelector('table')?.style.marginBottom || '', root.content.querySelector('p')!.dataset.hwpFitLine || ''];
    });
  });
  expect(values).toEqual([
    ['23.7px', 1, '23.7px', '110 diagram', '0px', ''],
    ['23.7px', 0, '23.7px', '', '8px', ''],
    ['23.7px', 2, '22.8px', '', '', '600 2 body 76'],
    ['23.7px', 0, '23.7px', '', '', ''],
  ]);
});

test('a deferred frame uses the available height below the banner only at the source page edge', async ({ page }) => {
  await page.goto('/');
  const result = await page.evaluate(async () => {
    const { applyHwpFlow } = await import('/src/hwp/import-flow');
    const { overflowFits, applyOverflowFits } = await import('/src/hwp/measured-flow');
    return ['frame', 'no banner', 'partial', 'short', 'windows'].map(mode => {
      const root = document.createElement('template');
      const pending = mode === 'windows' ? undefined : new Map();
      const inner = '<table><tr><td><p>표 내용</p></td></tr></table>';
      root.innerHTML = (mode === 'no banner' ? '<p></p>' : '<p><img width="590" height="53"></p>') +
        '<table data-hwp-guide="0 100 ' + (mode === 'short' ? 925 : 950) +
        ' 590 0 50 600" data-hwp-body-bottom="1050" style="width:590px"><tr><td>' +
        inner.repeat(mode === 'partial' ? 2 : 3) + '</td></tr></table>';
      applyHwpFlow(root.content, !pending, pending);
      const first = root.content.querySelector('table')!.dataset.hwpFitTable || '';
      const fits = pending ? overflowFits(root.content, pending) : [];
      if (fits.length) root.innerHTML = applyOverflowFits(root.innerHTML, fits)!;
      return [first, fits.length, root.content.querySelector('table')!.dataset.hwpFitTable || ''];
    });
  });
  expect(result).toEqual([
    ['', 1, '937 frame'], ['', 0, ''], ['', 0, ''], ['', 0, ''], ['926 frame', 0, '926 frame'],
  ]);
});

test('a measured paragraph in a continued row uses the Word line pitch before saving', async ({ page }) => {
  await page.goto('/');
  const values = await page.evaluate(async () => {
    const { defaultPage } = await import('/src/types.ts');
    const { importEditableHwp } = await import('/src/hwp/editing.ts');
    const { editorExtensions } = await import('/src/extensions.ts');
    const { generateHTML } = await import('/node_modules/@tiptap/core/dist/index.js');
    const { hwpWrapFingerprint } = await import('/src/hwp-text-advances');
    const text = '설계 및 시설 부대비';
    const modes = ['source', 'row', 'table', 'no heading', 'fixed', 'no measurement', 'cell pitch'];
    const html = modes.map(mode => {
      const grid = document.createElement('table');
      grid.innerHTML = '<tr data-hwp-grid-row="true" data-row-split="allow"><td colwidth="240">' +
        '<p style="line-height:19.1px">' + text + '</p></td></tr>';
      if (mode !== 'table') grid.dataset.hwpTableContinuation = '1';
      if (mode !== 'no heading') grid.dataset.hwpHeaderEdge = 'true';
      const row = grid.rows[0], p = row.querySelector('p')!;
      if (mode !== 'row') row.dataset.hwpRowContinued = 'true';
      if (mode === 'fixed') delete row.dataset.rowSplit;
      if (mode === 'cell pitch') p.dataset.hwpCellLine = '1 Percent 14.7 19.1 14.7 19.1';
      if (mode !== 'no measurement') p.dataset.hwpSourceWrap = JSON.stringify({
        fingerprint: hwpWrapFingerprint(text), ends: [4, 8],
      });
      return grid.outerHTML;
    }).join('');
    return ['win32', 'darwin', 'linux', 'android'].map(platform => {
      Object.defineProperty(window, 'wordDesktop', { value: { platform }, configurable: true });
      const doc = importEditableHwp({ html, page: defaultPage, warnings: [] }, '표.hwpx');
      const root = document.createElement('div');
      root.innerHTML = generateHTML(doc.content, editorExtensions);
      return [...root.querySelectorAll<HTMLParagraphElement>('td > p')].map(p => parseFloat(p.style.lineHeight));
    });
  });
  for (const row of values) {
    expect(row[0]).toBeCloseTo(287 / 15, 4);
    expect(row.slice(1)).toEqual([19.1, 19.1, 19.1, 19.1, 19.1, 19.1]);
  }
});

test('a last empty line uses its painted height only between two measured baselines', async ({ page }) => {
  await page.goto('/');
  const results = await page.evaluate(async () => {
    const { applyHwpFlow } = await import('/src/hwp/import-flow');
    return [true, false].map(win => ['same', 'text', 'br', 'gap', 'no start', 'different font'].map(mode => {
      const root = document.createElement('template');
      root.innerHTML = '<p data-hwp-guide="0 756 16 0 0 60 640" data-hwp-body-bottom="800.4" style="line-height:24px"></p>' +
        '<p data-hwp-guide="0 780 20 0 0 60 640" data-hwp-body-bottom="800.4" style="font-size:15pt;line-height:30px"></p>' +
        '<div data-page-break="true"></div><p data-hwp-guide="1 60 20 100 1 60 640" data-hwp-body-bottom="800.4">제목</p>';
      const [before, line, after] = [...root.content.querySelectorAll('p')];
      if (mode === 'text') line.textContent = '추가';
      if (mode === 'br') line.innerHTML = '<br>';
      if (mode === 'gap') before.style.lineHeight = '22px';
      if (mode === 'no start') delete after.dataset.hwpGuide;
      if (mode === 'different font') line.style.fontSize = '12pt';
      applyHwpFlow(root.content, win, win ? undefined : new Map());
      return [line.style.lineHeight, line.textContent, line.childElementCount];
    }));
  });
  for (const row of results) {
    expect(row.map(v => v[0])).toEqual(['20px', '30px', '30px', '30px', '30px', '30px']);
    expect(row[1][1]).toBe('추가');
    expect(row[2][2]).toBe(1);
  }
});

test('only the measured surplus of a floating label before a split table supplies paragraph spacing', async ({ page }) => {
  await page.goto('/');
  const result = await page.evaluate(async () => {
    const { fitMeasuredGrid } = await import('/src/hwp/measured-flow');
    return ['source', 'intact', 'extra', 'later', 'left', 'spacing'].map(mode => {
      const root = document.createElement('template');
      root.innerHTML = '<table><tr><td><p>절차</p></td></tr></table>' +
        '<p style="line-height:28px;font-size:15pt">첫 안내 문구</p><p></p>' +
        '<table data-table-anchor="{}"><tr><td><p>다음 분할 행</p></td></tr></table>';
      const blocks = [...root.content.children] as HTMLElement[];
      const table = blocks[0] as HTMLTableElement;
      table.dataset.tableAnchor = JSON.stringify({ x: 0, y: 0, bottom: 0, reference: 'paragraph',
        horizontal: 'margin', wrap: mode === 'left' ? 'left' : 'right', right: 0 });
      if (mode !== 'intact') blocks[3].querySelector('tr')!.dataset.hwpSplitRowMinimum = JSON.stringify({
        height: 320, fragment: 120, widths: [600], fingerprint: '0123456789abcdef',
      });
      if (mode === 'spacing') blocks[1].style.marginBottom = '3px';
      const box = { page: 3, y: 200, width: 150, height: 27.5, lines: 0, top: 50, bottom: 800, body: 600 };
      const boxes = [box, { ...box, height: 23.4, width: 590, lines: 2 },
        { ...box, y: mode === 'extra' ? 266 : 263.5, width: 0 },
        { ...box, page: mode === 'later' ? 4 : 3, y: 598, height: 200, width: 600 }];
      fitMeasuredGrid(table, box, blocks, boxes, 0);
      return [parseFloat(blocks[1].style.marginBottom) || 0, blocks[1].style.lineHeight];
    });
  });
  expect(result.map(v => v[0])).toEqual([7.53333, 0, 0, 0, 0, 3]);
  expect(result.map(v => v[1])).toEqual(Array(6).fill('28px'));
});

test('an inline diagram measures just the intact single-line captions in merged cells', async ({ page }) => {
  await page.goto('/');
  const result = await page.evaluate(async () => {
    const { fitMeasuredGrid } = await import('/src/hwp/measured-flow');
    return ['caption', 'tall', 'grid', 'hard return', 'source'].map(mode => {
      const root = document.createElement('template');
      root.innerHTML = '<table><tr><td><table style="width:580px;margin-bottom:6px">' +
        '<tr style="height:24px"><td colspan="2" colwidth="110,90" style="width:200px;padding:2px 6px">' +
        '<p style="text-align:center;line-height:16px;--hwp-cell-line:1 Percent 16 22.4 16 16">자금 신청 →</p>' +
        '</td></tr><tr><td></td><td></td></tr><tr><td></td><td></td></tr></table></td></tr></table><p></p>';
      const blocks = [...root.content.children] as HTMLElement[], grid = blocks[0] as HTMLTableElement;
      const row = grid.querySelector('table')!.rows[0], p = row.querySelector('p')!;
      if (mode === 'tall') row.style.height = '42px';
      if (mode === 'grid') row.cells[0].setAttribute('colwidth', '120,90');
      if (mode === 'hard return') p.append(document.createElement('br'));
      if (mode === 'source') p.dataset.hwpFitLine = '185 2';
      const box = { page: 0, y: 500, height: 120, width: 580, lines: 0, top: 50, bottom: 800, body: 600 };
      fitMeasuredGrid(grid, box, blocks, [box, { ...box, page: 1, y: 50 }], 0);
      return [p.dataset.hwpFitLine || '', p.textContent, p.style.lineHeight];
    });
  });
  expect(result).toEqual(['188 1', '', '', '', '185 2'].map(v => [v, '자금 신청 →', '16px']));
});

test('a continued grid must not be squeezed into the height of its first fragment', async ({ page }) => {
  await page.goto('/');
  const results = await page.evaluate(async () => {
    const { fitMeasuredGrid } = await import('/src/hwp/measured-flow');
    return [50, 330].map(y => {
      const root = document.createElement('template');
      root.innerHTML = '<table>' + '<tr data-hwp-grid-row="true"><td><p>항목</p></td></tr>'.repeat(12) + '</table><p></p>';
      const blocks = [...root.content.children] as HTMLElement[], table = blocks[0] as HTMLTableElement;
      const box = { page: 0, y: 80, height: 718, width: 570, lines: 0, top: 50, bottom: 800, body: 600 };
      fitMeasuredGrid(table, box, blocks, [box, { ...box, page: 1, y, height: 13, width: 0 }], 0);
      return table.dataset.hwpFitTable || '';
    });
  });
  expect(results).toEqual(['710 inline', '']);
});

test('a measured grid may use the trailing leading of its last caption across an explicit page break', async ({ page }) => {
  await page.goto('/');
  const values = await page.evaluate(async () => {
    const { fitMeasuredEnd, overflowFits, applyOverflowFits } = await import('/src/hwp/measured-flow');
    return ['good', 'noGrid', 'unrelated', 'twoLines', 'clipped', 'differentPage', 'changed'].map(mode => {
      const t = document.createElement('template');
      t.innerHTML = '<table><tr><td>표</td></tr></table><p style="line-height:26px">한 줄 설명</p>' +
        '<div data-page-break="true"></div><p>다음 장</p>';
      const blocks = [...t.content.children] as HTMLElement[];
      if (mode !== 'noGrid') blocks[0].dataset.hwpFlowGrid = 'measured';
      const row = { page: 5, top: 70, bottom: 960, y: 660, height: 275, lines: 0, body: 600, width: 598 };
      const caption = { ...row, y: 942, lines: mode === 'twoLines' ? 2 : 1, height: mode === 'clipped' ? 20 : 16 };
      const next = { ...row, page: mode === 'unrelated' ? 7 : 6, y: 72, height: 18, lines: 1 };
      if (mode === 'differentPage') row.page = 4;
      const pending = new Map();
      fitMeasuredEnd(blocks, [row, caption, undefined, next], 1, pending);
      const fits = overflowFits(t.content, pending);
      if (mode === 'changed') blocks[1].textContent += ' 수정';
      const result = applyOverflowFits(t.innerHTML, fits);
      if (!result) return 'invalid';
      t.innerHTML = result;
      return t.content.querySelector('p')!.style.lineHeight;
    });
  });
  expect(values).toEqual(['17px', '26px', '26px', '26px', '26px', '26px', 'invalid']);
});
test('reimported contents entries reserve only the remaining leading and never inset an adjusted tab twice', async ({page}) => {
  await page.goto('/');
  const result = await page.evaluate(async () => {
    const { applyHwpFlow } = await import('/src/hwp/import-flow');
    return [[600, 560], [569.5, 546], [521, 546], [569.5, 575]].map(([tab, width]) => {
      const root = document.createElement('template');
      root.innerHTML = '<p data-hwp-guide="2 860 18 ' + width + ' 1 40 600" data-hwp-body-bottom="900" ' +
        'style="line-height:56px;margin:0 30px 0 10px;text-indent:0">제목\t 42</p>';
      const p = root.content.querySelector('p')!;
      p.dataset.tabStops = JSON.stringify([{ position: tab, type:'right', leader:'dot' }]);
      applyHwpFlow(root.content, false);
      return [JSON.parse(p.dataset.tabStops!)[0].position, p.style.lineHeight];
    });
  });
  // The first save rounds down to Word twips. An existing stop, even
  // one half a twip away, must remain exactly where it was.
  expect(result).toEqual([[8542 / 15, '39px'], [569.5, '39px'], [521, '56px'], [569.5, '56px']]);
});

test('a measured inline table can retain a small illustration only with a matching caption baseline', async ({page}) => {
  await page.goto('/');
  const result = await page.evaluate(async () => {
    const { fitMeasuredGrid } = await import('/src/hwp/measured-flow');
    return ['small', 'floating', 'tall', 'different-page', 'no-baseline'].map(mode => {
      const table = document.createElement('table');
      table.dataset.hwpInlineTableTop = '142';
      table.innerHTML = '<tbody>' + '<tr data-hwp-grid-row="1" style="height:80px"><td>text</td></tr>'.repeat(10) + '</tbody>';
      const img = document.createElement('img');
      img.width = 70;
      img.height = mode === 'tall' ? 50 : 14;
      img.dataset.inlineImage = 'true';
      if (mode === 'floating') img.dataset.imageFloating = '1';
      table.rows[0].cells[0].prepend(img);
      const caption = document.createElement('p');
      const box = { page: 1, y: 40, top: 40, bottom: 990, height:800, width:600, body:600, lines:0 };
      const next = { ...box, page: mode === 'different-page' ? 2 : 1, y: mode === 'no-baseline' ? 915 : 850, lines:1, height:14 };
      fitMeasuredGrid(table, box, [table, caption], [box, next], 0);
      return table.dataset.hwpFitTable ?? '';
    });
  });
  expect(result).toEqual(['797 inline', '', '', '', '']);
});
