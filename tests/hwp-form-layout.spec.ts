import { test, expect } from '@playwright/test';

test('measured HWP lines only tighten a small overflow and remain editable', async ({ page }) => {
  await page.goto('/');
  const result = await page.evaluate(async () => {
    const { fitMeasuredHwpLines } = await import('/src/hwp/editing.ts');
    const root = document.createElement('div');
    document.body.append(root);
    const sample = document.createElement('span');
    sample.style.cssText = 'font-family:monospace;font-size:20px';
    sample.textContent = 'MMMMMMMMMM';
    root.append(sample);
    const width = sample.getBoundingClientRect().width / 2;
    sample.remove();
    const check = (space: number, lines: number, hardBreak = false) => {
      const p = document.createElement('p');
      p.style.cssText = `font:20px/32px monospace;width:${space}px;overflow-wrap:break-word;margin:0`;
      p.dataset.hwpFitLine = `${space} ${lines}`;
      p.append(sample.cloneNode(true));
      if (hardBreak) p.append(document.createElement('br'));
      root.replaceChildren(p);
      const before = p.offsetHeight;
      fitMeasuredHwpLines(root);
      const after = p.offsetHeight;
      const span = p.querySelector('span')!;
      const spacing = parseFloat(span.style.letterSpacing) || 0;
      span.textContent += sample.textContent;
      return { before, after, spacing, grew: p.offsetHeight > after, hint: p.hasAttribute('data-hwp-fit-line') };
    };
    const checks = [check(width - 3, 2), check(width + 3, 2), check(width / 2, 2),
      check(width - 3, 2, true), check(width - 3, 0)];
    root.remove();
    return checks;
  });
  expect(result[0]).toMatchObject({ before: 96, after: 64, grew: true });
  expect(result[0].spacing).toBeLessThan(0);
  expect(result[0].spacing).toBeGreaterThanOrEqual(-2.1);
  expect(result.slice(1).every(r => r.spacing === 0 && r.before === r.after)).toBe(true);
  expect(result.every(r => !r.hint)).toBe(true);
});

test('a verified one-line heading precedes an intact floating grid, but overlapping text does not', async ({ page }) => {
  await page.goto('/');
  const results = await page.evaluate(async () => {
    const { sourceHostBeforeFloatingTable } = await import('/src/hwp/paragraph-layout.ts');
    const pitches = new Map([['page:0:1', 1], ['top:0:1', 90], ['lines:0:1', 1]]);
    return [110, 99, 138].map(y => {
      const doc = {
        getTableProperties: () => JSON.stringify({ vertRelTo: 'Para', vertAlign: 'Top', textWrap: 'TopAndBottom', vertOffset: 1350 }),
        getParagraphLineMetrics: () => JSON.stringify({ stored: true, controlCount: 1, tables: [{ inline: false, outerTop: 2 }],
          lines: [{ baseline: 12, height: 15, spacing: 8, verticalPosition: 0 }] }),
        getTableCellBboxes: () => JSON.stringify([{ pageIndex: 1, y }, { pageIndex: 1, y: y + 40 }]),
        getPageInfo: () => JSON.stringify({ columns: [{}], marginTop: 60, marginHeader: 30 }),
      };
      return sourceHostBeforeFloatingTable(doc as any, 0, 1, 0, pitches);
    });
  });
  expect(results).toEqual([true, false, false]);
});

test('a URL field keeps a single visible label and rejects ambiguous commands', async ({ page }) => {
  await page.goto('/');
  const result = await page.evaluate(async () => {
    const { cellUrlHtml } = await import('/src/hwp/cell-content.ts');
    const url = 'https://example.org/?a=1&b=2';
    const source = '<p><span>https://example.org/?a=1&amp;b=2</span></p><!-- rhwp: 셀 안 Field -->';
    const begin = { offset: 0, kind: 'fieldBegin', fieldType: 'HYPERLINK', fieldId: '5', fieldArgument: url.replace(':', '\\:').replace('?', '\\?') + ';1;0;0;' };
    const end = { offset: url.length, kind: 'fieldEnd', fieldId: '5' };
    const target = document.createElement('div');
    target.innerHTML = cellUrlHtml(source, url, [begin, end]) ?? '';
    return [target.textContent === url, target.querySelector('a')?.getAttribute('href') === url,
      !!cellUrlHtml(source, url, [{ ...begin, fieldArgument: 'https://other.example/;1;0;0;' }, end]),
      !!cellUrlHtml(source, url, [begin, { ...end, fieldId: '7' }]),
      !!cellUrlHtml(source, url, [begin, { ...end, offset: 1 }])];
  });
  expect(result).toEqual([true, true, false, false, false]);
});

test('only verified cached field results replace cell object markers', async ({ page }) => {
  await page.goto('/');
  const result = await page.evaluate(async () => {
    const { cachedCellField, cellUrlHtml } = await import('/src/hwp/cell-content.ts');
    const marker = '<!-- rhwp: 셀 안 Field -->';
    const plain = '<p><span>1,234</span></p>';
    const start = { offset: 0, kind: 'fieldBegin', fieldId: '7', fieldType: 'FORMULA' };
    const end = { offset: 5, kind: 'fieldEnd', fieldId: '7' };
    const cached = (s: string, text = '1,234', id = '7') =>
      cachedCellField(s, text, [start, { ...end, fieldId: id }]);
    const url = 'https://example.org/';
    const linked = cellUrlHtml('<p><span>URL </span><span>' + url + '</span></p>' + marker, 'URL ' + url,
      [{ ...start, offset: 4, fieldType: 'HYPERLINK', fieldArgument: url + ';1;0;0;' }, { ...end, offset: 4 + url.length }]);
    return [cached(plain + marker) === plain, !!cached(plain), !!cached(plain + marker, '1,235'),
      !!cached(plain + marker, '1,234', '8'), !!cached(plain + marker + marker),
      linked === '<p><span>URL </span><a href="' + url + '"><span>' + url + '</span></a></p>',
      cachedCellField(plain + marker, '1,234', [{ ...start, fieldType: 'CLICK_HERE' }, end]) === plain];
  });
  expect(result).toEqual([true, false, false, false, false, true, true]);
});

test('inline labels share a line only if both painted grids fit the stored line', async ({ page }) => {
  await page.goto('/');
  const result = await page.evaluate(async () => {
    const { hwpSideBySideTableAnchor } = await import('/src/hwp/table-position.ts');
    const positions = [10, 130].map((x, i) => ({ x, y: 60, w: 100, h: i ? 90 : 100, page: 0, type: 'table' }));
    const doc = {
      getPageInfo: () => JSON.stringify({ columns: [{}], marginTop: 30, marginHeader: 10, bodyLeft: 10,
        bodyRight: 240, footerArea: { y: 200 } }),
      getParagraphLineMetrics: () => JSON.stringify({ stored: true, controlCount: 4,
        lines: [{ width: 230, height: 100, verticalPosition: 20 }] }),
      getTableProperties: () => JSON.stringify({ treatAsChar: true, allowOverlap: true, restrictInPage: true,
        textWrap: 'InFrontOfText', pageBreak: 0, outerTop: 0, outerBottom: 0, vertRelTo: 'Para',
        horzRelTo: 'Para', vertAlign: 'Top', horzAlign: 'Left' }),
      getTableDimensions: () => JSON.stringify({ colCount: 2, rowCount: 2, cellCount: 4 }),
      getTableCellBboxes: (_s: number, _p: number, c: number) => {
        const { x, y, h } = positions[c - 2];
        return JSON.stringify([0, 1, 2, 3].map(i => ({ cellIdx: i, pageIndex: 0, x: x + i % 2 * 50,
          y: y + Math.floor(i / 2) * h / 2, w: 50, h: h / 2 })));
      },
    };
    return [{}, { x: 90 }, { page: 1 }, { h: 120 }, { x: 140 }].map(change =>
      !!hwpSideBySideTableAnchor(doc as any, 0, 0, [2, 3], [positions[0], { ...positions[1], ...change }]));
  });
  expect(result).toEqual([true, false, false, false, false]);
});
