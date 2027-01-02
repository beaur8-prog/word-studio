import { expect, test } from '@playwright/test';

test('HWP continuation restores source lines only after the verified first fragment', async ({ page }) => {
  await page.goto('/');
  const proof = await page.evaluate(async () => {
    const { createPrintLayout } = await import('/src/print-layout.ts');
    const { hwpWrapFingerprint } = await import('/src/hwp-text-advances.ts');
    const labels = Array.from({ length: 7 }, (_, i) => [`Left ${i}`, `Right ${i}`]);
    const text = 'Alpha beta';
    const settings = {
      size: 'Custom', width: 100, height: 70, orientation: 'portrait', margin: 10,
      header: '', footer: '', pageNumbers: false,
    } as const;
    function source() {
      const wrapper = document.createElement('div');
      wrapper.innerHTML = '<table style="width:220px;table-layout:fixed;margin:0;border-collapse:collapse"><colgroup><col style="width:110px"><col style="width:110px"></colgroup></table>';
      const table = wrapper.querySelector('table')!;
      labels.forEach((cells, i) => {
        const row = table.insertRow();
        row.dataset.testRow = String(i);
        row.dataset.rowSplit = 'avoid';
        row.style.height = (i === 0 ? 30 : 55) + 'px';
        for (const label of cells) {
          const cell = document.createElement(i === 0 ? 'th' : 'td');
          cell.style.cssText = 'padding:0;border:0;vertical-align:top';
          const paragraph = document.createElement('p');
          paragraph.style.cssText = 'font:12px/20px Arial;margin:0';
          paragraph.textContent = label;
          cell.append(paragraph); row.append(cell);
        }
      });
      const paragraph = table.rows[4].cells[0].querySelector('p')!;
      paragraph.textContent = text;
      paragraph.dataset.hwpSourceSpaces = 'true';
      paragraph.dataset.testContinuation = 'true';
      return wrapper;
    }
    const before = await createPrintLayout(source().innerHTML, settings);
    const first = before.element.querySelector<HTMLTableElement>('.print-content table')!;
    const body = first.closest('.print-content')!.getBoundingClientRect();
    const cut = Number(first.rows[first.rows.length - 1].dataset.testRow);
    const line = before.element.querySelector<HTMLElement>('[data-test-continuation]')!;
    const sizes = { outer: line.parentElement!.getBoundingClientRect().width, text: line.getBoundingClientRect().width };
    const box = first.getBoundingClientRect();
    const sourcePolicy = { row: cut, rows: labels.length, bodyWidth: body.width, bodyHeight: body.height,
      tableTop: box.top - body.top, cells: labels[cut].map(hwpWrapFingerprint) };
    before.dispose();
    const base = source();
    const candidate = base.querySelector<HTMLElement>('[data-test-continuation]')!;
    candidate.dataset.hwpSourceWrap = JSON.stringify({ fingerprint: hwpWrapFingerprint(text), ends: [5, 9], cellWidth: sizes });
    const trial = async (mode: 'natural' | 'matching' | 'cell edited' | 'measure') => {
      const markup = base.cloneNode(true) as HTMLDivElement;
      const table = markup.querySelector('table')!;
      if (mode !== 'natural') table.dataset.hwpTableContinuation = JSON.stringify(sourcePolicy);
      if (mode === 'cell edited') table.rows[cut].cells[0].querySelector('p')!.textContent = 'Edited';
      const rendered = await createPrintLayout(markup.innerHTML, settings, undefined, undefined,
        { paintHwpCellLines: mode !== 'measure' });
      try {
        const projected = rendered.element.querySelector('[data-test-continuation]')!;
        return { text: projected.textContent, breaks: projected.querySelectorAll('br').length, pages: rendered.pages };
      } finally { rendered.dispose(); }
    };
    return { cut, natural: await trial('natural'), matching: await trial('matching'),
      edited: await trial('cell edited'), measure: await trial('measure') };
  });
  expect(proof.cut).toBeGreaterThan(0);
  expect(proof.cut).toBeLessThan(4);
  expect(proof.matching).toEqual({ ...proof.natural, breaks: 1 });
  expect(proof.natural).toEqual({ ...proof.measure, breaks: 0 });
  expect(proof.edited).toEqual(proof.natural);
});

test('native export uses only the witnessed cell heads in the clear bottom margin', async ({ page }) => {
  await page.goto('/');
  const result = await page.evaluate(async () => {
    const { createPrintLayout } = await import('/src/print-layout.ts');
    const { hwpOverhangCellFingerprint, nativeOverhangOriginAttribute } = await import('/src/hwp-table-continuation.ts');
    const { normalizeHwpWrapText, hwpWrapFingerprint } = await import('/src/hwp-text-advances.ts');
    const settings = { size: 'Custom', width: 100, height: 90, orientation: 'portrait',
      margin: 10, header: '', footer: '', pageNumbers: false } as const;
    const probe = await createPrintLayout('<p>Paper dimensions</p>', settings);
    const paper = probe.element.querySelector('.print-content')!.getBoundingClientRect();
    probe.dispose();
    const originals = ['The first written phrase continues over more lines', 'Short words followed by a longer last phrase'];
    const heads = ['The first', 'Short words'];
    const wrapper = document.createElement('div');
    wrapper.innerHTML = '<table style="width:220px;table-layout:fixed;margin:0;border-collapse:collapse"><colgroup><col style="width:110px"><col style="width:110px"></colgroup></table>';
    const table = wrapper.querySelector('table')!;
    for (const [index, texts] of [['Header A', 'Header B'], ['Tall row A', 'Tall row B'], originals, ['Tail A', 'Tail B']].entries()) {
      const row = table.insertRow();
      row.dataset.testRow = String(index);
      row.dataset.rowSplit = index === 2 ? 'allow' : 'avoid';
      if (index === 1) row.style.height = (paper.height - 30) + 'px';
      for (const text of texts) {
        const cell = document.createElement(index ? 'td' : 'th');
        cell.style.cssText = 'padding:0;border:0;vertical-align:top';
        const p = document.createElement('p');
        p.style.cssText = 'font:12px/20px Arial;margin:0';
        p.textContent = text;
        row.append(cell); cell.append(p);
      }
    }
    const proof = { row:2, rows:4, bodyWidth:paper.width, bodyHeight:paper.height, tableTop:0,
      cells: originals.map(value => hwpOverhangCellFingerprint([value])),
      overhang: { page:1, end:paper.height + 16, defaultHostOrigin:true, heads:heads.map(text => {
        const normalized = normalizeHwpWrapText(text);
        return { end:normalized.length, fingerprint:hwpWrapFingerprint(normalized) };
      }) },
    };
    async function fragments(mode: 'verified' | 'wrong' | 'ordinary') {
      if (mode === 'ordinary') delete table.dataset.hwpTableContinuation;
      else table.dataset.hwpTableContinuation = JSON.stringify(mode === 'verified' ? proof :
        { ...proof, overhang: { ...proof.overhang, heads: [proof.overhang.heads[0],
          { ...proof.overhang.heads[1], fingerprint:'0000000000000000' }] } });
      const layout = await createPrintLayout(wrapper.innerHTML, settings, undefined, undefined,
        { paintHwpCellLines:false, hwpNativeExport:true });
      try {
        return [...layout.element.querySelectorAll<HTMLTableRowElement>('[data-test-row="2"]')].map(row => ({
          page:Number(row.closest<HTMLElement>('.print-page')?.dataset.page),
          text:[...row.cells].map(cell => cell.textContent ?? ''),
          verifiedOrigin: row.closest('table')!.hasAttribute(nativeOverhangOriginAttribute),
        }));
      } finally { layout.dispose(); }
    }
    return { originals, heads, ordinary:await fragments('ordinary'), verified:await fragments('verified'), wrong:await fragments('wrong') };
  });
  expect(result.wrong).toEqual(result.ordinary);
  expect(result.ordinary[0].page).toBeGreaterThan(1);
  expect(result.verified[0].page).toBe(1);
  expect(result.verified.map(part => part.verifiedOrigin)).toEqual([true, ...result.verified.slice(1).map(() => false)]);
  expect(result.verified[0].text.map(text => text.trimEnd())).toEqual(result.heads);
  expect(result.originals.every((value, col) => result.verified.map(part => part.text[col]).join('') === value)).toBe(true);
});

test('an expanded first grid ends immediately before a complete repeated-header merge', async ({ page }) => {
  await page.goto('/');
  const states = await page.evaluate(async () => {
    const { sourceExpandedFirstRows, sourceMergeAfterHeader, sourceSplitGridHeight } = await import('/src/hwp/source-table-continuation');
    const { prefersIntactHwpMerge } = await import('/src/row-split-policy');
    const body = () => ({ top: 20, bottom: 410, columns: 1 });
    const ends = new Map([[1, 40], [2, 40]]);
    const cell = (index: number, row: number, col: number, rowSpan = 1, colSpan = 1) =>
      ({ index, row, col, rowSpan, colSpan, isHeader: !row });
    const rows = new Map([
      [0, [cell(0, 0, 0), cell(1, 0, 1), cell(2, 0, 2)]],
      [1, [cell(3, 1, 0), cell(4, 1, 1), cell(5, 1, 2)]],
      [2, [cell(6, 2, 0, 2), cell(7, 2, 1), cell(8, 2, 2)]],
      [3, [cell(9, 3, 1), cell(10, 3, 2)]],
    ]);
    const bands = [[0, 180, 20], [0, 200, 120], [1, 40, 80], [1, 120, 60]];
    const boxes = new Map([...rows].map(([row, cells]) => [row, cells.map(c => ({
      row, cellIdx: c.index, pageIndex: bands[row][0], y: bands[row][1], h: c.rowSpan > 1 ? 140 : bands[row][2],
    }))]));
    const measure = () => sourceExpandedFirstRows(rows, boxes, [20, 100, 80, 60], body, ends) ?? null;
    const placement = (start = 40, page = 1, bounds = body()) =>
      sourceMergeAfterHeader(rows, boxes, 2, page, bounds, start) ?? null;
    // Merges later in the table use just the witnessed last row, header and
    // complete group. The original first rows need not have expanded.
    const merged = [placement(), placement(41), placement(40, 0), placement(40, 1, { ...body(), columns: 2 }),
      placement(40, 1, { ...body(), bottom: 179 })];
    const grid = [measure()];
    boxes.get(1)![1].h -= 4;
    merged.push(placement());
    grid.push(measure());
    boxes.get(1)![1].h += 4;
    boxes.get(2)![0].h += 5;
    merged.push(placement());
    grid.push(measure());
    boxes.get(2)![0].h -= 5;
    boxes.get(3)![0].pageIndex = 2;
    merged.push(placement());
    grid.push(measure());

    const cells = [cell(11, 4, 0, 1, 2), cell(12, 4, 2)];
    const parts = [1, 2].flatMap(p => cells.map(c => ({ cellIdx: c.index, row: 4, pageIndex: p,
      y: p === 1 ? 360 : 40, h: p === 1 ? 45 : 95, w: 60 * c.colSpan })));
    const split = () => sourceSplitGridHeight(cells, parts, 150, body, ends) ?? null;
    const heights = [split()];
    parts[2].w++;
    heights.push(split());
    parts[2].w--;
    ends.set(2, 42);
    heights.push(split());

    const table = document.createElement('table');
    table.innerHTML = '<tr><td rowspan="2" style="vertical-align:middle">항목</td><td>1</td><td>2</td></tr>' +
      '<tr><td>3</td><td>4</td></tr>';
    const group = [...table.rows];
    for (const row of group) Object.assign(row.dataset, { hwpRowIntact: 'true', rowSplit: 'allow', hwpGridRow: 'true' });
    const applies = () => prefersIntactHwpMerge(group);
    const editable = [applies()];
    group[1].dataset.rowSplit = 'avoid';
    editable.push(applies());
    group[1].dataset.rowSplit = 'allow';
    group[0].cells[0].rowSpan = 1;
    editable.push(applies());
    return { grid, heights, editable, merged };
  });
  expect(states.merged).toEqual([2, null, null, null, null, 2, null, null]);
  expect(states.grid).toEqual([{ heights: [20, 120], span: 2 }, null, null, null]);
  expect(states.heights).toEqual([140, null, null]);
  expect(states.editable).toEqual([true, false, false]);
});

test('a form cover uses only the complete rows above a witnessed full-width continuation', async ({ page }) => {
  await page.goto('/');
  const cases = await page.evaluate(async () => {
    const { sourceCoverRowHeights, sourceMatchesRowHeights } = await import('/src/hwp/source-table-continuation');
    const cell = (index: number, row: number, col: number, rowSpan = 1, colSpan = 1, isHeader = false) =>
      ({ index, row, col, rowSpan, colSpan, isHeader });
    const cells = [cell(0, 0, 0, 2), cell(1, 0, 1), cell(2, 1, 1), cell(3, 2, 0, 1, 2)];
    const box = (cellIdx: number, y: number, h: number, pageIndex = 0) =>
      ({ cellIdx, pageIndex, row: cells[cellIdx].row, y, h, w: 120 * cells[cellIdx].colSpan });
    const boxes = [box(0, 160, 100), box(1, 160, 40), box(2, 200, 60), box(3, 260, 100), box(3, 20, 60, 1)];
    const body = () => ({ top: 20, bottom: 370, columns: 1 });
    const cover = () => sourceCoverRowHeights(cells, boxes, [35, 59, 80], 2, body) ?? null;
    const grid = [cover()];
    boxes[0].h -= 3;
    grid.push(cover());
    boxes[0].h += 3;
    boxes[2].y += 1;
    grid.push(cover());
    boxes[2].y -= 1;
    boxes[4].w--;
    grid.push(cover());
    boxes[4].w++;
    boxes[4].y += 4;
    grid.push(cover());
    boxes[4].y -= 4;
    boxes.pop();
    grid.push(cover());
    const same = () => sourceMatchesRowHeights(cells, boxes, [40, 60, 100]);
    const heights = [same()];
    boxes.push(box(1, 20, 40, 1));
    heights.push(same());
    cells[1].isHeader = true;
    heights.push(same());
    boxes.at(-1)!.h--;
    heights.push(same());
    boxes.pop();
    boxes.splice(2, 1);
    heights.push(same());
    return { grid, heights };
  });
  expect(cases.grid).toEqual([[40, 60], null, null, null, null, null]);
  expect(cases.heights).toEqual([true, false, true, false, false]);
});

test('a split inside a full-width group of empty HWP paragraphs retains the leading reservation', async ({ page }) => {
  await page.goto('/');
  const samples = await page.evaluate(async () => {
    const { tableFragmenter } = await import('/src/table-fragments');
    const { splitElement } = tableFragmenter({
      bodyHeight: () => 600, hasDeferredNote: () => false, deferredNotes: () => new Set<string>(),
    });
    return ['form', 'ordinary', 'exact', 'short', 'narrow', 'last'].map(mode => {
      const table = document.createElement('table');
      table.style.cssText = 'border-collapse:collapse;width:400px';
      const cell = table.insertRow().insertCell(), row = table.rows[0];
      cell.colSpan = mode === 'narrow' ? 1 : 3;
      cell.style.cssText = 'padding:0;vertical-align:middle;border:0';
      if (mode !== 'ordinary') row.dataset.hwpGridRow = 'true';
      if (mode === 'exact') row.dataset.wordRowRule = 'exact';
      row.dataset.rowSplit = 'allow';
      row.style.height = mode === 'short' ? '150px' : '60px';
      cell.innerHTML = '<p data-exact-line-height="true" style="margin:0;line-height:20px;height:20px"></p>'.repeat(mode === 'last' ? 5 : 7) +
        '<p style="margin:0;line-height:20px">본문</p>';
      document.body.append(table);
      const rest = splitElement(row, row.getBoundingClientRect().top + 106);
      const result = [!!rest, row.querySelectorAll('p').length, (row.textContent || '') + (rest?.textContent || '')];
      table.remove();
      return result;
    });
  });
  expect(samples).toEqual([[true, 5, '본문'], ...Array(4).fill([false, 8, '본문']), [false, 6, '본문']]);
});

test('repeated header edges require the whole original band including blank rows', async ({ page }) => {
  await page.goto('/');
  const observed = await page.evaluate(async () => {
    const { sourceRepeatedBandEnds, sourceMatchesIntactRow } = await import('/src/hwp/source-table-continuation');
    const cells = Array.from({ length: 6 }, (_, index) => ({
      index, row: Math.floor(index / 2), col: index % 2, rowSpan: 1, colSpan: 1, isHeader: index < 4,
    }));
    const body = (page: number) => ({ columns: 1, top: 100 + 10 * page, bottom: 800 });
    const band = (pageIndex: number) => cells.slice(0, 4).map(({ index: cellIdx, row, col }) => ({
      cellIdx, row, pageIndex, x: 60 + col * 200, w: 200, y: body(pageIndex).top + 4 + row * 30, h: row ? 6 : 30,
    }));
    const second = band(1);
    const edges = (copy = second) => Array.from(sourceRepeatedBandEnds(cells, [...band(0), ...copy], body));
    const bands = [edges(), edges(second.slice(0, 2)), edges([...second.slice(0, 3), second[1]])];
    for (const property of ['x', 'y', 'w', 'h'] as const) {
      second[3][property] += 1;
      bands.push(edges());
      second[3][property] -= 1;
    }
    bands.push(Array.from(sourceRepeatedBandEnds(cells, [...band(0), ...second],
      i => ({ ...body(i), columns: i ? 2 : 1 }))));
    cells[2].colSpan = 2;
    bands.push(edges());
    const pair = cells.slice(4);
    const parts = pair.map(({ index: cellIdx, row }) => ({ cellIdx, row, pageIndex: 2, y: 160, h: 42.04 }));
    const intact = () => sourceMatchesIntactRow(pair, parts, 42);
    const rows = [intact()];
    parts[1].h++;
    rows.push(intact());
    pair[1].rowSpan = 2;
    rows.push(intact());
    parts[1].pageIndex++;
    rows.push(intact());
    parts[1].pageIndex--;
    parts[1].y++;
    rows.push(intact());
    parts[1].y--;
    parts.push({ ...parts[0], pageIndex: 3 });
    rows.push(intact());
    return { bands, rows };
  });
  expect(observed.bands).toEqual([[[0, 140], [1, 150]], ...Array(7).fill([[0, 140]]), []]);
  expect(observed.rows).toEqual([true, false, true, false, false, false]);
});

test('a partially marked first row repeats only if every source cell reappears above the next row', async ({ page }) => {
  await page.goto('/');
  const options = await page.evaluate(async () => {
    const { sourceRepeatsFirstRow } = await import('/src/hwp/source-table-continuation');
    const cells = [0, 1, 2, 3].map(index => ({
      index, row: Math.floor(index / 2), col: index % 2, isHeader: index === 1, rowSpan: 1, colSpan: 1,
    }));
    const body = () => ({ columns: 1, top: 72, bottom: 800 });
    const boxes = [4, 5].flatMap(pageIndex => cells.map(({ index: cellIdx, row, col }) => ({
      cellIdx, row, pageIndex, x: 70 + col * 90, y: (pageIndex === 4 ? 190 : 74) + row * 21,
      w: col ? 480 : 90, h: row ? 300 : 21.1,
    })));
    const repeats = () => sourceRepeatsFirstRow(cells, boxes, 2, body, 2);
    const values = [repeats(), sourceRepeatsFirstRow(cells, boxes.slice(0, 4), 2, body, 2),
      sourceRepeatsFirstRow(cells, boxes.filter((_, i) => i !== 4), 2, body, 2)];
    for (const key of ['cellIdx', 'pageIndex', 'x', 'y', 'w', 'h'] as const) {
      boxes[4][key] += 1;
      values.push(repeats());
      boxes[4][key] -= 1;
    }
    boxes[6].y--;
    values.push(repeats());
    boxes[6].y++;
    cells[0].rowSpan = 2;
    values.push(repeats());
    cells[0].rowSpan = 1;
    cells[1].isHeader = false;
    values.push(repeats());
    return values;
  });
  expect(options).toEqual([true, ...Array(11).fill(false)]);
});

test('expanded row heights require ink at both insets and no split or edited minimum', async ({ page }) => {
  await page.goto('/');
  const values = await page.evaluate(async () => {
    const { sourceCenteredRowMinimum } = await import('/src/hwp/source-table-continuation');
    const cells = [0, 1].map(index => ({
      index, row: 1, col: index, rowSpan: 1, colSpan: 1, verticalAlign: 1, paddingTop: 525, paddingBottom: 525,
    }));
    const boxes = cells.map(c => ({ cellIdx: c.index, row: 1, pageIndex: 4, y: 80, h: 48 }));
    const lines = [[{ page: 4, y: 97, h: 14 }], [{ page: 4, y: 87, h: 14 }, { page: 4, y: 107, h: 14 }]];
    const run = (min = 32) => sourceCenteredRowMinimum(cells, boxes, min,
      () => ({ columns: 1, top: 60, bottom: 720 }), index => lines[index]) ?? null;
    const result = [run(), run(48), run(56)];
    lines[1][1].page++;
    result.push(run());
    lines[1][1].page--;
    lines[1][1].y--;
    result.push(run());
    lines[1][1].y++;
    cells[1].paddingBottom += 75;
    result.push(run());
    cells[1].paddingBottom -= 75;
    lines[0] = [];
    result.push(run());
    return result;
  });
  expect(values).toEqual([48, ...Array(6).fill(null)]);
});

test('continued rows retain the centred height only for ordered lines inside both native insets', async ({ page }) => {
  await page.goto('/');
  const values = await page.evaluate(async () => {
    const { sourceCenteredRowMinimum } = await import('/src/hwp/source-table-continuation');
    const cells = [0, 1].map(index => ({
      index, row: 1, col: index, rowSpan: 1, colSpan: 1, verticalAlign: 1, paddingTop: 525, paddingBottom: 525,
    }));
    const boxes = cells.map(c => ({ cellIdx: c.index, row: 1, pageIndex: 4, y: 80, h: 88 }));
    const lines = [87, 107, 127, 147].map(y => ({ page: 4, y, h: 14 }));
    return [{}, { page: 5 }, { y: 92 }, { y: 180 }, { y: NaN }, { h: 50 }].map(change =>
      sourceCenteredRowMinimum(cells, boxes, 32, () => ({ columns: 1, top: 60, bottom: 720 }),
        index => index === 0 ? [{ page: 4, y: 117, h: 14 }]
          : lines.map((line, i) => i === 1 ? { ...line, ...change } : line)) ?? null);
  });
  expect(values).toEqual([88, null, null, null, null, null]);
});

test('a grid fitted by the original viewer needs a common ratio, a real page edge and every merged cell', async ({ page }) => {
  await page.goto('/');
  const result = await page.evaluate(async () => {
    const { sourceFittedPageRows } = await import('/src/hwp/source-table-continuation');
    const cells = [[0,0,2],[0,1,1],[1,1,1],[2,0,1],[2,1,1]].map(([row,col,rowSpan],index) =>
      ({row,col,rowSpan,index,colSpan:1}));
    const boxes = [[100,147],[100,49],[149,98],[247,49],[247,49]].map(([y,h],cellIdx) =>
      ({pageIndex:2,cellIdx,row:cells[cellIdx].row,y,h}));
    const call = (bottom=298) => sourceFittedPageRows(cells,boxes,[50,100,50],() => ({top:20,bottom,columns:1})) ?? null;
    const observed = [call(),call(302)];
    boxes[0].h -= 2;
    observed.push(call());
    boxes[0].h += 2;
    boxes[2].pageIndex = 3;
    observed.push(call());
    boxes[2].pageIndex = 2;
    boxes[2].h += 3;
    boxes[2].y -= 3;
    boxes[1].h -= 3;
    observed.push(call());
    return observed;
  });
  expect(result).toEqual([[49,98,49],null,null,null,null]);
});
test('an anchored frame can absorb a taller header in the last row only with matching physical edges', async ({ page }) => {
  await page.goto('/');
  const result = await page.evaluate(async () => {
    const { sourceFittedPageRows } = await import('/src/hwp/source-table-continuation');
    const cells = [[0,0,2],[0,1,1],[1,1,1],[2,0,1],[2,1,1]].map(([row,col,rowSpan],index) =>
      ({row,col,rowSpan,index,colSpan:1}));
    const boxes = [[100,154],[100,54],[154,100],[254,42],[254,42]].map(([y,h],cellIdx) =>
      ({pageIndex:2,cellIdx,row:cells[cellIdx].row,y,h}));
    const call = (frame?: number, bottom = 298) =>
      sourceFittedPageRows(cells, boxes, [50,100,50], () => ({ top:20, bottom, columns:1 }), frame) ?? null;
    const matches = [call(196), call(), call(198), call(196, 306)];
    boxes[0].h--;
    matches.push(call(196));
    boxes[0].h++;
    boxes[3].pageIndex++;
    matches.push(call(196));
    return matches;
  });
  expect(result).toEqual([[54,100,42], null, null, null, null, null]);
});
