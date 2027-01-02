import { expect, test } from '@playwright/test';
import { measuredHwpColumns, measuredVerticalOverhang, mergedCellFinalMinimum, widthsPreserveSoftWrap } from '../src/hwp/table-grid';
import { measuredGridFits } from '../src/hwp-measured-grid';

test('keep the one-page vertical merge past the body only with matching cell and line measures', () => {
  const columns = [100.4, 80.4];
  const cells = [0, 1, 1].map((col, index) => ({
    index, col, colSpan: 1, rowSpan: col ? 1 : 2, width: col ? 6030 : 7530,
    textDirection: 0, paddingLeft: 75, paddingRight: 75,
  }));
  const boxes = cells.map(c => ({ cellIdx: c.index, pageIndex: 0, x: c.col ? 120.4 : 20, w: c.width / 75 }));
  const measure = (mode = '') => {
    const reader = {
      getPageInfo: () => JSON.stringify({ width: mode === 'paper' ? 198 : 220, bodyLeft: 20, columns: [{ width: 160 }] }),
      getCellParagraphCount: () => 1,
      getCellParaPropertiesAt: () => JSON.stringify({ headType: 'None', indent: mode === 'indent' ? 2 : 0 }),
      getTextInCellByPath: () => mode === 'empty' ? ' ' : '가나다라',
      getParagraphLineMetrics: (_s: number, _p: number, path: string) => {
        const width = JSON.parse(path)[0].cellIndex === 0 ? 98.4 : 78.4;
        return JSON.stringify({ stored: mode !== 'missing', controlCount: mode === 'control' ? 1 : 0,
          lines: [{ textStart: 0, width }, { textStart: mode === 'offset' ? 0 : 3, width: mode === 'width' ? width + 1 : width }] });
      },
    };
    return measuredVerticalOverhang(reader, 0, 0, 0, columns, cells, boxes);
  };
  expect(measuredHwpColumns(cells, 2, 13560, boxes)).toBeDefined();
  expect(measure()).toBe('2700 2400');
  expect(measuredGridFits(measure(), 2700, 2400)).toBe(true);
  expect(measuredGridFits(measure(), 2700, 2385)).toBe(false);
  expect(measuredGridFits(measure(), 2715, 2400)).toBe(false);
  for (const input of ['paper', 'indent', 'empty', 'control', 'missing', 'offset', 'width'])
    expect(measure(input)).toBeUndefined();
  boxes[2].pageIndex++;
  expect(measure()).toBeUndefined();
  boxes[2].pageIndex--;
  cells[0].rowSpan = 1;
  expect(measure()).toBeUndefined();
});

test('round cumulative Hangul grid edges just once and preserve ordinary row flow', () => {
  const cols = [752, 768], width = 1520;
  const cells = [
    { index: 0, col: 0, colSpan: 2, width, isHeader: true },
    ...cols.map((width, col) => ({ index: col + 1, col, colSpan: 1, width, isHeader: false })),
  ];
  const b = (cellIdx: number, pageIndex: number, x: number, w: number) => ({cellIdx, pageIndex, x, w});
  const boxes = [b(0, 0, 20, 20.3), b(0, 1, 20, 20.3), b(1, 1, 20, 10), b(2, 1, 30, 10.2)];
  expect(measuredHwpColumns(cells, 2, width, boxes)?.map(w => Math.round(w * 15))).toEqual([150,154]);
  expect(measuredHwpColumns(cells, 2, width, [...boxes, b(2, 2, 30, 10.2)])).toBeUndefined();
  expect(measuredHwpColumns(cells, 2, width, boxes.slice(0,-1))).toBeUndefined();
  expect(measuredHwpColumns(cells, 2, width, [...boxes.slice(0,-1), b(2, 1, 33, 10.2)])).toBeUndefined();
  expect(measuredGridFits('304 300', 304, 300)).toBe(true);
  expect(measuredGridFits('304 300', 310, 300)).toBe(false);
  expect(measuredGridFits('304 300', 304, 290)).toBe(false);
});

test('overlapping merged cells can uniquely determine a column with no single-cell width', () => {
  const widths = [762, 779, 793];
  const edges = [0, 762, 1541, 2334];
  const cells = [[0,2],[2,1],[0,1],[1,2]].map(([col,colSpan], index) =>
    ({ index, col, colSpan, width: edges[col+colSpan] - edges[col] }));
  const boxes = cells.map(c => ({ cellIdx: c.index, pageIndex: 0, x: 8 + edges[c.col] / 75, w: c.width / 75 }));
  expect(measuredHwpColumns(cells, 3, edges[3], boxes)?.map(v => Math.round(v * 15)))
    .toEqual(widths.map((_,i) => Math.round(edges[i+1]/5) - Math.round(edges[i]/5)));
  expect(measuredHwpColumns(cells.slice(0,2), 3, edges[3], boxes.slice(0,2))).toBeUndefined();
  expect(measuredHwpColumns(cells.map((c,i) => i ? c : {...c, width:c.width+1}), 3, edges[3], boxes)).toBeUndefined();
  expect(measuredHwpColumns(cells, 3, edges[3], boxes.slice(1))).toBeUndefined();
});

test('merged widths retain a measured wrap only with room on both sides of the line break', () => {
  const lines = [{ textStart: 0 }, { textStart: 3 }];
  const runs = [{ text:'AB ', w:19, h:10, y:1, charStart:0, charX:[0,8,16,19] },
    { text:'CD', w:16, h:10, y:13, charStart:3, charX:[0,8,16] }];
  const fits = (before: number, after: number) => widthsPreserveSoftWrap('AB CD', lines, runs, before, after, .16);
  expect(fits(22, 23)).toBe(true);
  expect(fits(22, 27)).toBe(false);
  expect(fits(19, 23)).toBe(false);
  expect(widthsPreserveSoftWrap('AX CD', lines, runs, 22, 23, .16)).toBe(false);
  expect(widthsPreserveSoftWrap('AB CD', lines, runs.slice(1), 22, 23, .16)).toBe(false);
});

test('align a collapsed grid only while its source indent and merged column widths match', async ({page}) => {
  expect(measuredGridFits('1800 3000 0', 1800, 3000)).toBe(true);
  expect(measuredGridFits('1800 3000 3001', 1800, 3000)).toBe(false);
  expect(measuredGridFits('1800 3000 -1', 1800, 3000)).toBe(false);
  await page.goto('/');
  const positions = await page.evaluate(async () => {
    const {alignHwpMeasuredGrid} = await import('/src/hwp-measured-grid.ts');
    const paper = document.createElement('div');
    paper.className = 'print-page';
    paper.style.cssText = 'width:220px;position:absolute;left:0;top:0';
    paper.innerHTML = '<div class="print-content" style="width:200px">' +
      '<table style="border-collapse:collapse;table-layout:fixed;width:120px" data-hwp-measured-grid="1800 3000 0" ' +
      'data-hwp-native-grid="[9000,[40,40,40],[[0,2,6000],[2,1,3000],[0,1,3000],[1,2,6000]]]">' +
      '<colgroup>' + '<col style="width:40px">'.repeat(3) + '</colgroup>' +
      '<tbody><tr><td colspan="2" style="border:2px solid">A</td><td>B</td></tr>' +
      '<tr><td>C</td><td colspan="2">D</td></tr></tbody></table></div>';
    document.body.append(paper);
    try {
      const table = paper.querySelector('table')!;
      const cols = table.querySelectorAll('col');
      const offset = () => table.rows[0].cells[0].getBoundingClientRect().left - paper.querySelector('div')!.getBoundingClientRect().left;
      const initial = offset();
      const run = () => { alignHwpMeasuredGrid(table); return offset(); };
      const aligned = [run(),run()];
      table.style.marginLeft = '10px';
      const moved = run();
      table.style.marginLeft = '0px';
      cols[0].style.width = '39px'; cols[1].style.width = '41px';
      const resized = run();
      cols[0].style.width = cols[1].style.width = '40px';
      const restored = run();
      table.removeAttribute('data-hwp-measured-grid');
      return {initial, aligned, moved, resized, restored, ordinary:run()};
    } finally { paper.remove(); }
  });
  expect(positions).toEqual({initial:1, aligned:[0,0], moved:11, resized:1, restored:0, ordinary:1});
});


test('a complete merged minimum can extend its final row alongside automatic rows elsewhere', () => {
  const cell = (index: number, row: number, rowSpan: number, height: number) => ({ index, row, rowSpan, height, isHeader: false });
  const owner = cell(1, 1, 2, 3300), first = cell(2, 1, 1, 1500), last = cell(3, 2, 1, 1500);
  const cells = new Map([[1, [owner, first]], [2, [last]]]);
  const box = (cellIdx: number, y: number, h: number) => ({ cellIdx, pageIndex: 2, y, h });
  const boxes = new Map([[1, [box(1, 70, 44), box(2, 70, 20)]], [2, [box(3, 90, 24)]]]);
  const merges = new Map([[1, [1]], [2, [1]]]);
  const measure = () => mergedCellFinalMinimum(owner, [11, 20, 20], cells, boxes, merges);
  expect(measure()).toBe(24);
  last.height = 0;
  expect(measure()).toBeUndefined();
  last.height = 1500;
  boxes.get(2)![0].pageIndex = 3;
  expect(measure()).toBeUndefined();
  boxes.get(2)![0].pageIndex = 2;
  boxes.get(2)![0].h = 20;
  expect(measure()).toBeUndefined();
  boxes.get(2)![0].h = 24;
  merges.get(2)!.push(4);
  expect(measure()).toBeUndefined();
});
test('a dense inline form can keep whole columns across independent border rounding', () => {
  const cells = [0, 1].map(col => ({ index: col, col, colSpan: 1, width: 7500 }));
  const boxes = cells.map(c => ({ cellIdx: c.index, pageIndex: 0, x: 20 + c.col * 100, w: 99.8 }));
  expect(measuredHwpColumns(cells, 2, 15000, boxes)).toBeUndefined();
  expect(measuredHwpColumns(cells, 2, 15000, boxes, true)).toEqual([100, 100]);
  expect(measuredHwpColumns(cells, 2, 15000, [{ ...boxes[0], w: 99.7 }, boxes[1]], true)).toBeUndefined();
  expect(measuredHwpColumns(cells, 2, 15000, [boxes[0], { ...boxes[1], x: 120.5 }], true)).toBeUndefined();
  expect(measuredHwpColumns(cells, 2, 15000, boxes.slice(0, 1), true)).toBeUndefined();
});
