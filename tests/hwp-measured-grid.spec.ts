import { expect, test } from '@playwright/test';
import { measuredHwpColumns } from '../src/hwp/table-grid';
import { measuredGridFits } from '../src/hwp-measured-grid';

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
