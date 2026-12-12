import { expect, test } from '@playwright/test';
import type { HwpDocument } from '@rhwp/core';
import { sourcePaintedHangingLines } from '../src/hwp/source-caption-cell-line';
import { hwpWrapFingerprint } from '../src/hwp-text-advances';

test('a source hard break can separate two painted lines with one authored scale', () => {
  const literal = 'A 항목\n계속';
  const stored = { stored: true, controlCount: 0, lines: [
    { textStart: 0, textHeight: 12, verticalPosition: 0, width: 48 },
    { textStart: 5, textHeight: 12, verticalPosition: 16, width: 48 },
  ] };
  const doc = {
    getTextInCellByPath: () => literal,
    getParagraphLineMetrics: () => JSON.stringify(stored),
    getCharShapeRunsInCellByPath: () => JSON.stringify([{ startOffset: 0, endOffset: literal.length }]),
    getCellCharPropertiesAtByPath: () => JSON.stringify({ fontSize: 900, ratios: Array(7).fill(90) }),
  } as unknown as HwpDocument;
  const box = { x: 60, y: 30, w: 52, h: 40 };
  const common = { secIdx: 0, parentParaIdx: 7, ratio: .9, h: 12,
    cellPath: [{ controlIndex: 0, cellIndex: 1, cellParaIndex: 0 }] };
  const runs = [
    { ...common, text: 'A ', charStart: 0, x: 62, y: 34, w: 12 },
    { ...common, text: '항목', charStart: 2, x: 74, y: 34, w: 34 },
    { ...common, text: '계속', charStart: 5, x: 70, y: 50, w: 23 },
  ];
  const measure = (paint = runs, hard = true) => sourcePaintedHangingLines(doc, 0, 7, 0, 1, 0, box, 2, 2, 8, paint, hard);
  expect(measure()?.fingerprint).toBe(hwpWrapFingerprint(literal));
  expect(measure()?.ends).toEqual([3, 5]);
  expect(measure(runs, false)).toBeUndefined();
  expect(measure([runs[0], runs[1], { ...runs[2], charStart: 4 }])).toBeUndefined();
  expect(measure([runs[0], runs[1], { ...runs[2], x: 63 }])).toBeUndefined();
  stored.lines[1].textStart = 4;
  expect(measure()).toBeUndefined();
});
