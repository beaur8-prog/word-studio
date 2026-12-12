import { expect, test } from '@playwright/test';
import { sourceMixedIndentCellLines } from '../src/hwp/source-caption-cell-line';
import { parseHwpSourceWrap } from '../src/hwp-text-advances';

test('the painted one-line stack retains the distinct paragraph indents needed for its authored width', () => {
  const text = ['하나. 첫 설명', '두 번째 설명'];
  const indents = [-10, 0];
  const reader = {
    getCellParaPropertiesAt: (_s: number, _p: number, _c: number, _i: number, index: number) => JSON.stringify({
      alignment: 'justify', indent: indents[index], marginLeft: 0, marginRight: 0,
      spacingBefore: 0, spacingAfter: 0, headType: 'None', tabStops: [],
    }),
    getParagraphLineMetrics: (_s: number, _p: number, key: string) => JSON.stringify({
      stored: true, controlCount: 0, lines: [{ textStart: 0, width: 100, height: 10, textHeight: 10,
        spacing: 2, verticalPosition: JSON.parse(key)[0].cellParaIndex * 12 }],
    }),
    getTextInCellByPath: (_s: number, _p: number, key: string) => text[JSON.parse(key)[0].cellParaIndex],
  };
  const box = { x: 20, y: 40, w: 112, h: 34 }, padding = { left: 6, right: 6, top: 6, bottom: 6 };
  const lines = text.map((literal, i) => ({
    secIdx: 0, parentParaIdx: 4, x: 26, y: 46 + i * 12, w: 98, h: 10, ratio: .95, text: literal,
    cellPath: [{ controlIndex: 0, cellIndex: 2, cellParaIndex: i }],
  }));
  const measure = (runs = lines, height = box.h) => sourceMixedIndentCellLines(reader as never, 0, 4, 0, 2,
    { ...box, h: height }, padding, text.length, runs);
  const result = measure()?.map(proof => parseHwpSourceWrap(JSON.stringify(proof)));
  expect(result?.map(proof => proof?.scaledCellLine?.hanging)).toEqual([10, 0]);
  expect(measure([{ ...lines[0], w: 60 }, lines[1]])?.[0]).toBeUndefined();
  expect(measure([{ ...lines[0], y: 47 }, lines[1]])).toBeUndefined();
  expect(measure([lines[0], { ...lines[1], text: '다른 문구' }])).toBeUndefined();
  expect(measure(lines, 39)).toBeUndefined();
  indents[1] = -10;
  expect(measure()).toBeUndefined();
});
