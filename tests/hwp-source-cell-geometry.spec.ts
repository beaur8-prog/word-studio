import { expect, test } from '@playwright/test';

test('a leading HWP column control needs a second witness for each visible line', async ({ page }) => {
  await page.goto('/');
  const result = await page.evaluate(async () => {
    const { columnDefinitionWrap } = await import('/src/hwp/source-cell-geometry.ts');
    const text = '기준 문구 다음 문장 끝입니다';
    const html = '<span><!-- rhwp: ColumnDef -->' + text + '</span>';
    const ink = [0, 6, 12].map((charStart, i) => ({ charStart, y: i * 20, page: 2, h: 13 }));
    const lines = [0, 14, 20].map(textStart => ({ textStart, width: 140 }));
    const source = {
      getTextInCellByPath: () => text,
      getParagraphLineMetrics: () => JSON.stringify({ stored: true, controlCount: 1, lines }),
    };
    const get = (markup = html, actual = text, width = 140) =>
      columnDefinitionWrap(source, 0, 0, '[]', ink, markup, actual, width);
    const good = JSON.parse(get()).ends;
    const invalid = [get(html.replace('ColumnDef', 'Table')), get(html + '<!-- other -->'), get(html, text + '가'),
      get(html, text, 139), get('나' + html)];
    lines[1].textStart--;
    invalid.push(get());
    lines[1].textStart++;
    ink[2].page++;
    invalid.push(get());
    return { good, invalid: invalid.some(Boolean) };
  });
  expect(result).toEqual({ good: [4, 8, 12], invalid: false });
});

test('a final floating grid keeps only a verified gap, accounting for the editable anchor', async ({ page }) => {
  await page.goto('/');
  const result = await page.evaluate(async () => {
    const { finalGridGap } = await import('/src/hwp/source-cell-geometry.ts');
    const grid = { index: 0, inline: false, outerTop: 2 };
    const box = { x: 10, y: 152, w: 180, h: 60, pageIndex: 3 };
    const cellBounds = { x: 0, y: 10, w: 200, h: 250 };
    const last = (address: string) => JSON.parse(address)[0].cellParaIndex === 1;
    let literal = ' ';
    const source = {
      getTextInCellByPath: (_s: number, _p: number, id: string) => last(id) ? literal : '앞 문단',
      getCellParaPropertiesAtByPath: () => '{}',
      getParagraphLineMetrics: (_s: number, _p: number, id: string) => JSON.stringify({
        stored: true, controlCount: Number(last(id)), tables: last(id) ? [grid] : [],
        lines: [{ height: 14, spacing: 6, verticalPosition: last(id) ? 130 : 20 }],
      }),
      getTableCellBboxesByPath: () => JSON.stringify([box]),
      getCursorRectByPath: (_s: number, _p: number, id: string) => JSON.stringify({
        x: 10, y: last(id) ? 152 : 40, pageIndex: 3, cellBounds, cellOverflowed: false,
      }),
    };
    const read = (width = 200) => finalGridGap(source, 0, 1, 0, 0, 1, width);
    const good = read(), invalid = [read(180)];
    literal = '내용';
    invalid.push(read());
    literal = ' ';
    grid.inline = true;
    invalid.push(read());
    grid.inline = false;
    box.pageIndex++;
    invalid.push(read());
    box.pageIndex--;
    box.y--;
    invalid.push(read());
    box.y++;
    cellBounds.h = 205;
    invalid.push(read());
    return { good, invalid: invalid.some(Boolean) };
  });
  expect(result).toEqual({ good: 78, invalid: false });
});
