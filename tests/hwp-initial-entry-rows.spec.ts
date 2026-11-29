import { expect, test } from '@playwright/test';

test('the native first inline form must prove both its origin and its empty row pitches', async ({ page }) => {
  await page.goto('/');
  const modes = await page.evaluate(async () => {
    const { sourceCentersTableBorders } = await import('/src/hwp/source-centered-table-borders');
    const top = 30, header = 20, entry = 26;
    const cells = [0, 1, 2].map(index => ({
      index, row: index ? 1 : 0, rowSpan: 1, colSpan: index ? 1 : 2, isHeader: false,
      height: (index ? entry : header) * 75, paddingTop: 150, paddingBottom: 150,
      textDirection: 0, diagonalSlash: 0, diagonalBackSlash: 0, borderTop: { type: 1 }, borderBottom: { type: 1 },
    }));
    const boxes = cells.map(c => ({ cellIdx: c.index, pageIndex: 0, row: c.row,
      y: top + 2 + c.row * header, h: c.height / 75 }));
    const table = { treatAsChar: true, repeatHeader: true, pageBreak: 2, hasCaption: false, cellSpacing: 0,
      vertRelTo: 'Para', vertAlign: 'Top', textWrap: 'TopAndBottom', vertOffset: 0, outerTop: 150, outerBottom: 75 };
    let pitch = 12, placed = true, literal = '';
    const doc = {
      getPageInfo: () => JSON.stringify({ height: 200, marginTop: top, marginHeader: 0, marginBottom: 20, marginFooter: 0 }),
      getCellParagraphCount: (_s: number, _p: number, _c: number, i: number) => i === 2 ? 2 : 1,
      getParagraphLineMetrics: (_s: number, _p: number, path: string) => JSON.stringify(path === '[]' ?
        { stored: true, lines: [{ textStart: 0, verticalPosition: 0, height: header + entry + 3 }], tables: [{ inline: true, index: 1 }] } :
        { stored: true, controlCount: 0, lines: [{ verticalPosition: JSON.parse(path)[0].cellParaIndex * pitch,
          textHeight: 10, height: 10, spacing: 2 }] }),
      getTextInCellByPath: (_s: number, _p: number, path: string) => JSON.parse(path)[0].cellIndex === 0 ? 'Form' : literal,
      getTextRange: () => '', getParaPropertiesAt: () => '{}', getCellParaPropertiesAt: () => '{}',
      getControls: () => JSON.stringify(placed ? [{ list: 0, para: 0, ctrlId: 'tbl', controlIndex: 1 }] :
        [{ list: 0, para: 0, ctrlId: 'pic', controlIndex: 2 }]),
    } as unknown as Parameters<typeof sourceCentersTableBorders>[0];
    const read = () => sourceCentersTableBorders(doc, 0, 0, 1, table, cells, boxes, () => true, new Map());
    const result = [read()];
    pitch = 13; result.push(read()); pitch = 12;
    literal = ' '; result.push(read()); literal = '';
    placed = false; result.push(read()); placed = true;
    table.outerTop = 75; result.push(read());
    return result;
  });
  expect(modes).toEqual(['initialFormRows', false, false, false, false]);
});

test('typing in one blank entry row releases only that row and keeps the original cell margins', async ({ page }) => {
  await page.goto('/');
  const result = await page.evaluate(async () => {
    const { layoutHwpCenteredTableBorders } = await import('/src/hwp-centered-table-borders');
    const sheet = document.createElement('div');
    sheet.className = 'print-page'; sheet.dataset.page = '1';
    const body = document.createElement('div'); body.className = 'print-content'; sheet.append(body);
    const table = document.createElement('table');
    table.dataset.hwpCenteredBorders = 'initialFormRows'; table.dataset.hwpInlineTableTop = '150';
    table.style.borderCollapse = 'collapse'; body.append(table); document.body.append(sheet);
    try {
      const cells = [0, 1, 2].map(() => {
        const row = table.insertRow();
        row.insertCell().append(document.createElement('p'));
        const cell = row.insertCell();
        const last = document.createElement('p'); last.dataset.hwpCellLine = '1 Percent 10 12 10 10';
        cell.append(document.createElement('p'), last);
        for (const td of row.cells) { td.style.border = '2px solid'; td.style.padding = '4px'; }
        return cell;
      });
      const read = () => {
        layoutHwpCenteredTableBorders(table);
        return [getComputedStyle(table).marginTop, ...cells.map(c => getComputedStyle(c).paddingTop)];
      };
      const a = read();
      cells[0].firstElementChild!.textContent = 'entry';
      const edited = read();
      cells[0].firstElementChild!.textContent = '';
      body.prepend(document.createElement('p'));
      const moved = read();
      return { a, edited, moved, padding: cells.map(c => c.style.paddingTop) };
    } finally { sheet.remove(); }
  });
  expect(result).toEqual({ a: ['2px', '3px', '3px', '3px'], edited: ['2px', '4px', '3px', '3px'],
    moved: ['0px', '3px', '3px', '3px'], padding: ['4px', '4px', '4px'] });
});
