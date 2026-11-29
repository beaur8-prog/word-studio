'use strict';
const assert = require('node:assert/strict');
const { readFile } = require('node:fs/promises');
const path = require('node:path');
const { pathToFileURL } = require('node:url');

const key = text => text.normalize('NFKC').replace(/[\s\u0000-\u001f\ufffc]/gu, '');

module.exports = async function verifyRepeatedHeader(page, item, generation) {
  const core = await import(pathToFileURL(require.resolve('@rhwp/core')).href);
  await core.default({ module_or_path: await readFile(path.join(path.dirname(require.resolve('@rhwp/core')), 'rhwp_bg.wasm')) });
  const doc = new core.HwpDocument(await readFile(item.path));
  try {
    const controls = JSON.parse(doc.getControls()).filter(c => c.ctrlId === 'tbl');
    assert.equal(controls.length, 1, 'Expected a single reference table');
    const {list, para, controlIndex} = controls[0];
    const boxes = JSON.parse(doc.getTableCellBboxes(list, para, controlIndex));
    const rows = [];
    for (const b of boxes) {
      assert.equal(b.rowSpan, 1);
      assert.equal(b.colSpan, 1);
      const row = rows[b.row] ??= [];
      if (!row[b.col]) {
        const count = doc.getCellParagraphCount(list, para, controlIndex, b.cellIdx);
        let text = '';
        for (let i=0; i<count; i++) {
          const address = JSON.stringify([{controlIndex, cellIndex:b.cellIdx, cellParaIndex:i}]);
          text += doc.getTextInCellByPath(list, para, address, 0, 0xffffffff);
        }
        row[b.col] = {text:key(text), source:[], printed:[]};
      }
      row[b.col].source.push(b);
    }
    const sheets = await page.locator('.print-layout.preview .print-page').evaluateAll(sheets => sheets.map((sheet, pageIndex) => {
      const pageBox = sheet.getBoundingClientRect();
      const zoom = pageBox.width / parseFloat(getComputedStyle(sheet).width);
      return Array.from(sheet.querySelectorAll('.print-content table')).flatMap(table =>
        Array.from(table.rows, row => Array.from(row.cells, cell => {
          const rect = cell.getBoundingClientRect();
          return {pageIndex, text:cell.textContent, rowSpan:cell.rowSpan, colSpan:cell.colSpan,
            y:(rect.top-pageBox.top)/zoom, h:rect.height/zoom};
        })));
    }));
    let bodyRow = 1;
    let collected = rows[0].map(() => '');
    for (const sheetRows of sheets) {
      assert.ok(sheetRows.length > 1, 'Expected repeated table on each sheet');
      for (const [index, fragment] of sheetRows.entries()) {
        const row = rows[index === 0 ? 0 : bodyRow];
        assert.ok(row, 'Unexpected extra body row');
        assert.equal(fragment.length, row.length);
        for (const [col, f] of fragment.entries()) {
          assert.equal(f.rowSpan, 1);
          assert.equal(f.colSpan, 1);
          if (index === 0) assert.equal(key(f.text) === row[col].text, true, 'Header story differs');
          else {
            collected[col] += key(f.text);
            assert.equal(row[col].text.startsWith(collected[col]), true, 'Body story order differs at row '+bodyRow+', column '+col);
          }
          row[col].printed.push(f);
        }
        if (index > 0 && row.every((cell,col) => collected[col] === cell.text)) {
          bodyRow++;
          collected = row.map(() => '');
        }
      }
    }
    assert.equal(bodyRow, rows.length, 'Incomplete row coverage');
    let exact = 0, comparable = 0, overOne = 0, maxY = 0, maxHeight = 0;
    const cells = rows.flat();
    for (const cell of cells) {
      const pages = boxes => [...new Set(boxes.map(b => b.pageIndex))].sort((a,b)=>a-b).join(',');
      if (pages(cell.source) === pages(cell.printed)) exact++;
      for (const b of cell.source) {
        const found = cell.printed.filter(f => f.pageIndex === b.pageIndex);
        if (found.length !== 1) continue;
        const dy = Math.abs(found[0].y-b.y);
        comparable++;
        if (dy>1) overOne++;
        maxY = Math.max(dy, maxY);
        maxHeight = Math.max(Math.abs(found[0].h-b.h), maxHeight);
      }
    }
    console.log('WINDOWS_REPEATED_HEADER '+JSON.stringify({generation,pages:sheets.length,referencePages:doc.pageCount(),
      rows:rows.length,cells:cells.length,exact,comparable,overOne,maxY,maxHeight}));
    assert.equal(sheets.length, doc.pageCount());
    if (process.env.WINDOWS_REQUIRE_EXACT_HEADER === '1') assert.equal(exact,cells.length,'Cell occupied page sets differ');
  } finally { doc.free(); }
};
