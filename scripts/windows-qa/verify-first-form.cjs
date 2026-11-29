'use strict';
const { readFile } = require('node:fs/promises');
const path = require('node:path');
const { pathToFileURL } = require('node:url');

module.exports = async function verifyFirstForm(page, item, generation) {
  const core = await import(pathToFileURL(require.resolve('@rhwp/core')).href);
  await core.default({ module_or_path: await readFile(path.join(path.dirname(require.resolve('@rhwp/core')), 'rhwp_bg.wasm')) });
  const doc = new core.HwpDocument(await readFile(item.path));
  try {
    const controls = JSON.parse(doc.getControls()).filter(c => c.list === 0 && c.para === 0 && c.ctrlId === 'tbl');
    if (controls.length !== 1) throw Error('Expected a first body table');
    const control = controls[0].controlIndex, source = JSON.parse(doc.getTableCellBboxes(0, 0, control));
    if (!source.length || source.some(b => b.pageIndex !== 0)) throw Error('Expected an intact first-page table');
    const tables = page.locator('.print-layout.preview .print-content > table[data-hwp-measured-grid][data-hwp-native-grid]');
    if (await tables.count() !== 1) throw Error('Expected a uniquely identified editable form');
    const printed = await tables.evaluate(table => {
      const sheet = table.closest('.print-page'), bounds = sheet.getBoundingClientRect();
      const zoom = bounds.width / parseFloat(getComputedStyle(sheet).width), until = [], result = [];
      for (const [i, row] of [...table.rows].entries()) {
        let col = 0;
        for (const cell of row.cells) {
          while (until[col] > i) col++;
          const b = cell.getBoundingClientRect();
          result.push({row:i, col, cols:cell.colSpan, rows:cell.rowSpan, x:(b.x-bounds.x)/zoom, w:b.width/zoom, y:(b.y-bounds.y)/zoom,
            h:b.height/zoom, text:cell.textContent.replace(/\s/gu,'')});
          for (let j=0; j<cell.colSpan; j++) until[col+j]=i+cell.rowSpan;
          col += cell.colSpan;
        }
      }
      return result;
    });
    const map = new Map(printed.map(c => [c.row + ':' + c.col, c]));
    if (map.size !== source.length || map.size !== printed.length) throw Error('Incomplete cell map');
    let maxX=0, maxWidth=0, maxY=0, maxHeight=0;
    for (const b of source) {
      const cell = map.get(b.row + ':' + b.col);
      const info = JSON.parse(doc.getCellInfo(0,0,control,b.cellIdx));
      const count = doc.getCellParagraphCount(0,0,control,b.cellIdx);
      const text = Array.from({length:count},(_,i)=>doc.getTextInCellByPath(0,0,
        JSON.stringify([{controlIndex:control,cellIndex:b.cellIdx,cellParaIndex:i}]),0,0xffffffff)).join('').replace(/\s/gu,'');
      if (!cell || cell.rows !== info.rowSpan || cell.cols !== info.colSpan || cell.text !== text) throw Error('Cell merge or story mismatch');
      maxX = Math.max(maxX, Math.abs(cell.x-b.x));
      maxWidth = Math.max(maxWidth, Math.abs(cell.w-b.w));
      maxY = Math.max(maxY, Math.abs(cell.y-b.y));
      maxHeight = Math.max(maxHeight, Math.abs(cell.h-b.h));
    }
    const pages=await page.locator('.print-layout.preview .print-page').count();
    console.log('WINDOWS_INITIAL_FORM '+JSON.stringify({id:item.id,generation,cells:map.size,pages,maxX,maxWidth,maxY,maxHeight}));
    if (pages!==doc.pageCount() || maxX>.25 || maxWidth>.25) throw Error('Form pages or horizontal grid differ from source');
    // The entry form has a separately verified native row height bound.
    if (await tables.getAttribute('data-hwp-centered-borders') === 'initialFormRows' && (maxY>1 || maxHeight>1))
      throw Error('Entry form row heights differ from source');
  } finally { doc.free(); }
};
