'use strict';
const assert = require('node:assert/strict');
const {readFile} = require('node:fs/promises');
const path = require('node:path');
const {pathToFileURL} = require('node:url');

const key = text => text.normalize('NFKC').replace(/[\s\u0000-\u001f\ufffc]/gu, '');

module.exports = async function verifyMergeBoundary(page, item, generation) {
  const moduleFile = require.resolve('@rhwp/core');
  const core = await import(pathToFileURL(moduleFile).href);
  await core.default({module_or_path:await readFile(path.join(path.dirname(moduleFile), 'rhwp_bg.wasm'))});
  const doc = new core.HwpDocument(await readFile(item.path));
  try {
    const controls = JSON.parse(doc.getControls()).filter(c => c.list === 0 && c.ctrlId === 'tbl');
    assert.equal(doc.getSectionCount(), 1, 'This fixture uses a single section');
    const source = [];
    const previous = [];
    for (const c of controls) {
      const address = [0, c.para, c.controlIndex];
      const boxes = JSON.parse(doc.getTableCellBboxes(...address));
      const rows = new Map(), cells = new Map();
      for (const b of boxes) {
        if (!rows.has(b.row)) rows.set(b.row, []);
        rows.get(b.row).push(b);
        if (!cells.has(b.cellIdx)) cells.set(b.cellIdx, []);
        cells.get(b.cellIdx).push(b);
      }
      for (const [row, group] of rows) {
        const before = rows.get(row - 1) || [];
        if (group.some(b => b.rowSpan > 1) && before.length &&
            before.every(b => b.rowSpan === 1 && b.pageIndex === before[0].pageIndex) &&
            group.every(b => b.pageIndex === before[0].pageIndex + 1)) previous.push(...before);
      }
      for (const [cellIndex, fragments] of cells) {
        let text = '';
        for (let p=0; p<doc.getCellParagraphCount(...address,cellIndex); p++)
          text += doc.getTextInCell(...address,cellIndex,p,0,0xffffffff);
        source.push({key:key(text),fragments});
      }
    }
    assert.ok(previous.length, 'Expected a native page boundary immediately before a vertical merge');
    const counts = new Map();
    for (const c of source) counts.set(c.key,(counts.get(c.key)||0)+1);
    const pages = await page.locator('.print-layout.preview .print-page').evaluateAll(sheets => sheets.map((s,pageIndex) => {
      const bounds = s.getBoundingClientRect(), zoom = bounds.width / parseFloat(getComputedStyle(s).width);
      return Array.from(s.querySelectorAll('.print-content td, .print-content th'), c => {
        const box = c.getBoundingClientRect();
        return {text:c.textContent,pageIndex,height:box.height/zoom};
      });
    }));
    const printed = new Map();
    for (const c of pages.flat()) {
      const k = key(c.text);
      if (!printed.has(k)) printed.set(k,[]);
      printed.get(k).push(c);
    }
    let fixed = 0, found = 0, samePage = 0;
    const precedingHeightErrors = [];
    for (const c of source) {
      if (!c.key || counts.get(c.key)!==1 || c.fragments.length!==1 || c.fragments[0].rowSpan!==1) continue;
      fixed++;
      const matches = printed.get(c.key) || [];
      if (matches.length!==1) continue;
      found++;
      const b = c.fragments[0], match = matches[0];
      if (match.pageIndex!==b.pageIndex) continue;
      samePage++;
      if (previous.includes(b)) precedingHeightErrors.push(Math.round((match.height-b.h)*100)/100);
    }
    assert.ok(precedingHeightErrors.length, 'Expected an unambiguous cell in the row preceding the merged group');
    console.log('WINDOWS_MERGE_BOUNDARY '+JSON.stringify({generation,referencePages:doc.pageCount(),pages:pages.length,
      fixed,found,samePage,precedingHeightErrors}));
  } finally {doc.free();}
};
