'use strict';

const { readFile } = require('node:fs/promises');
const { dirname, join } = require('node:path');
const { pathToFileURL } = require('node:url');

module.exports = async function compareContentRows(page, item, generation) {
  const targets = await page.locator('.print-layout.preview table[data-hwp-centered-borders="contentRows"]').evaluateAll(tables =>
    tables.map(table => {
      const sheet = table.closest('.print-page');
      const zoom = sheet.getBoundingClientRect().width / sheet.offsetWidth;
      return Array.from(table.rows, row => Array.from(row.cells, c => ({
        text: c.textContent.replace(/\s/gu, ''), height: c.getBoundingClientRect().height / zoom,
      })));
    }));
  if (item.id === '05-return-form' && process.env.WINDOWS_CHECK_FRACTIONAL_CAPTION === '1') {
    const line = await require('./compare-editor-grid.cjs').measureSourceLine(page);
    const exactWidth = Math.abs(line.outer - line.sourceOuter) <= .1;
    const sheetCount = await page.locator('.print-layout.preview .print-page').count();
    console.log('WINDOWS_FRACTIONAL_CAPTION ' + JSON.stringify({ generation, exactWidth, sheetCount, bands:line.bands, allCaretBoxesInCell:line.allCaretBoxesInCell }));
    if (!exactWidth || sheetCount !== 1 || line.bands !== 1 || !line.allCaretBoxesInCell)
      throw Error('Source caption, width, or pagination changed');
  }
  const expected = item.id === '01-employment-contract' ? 1 : 0;
  if (targets.length !== expected) throw Error('Unexpected number of content-sized grids');
  const root = dirname(require.resolve('@rhwp/core'));
  const {default: init, HwpDocument} = await import(pathToFileURL(join(root, 'rhwp.js')).href);
  await init({ module_or_path: await readFile(join(root, 'rhwp_bg.wasm')) });
  const source = new HwpDocument(await readFile(item.path));
  let measured = 0, within = 0, maximum = 0;
  try {
    const starts = [0];
    for (let s = 0; s < source.getSectionCount(); s++) starts.push(starts.at(-1) + source.getParagraphCount(s));
    for (const target of targets) {
      const matches = [];
      for (const control of JSON.parse(source.getControls()).filter(c => c.list === 0 && c.ctrlId === 'tbl')) {
        const section = starts.findIndex((start, i) => start <= control.para && starts[i + 1] > control.para);
        const ref = [section, control.para - starts[section], control.controlIndex];
        const dims = JSON.parse(source.getTableDimensions(...ref));
        if (dims.rowCount !== target.length || dims.cellCount !== target.flat().length) continue;
        const boxes = JSON.parse(source.getTableCellBboxes(...ref));
        const errors = [];
        for (let i = 0; i < dims.cellCount; i++) {
          const cell = JSON.parse(source.getCellInfo(...ref, i));
          const destination = target[cell.row]?.[cell.col];
          const count = source.getCellParagraphCount(...ref, i);
          const text = Array.from({length:count}, (_, p) => source.getTextInCell(...ref, i, p, 0, 0xffffffff)).join('').replace(/\s/gu, '');
          const pieces = boxes.filter(box => box.cellIdx === i);
          if (cell.rowSpan !== 1 || cell.colSpan !== 1 || !destination || destination.text !== text || pieces.length !== 1) break;
          errors.push(Math.abs(destination.height - pieces[0].h));
        }
        if (errors.length === dims.cellCount) matches.push(errors);
      }
      if (matches.length !== 1) throw Error('Source cell correspondence ambiguous');
      for (const error of matches[0]) {
        measured++;
        if (error <= 0.1) within++;
        maximum = Math.max(maximum, error);
      }
    }
  } finally { source.free(); }
  console.log('WINDOWS_CONTENT_ROW_GEOMETRY ' + JSON.stringify({ id:item.id, generation, tables:targets.length,
    measured, within, maxErrorPx:Number(maximum.toFixed(4)) }));
  if (expected && (!measured || within !== measured)) throw Error('Printed cell height differs from the source');
};
