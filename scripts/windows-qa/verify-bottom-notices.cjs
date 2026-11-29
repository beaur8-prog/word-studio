'use strict';
const assert = require('node:assert/strict');
const {readFile} = require('node:fs/promises');
const path = require('node:path');
const {pathToFileURL} = require('node:url');

const key = text => text.normalize('NFKC').replace(/[\s\u0000-\u001f\ufffc]/gu, '');

module.exports = async function verifyBottomNotices(page, item, generation) {
  const core = await import(pathToFileURL(require.resolve('@rhwp/core')).href);
  await core.default({module_or_path:await readFile(path.join(path.dirname(require.resolve('@rhwp/core')), 'rhwp_bg.wasm'))});
  const doc = new core.HwpDocument(await readFile(item.path));
  try {
    const source = [];
    let first = 0;
    const sections = Array.from({length:doc.getSectionCount()}, (_,section) => {
      const start = first;
      first += doc.getParagraphCount(section);
      return {section,start,end:first};
    });
    for (const c of JSON.parse(doc.getControls()).filter(c => c.list === 0 && c.ctrlId === 'tbl')) {
      const owner = sections.find(s => s.start <= c.para && c.para < s.end);
      assert.ok(owner,'Unknown source section');
      const address = [owner.section,c.para-owner.start,c.controlIndex];
      const props = JSON.parse(doc.getTableProperties(...address));
      if (props.vertRelTo !== 'Page' || props.vertAlign !== 'Bottom' || props.textWrap !== 'TopAndBottom') continue;
      const boxes = JSON.parse(doc.getTableCellBboxes(...address));
      assert.equal(boxes.length,1);
      const [box] = boxes;
      const count = doc.getCellParagraphCount(...address,box.cellIdx);
      const paragraphs = [];
      for (let i=0; i<count; i++) {
        paragraphs.push(key(doc.getTextInCell(...address,box.cellIdx,i,0,0xffffffff)));
      }
      source.push({box, paragraphs});
    }
    assert.equal(source.length,3);
    const pages = await page.locator('.print-layout.preview .print-page').evaluateAll(sheets => sheets.map(sheet => {
      const paper = sheet.getBoundingClientRect(), zoom = paper.width / parseFloat(getComputedStyle(sheet).width);
      return Array.from(sheet.querySelectorAll('.print-content table')).filter(t => t.rows.length === 1 && t.rows[0].cells.length === 1)
        .map(t => {
          const cell = t.rows[0].cells[0], rect = cell.getBoundingClientRect();
          return {x:(rect.left-paper.left)/zoom, y:(rect.top-paper.top)/zoom, h:rect.height/zoom, w:rect.width/zoom,
            paragraphs:[...cell.children].filter(e => e.tagName==='P').map(p=>p.textContent),
            lines:cell.querySelectorAll('[data-hwp-bottom-line]').length};
        });
    }));
    assert.equal(pages.length,doc.pageCount());
    const results = source.map(({box,paragraphs}) => {
      const match = pages[box.pageIndex].filter(c=>JSON.stringify(c.paragraphs.map(key)) === JSON.stringify(paragraphs));
      assert.equal(match.length,1,'Expected one matching native cell on the reference page');
      const [cell] = match;
      const delta = prop => Math.round((cell[prop]-box[prop])*100)/100;
      return {page:box.pageIndex+1, dx:delta('x'), dy:delta('y'), dh:delta('h'), dw:delta('w'), softLines:cell.lines};
    });
    console.log('WINDOWS_BOTTOM_TABLES '+JSON.stringify({generation,pages:pages.length,results}));
    if (process.env.WINDOWS_REQUIRE_BOTTOM_TABLES === '1') for (const r of results)
      assert.ok(Math.abs(r.dx)<3 && Math.abs(r.dy)<3 && Math.abs(r.dh)<3 && Math.abs(r.dw)<2 && r.softLines>0,
        'Printed note bounds or soft lines differ on page '+r.page);
  } finally {doc.free();}
};
