'use strict';

const { readFile } = require('node:fs/promises');
const path = require('node:path');
const { pathToFileURL } = require('node:url');

async function nativeTables(file) {
  const core = await import(pathToFileURL(require.resolve('@rhwp/core')).href);
  await core.default({module_or_path: await readFile(path.join(path.dirname(require.resolve('@rhwp/core')), 'rhwp_bg.wasm'))});
  const source = new core.HwpDocument(await readFile(file));
  const entries = [];
  try {
    const starts = [0];
    for (let s = 0; s < source.getSectionCount(); s++) starts.push(starts.at(-1) + source.getParagraphCount(s));
    for (const control of JSON.parse(source.getControls()).filter(c => c.list === 0 && c.ctrlId === 'tbl')) {
      const section = starts.findIndex((first,i) => first <= control.para && control.para < starts[i+1]);
      const paragraph = control.para - starts[section], ref = [section, paragraph, control.controlIndex];
      const { cellCount } = JSON.parse(source.getTableDimensions(...ref));
      const outer = JSON.parse(source.getTableCellBboxes(...ref));
      for (let cell = 0; cell < cellCount; cell++) {
        if (source.getCellParagraphCount(...ref,cell) !== 1) continue;
        const owner = [{ controlIndex:control.controlIndex, cellIndex:cell, cellParaIndex:0 }];
        const parent = JSON.stringify(owner);
        const m = JSON.parse(source.getParagraphLineMetrics(section,paragraph,parent));
        if (!m.stored || m.controlCount !== 1 || m.tables.length !== 1 || !m.tables[0].inline || m.lines.length !== 1) continue;
        if (source.getTextInCellByPath(section,paragraph,parent,0,0xffffffff) !== '') continue;
        const t = m.tables[0], home = outer.filter(box => box.cellIdx === cell);
        if (home.length !== 1) continue;
        const key = index => JSON.stringify([...owner,{controlIndex:t.index,cellIndex:index,cellParaIndex:0}]);
        const dims = JSON.parse(source.getTableDimensionsByPath(section,paragraph,key(0)));
        const inner = JSON.parse(source.getTableCellBboxesByPath(section,paragraph,key(0)));
        if (!inner.length || inner.length !== dims.cellCount || inner.some(b => b.pageIndex !== home[0].pageIndex)) continue;
        const top = Math.min(...inner.map(b => b.y)), bottom = Math.max(...inner.map(b => b.y+b.h));
        const padding = JSON.parse(source.getCellPropertiesByPath(section,paragraph,parent,cell));
        if (Math.abs(top-home[0].y-padding.paddingTop/75-t.outerTop) > .16 ||
            Math.abs(home[0].y+home[0].h-padding.paddingBottom/75-bottom-t.outerBottom) > .16 ||
            Math.abs(bottom-top+t.outerTop+t.outerBottom-m.lines[0].height) > .16) continue;
        const text = inner.slice().sort((a,b)=>a.row-b.row || a.col-b.col).map(b=>{
          const count = source.getCellParagraphCountByPath(section,paragraph,key(b.cellIdx));
          return Array.from({length:count},(_,i)=>source.getTextInCellByPath(section,paragraph,
            JSON.stringify([...owner,{controlIndex:t.index,cellIndex:b.cellIdx,cellParaIndex:i}]),0,0xffffffff)).join('').replace(/\s/gu,'');
        });
        entries.push({text,height:home[0].h,gap:t.outerBottom});
      }
    }
    return { entries, pages:source.pageCount() };
  } finally { source.free(); }
}

module.exports = async function verifyNestedTerminal(page,item,generation) {
  const native = await nativeTables(item.path);
  if (!native.entries.length) throw Error('No source nested-table witness');
  const printed = await page.locator('.print-layout.preview .print-content td table').evaluateAll(tables =>
    tables.map(table=>{
      const sheet=table.closest('.print-page'),scale=sheet.getBoundingClientRect().width/sheet.offsetWidth;
      return {text:[...table.rows].flatMap(row=>[...row.cells].map(c=>c.textContent.replace(/\s/gu,''))),
        height:table.closest('td').getBoundingClientRect().height/scale,gap:parseFloat(getComputedStyle(table).marginBottom)};
    }));
  const metrics = native.entries.map(reference=>{
    const matches=printed.filter(row=>JSON.stringify(row.text)===JSON.stringify(reference.text));
    if(matches.length!==1)throw Error('Ambiguous nested-table match');
    return {sourceHeight:reference.height,printedHeight:matches[0].height,gapError:Math.abs(matches[0].gap-reference.gap)};
  });
  const pages=await page.locator('.print-layout.preview .print-page').count();
  console.log('WINDOWS_NESTED_TABLE '+JSON.stringify({generation,pages,metrics}));
  if(pages!==native.pages||metrics.some(row=>row.gapError>.1||Math.abs(row.printedHeight-row.sourceHeight)>1))
    throw Error('Nested table host or spacing differs from the source geometry');
};
