'use strict';
const { readFile } = require('node:fs/promises');
const path = require('node:path');
const { pathToFileURL } = require('node:url');

module.exports = async function verifyAdjacentGrids(page, item, generation) {
  const core = await import(pathToFileURL(require.resolve('@rhwp/core')).href);
  await core.default({module_or_path: await readFile(path.join(path.dirname(require.resolve('@rhwp/core')), 'rhwp_bg.wasm'))});
  const doc = new core.HwpDocument(await readFile(item.path));
  try {
    const bands = [];
    for (let i=0; i<doc.pageCount(); i++) {
      const controls = JSON.parse(doc.getPageControlLayout(i)).controls.filter(c =>
        c.type === 'table' && !c.headerFooter && !c.cellPath?.length && c.parentParaIdx === undefined);
      for (let j=1; j<controls.length; j++) {
        const left = controls[j-1], right = controls[j];
        if (left.secIdx !== right.secIdx || left.paraIdx !== right.paraIdx ||
            Math.abs(left.y-right.y) > .16 || right.x <= left.x+left.w+.16) continue;
        const pair = [left,right].map(c => {
          const a = [c.secIdx,c.paraIdx,c.controlIdx];
          const props = JSON.parse(doc.getTableProperties(...a)), dims = JSON.parse(doc.getTableDimensions(...a));
          const boxes = JSON.parse(doc.getTableCellBboxes(...a));
          if (!props.treatAsChar || props.hasCaption || dims.colCount < 2 || dims.rowCount < 2 ||
              boxes.length !== dims.cellCount || boxes.some(b => b.pageIndex !== i)) return null;
          return boxes.sort((a,b)=>a.row-b.row || a.col-b.col).map(b => {
            const text = Array.from({length:doc.getCellParagraphCount(...a,b.cellIdx)},(_,n) =>
              doc.getTextInCellByPath(c.secIdx,c.paraIdx,JSON.stringify([{controlIndex:c.controlIdx,cellIndex:b.cellIdx,cellParaIndex:n}]),0,0xffffffff)).join('');
            return { row:b.row, col:b.col, rows:b.rowSpan, cols:b.colSpan, text, x:b.x,y:b.y,w:b.w,h:b.h };
          });
        });
        if (pair.every(Boolean)) bands.push({page:i+1,pair});
      }
    }
    if (!bands.length) throw Error('Missing intact adjacent grids in original');
    const result = await page.locator('.print-layout.preview').evaluate((preview,bands)=>{
      const sheets = [...preview.querySelectorAll('.print-page')];
      const key = cells=>JSON.stringify(cells.map(c=>[c.row,c.col,c.rows,c.cols,c.text.normalize('NFKC').replace(/[\s\x00-\x1f\ufffc]/gu,'')]));
      const reported = [];
      for (const band of bands) {
        const sheet=sheets[band.page-1]; if (!sheet) throw Error('Missing source sheet in preview');
        const box=sheet.getBoundingClientRect(), scale=box.width/parseFloat(getComputedStyle(sheet).width);
        const tables=[...sheet.querySelectorAll('.print-content table')].map(table=>{
          const cells=[], until=[];
          for(const [i,row] of [...table.rows].entries()) {
            let col=0;
            for(const cell of row.cells) {
              while(until[col]>i)col++;
              const b=cell.getBoundingClientRect();
              cells.push({row:i,col,rows:cell.rowSpan,cols:cell.colSpan,text:cell.textContent,
                x:(b.x-box.x)/scale,y:(b.y-box.y)/scale,w:b.width/scale,h:b.height/scale});
              for(let j=col;j<col+cell.colSpan;j++)until[j]=i+cell.rowSpan;
              col+=cell.colSpan;
            }
          }
          return {key:key(cells),cells};
        });
        const found=band.pair.map(source=>{
          const hits=tables.filter(grid=>grid.key===key(source));
          if(hits.length!==1)throw Error('Editable grid structure or cell content missing on its source page');
          return hits[0].cells;
        });
        const gap=Math.min(...found[1].map(c=>c.x))-Math.max(...found[0].map(c=>c.x+c.w));
        const topError=Math.abs(Math.min(...found[0].map(c=>c.y))-Math.min(...found[1].map(c=>c.y)));
        if(gap<=0 || topError>1)throw Error('Side-by-side grids intersect or occupy different rows');
        const cells=found.flat(),source=band.pair.flat();
        const maxError=Object.fromEntries(['x','y','w','h'].map(k=>[k,Math.max(...cells.map((c,i)=>Math.abs(c[k]-source[i][k])))]));
        reported.push({cells:cells.length,gap,topError,maxError});
      }
      return {pages:sheets.length,bands:reported};
    },bands);
    console.log('WINDOWS_ADJACENT_GRIDS '+JSON.stringify({id:item.id,generation,...result}));
    if(result.pages!==doc.pageCount())throw Error('Total pages differ from original');
  } finally {doc.free();}
};
