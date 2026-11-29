'use strict';
const {readFile,writeFile} = require('node:fs/promises');
const path = require('node:path');
const {pathToFileURL} = require('node:url');
const compact = text => text.normalize('NFKC').replace(/[\s\x00-\x1f\ufffc]/gu,'');
module.exports = async function measureStarts(page,item,output) {
  const core=await import(pathToFileURL(require.resolve('@rhwp/core')).href);
  await core.default({module_or_path:await readFile(path.join(path.dirname(require.resolve('@rhwp/core')),'rhwp_bg.wasm'))});
  const doc=new core.HwpDocument(await readFile(item.path));
  try {
    const starts=[0];
    for(let section=0;section<doc.getSectionCount();section++)
      starts.push(starts.at(-1)+doc.getParagraphCount(section));
    const tables=new Set(JSON.parse(doc.getControls()).filter(c=>c.list===0&&c.ctrlId==='tbl')
      .map(c=>[c.para,c.controlIndex].join('/')));
    const paragraphs=new Map();
    for(let i=0;i<doc.pageCount();i++){
      for(const run of JSON.parse(doc.getPageTextLayout(i)).runs){
        const cell=run.cellPath?.[0];
        if(run.headerFooter || run.cellPath?.length!==1 || !Number.isInteger(run.parentParaIdx) ||
            !Number.isInteger(cell.cellParaIndex) || !compact(run.text) ||
            !tables.has([starts[run.secIdx]+run.parentParaIdx,cell.controlIndex].join('/'))) continue;
        const address=[run.secIdx,run.parentParaIdx,cell.controlIndex,cell.cellIndex,cell.cellParaIndex];
        const key=address.join('/');if(paragraphs.has(key))continue;
        const story=doc.getTextInCellByPath(run.secIdx,run.parentParaIdx,JSON.stringify(run.cellPath),0,0xffffffff);
        const text=compact(story);if(text.length<20)continue;
        paragraphs.set(key,{key,source:i+1,prefix:text.slice(0,20)});
      }
    }
    const hits=new Map();
    for(const row of paragraphs.values())hits.set(row.prefix,(hits.get(row.prefix)||0)+1);
    const fixed=[...paragraphs.values()].filter(row=>hits.get(row.prefix)===1);
    const capture=await page.locator('.print-layout.preview').evaluate((view,fixed)=>{
      const sheets=[...view.querySelectorAll('.print-page')], observed=new Map();
      for(const [i,sheet] of sheets.entries())for(const p of sheet.querySelectorAll('.print-content td p,.print-content th p')){
        if(p.closest('[data-flow-widget]'))continue;
        const text=p.textContent.normalize('NFKC').replace(/[\s\x00-\x1f\ufffc]/gu,'');
        if(text.length<20)continue;
        const key=text.slice(0,20);
        observed.set(key,observed.has(key)?null:i+1);
      }
      return {pages:sheets.length,rows:fixed.map(row=>({key:row.key,source:row.source,actual:observed.get(row.prefix)??null}))};
    },fixed);
    capture.sourcePages=doc.pageCount();
    await writeFile(output,JSON.stringify(capture));
    console.log('WINDOWS_PAIRED_STARTS '+JSON.stringify({sourcePages:doc.pageCount(),print:capture.pages,keys:fixed.length,
      found:capture.rows.filter(r=>r.actual!==null).length,match:capture.rows.filter(r=>r.actual===r.source).length}));
  } finally {doc.free();}
};
