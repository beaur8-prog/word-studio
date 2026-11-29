'use strict';
const { readFile } = require('node:fs/promises');
const { pathToFileURL } = require('node:url');
const path = require('node:path');

module.exports = async function verifyColumnRunLines(page, item, generation) {
  const core = await import(pathToFileURL(require.resolve('@rhwp/core')).href);
  await core.default({module_or_path:await readFile(path.join(path.dirname(require.resolve('@rhwp/core')),'rhwp_bg.wasm'))});
  const doc = new core.HwpDocument(await readFile(item.path));
  try {
    const bodies = [];
    for (let number = 0; number < doc.pageCount(); number++) {
      if (JSON.parse(doc.getPageInfo(number)).columns?.length !== 2) continue;
      const groups = new Map();
      for (const r of JSON.parse(doc.getPageTextLayout(number)).runs) {
        if (r.headerFooter || r.cellPath?.length || r.parentParaIdx != null || !Number.isInteger(r.paraIdx)) continue;
        const addr = r.secIdx+':'+r.paraIdx;
        if (!groups.has(addr)) groups.set(addr, []);
        groups.get(addr).push(r);
      }
      for (const runs of groups.values()) {
        if (runs.length !== 2) continue;
        const [a,b] = runs;
        if (a.charStart!==0 || !a.text.endsWith('\u00a0') || Math.abs(b.y-a.y)>.11 ||
            b.charStart!==Array.from(a.text).length || Math.abs(a.x+a.w-b.x)>.16) continue;
        const literal = doc.getTextRange(a.secIdx,a.paraIdx,0,0xffffffff);
        if (literal!==a.text+b.text) continue;
        const lines = JSON.parse(doc.getParagraphLineMetrics(a.secIdx,a.paraIdx,'[]'));
        if (lines.stored && lines.controlCount===0 && lines.lines.length===1)
          bodies.push({literal,page:number+1,widths:[a.w,b.w]});
      }
    }
    const result = await page.evaluate(source => {
      const byText = new Map();
      for (const p of source) {
        const list=byText.get(p.literal)||[];
        list.push(p);byText.set(p.literal,list);
      }
      const outputs=new Map(),root=document.querySelector('.print-layout.preview');
      for (const sheet of root.querySelectorAll('.print-page')) {
        for (const p of sheet.querySelectorAll('[data-column-count="2"] > p[data-hwp-source-wrap*="authoredColumnRuns"]')) {
          const key=p.dataset.hwpSourceWrap;
          const data=outputs.get(key)||{text:'',lineCount:0,start:Number(sheet.dataset.page)};
          data.text+=p.textContent;
          const rows=[],walker=document.createTreeWalker(p,NodeFilter.SHOW_TEXT),range=document.createRange();
          const group=p.parentElement.getBoundingClientRect();
          while(walker.nextNode()){
            const t=walker.currentNode;
            for(let offset=0;offset<t.length;offset++)if(t.data[offset].trim()){
              range.setStart(t,offset);range.setEnd(t,offset+1);const r=range.getBoundingClientRect();
              if(r.width<=0||r.height<=0)continue;
              const column=r.left+r.width/2<group.left+group.width/2?0:1;
              if(!rows.some(row=>row.column===column&&Math.abs(r.top-row.top)<r.height/2))rows.push({column,top:r.top});
            }
          }
          data.lineCount+=rows.length;outputs.set(key,data);
        }
      }
      let matched=0,singleLine=0,startMatches=0;
      for(const [key,actual] of outputs){
        const original=byText.get(actual.text),runs=JSON.parse(key).authoredColumnRuns.runs;
        if(original?.length!==1 || runs.some((r,i)=>r.width!==original[0].widths[i])) continue;
        matched++;if(actual.lineCount===1)singleLine++;if(actual.start===original[0].page)startMatches++;
      }
      return {pages:root.querySelectorAll('.print-page').length,marked:outputs.size,matched,singleLine,startMatches};
    },bodies);
    console.log('WINDOWS_SOURCE_COLUMN_LINES '+JSON.stringify({id:item.id,generation,reader:doc.pageCount(),...result}));
    if (!result.marked || result.matched!==result.marked) throw Error('Source paragraph or run identity changed');
    if (generation===0 && result.pages!==doc.pageCount()) throw Error('Original packaged preview pagination changed');
  } finally {doc.free();}
};
