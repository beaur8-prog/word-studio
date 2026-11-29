'use strict';
const assert = require('node:assert/strict');
const fs = require('node:fs/promises');
const path = require('node:path');
const {createHash} = require('node:crypto');

const key = text => text.normalize('NFKC').replace(/[\s\u0000-\u001f\ufffc]/gu, '');

// Align successive physical rows with logical rows. A row may repeat at a page
// cut, but a physical cell spanning several rows must retain the same owner.
// Require the complete original story in each cell before counting any pages.
module.exports = async function measureMergedGrid(page, source, generation) {
  const grid = [], expected = [];
  for (const [index,c] of source.entries()) {
    const b = c.fragments[0];
    for (let r=b.row; r<b.row+b.rowSpan; r++) {
      const row = grid[r] ??= [];
      for (let col=b.col; col<b.col+b.colSpan; col++) {
        assert.equal(row[col],undefined,'Overlapping native grid');
        row[col]=index;
      }
    }
    expected.push(new Set(c.fragments.map(f => f.pageIndex)));
  }
  const width = grid[0].length;
  assert.ok(grid.every(row => row.length===width && Array.from(row).every(i=>Number.isInteger(i))));
  const header = [...new Set(grid[0])].map(i=>source[i].key);
  const sheets = await page.locator('.print-layout.preview .print-page').evaluateAll(nodes => nodes.map(s => {
    const paper=s.getBoundingClientRect(), zoom=paper.width/parseFloat(getComputedStyle(s).width);
    return [...s.querySelectorAll('.print-content table')].map(t => [...t.rows].map(r=>[...r.cells].map(c=>{
      const box=c.getBoundingClientRect();
      return {text:c.textContent,cols:c.colSpan,rows:c.rowSpan,y:(box.top-paper.top)/zoom,height:box.height/zoom};
    })));
  }));
  const headerPages = new Set(), rows = [];
  let physicalTables=0, physicalId=0;
  for (const [p,tables] of sheets.entries()) for (const table of tables) {
    if (JSON.stringify(table[0]?.map(c=>key(c.text)))!==JSON.stringify(header)) continue;
    physicalTables++; headerPages.add(p);
    const occupied = [];
    for (const [r,cells] of table.entries()) {
      const slots = occupied[r] ??= [];
      let col = 0;
      for (const c of cells) {
        while (slots[col]) col++;
        const cell = {id:physicalId++,text:key(c.text),page:p,y:c.y,height:c.height};
        for (let rr=r; rr<r+c.rows; rr++) {
          const target = occupied[rr] ??= [];
          for (let cc=col; cc<col+c.cols; cc++) {
            assert.equal(target[cc],undefined,'Overlapping printed grid');
            target[cc]=cell;
          }
        }
        col+=c.cols;
      }
      assert.ok(slots.length===width && Array.from(slots).every(Boolean),'Incomplete printed row');
      if (r) rows.push(slots);
    }
    assert.equal(occupied.length,table.length,'Printed rowspan escapes its table fragment');
  }
  assert.ok(physicalTables>=2,'Expected fragments of the same repeated-header table');
  const headerCells=new Set(grid[0]);
  let nodes=0, solutions=0, result, physicalOwners;
  function align(i, logical, owners, stories) {
    assert.ok(++nodes<50000,'Grid is too ambiguous to measure');
    if (i===rows.length) {
      if (logical!==grid.length-1 || source.some((c,j)=>!headerCells.has(j) && c.key!==stories[j])) return;
      const occupied=source.map((c,j)=>headerCells.has(j)?new Set(headerPages):new Set());
      for (const row of rows) for (const cell of row) occupied[owners.get(cell.id)].add(cell.page);
      const vector=occupied.map(set=>[...set].sort((a,b)=>a-b));
      if (result) assert.deepEqual(vector,result,'Cell page agreement has multiple possible assignments');
      result=vector; physicalOwners=owners; solutions++; return;
    }
    for (const r of (i ? [logical,logical+1] : [1])) {
      const target=grid[r];
      if (!target || grid.length-1-r > rows.length-1-i) continue;
      const physical=rows[i], nextOwners=new Map(owners), nextStories=stories.slice();
      let fits=true;
      for (let col=0; col<width; col++) {
        const cell=physical[col], j=target[col];
        if (col && (physical[col-1]===cell)!==(target[col-1]===j)) { fits=false; break; }
        if (nextOwners.has(cell.id)) {
          if (nextOwners.get(cell.id)!==j) { fits=false; break; }
        } else {
          nextOwners.set(cell.id,j); nextStories[j]+=cell.text;
          if (!source[j].key.startsWith(nextStories[j])) { fits=false; break; }
        }
      }
      if (fits) align(i+1,r,nextOwners,nextStories);
    }
  }
  align(0,0,new Map(),source.map(()=>''));
  assert.ok(solutions,'Could not reconstruct every logical cell and its text');
  if(process.env.WINDOWS_MEASURE_OVERSIZE_ROWS==='1'){
    const targets=[];
    for(const [id,owner] of physicalOwners){
      const cell=source[owner], box=cell.fragments[0];
      if([8,11,12].includes(box.row) && cell.fragments.length===1 && box.rowSpan===1)
        targets.push({id,owner,row:box.row,col:box.col,stored:cell.storedLines,key:cell.key});
    }
    const compared=await page.locator('.print-layout.preview .print-page').evaluateAll((pages,{header,targets})=>{
      const norm=s=>s.normalize('NFKC').replace(/[\s\u0000-\u001f\ufffc]/gu,'');
      const byId=new Map(targets.map(t=>[t.id,t])), measurements=[];
      let id=0;
      for(const page of pages) {
        const zoom=page.getBoundingClientRect().width/parseFloat(getComputedStyle(page).width);
        for(const table of page.querySelectorAll('.print-content table')){
          if(JSON.stringify([...table.rows[0].cells].map(c=>norm(c.textContent)))!==JSON.stringify(header)) continue;
          for(const row of table.rows) for(const cell of row.cells){
            const target=byId.get(id++);
            if(!target || norm(cell.textContent)!==target.key) continue;
            const paragraphs=[...cell.children].filter(p=>p.tagName==='P').map(p=>{
              const walker=document.createTreeWalker(p,NodeFilter.SHOW_TEXT),range=document.createRange(),bands=[];
              while(walker.nextNode()){
                const node=walker.currentNode;let offset=0;
                for(const ch of node.data){
                  const start=offset;offset+=ch.length;if(!ch.trim())continue;
                  range.setStart(node,start);range.setEnd(node,offset);
                  const b=range.getBoundingClientRect();if(!b.width||!b.height)continue;
                  const middle=(b.top+b.bottom)/2;
                  if(!bands.some(line=>Math.abs(line.middle-middle)<Math.min(line.height,b.height)*.45))
                    bands.push({middle,height:b.height});
                }
              }
              const css=getComputedStyle(p),round=x=>Math.round(x*100)/100;
              return {lines:bands.length,height:round(p.getBoundingClientRect().height/zoom),marginTop:parseFloat(css.marginTop),
                marginBottom:parseFloat(css.marginBottom),lineHeight:parseFloat(css.lineHeight)};
            });
            measurements.push({row:target.row,col:target.col,stored:target.stored,paragraphs});
          }
        }
      }
      return measurements;
    },{header,targets});
    assert.equal(compared.length,targets.length,'Could not identify every intact target cell');
    console.log('WINDOWS_OVERSIZE_ROW_PARAGRAPHS '+JSON.stringify({generation,compared}));
  }
  // One ordinary cell per logical row gives a distinct vertical boundary.
  // Select by native grid coordinates to avoid mixing merged owner heights.
  const cellsById=new Map();
  for(const r of rows) for(const cell of r) cellsById.set(cell.id,cell);
  const measures=[];
  for(let r=1;r<grid.length;r++) {
    const idx=grid[r].find(i=>source[i].fragments[0].row===r && source[i].fragments[0].rowSpan===1);
    if(idx===undefined) continue;
    const native=source[idx].fragments.map(f=>[f.pageIndex,Math.round(f.y*10)/10,Math.round(f.h*10)/10]);
    const actual=[...cellsById.values()].filter(c=>physicalOwners.get(c.id)===idx)
      .map(c=>[c.page,Math.round(c.y*10)/10,Math.round(c.height*10)/10]);
    measures.push({row:r,native,actual});
  }
  console.log('WINDOWS_MERGED_ROW_GEOMETRY '+JSON.stringify({generation,measures}));
  const equal=(a,b)=>a.size===b.length && b.every(page=>a.has(page));
  const matches=result.map((pages,i)=>equal(expected[i],pages));
  const exact=matches.filter(Boolean).length;
  if (process.env.WINDOWS_PAIRED_CELL_OCCUPANCY==='1') {
    const binding=createHash('sha256').update(JSON.stringify(source.map((cell,i)=>[
      cell.key,cell.fragments[0].row,cell.fragments[0].col,cell.fragments[0].rowSpan,
      cell.fragments[0].colSpan,[...expected[i]].sort((a,b)=>a-b),
    ]))).digest('hex');
    const baselineFile=path.join(process.env.RUNNER_TEMP,'cell-occupancy-'+generation+'.json');
    if (process.env.QA_VERSION==='baseline') {
      await fs.writeFile(baselineFile,JSON.stringify({binding,matches}),{flag:'wx'});
    } else {
      const baseline=JSON.parse(await fs.readFile(baselineFile,'utf8'));
      assert.equal(binding,baseline.binding,'Native reference changed in paired cell comparison');
      assert.equal(matches.length,baseline.matches.length);
      const gainedByRow={}, lostByRow={};
      matches.forEach((matched,i)=>{
        if (matched===baseline.matches[i]) return;
        const counts=matched?gainedByRow:lostByRow;
        const row=source[i].fragments[0].row;
        counts[row]=(counts[row]??0)+1;
      });
      console.log('WINDOWS_PAIRED_CELL_CHANGES '+JSON.stringify({generation,gainedByRow,lostByRow}));
    }
  }
  console.log('WINDOWS_MERGED_GRID '+JSON.stringify({generation,rows:grid.length,columns:width,cells:source.length,
    physicalTables,physicalRows:rows.length,exact,solutions}));
};
