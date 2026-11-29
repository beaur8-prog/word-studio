'use strict';
const assert = require('node:assert/strict');
const {readFile} = require('node:fs/promises');
const path = require('node:path');
const {pathToFileURL} = require('node:url');

const key = text => text.normalize('NFKC').replace(/[\s\u0000-\u001f\ufffc]/gu, '');

module.exports = async function verifyMergeBoundary(page, item, generation) {
  const measureRowLines=process.env.WINDOWS_MEASURE_OVERSIZE_ROWS==='1';
  if (measureRowLines && generation!==2 && process.env.WINDOWS_PAIRED_CELL_OCCUPANCY!=='1') return;
  const moduleFile = require.resolve('@rhwp/core');
  const core = await import(pathToFileURL(moduleFile).href);
  await core.default({module_or_path:await readFile(path.join(path.dirname(moduleFile), 'rhwp_bg.wasm'))});
  const doc = new core.HwpDocument(await readFile(item.path));
  try {
    const controls = JSON.parse(doc.getControls()).filter(c => c.list === 0 && c.ctrlId === 'tbl');
    assert.equal(doc.getSectionCount(), 1, 'This fixture uses a single section');
    if (process.env.WINDOWS_CHECK_CONTAINER_FLOW === '1')
      await require('./check-container-flow.cjs')(page, doc, controls, generation);
    const source = [];
    const previous = [], mergedTables = [];
    let mergedAddress;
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
      const beforeCount = previous.length, tableCells = [];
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
        const storedLines = [];
        if (fragments.some(f => previous.includes(f)) || measureRowLines && [8,11,12].includes(fragments[0].row)) {
          for (let p=0; p<doc.getCellParagraphCount(...address,cellIndex); p++) {
            const offset = JSON.stringify([{controlIndex:c.controlIndex,cellIndex,cellParaIndex:p}]);
            const metrics = JSON.parse(doc.getParagraphLineMetrics(0,c.para,offset));
            storedLines.push(metrics.stored ? metrics.lines.length : null);
          }
        }
        tableCells.push({key:key(text),fragments,storedLines});
      }
      source.push(...tableCells);
      if (previous.length > beforeCount) { mergedTables.push(tableCells); mergedAddress = address; }
    }
    assert.equal(mergedTables.length,1);
    await require('./measure-merged-grid.cjs')(page,mergedTables[0],generation);
    if (measureRowLines) {
      await require('./probe-stored-cell-width.cjs')(page, doc, mergedAddress[1], mergedAddress[2], mergedTables[0], generation);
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
    const precedingHeightErrors = [], preceding = [];
    for (const c of source) {
      if (!c.key || counts.get(c.key)!==1 || c.fragments.length!==1 || c.fragments[0].rowSpan!==1) continue;
      fixed++;
      const matches = printed.get(c.key) || [];
      if (matches.length!==1) continue;
      found++;
      const b = c.fragments[0], match = matches[0];
      if (match.pageIndex!==b.pageIndex) continue;
      samePage++;
      if (previous.includes(b)) {
        precedingHeightErrors.push(Math.round((match.height-b.h)*100)/100);
        preceding.push({key:c.key, stored:c.storedLines});
      }
    }
    assert.ok(precedingHeightErrors.length, 'Expected an unambiguous cell in the row preceding the merged group');
    const lineCounts = await page.locator('.print-layout.preview .print-content').evaluateAll((sheets, expected) => {
      const normalize = s => s.normalize('NFKC').replace(/[\s\u0000-\u001f\ufffc]/gu, '');
      const cells = sheets.flatMap(s => [...s.querySelectorAll('td,th')]);
      return expected.map(({key,stored}) => {
        const cell = cells.find(c => normalize(c.textContent) === key);
        const countLines = p => {
          const walker=document.createTreeWalker(p,NodeFilter.SHOW_TEXT),lines=new Set(),range=document.createRange();
          while(walker.nextNode()) {
            let offset=0;
            for(const ch of walker.currentNode.data) {
              const from=offset; offset+=ch.length;
              if(!ch.trim()) continue;
              range.setStart(walker.currentNode,from);range.setEnd(walker.currentNode,offset);
              const r=range.getBoundingClientRect();
              if(r.width>0 && r.height>0) lines.add(Math.round(r.bottom));
            }
          }
          return lines.size;
        };
        const paragraphs = [...cell.children].filter(el=>el.tagName==='P');
        const actual = paragraphs.map(countLines), trials = [];
        for(const [index,p] of paragraphs.entries()) {
          if(stored[index]!==1 || actual[index]<=1) continue;
          const runs=[...p.querySelectorAll('span')].filter(el=>[...el.childNodes].some(n=>n.nodeType===3 && n.textContent.trim()));
          const scales=runs.map(el=>parseFloat(getComputedStyle(el).getPropertyValue('--word-character-scale')));
          const scale=scales[0], css=getComputedStyle(p), hanging=parseFloat(css.marginLeft);
          if(!runs.length || !Number.isFinite(scale) || !(scale>0 && scale<100) || !scales.every(x=>x===scale) ||
             !Number.isFinite(hanging) || Math.abs(hanging+parseFloat(css.textIndent))>.1 || css.transform!=='none') continue;
          const previous=p.getAttribute('style'), factor=scale/100;
          const inkWidth=() => {
            const range=document.createRange();range.selectNodeContents(p);
            const rects=[...range.getClientRects()].filter(r=>r.width>0 && r.height>0);
            const paper=p.closest('.print-page'), zoom=paper.getBoundingClientRect().width/parseFloat(getComputedStyle(paper).width);
            return Math.round((Math.max(...rects.map(r=>r.right))-Math.min(...rects.map(r=>r.left)))*100/zoom)/100;
          };
          try {
            p.style.whiteSpace='nowrap';
            const unscaledWidth=inkWidth();
            p.style.whiteSpace='';
            p.style.width='calc('+(100/factor)+'% - '+(hanging/factor)+'px)';
            p.style.textIndent=(-hanging/factor)+'px';
            p.style.transform='scaleX('+factor+')';p.style.transformOrigin='left center';
            const withAuthoredScale=countLines(p);
            p.style.whiteSpace='nowrap';const scaledWidth=inkWidth();
            trials.push({index,scale,unscaledWidth,scaledWidth,withAuthoredScale});
          } finally {
            if(previous===null) p.removeAttribute('style'); else p.setAttribute('style',previous);
          }
        }
        return {stored,actual,trials};
      });
    },preceding);
    console.log('WINDOWS_PRECEDING_ROW_LINES '+JSON.stringify({generation,lineCounts}));
    console.log('WINDOWS_MERGE_BOUNDARY '+JSON.stringify({generation,referencePages:doc.pageCount(),pages:pages.length,
      fixed,found,samePage,precedingHeightErrors}));
  } finally {doc.free();}
};
