'use strict';

// Compare tables containing an editable nested table and independently
// identifiable body paragraphs to the public input opened by the reader.
module.exports = async function checkContainerFlow(page, doc, controls, generation) {
  const normalize = s => s.normalize('NFKC').replace(/[\s\u0000-\u001f\ufffc]/gu, '');
  const sources = [];
  for (const c of controls) {
    const address = [0, c.para, c.controlIndex];
    const boxes = JSON.parse(doc.getTableCellBboxes(...address));
    if (boxes.length !== 1 || boxes[0].colSpan !== 1 || boxes[0].rowSpan !== 1) continue;
    const paragraphs = [], cell = boxes[0].cellIdx;
    let nested = false;
    for (let i = 0; i < doc.getCellParagraphCount(...address, cell); i++) {
      const path = JSON.stringify([{controlIndex:c.controlIndex,cellIndex:cell,cellParaIndex:i}]);
      const metrics = JSON.parse(doc.getParagraphLineMetrics(0, c.para, path));
      nested ||= !!metrics.tables?.length;
      paragraphs.push(normalize(doc.getTextInCellByPath(0,c.para,path,0,0xffffffff)));
    }
    const key = paragraphs.join('');
    if (nested && key) sources.push({key,height:boxes[0].h,page:boxes[0].pageIndex + 1});
  }
  const locations = new Map();
  for (let index = 0; index < doc.pageCount(); index++) {
    for (const run of JSON.parse(doc.getPageTextLayout(index)).runs) {
      if (run.cellPath || typeof run.parentParaIdx === 'number' || run.secIdx !== 0 || !normalize(run.text)) continue;
      if (!locations.has(run.paraIdx)) locations.set(run.paraIdx,new Set());
      locations.get(run.paraIdx).add(index+1);
    }
  }
  const paragraphs = [];
  for (const [index, pages] of locations) {
    if (pages.size !== 1) continue;
    const text = normalize(doc.getTextRange(0,index,0,0xffffffff));
    if (text.length >= 8) paragraphs.push({index,text,page:[...pages][0]});
  }
  const report = await page.locator('.print-layout.preview').evaluate((root, {sources,paragraphs}) => {
    const norm = s => s.normalize('NFKC').replace(/[\s\u0000-\u001f\ufffc]/gu, '');
    const sheets = [...root.querySelectorAll('.print-page')], tables = [], starts = new Map();
    for (const [i,sheet] of sheets.entries()) {
      const body = sheet.querySelector('.print-content');
      const zoom = sheet.getBoundingClientRect().width / parseFloat(getComputedStyle(sheet).width);
      for (const t of body.querySelectorAll('table')) {
        if (t.parentElement.closest('table') || t.rows.length !== 1 || t.rows[0].cells.length !== 1) continue;
        const cell = t.rows[0].cells[0];
        if (!cell.querySelector('table')) continue;
        const text = [...cell.querySelectorAll(':scope > p')].map(p => norm(p.textContent)).join('');
        tables.push({key:text, page:i+1, height:cell.getBoundingClientRect().height / zoom});
      }
      for (const p of body.querySelectorAll('p,h1,h2,h3,h4,h5,h6')) {
        if (p.closest('table,[data-document-textbox],[data-document-note]')) continue;
        const key = norm(p.textContent);
        if (!starts.has(key)) starts.set(key,[]);
        starts.get(key).push(i+1);
      }
    }
    const measured = sources.map((source,index)=>{
      const matches=tables.filter(t=>t.key===source.key);
      if(matches.length!==1)return null;
      return {index,pageMatch:matches[0].page===source.page,error:Math.abs(matches[0].height-source.height)};
    }).filter(Boolean);
    const correct = paragraphs.filter(p => starts.get(p.text)?.length===1 && starts.get(p.text)[0]===p.page).map(p=>p.index);
    return {measured,correct,pages:sheets.length};
  }, {sources,paragraphs});
  console.log('WINDOWS_CONTAINER_FLOW ' + JSON.stringify({generation,sourcePages:doc.pageCount(),...report}));
};
