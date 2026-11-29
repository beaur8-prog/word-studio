'use strict';

const fs = require('node:fs/promises');

// Run only in the isolated QA process. The two snapshots contain cell spans
// and numeric widths, so both builds can be compared without recording text.
module.exports = async function compareEditorGrid(page, baselineFile, mode, output) {
  const baseline = mode === 'baseline' ? null : JSON.parse(await fs.readFile(baselineFile, 'utf8'));
  const result = await page.evaluate(({baseline, mode}) => {
    const editors = [...document.querySelectorAll('.tiptap[aria-label="문서 편집 영역"]')].map(el => el.editor).filter(e => e?.isEditable);
    if (editors.length !== 1) throw Error('Expected a single active editor');
    const editor = editors[0], state = editor.state, tables = [];
    function walk(node, pos, table) {
      if (node.type.name === 'table') {
        table = { pos, marker: node.attrs.hwpMeasuredGrid ?? null, cells: [] };
        const occupied = [];
        table.columns = {};
        node.forEach((row, rowOffset, r) => {
          let col = 0;
          row.forEach((cell, cellOffset) => {
            while ((occupied[col] ?? 0) > r) col++;
            table.columns[pos + 2 + rowOffset + cellOffset] = col;
            for (let j = 0; j < cell.attrs.colspan; j++) occupied[col + j] = r + cell.attrs.rowspan;
            col += cell.attrs.colspan;
          });
        });
        tables.push(table);
      }
      if (['tableCell','tableHeader'].includes(node.type.name)) {
        if (!table) throw Error('Unowned cell');
        table.cells.push({pos, kind:node.type.name, colspan:node.attrs.colspan, rowspan:node.attrs.rowspan,
          widths:node.attrs.colwidth ?? null});
      }
      node.forEach((child, offset) => walk(child, pos + 1 + offset, table));
    }
    walk(state.doc, -1, null);
    if (!tables.length) throw Error('No editable table');
    const changed = [];
    if (baseline) {
      if (tables.length !== baseline.length) throw Error('Table count changed');
      const tr = state.tr;
      tables.forEach((table, index) => {
        const old = baseline[index];
        if (table.pos !== old.pos || table.cells.length !== old.cells.length) throw Error('Table identity changed');
        const apply = mode === 'all' || mode === String(index);
        const [target, part] = mode.split(':');
        const selected = target === String(index);
        let modified = table.marker !== old.marker;
        if (modified && (apply || selected && part === 'marker')) tr.setNodeMarkup(table.pos, null, {...state.doc.nodeAt(table.pos).attrs, hwpMeasuredGrid:old.marker});
        table.cells.forEach((cell,i) => {
          const prior = old.cells[i];
          if (prior.pos !== cell.pos || prior.kind !== cell.kind || prior.colspan !== cell.colspan || prior.rowspan !== cell.rowspan)
            throw Error('Cell identity changed');
          if (JSON.stringify(prior.widths) === JSON.stringify(cell.widths)) return;
          modified = true;
          if (apply) tr.setNodeMarkup(cell.pos, null, {...state.doc.nodeAt(cell.pos).attrs, colwidth:prior.widths});
          if (!apply && selected && /^\d+$/.test(part) && cell.widths && prior.widths) {
            const offset = Number(part) - table.columns[cell.pos];
            if (offset < 0 || offset >= cell.widths.length || cell.widths[offset] === prior.widths[offset]) return;
            const widths = [...cell.widths];
            widths[offset] = prior.widths[offset];
            tr.setNodeMarkup(cell.pos, null, {...state.doc.nodeAt(cell.pos).attrs, colwidth:widths});
          }
        });
        if (modified) changed.push(index);
      });
      if (mode !== 'before') {
        if (!tr.docChanged || tr.doc.textContent !== state.doc.textContent) throw Error('Expected only grid edits');
        editor.view.dispatch(tr);
      }
    }
    return {tables, changed};
  }, {baseline, mode});
  if (mode === 'baseline') await fs.writeFile(baselineFile,JSON.stringify(result.tables));
  if (mode === 'before') await fs.writeFile(output,JSON.stringify(result.changed));
  console.log('FORM_GRID_CONTROL '+mode+' tables='+result.tables.length+' differing='+result.changed.join(','));
};
