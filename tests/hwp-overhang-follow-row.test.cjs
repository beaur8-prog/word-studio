const { test } = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const ts = require('typescript');
const { createRequire } = require('node:module');

const modules = new Map();
function load(file) {
  if (modules.has(file)) return modules.get(file).exports;
  const result = { exports: {} };
  modules.set(file, result);
  const source = fs.readFileSync(file, 'utf8');
  const options = { target: ts.ScriptTarget.ES2022, module: ts.ModuleKind.CommonJS, esModuleInterop: true };
  const compiled = ts.transpileModule(source, { compilerOptions: options }).outputText;
  new Function('require', 'module', 'exports', compiled)(
    name => name.startsWith('.') && !path.extname(name) ? load(path.resolve(path.dirname(file), name + '.ts')) : createRequire(file)(name),
    result, result.exports);
  return result.exports;
}
const { sourceOverhangFollowRow } = load(path.join(__dirname, '../src/hwp/source-overhang-follow-row.ts'));

function sample() {
  const placement = { row: 3, cells: ['a', 'b'], overhang: { page: 2, heads: [{ end: 1 }, { end: 1 }] } };
  const boxes = new Map(), cells = [0, 1].map(col => ({
    index: 8 + col, col, rowSpan: 1, colSpan: 1, paddingTop: 150, paddingBottom: 150, borderBottom: { type: 0 },
  }));
  const bands = (id, pageIndex, y, h) => cells.map(cell => ({
    cellIdx: id + cell.col, pageIndex, x: cell.col * 40, w: 40, y, h,
  }));
  boxes.set(3, [...bands(6, 1, 97, 12), ...bands(6, 2, 12, 44)]);
  boxes.set(4, [...bands(8, 2, 56, 40), ...bands(8, 3, 12, 44)]);
  const paint = new Map(), stories = [[], []];
  function paragraph(cell, gap, origins) {
    const paras = stories[cell], index = paras.length;
    const props = { spacingBefore: gap * 2, spacingAfter: 0, headType: 'None', lineSpacingType: 'Percent' };
    const lines = origins.map((_, i) => ({ textStart: i, height: 7, textHeight: 7, spacing: 3 }));
    const text = 'x'.repeat(lines.length);
    paras.push({ props, metric: { stored: true, controlCount: 0, lines }, text });
    paint.set('0:2:0:' + (8 + cell) + ':' + index,
      origins.map(([page, y], i) => ({ page, y, h: 7, charStart: i })));
  }
  paragraph(0, 2, [[2, 60], [2, 70]]);
  paragraph(0, 3, [[2, 83]]);
  paragraph(0, 5, [[3, 19]]);
  paragraph(0, 4, [[3, 33]]);
  paragraph(0, 4, [[3, 47]]);
  paragraph(1, 2, [[2, 60], [2, 70]]);
  paragraph(1, 3, [[2, 83], [3, 14]]);
  const at = address => { const p = JSON.parse(address)[0]; return stories[p.cellIndex - 8][p.cellParaIndex]; };
  const reader = {
    getCellParagraphCount: (s, p, c, cell) => stories[cell - 8].length,
    getCellParaPropertiesAt: (s, p, c, cell, i) => JSON.stringify(stories[cell - 8][i].props),
    getParagraphLineMetrics: (s, p, address) => JSON.stringify(at(address).metric),
    getTextInCellByPath: (s, p, address) => at(address).text,
  };
  const paper = { columns: 1, top: 0, bottom: 100 };
  const run = () => sourceOverhangFollowRow(reader, [0, 2, 0], placement, 4, cells, boxes, () => paper, paint, new Map());
  return { run, placement, boxes, cells, stories, paint, paper };
}

test('the fully measured following row admits one line and restores only accumulating paragraph gaps', () => {
  assert.deepEqual(sample().run(), { fragment: 14, cell: 8, before: [0, 3, 5, 4, 4] });
});

test('the shortened minimum requires a verified overhang next to a fully used first fragment', () => {
  for (const change of [
    s => { s.placement.overhang.heads = undefined; },
    s => { s.placement.row--; },
    s => { s.boxes.get(3)[2].h--; },
    s => { s.boxes.get(4)[3].h++; },
    s => { s.paper.bottom += 10; },
    s => { s.cells[0].rowSpan = 2; },
    s => { s.cells[0].borderBottom.type = 1; },
  ]) {
    const data = sample(); change(data); assert.equal(data.run(), undefined);
  }
});

test('both cell line sequences and the owner of the last source fragment must agree', () => {
  for (const change of [
    s => { s.paint.get('0:2:0:9:0')[1].y++; },
    s => { s.paint.get('0:2:0:8:2')[0].charStart = 1; },
    s => { s.stories[0][1].props.spacingBefore += 4; },
    s => { s.stories[0][1].props.pageBreakBefore = true; },
    s => { s.stories[1][1].props.keepWithNext = true; },
    s => { s.stories[0][0].metric.stored = false; },
    s => { s.stories[0][0].metric.controlCount = 1; },
    s => { s.stories[0].pop(); },
  ]) {
    const data = sample(); change(data); assert.equal(data.run(), undefined);
  }
});

const { sourceSplitCellSpacing } = load(path.join(__dirname, '../src/hwp/source-split-cell-spacing.ts'));

function splitSpacing(stories, { firstLeading = 0, hardBreak, otherPitch } = {}) {
  const cells = stories.map((_, index) => ({ index, paddingTop: 75, paddingBottom: 75 }));
  const paint = new Map(), records = new Map(), heights = [0, 0];
  for (const [cell, paras] of stories.entries()) {
    let previous;
    for (const [para, pages] of paras.entries()) {
      let text = '';
      const metrics = [], ink = [];
      const key = '0:2:0:' + cell + ':' + para;
      for (const [index, page] of pages.entries()) {
        if (hardBreak === key && index === 1) text += '\n';
        const textStart = text.length;
        text += 'x';
        const height = 7, spacing = otherPitch === key ? 2 : 3;
        let y = (previous?.page === page ? previous.bottom : 1) + (index ? 0 : 4);
        metrics.push({ textStart, height, textHeight: height, spacing });
        ink.push({ page, y, h: height, charStart: textStart });
        previous = { page, bottom: y + height + spacing };
        heights[page] = Math.max(heights[page], y + height + 1);
      }
      paint.set(key, ink);
      records.set(cell + ':' + para, { text, lines: metrics });
    }
  }
  const read = p => {
    const [{cellIndex, cellParaIndex}] = JSON.parse(p);
    return records.get(cellIndex + ':' + cellParaIndex);
  };
  const doc = {
    getCellParagraphCount: (_s, _p, _t, c) => stories[c].length,
    getCellParaPropertiesAt: () => JSON.stringify({ spacingBefore: 8, spacingAfter: 0,
      headType: 'None', lineSpacingType: 'Percent' }),
    getTextInCellByPath: (_s, _p, p) => read(p).text,
    getParagraphLineMetrics: (_s, _p, p) => JSON.stringify({ stored: true, controlCount: 0, lines: read(p).lines }),
  };
  heights[0] += firstLeading;
  const boxes = cells.map(() => heights.map((h, pageIndex) => ({pageIndex, h, y: 0})));
  return sourceSplitCellSpacing(doc, [0,2,0], cells, boxes, paint, new Map());
}

test('the complete opening-line advance in both cells proves only a natural wrap', () => {
  const stories = [[[0,1,1],[1]],[[0,1],[1]]];
  assert.deepEqual(splitSpacing(stories,{firstLeading:3}), [[4,4],[4,4]]);
  assert.equal(splitSpacing(stories), undefined);
  assert.equal(splitSpacing(stories,{firstLeading:3,hardBreak:'0:2:0:1:0'}), undefined);
});

test('a cut between whole paragraphs requires a transfer of the measured bottom to the other cell', () => {
  const leftEdge = [[0,0,0],[1]], rightEdge = [[0,0],[1,1]];
  assert.deepEqual(splitSpacing([leftEdge,rightEdge]), [[4,4],[4,4]]);
  assert.equal(splitSpacing([[[0,0],[1]],[[0,0,0],[1,1]]]), undefined);
});

test('a single carried final line accounts for both fragment edges at the common row pitch', () => {
  const stories = [[[0]],[[0,0],[0,1]]];
  assert.deepEqual(splitSpacing(stories), [[4],[4,4]]);
  assert.equal(splitSpacing(stories,{otherPitch:'0:2:0:1:1'}), undefined);
  assert.equal(splitSpacing(stories,{hardBreak:'0:2:0:1:1'}), undefined);
  assert.equal(splitSpacing([[[0]],[[0,0],[0,1,1]]]), undefined);
});
