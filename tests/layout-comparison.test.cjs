const { test } = require('node:test');
const assert = require('node:assert/strict');
const tools = import('../scripts/layout-comparison.mjs');
const sheet = () => ({ width: 800, height: 1200 });
const paragraph = (key, page, parts, inCell = false, x = 100) => ({
  key, inCell, text: parts.join(''), lines: parts.map((text, i) => ({page, x, y: 70 + 20*i, text})),
});
const page = (...paragraphs) => ({ sheets: [sheet(), sheet()], paragraphs, tables: [] });
const options = { tolerance: 1, maxPages: 0, coverage: 90 };

test('coverage and text presence do not mistake an ambiguous or moved cell label for an exact match', async () => {
  const { compareLayouts, failedChecks, normalize } = await tools;
  assert.equal(normalize('가\u00ad나 ① \u200b'), '가나1');
  const source = page(paragraph('p0',1,['same']), paragraph('p1',2,['same']), paragraph('p2',2,['unique'],true),
    paragraph('p3',1,['moved']), paragraph('p4',2,['a','bc']));
  const after = page(paragraph('o1',1,['same']), paragraph('o2',2,['same']), paragraph('o3',2,['unique']),
    paragraph('o4',2,['moved']), paragraph('o5',2,['ab','c'],false,124));
  const c = compareLayouts(source, after);
  assert.equal(c.paragraphs.textPresent,5);
  assert.equal(c.paragraphs.sourceDuplicates,2);
  assert.equal(c.paragraphs.changedCell,1);
  assert.equal(c.paragraphs.matched,2);
  assert.equal(c.paragraphs.samePages,1);
  assert.equal(c.paragraphs.sameWrap,1);
  assert.deepEqual(c.paragraphs.startShiftMm,{measured:1,mean:6.35,p95:6.35,max:6.35});
  assert.deepEqual(failedChecks(c,options),['paragraph-coverage','paragraph-pages','line-breaks','paragraph-offset']);
  assert.doesNotMatch(JSON.stringify(c), /unique|moved/);
});

test('compares repeated cell occurrences and never shifts the grid keys after losing a nested table', async () => {
  const { compareLayouts, failedChecks, regressions } = await tools;
  const source = page();
  const box = {x:12,y:31,w:500,h:70};
  const cell = {...box,row:0,col:0,rowSpan:1,colSpan:2};
  source.tables = [{key:'T',fragments:[1,2].map(page=>({...box,page,cells:[cell]}))}];
  const good = compareLayouts(source, source);
  assert.deepEqual(failedChecks(good,options),[]);
  const output = structuredClone(source);
  output.tables[0].fragments[1].cells = [{...cell,colSpan:1,h:94}];
  const mismatch=compareLayouts(source,output);
  assert.equal(mismatch.tables.cellEdgeMm.max,6.35);
  assert.equal(mismatch.tables.sameSpan,1);
  assert.deepEqual(regressions(good,mismatch,1),['T:cell:0:0:1']);
  output.tables.push({key:'nested',fragments:[]});
  const extra=compareLayouts(source,output);
  assert.equal(extra.tables.comparable,false);
  assert.equal(extra.tables.matchedCells,0);
  assert.deepEqual(regressions(good,extra,1),['table-count','T:table-missing']);
});

test('fixed-key comparison catches a lost correct page even if the net score rises', async () => {
  const { compareLayouts, regressions } = await tools;
  const sample = pages => page(...pages.map((p,i)=>paragraph('p'+i,p,['line'+i])));
  const source=sample([1,1,2]);
  const old=compareLayouts(source,sample([2,2,2]));
  const current=compareLayouts(source,sample([1,1,1]));
  assert.equal(current.paragraphs.samePages,old.paragraphs.samePages+1);
  assert.deepEqual(regressions(old,current,1),['p2:page','p2:offset']);
});

test('first visible positions do not depend on whitespace-only run boundaries', async () => {
  const { firstVisible, visibleRunX } = await tools;
  assert.equal(firstVisible('\t \u00a0\u200b가'), 4);
  assert.equal(firstVisible('\u200b𝓐'), 1);
  assert.equal(visibleRunX({text:'   ', x:43}), null);
  assert.equal(visibleRunX({text:'    한글',x:42,charX:[0,7,14,21,28,42,56]}), 70);
  assert.equal(visibleRunX({text:'한글',x:70}), 70);
  assert.equal(visibleRunX({text:'    한글',x:42}), null);
});

test('extra grids do not hide unrelated edge changes or claim a split or ambiguous label as a recovered table', async () => {
  const {compareLayouts,failedChecks,regressions}=await tools;
  const grid=(key,x,y=10,w=100,h=100)=>{
    const box={x,y,w,h};
    const cells=[{...box,row:0,col:0,rowSpan:1,colSpan:1}];
    return {key,fragments:[{...box,cells,page:1}]};
  };
  const text=(id,body,x)=>paragraph(id,1,[body],true,x);
  const source=page(text('a','unique anchor',25),text('b','one',125),
    text('c','two',185),text('d','label',245),text('e','label',381));
  source.tables=[grid('first',10),grid('both',115),grid('repeat1',225),grid('repeat2',350)];
  const target=page(text('aa','unique anchor',480),text('bb','one',130),
    text('cc','two',270),text('dd','label',372),text('ee','label',22));
  target.tables=[grid('added',2),grid('L',115),grid('R',225),grid('dup',350),grid('moved',460)];
  const result=compareLayouts(source,target);
  assert.equal(result.tables.comparable,false);
  assert.equal(result.tables.matchedTables,1);
  assert.equal(result.tables.matchedCells,1);
  assert.deepEqual(result.tables.unmatchedSource,['both','repeat1','repeat2']);
  assert.equal(result.tables.checks[0].outputKey,'moved');
  assert.ok(result.tables.cellEdgeMm.max>100);
  assert.ok(failedChecks(result,options).includes('table-pages'));
  assert.ok(regressions(compareLayouts(source,source),result,1).includes('first:edges'));
  assert.ok(!JSON.stringify(result).includes('unique anchor'));
});

test('unique text in a nested table anchors only that table and never an overlapping float', async () => {
  const {compareLayouts}=await tools;
  const grid=(key,x,w)=>{
    const box={x,y:20,w,h:120};
    return {key,fragments:[{...box,cells:[{...box,row:0,col:0,rowSpan:1,colSpan:1}],page:1}]};
  };
  const source=page(paragraph('p',1,['inner'],true,100));
  source.tables=[grid('T',10,250),grid('T/child',88,50)];
  const actual=structuredClone(source);
  actual.tables.unshift(grid('other',320,100));
  const partial=compareLayouts(source,actual).tables;
  assert.deepEqual(partial.unmatchedSource,['T']);
  assert.equal(partial.checks[0].key,'T/child');
  actual.tables.push(grid('float',72,40));
  assert.equal(compareLayouts(source,actual).tables.matchedTables,0);
});

test('a mixed picture line compares two physical baselines and reports the same signed distance', async () => {
  const { compareLayouts } = await tools;
  const a = paragraph('a', 1, ['by picture']), b = paragraph('b', 1, ['by picture']);
  Object.assign(a.lines[0], { y: 132, imageBaseline: 304 });
  Object.assign(b.lines[0], { y: 294, imageBaseline: 301 });
  const result = () => compareLayouts(page(a), page(b)).paragraphs.checks[0];
  assert.equal(result().verticalMetric, 'inline-image-baseline');
  assert.deepEqual(result().deltaMm, [0, -0.794]);
  assert.equal(result().shiftMm, 0.794);
  delete b.lines[0].imageBaseline;
  assert.equal(result().verticalMetric, undefined);
  assert.deepEqual(result().deltaMm, [0, 42.863]);
});
