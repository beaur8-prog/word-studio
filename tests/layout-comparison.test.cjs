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
