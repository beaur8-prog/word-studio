'use strict';

const test = require('node:test');
const assert = require('node:assert/strict');
const { guardHwpLines } = require('../scripts/hwp-layout-guard.cjs');

function sample(stage = 'before', inCell = true) {
  const body = { text: 'same', inCell: false, simple: true, starts: [3] };
  const page = { text: 'body', rows: 1, images: 0, lines: 'ok',
    paragraphs: [body, { ...body, inCell: true }] };
  const doc = { file: 'form.hwp', before: [structuredClone(page)], after: [structuredClone(page)],
    sourceTrace: { total: 2, cellTotal: 1, matched: 2, cellsMatched: 1,
      beforeDifferent: 0, afterDifferent: 0, differences: [] } };
  if (stage) {
    const p = inCell ? 2 : 1;
    const deviation = {
      text: 'same', occurrence: 1,
      original: { section: 1, paragraph: 1, starts: [3],
        ...(inCell ? { cellPath: [{ controlIndex: 0, cellIndex: 0, cellParaIndex: 0 }] } : {}) },
      before: { page: 1, paragraph: p, starts: [3] },
      after: { page: 1, paragraph: p, starts: [3] },
    };
    doc[stage][0].lines = 'changed';
    doc[stage][0].paragraphs[p - 1].starts = deviation[stage].starts = [4];
    doc.sourceTrace[stage + 'Different'] = 1;
    doc.sourceTrace.differences.push(deviation);
  }
  return doc;
}

test('HWP report guard accepts a repaired soft wrap and detects an equal-count trade', () => {
  guardHwpLines(sample(), sample(null));
  guardHwpLines(sample(), sample());
  assert.throws(() => guardHwpLines(sample(), sample('after')), /Lost source match.*after/);
  assert.throws(() => guardHwpLines(sample(), sample('before', false)), /Lost source match.*before/);
});

test('a second save/reopen mismatch cannot hide on a page already known to differ', () => {
  const next = sample();
  next.after[0].paragraphs[0].starts = [2];
  assert.throws(() => guardHwpLines(sample(), next), /New save\/reopen mismatch.*paragraph 1/);
});

test('HWP report guard requires comparable pages and coverage', () => {
  for (const change of [
    d => { delete d.sourceTrace; },
    d => { d.sourceTrace.matched--; },
    d => { d.sourceTrace.differences = []; },
    d => { d.after[0].rows++; },
    d => { d.before[0].images++; },
    d => { d.after[0].paragraphs[0].text = 'replaced'; },
    d => { d.before[0].paragraphs[0].inCell = true; },
    d => { d.before[0].paragraphs[0].simple = false; },
  ]) {
    const next = sample();
    change(next);
    assert.throws(() => guardHwpLines(sample(), next), assert.AssertionError);
  }
});

test('a new save/reopen difference in an unpaired paragraph is still a regression', () => {
  const previous = sample(null);
  previous.sourceTrace.matched--;
  previous.before[0].paragraphs[0].simple = previous.after[0].paragraphs[0].simple = false;
  const next = structuredClone(previous);
  next.after[0].lines = 'changed';
  assert.throws(() => guardHwpLines(previous, next), /New save\/reopen difference/);
});
