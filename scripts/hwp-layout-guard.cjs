'use strict';

const assert = require('node:assert/strict');

// The totals alone can hide a loss in one cell when a different cell improves.
// Compare the same source positions independently on import and after a save.
function sourceDifferences(doc, stage) {
  const out = new Map();
  for (const entry of doc.sourceTrace.differences) {
    const { text, occurrence, original } = entry;
    if (String(original.starts) === String(entry[stage].starts)) continue;
    const key = JSON.stringify([text, occurrence, original.section, original.paragraph,
      original.cellPath, original.starts]);
    out.set(key, entry[stage]);
  }
  assert.equal(out.size, doc.sourceTrace[stage + 'Different'], 'Incomplete ' + stage + ' trace for ' + doc.file);
  return out;
}

function guardHwpLines(previous, current) {
  const name = current.file;
  for (const d of [previous, current]) {
    assert(d.sourceTrace && Array.isArray(d.sourceTrace.differences), 'Need --trace-lines for ' + name);
    assert.equal(d.before.length, d.after.length, 'Page count changed after saving ' + name);
  }
  for (const key of ['total', 'cellTotal', 'matched', 'cellsMatched'])
    assert.equal(current.sourceTrace[key], previous.sourceTrace[key], 'Different source coverage ' + key + ' in ' + name);

  for (const stage of ['before', 'after']) {
    const a = previous[stage], b = current[stage];
    assert.equal(a.length, b.length, 'Page count changed in ' + name);
    for (const [i, page] of a.entries()) {
      const where = name + ' ' + stage + ' page ' + (i + 1);
      for (const key of ['text', 'rows', 'images'])
        assert.equal(b[i][key], page[key], 'Changed ' + key + ' on ' + where);
      const left = page.paragraphs, right = b[i].paragraphs;
      assert(Array.isArray(left) && Array.isArray(right), 'Missing paragraphs on ' + where);
      assert.equal(left.length, right.length, 'Different paragraph count on ' + where);
      for (const [j, p] of left.entries()) {
        const q = right[j];
        assert(p.text === q.text && p.inCell === q.inCell && p.simple === q.simple,
          'Different paragraph ' + (j + 1) + ' on ' + where);
      }
    }
    const old = sourceDifferences(previous, stage);
    for (const [key, at] of sourceDifferences(current, stage))
      assert(old.has(key), 'Lost source match in ' + name + ' ' + stage + ' page ' + at.page +
        ' paragraph ' + at.paragraph);
  }
  for (const [i, page] of previous.before.entries()) {
    const saved = previous.after[i];
    if (page.lines === saved.lines)
      assert.equal(current.before[i].lines, current.after[i].lines,
        'New save/reopen difference in ' + name + ' page ' + (i + 1));
    // A second mismatch can otherwise hide on an already different page.
    if (page.paragraphs.length !== saved.paragraphs.length) continue;
    for (const [j, p] of page.paragraphs.entries()) {
      const q = saved.paragraphs[j];
      if (p.text !== q.text || p.inCell !== q.inCell || p.simple !== q.simple ||
          String(p.starts) !== String(q.starts)) continue;
      assert.deepEqual(current.before[i].paragraphs[j].starts, current.after[i].paragraphs[j].starts,
        'New save/reopen mismatch in ' + name + ' page ' + (i + 1) + ' paragraph ' + (j + 1));
    }
  }
}

module.exports = { guardHwpLines };
