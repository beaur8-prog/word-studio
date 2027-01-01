const test = require('node:test');
const assert = require('node:assert/strict');
const { mkdtemp, readFile, writeFile, rm } = require('node:fs/promises');
const path = require('node:path');
const os = require('node:os');

const head = { schema: 1, coordinates: 'first-visible', files: [], missingBaseline: [] };
const record = (key) => ({
  name: '표•시험지 ' + key + '.hwp',
  sha256: key,
  records: [
    {
      stage: 'editable',
      regressions: [1],
      comparison: { paragraphs: { matched: 1, checks: [{ samePage: true }] } },
    },
    { stage: 'docx-2', driftFromSaveOne: { sheets: [1], tables: { matchedTables: 7, checks: [1, 2, 3] } } },
  ],
});
async function files(t) {
  const d = await mkdtemp(path.join(os.tmpdir(), 'word-layout-'));
  t.after(() => rm(d, { force: true, recursive: true }));
  const file = path.join(d, 'report.json');
  return { file, ...(await import('../scripts/layout-report.mjs')) };
}

test('geometry reports retain all per-file details on disk and locate UTF-8 checks by source hash', async (t) => {
  const { file, startReport, indexBaseline } = await files(t);
  const writer = await startReport(file, head);
  t.after(() => writer.close());
  for (const key of ['가', 'abc', 'light/💡']) {
    const result = record(key);
    await writer.record(result);
    assert.equal(result.records[0].regressionCount, 1);
    assert.equal(result.records[0].comparison.paragraphs.checks, undefined);
    assert.equal(result.records[1].driftFromSaveOne.tables.matchedTables, 7);
  }
  await writer.finish(['missing']);
  const saved = JSON.parse(await readFile(file, 'utf8'));
  assert.deepEqual(saved.files, ['가', 'abc', 'light/💡'].map(record));
  assert.deepEqual(saved.missingBaseline, ['missing']);
  const index = await indexBaseline(file);
  assert.deepEqual([...index.keys], ['가', 'abc', 'light/💡']);
  for (const id of ['light/💡', 'abc', '가']) assert.deepEqual(await index.lookup(id), record(id));
  assert.equal(await index.lookup('missing'), undefined);
});

test('a new report never overwrites a concurrent or interrupted report', async (t) => {
  const { file, startReport, indexBaseline } = await files(t);
  const writer = await startReport(file, head);
  t.after(() => writer.close());
  await writer.record(record('X'));
  await assert.rejects(startReport(file, head), { code: 'EEXIST' });
  await assert.rejects(indexBaseline(file + '.partial'));
  await writeFile(file, 'existing');
  await assert.rejects(writer.finish([]), { code: 'EEXIST' });
  assert.equal(await readFile(file, 'utf8'), 'existing');
});

test('previous indented baselines remain readable and unknown schemas are rejected', async (t) => {
  const { file, indexBaseline } = await files(t);
  await writeFile(file, JSON.stringify({ ...head, files: [record('base')] }, null, 2));
  const index = await indexBaseline(file);
  assert.deepEqual(await index.lookup('base'), record('base'));
  await writeFile(file, JSON.stringify({ ...head, schema: 0 }));
  await assert.rejects(indexBaseline(file));
});
