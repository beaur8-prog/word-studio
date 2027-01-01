const { test } = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs/promises');
const path = require('node:path');
const os = require('node:os');
const { createRecoveryStore } = require('../electron/recovery.cjs');
const limits = require('../electron/document-limits.json');

test('native recovery serializes writes, preserves previous version and rejects path traversal', async () => {
  const directory = await fs.mkdtemp(path.join(os.tmpdir(), 'word-studio-recovery-test-'));
  const store = createRecoveryStore(directory);
  const doc = (id, text) => JSON.stringify({ format: 'word-studio', id, title: 'same title', text });
  await Promise.all([store.save(doc('a', 'first')), store.save(doc('a', 'second')), store.save(doc('b', 'other'))]);
  const records = await store.list();
  assert.equal(records.length, 2);
  const a = records.find(r => JSON.parse(r.current).id === 'a');
  assert.equal(JSON.parse(a.current).text, 'second');
  assert.equal(JSON.parse(a.previous).text, 'first');
  await assert.rejects(store.save(doc('../outside', 'invalid')));
  await assert.rejects(store.save('{bad json'));
  await store.save(doc('a', 'third'));
  assert.equal(JSON.parse((await store.list()).find(r => JSON.parse(r.current).id === 'a').previous).text, 'second');
  assert.equal((await fs.readdir(directory)).filter(f => f.endsWith('.tmp')).length, 0);
  // Delete only this test's known files, leaving recursive cleanup unnecessary.
  for (const name of ['a.json', 'b.json']) await fs.unlink(path.join(directory, name));
  await fs.rmdir(directory);
});

for (const manifest of [false, true]) {
  test(`saving after a corrupt ${manifest ? 'snapshot' : 'inline record'} retains the last readable copy`, async t => {
    const dir = await fs.mkdtemp(path.join(os.tmpdir(), 'word-studio-recovery-corruption-'));
    t.after(async () => {
      for (const name of await fs.readdir(dir)) await fs.unlink(path.join(dir, name));
      await fs.rmdir(dir);
    });
    const previous = JSON.stringify({ id: 'sample', format: 'word-studio', title: 'survived' });
    const current = '{"id":"sample",';
    const file = path.join(dir, 'sample.json');
    if (manifest) {
      const currentFile = 'sample.00000000-0000-4000-8000-000000000000.snapshot';
      const previousFile = 'sample.00000000-0000-4000-8000-000000000001.snapshot';
      await fs.writeFile(path.join(dir, currentFile), current);
      await fs.writeFile(path.join(dir, previousFile), previous);
      await fs.writeFile(file, JSON.stringify({ version: 2, currentFile, previousFile }));
    } else await fs.writeFile(file, JSON.stringify({ current, previous }));
    const store = createRecoveryStore(dir);
    assert.equal((await store.list())[0].previous, previous);
    const next = JSON.stringify({ id: 'sample', format: 'word-studio', title: 'more edits' });
    await store.save(next);
    const [record] = await store.list();
    assert.equal(record.current, next);
    assert.equal(record.previous, previous);
  });
}

for (const manifest of [false, true]) {
  test(`detects valid JSON with silently altered text in ${manifest ? 'a snapshot' : 'an inline record'} even after a restart`, async t => {
    const dir = await fs.mkdtemp(path.join(os.tmpdir(), 'word-integrity-'));
    t.after(async () => {
      for (const name of await fs.readdir(dir)) await fs.unlink(path.join(dir, name));
      await fs.rmdir(dir);
    });
    const doc = title => JSON.stringify({ id: 'sample', format: 'word-studio', title });
    const file = path.join(dir, 'sample.json');
    const store = createRecoveryStore(dir);
    if (manifest) {
      // Start with a pre-checksum manifest. The next write upgrades it.
      const currentFile = 'sample.00000000-0000-4000-8000-000000000000.snapshot';
      await fs.writeFile(path.join(dir, currentFile), doc('first'));
      await fs.writeFile(file, JSON.stringify({ version: 2, currentFile }));
    } else await store.save(doc('first'));
    await store.save(doc('3400'));
    const record = JSON.parse(await fs.readFile(file, 'utf8'));
    const destination = manifest ? path.join(dir, record.currentFile) : file;
    const data = await fs.readFile(destination, 'utf8');
    await fs.writeFile(destination, data.replace('3400', '9400'));
    const restarted = createRecoveryStore(dir);
    const [found] = await restarted.list();
    assert.equal(found.current, '');
    assert.equal(found.previous, doc('first'));
    await restarted.save(doc('third'));
    const [next] = await restarted.list();
    assert.equal(next.current, doc('third'));
    assert.equal(next.previous, doc('first'));
    if (manifest) assert.equal((await fs.readdir(dir)).filter(name => name.endsWith('.snapshot')).length, 2);
  });
}

test('corrupt previous contents and mixed document IDs cannot displace a valid current copy', async t => {
  const dir = await fs.mkdtemp(path.join(os.tmpdir(), 'word-two-recoveries-'));
  t.after(async () => {
    for (const name of await fs.readdir(dir)) await fs.unlink(path.join(dir, name));
    await fs.rmdir(dir);
  });
  const store = createRecoveryStore(dir);
  const doc = title => JSON.stringify({ id: 'one', format: 'word-studio', title });
  await store.save(doc('before'));
  await store.save(doc('after'));
  const file = path.join(dir, 'one.json');
  const raw = await fs.readFile(file, 'utf8');
  await fs.writeFile(file, raw.replace('before', 'broken'));
  await fs.writeFile(path.join(dir, 'two.json'), raw);
  await fs.writeFile(path.join(dir, 'three.json'), JSON.stringify({ current: doc('wrong ID') }));
  const records = await store.list();
  assert.equal(records.length, 1);
  assert.equal(records[0].current, doc('after'));
  assert.equal(records[0].previous, undefined);
});

test('a damaged temporary recovery index cannot replace either generation or block a later save', async t => {
  const dir = await fs.mkdtemp(path.join(os.tmpdir(), 'word-recovery-commit-'));
  const file = path.join(dir, 'good.json');
  t.after(async () => {
    for (const name of await fs.readdir(dir)) await fs.unlink(path.join(dir, name));
    await fs.rmdir(dir);
  });
  const store = createRecoveryStore(dir);
  const doc = title => JSON.stringify({ id: 'good', format: 'word-studio', title });
  await store.save(doc('first'));
  await store.save(doc('second'));
  const prior = await fs.readFile(file);
  const open = fs.open;
  const io = t.mock.method(fs, 'open', async (...args) => {
    const handle = await open(...args);
    if (args[1] === 'wx+') {
      const write = handle.writeFile.bind(handle);
      handle.writeFile = bytes => write(bytes.subarray(0, bytes.length - 1));
    }
    return handle;
  });
  await assert.rejects(store.save(doc('damaged')), /일치하지/);
  io.mock.restore();
  assert.deepEqual(await fs.readFile(file), prior);
  assert.deepEqual(await fs.readdir(dir), ['good.json']);
  await store.save(doc('retry'));
  const [record] = await store.list();
  assert.equal(record.current, doc('retry'));
  assert.equal(record.previous, doc('second'));
});

test('silent damage to a new snapshot cannot rotate out either good generation', async t => {
  const dir = await fs.mkdtemp(path.join(os.tmpdir(), 'word-recovery-snapshot-'));
  t.after(async () => {
    for (const name of await fs.readdir(dir)) await fs.unlink(path.join(dir, name));
    await fs.rmdir(dir);
  });
  // An existing version 2 manifest exercises the large document storage path.
  const file = path.join(dir, 'sample.json');
  const doc = title => JSON.stringify({ id: 'sample', format: 'word-studio', title });
  const currentFile = 'sample.00000000-0000-4000-8000-000000000000.snapshot';
  await fs.writeFile(path.join(dir, currentFile), doc('first'));
  await fs.writeFile(file, JSON.stringify({ version: 2, currentFile }));
  const store = createRecoveryStore(dir);
  await store.save(doc('second'));
  const originalFiles = await fs.readdir(dir);
  const originalRecord = await fs.readFile(file, 'utf8');
  const open = fs.open;
  const io = t.mock.method(fs, 'open', async (...args) => {
    const handle = await open(...args);
    if (args[0].endsWith('.snapshot')) {
      const write = handle.writeFile.bind(handle);
      handle.writeFile = bytes => write(Buffer.from(bytes.toString().replace('3400', '9400')));
    }
    return handle;
  });
  await assert.rejects(store.save(doc('3400')), /일치하지/);
  io.mock.restore();
  assert.equal(await fs.readFile(file, 'utf8'), originalRecord);
  assert.deepEqual(await fs.readdir(dir), originalFiles);
  const [record] = await createRecoveryStore(dir).list();
  assert.equal(record.current, doc('second'));
  assert.equal(record.previous, doc('first'));
  await store.save(doc('retry'));
  assert.equal((await store.list())[0].current, doc('retry'));
});

test('expanded picture documents above 40 MiB retain current and previous native recovery data', async () => {
  const directory = await fs.mkdtemp(path.join(os.tmpdir(), 'word-studio-large-recovery-'));
  const store = createRecoveryStore(directory);
  try {
    const first = JSON.stringify({ format: 'word-studio', id: 'large-images', title: 'before' });
    const current = JSON.stringify({ format: 'word-studio', id: 'large-images', title: 'after', content: { type: 'doc', content: [{ type: 'image', attrs: { src: 'data:image/png;base64,' + 'A'.repeat(65 * 1024 * 1024) } }] } });
    await store.save(first); await store.save(current);
    let records = await store.list();
    assert.equal(records.length, 1); assert.equal(records[0].current, current); assert.equal(records[0].previous, first);
    const manifest = JSON.parse(await fs.readFile(path.join(directory, 'large-images.json'), 'utf8'));
    assert.equal(manifest.version, 2); assert.ok(manifest.currentFile.endsWith('.snapshot')); assert.ok(manifest.previousFile.endsWith('.snapshot'));
    await assert.rejects(store.save('x'.repeat(limits.studioDocumentBytes + 1)), /384 MiB/);
    records = await store.list(); assert.equal(records[0].current, current); assert.equal(records[0].previous, first);
    const rename = fs.rename;
    try {
      fs.rename = async () => { throw new Error('simulated atomic commit failure'); };
      await assert.rejects(store.save(JSON.stringify({ format: 'word-studio', id: 'large-images', title: 'not committed' })), /atomic commit failure/);
    } finally { fs.rename = rename; }
    records = await store.list(); assert.equal(records[0].current, current); assert.equal(records[0].previous, first);
    assert.equal((await fs.readdir(directory)).filter(name => name.endsWith('.snapshot')).length, 2);
    await store.save(JSON.stringify({ format: 'word-studio', id: 'large-images', title: 'next' }));
    records = await store.list(); assert.equal(JSON.parse(records[0].current).title, 'next'); assert.equal(records[0].previous, current);
    assert.equal((await fs.readdir(directory)).filter(name => name.endsWith('.snapshot')).length, 2);
  } finally { await fs.rm(directory, { recursive: true, force: true }); }
});

test('recovery manifests reject paths outside the document and keep a valid previous snapshot available', async () => {
  const directory = await fs.mkdtemp(path.join(os.tmpdir(), 'word-studio-recovery-paths-'));
  try {
    const previousFile = 'safe.00000000-0000-4000-8000-000000000000.snapshot';
    const previous = JSON.stringify({ format: 'word-studio', id: 'safe', title: 'previous valid' });
    await fs.writeFile(path.join(directory, previousFile), previous);
    await fs.writeFile(path.join(directory, 'outside'), 'LEAVE ALONE');
    await fs.writeFile(path.join(directory, 'safe.json'), JSON.stringify({ version: 2, currentFile: '../outside', previousFile, savedAt: '2026-10-20' }));
    const store = createRecoveryStore(directory), records = await store.list();
    assert.equal(records.length, 1); assert.equal(records[0].current, ''); assert.equal(records[0].previous, previous);
    await store.save(JSON.stringify({ format: 'word-studio', id: 'safe', title: 'recovered' }));
    assert.equal((await store.list())[0].previous, previous); assert.equal(await fs.readFile(path.join(directory, 'outside'), 'utf8'), 'LEAVE ALONE');
  } finally { await fs.rm(directory, { recursive: true, force: true }); }
});
