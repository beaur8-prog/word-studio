const { test } = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs/promises');
const os = require('node:os');
const path = require('node:path');
const { atomicWrite } = require('../electron/atomic-write.cjs');
const { guardDestination } = require('../electron/document-windows.cjs');

async function fixture(t, operation) {
  const dir = await fs.mkdtemp(path.join(os.tmpdir(), 'word-write-'));
  const file = path.join(dir, '시험.docx');
  t.after(async () => {
    for (const name of await fs.readdir(dir)) await fs.unlink(path.join(dir, name));
    await fs.rmdir(dir);
  });
  await fs.writeFile(file, 'original');
  const open = fs.open;
  t.mock.method(fs, 'open', async (...args) => {
    const handle = await open(...args);
    if (args[1] === 'wx+') operation(handle);
    return handle;
  });
  return { dir, file };
}

for (const failure of ['truncated', 'same size', 'sync', 'read', 'zero read', 'replace', 'empty']) {
  test(`an interrupted or invalid save preserves the document and removes its temporary file — ${failure}`, async t => {
    const { file, dir } = await fixture(t, handle => {
      const write = handle.writeFile.bind(handle);
      if (failure === 'truncated') handle.writeFile = bytes => write(bytes.subarray(0, bytes.length - 1));
      if (failure === 'same size') handle.writeFile = bytes => {
        const copy = Buffer.from(bytes);
        copy[copy.length - 1] ^= 1;
        return write(copy);
      };
      if (failure === 'sync') handle.sync = async () => { throw Error('ENOSPC'); };
      if (failure === 'read') handle.read = async () => { throw Error('EIO'); };
      if (failure === 'zero read') handle.read = async () => ({ bytesRead: 0 });
    });
    if (failure === 'replace') t.mock.method(fs, 'rename', async () => { throw Error('EBUSY'); });
    const bytes = Buffer.alloc(failure === 'empty' ? 0 : 512 * 1024 + 3, 42);
    await assert.rejects(atomicWrite(file, bytes), /일치하지|ENOSPC|EIO|EBUSY/);
    assert.equal(await fs.readFile(file, 'utf8'), 'original');
    assert.deepEqual(await fs.readdir(dir), [path.basename(file)]);
  });
}

test('a short read is retried and the entire requested view is committed', async t => {
  const { file } = await fixture(t, handle => {
    const read = handle.read.bind(handle);
    handle.read = (chunk, start, length, pos) => read(chunk, start, Math.min(8000, length), pos);
  });
  const expected = Buffer.from('한글 ABC'.repeat(34000)).subarray(7);
  await atomicWrite(file, expected, await guardDestination(file));
  assert.deepEqual(await fs.readFile(file), expected);
});

test('a destination edited during temporary verification wins the conflict', async t => {
  const { file } = await fixture(t, handle => {
    const read = handle.read.bind(handle);
    handle.read = async (...args) => {
      await fs.writeFile(file, 'new external edit');
      return read(...args);
    };
  });
  await assert.rejects(atomicWrite(file, Buffer.from('my edit'), await guardDestination(file)), /다른 이름/);
  assert.equal(await fs.readFile(file, 'utf8'), 'new external edit');
});
