const { test } = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs/promises');
const path = require('node:path');
const os = require('node:os');
const { createDocumentWindows } = require('../electron/document-windows.cjs');

const windowStub = () => ({ isDestroyed: () => false, isVisible: () => false, isMinimized: () => false });
const docx = { extension: 'docx', data: Buffer.from('edited') };
const read = async filename => ({ data: await fs.readFile(filename) });
const write = async (filename, bytes, beforeReplace) => {
  await beforeReplace?.();
  await fs.writeFile(filename, bytes);
};

async function setup(t, action = 'accept') {
  const dir = await fs.mkdtemp(path.join(os.tmpdir(), 'word-studio-windows-'));
  const file = path.join(dir, '원본.docx');
  const copy = path.join(dir, '새 이름.DOCX');
  t.after(async () => {
    for (const entry of await fs.readdir(dir)) await fs.unlink(path.join(dir, entry));
    await fs.rmdir(dir);
  });
  const docs = createDocumentWindows(), win = windowStub();
  await fs.writeFile(file, 'before');
  const payload = await docs.offer(win, file, read);
  docs.finish(win, payload.openId, action);
  return { docs, win, file, copy };
}

test('lossy DOCX imports must create a copy, even for an explicit attempt to replace the source', async t => {
  const { docs, win, file, copy } = await setup(t, 'protect');
  for (const [selected, bind] of [[undefined, true], [file, true], [file, false]]) {
    await assert.rejects(docs.write(win, docx, selected, bind, write), /원본/);
    assert.equal(await fs.readFile(file, 'utf8'), 'before');
  }
  await docs.write(win, docx, copy, true, write);
  await docs.write(win, { ...docx, data: Buffer.from('next') }, undefined, true, write);
  assert.equal(await fs.readFile(copy, 'utf8'), 'next');
  assert.equal(await fs.readFile(file, 'utf8'), 'before');
});

test('a same-length edit, deletion or failed write keeps the existing binding and permits Save As', async t => {
  const { docs, win, file, copy } = await setup(t);
  const original = docs.binding(win);
  await fs.writeFile(file, 'extern');
  await assert.rejects(docs.write(win, docx, undefined, true, write), /원본 파일/);
  assert.equal(await fs.readFile(file, 'utf8'), 'extern');
  assert.equal(docs.binding(win).protectOriginal, true);
  await fs.writeFile(file, 'before');
  await assert.rejects(docs.write(win, docx, undefined, true, write), /다른 이름/);
  assert.equal(await fs.readFile(file, 'utf8'), 'before');
  await fs.unlink(file);
  await assert.rejects(docs.write(win, docx, file, true, write), /원본 파일/);
  await assert.rejects(docs.write(win, docx, copy, true, async () => { throw Error('ENOSPC'); }), /ENOSPC/);
  assert.equal(docs.binding(win), original);
  await docs.write(win, docx, copy, true, write);
  await docs.write(win, { ...docx, data: Buffer.from('more') }, undefined, true, write);
  assert.equal(await fs.readFile(copy, 'utf8'), 'more');
  await assert.rejects(fs.stat(file), { code: 'ENOENT' });
});

for (const change of ['moved', 'modified']) {
  test(`a clean document whose file was ${change} must no longer report a saved copy`, async t => {
    const { docs, win, file, copy } = await setup(t);
    assert.equal(await docs.verify(win), true);
    if (change === 'moved') await fs.rename(file, file + '.moved');
    else await fs.writeFile(file, 'extern');
    assert.equal(await docs.verify(win), false);
    assert.equal(docs.binding(win).protectOriginal, true);
    await assert.rejects(docs.write(win, docx, file, true, write), /원본/);
    await docs.write(win, docx, copy, true, write);
    assert.equal(await docs.verify(win), true);
    assert.equal(await fs.readFile(copy, 'utf8'), 'edited');
    if (change === 'modified') assert.equal(await fs.readFile(file, 'utf8'), 'extern');
    else await assert.rejects(fs.stat(file), { code: 'ENOENT' });
  });
}

test('accepted and pending opens in other windows protect files from replacement', async t => {
  const { docs, win, copy } = await setup(t);
  const other = windowStub();
  await fs.writeFile(copy, 'owned');
  const request = await docs.offer(other, copy, read);
  for (const accepted of [false, true]) {
    if (accepted) docs.finish(other, request.openId, 'accept');
    await assert.rejects(docs.write(win, docx, copy, true, write), /다른 창/);
    assert.equal(await fs.readFile(copy, 'utf8'), 'owned');
  }
  docs.clear(other);
  await docs.write(win, docx, copy, true, write);
  assert.deepEqual(await fs.readFile(copy), docx.data);
});

test('even an unbound export cannot write Word data over HWP or PDF', async t => {
  const { docs, win, copy } = await setup(t);
  for (const ext of ['hwp', 'hwpx', 'pdf', 'txt']) {
    const file = copy + '.' + ext;
    await fs.writeFile(file, 'keep');
    await assert.rejects(docs.write(win, docx, file, false, write), /확장자/);
    assert.equal(await fs.readFile(file, 'utf8'), 'keep');
  }
});

for (const existed of [false, true]) {
  test(`Save As preserves a target ${existed ? 'changed' : 'created'} while the temporary copy is being written`, async t => {
    const { docs, win, copy } = await setup(t);
    const original = docs.binding(win);
    if (existed) await fs.writeFile(copy, 'before');
    const concurrent = async (...args) => {
      await fs.writeFile(copy, 'new external version');
      return write(...args);
    };
    await assert.rejects(docs.write(win, docx, copy, true, concurrent), /다른 이름/);
    assert.equal(await fs.readFile(copy, 'utf8'), 'new external version');
    assert.equal(docs.binding(win), original);
  });
}
