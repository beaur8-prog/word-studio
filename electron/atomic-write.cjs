'use strict';
const fs = require('node:fs/promises');
const path = require('node:path');
const { randomUUID } = require('node:crypto');

// Flush and compare the temporary file before replacing an existing document.
// A single small buffer also handles very large exports and short reads.
async function verifyContents(handle, expected) {
  const mismatch = () => new Error('저장한 내용이 일치하지 않습니다. 다른 위치에 저장해 주세요.');
  if (!expected.length || (await handle.stat()).size !== expected.length) throw mismatch();
  const chunk = Buffer.allocUnsafe(Math.min(expected.length, 256 * 1024));
  for (let offset = 0; offset < expected.length;) {
    const length = Math.min(chunk.length, expected.length - offset);
    const { bytesRead } = await handle.read(chunk, 0, length, offset);
    if (!bytesRead || !chunk.subarray(0, bytesRead).equals(expected.subarray(offset, offset + bytesRead)))
      throw mismatch();
    offset += bytesRead;
  }
}

// Recovery snapshots have their own unique name. They need the same check
// before their index can reference them, without an extra rename or backup.
async function writeVerifiedFile(filename, buffer) {
  const handle = await fs.open(filename, 'wx+', 0o600);
  try {
    try {
      await handle.writeFile(buffer);
      await handle.sync();
      await verifyContents(handle, buffer);
    } finally { await handle.close(); }
  } catch (error) {
    await fs.rm(filename, { force: true }).catch(() => {});
    throw error;
  }
}

async function atomicWrite(filename, buffer, beforeReplace) {
  const temporary = path.join(path.dirname(filename), `.word-studio-${randomUUID()}.tmp`);
  await writeVerifiedFile(temporary, buffer);
  try {
    // Check the destination *after* read-back so a concurrent edit wins.
    await beforeReplace?.();
    await fs.rename(temporary, filename);
  } catch (error) {
    await fs.rm(temporary, { force: true }).catch(() => {});
    throw error;
  }
}

module.exports = { atomicWrite, writeVerifiedFile };
