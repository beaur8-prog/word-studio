'use strict';

const fs = require('node:fs/promises');
const path = require('node:path');
const { createHash, randomUUID } = require('node:crypto');

const digest = bytes => createHash('sha256').update(bytes).digest('hex');
const key = filename => process.platform === 'win32' ? filename.toLowerCase() : filename;
const directFormats = new Set(['docx']);

async function canonical(filename) {
  try { return await fs.realpath(filename); }
  catch (error) {
    if (error.code !== 'ENOENT') throw error;
    return path.join(await fs.realpath(path.dirname(filename)), path.basename(filename));
  }
}

// A Save As or print dialog grants permission for the target the user saw.
// Do not replace a file created, moved or changed during the pending write.
async function guardDestination(filename) {
  async function version() {
    try {
      const stat = await fs.stat(filename, { bigint: true });
      return [stat.dev, stat.ino, stat.size, stat.mtimeNs, stat.ctimeNs].join(':');
    } catch (error) {
      if (error.code !== 'ENOENT') throw error;
      return null;
    }
  }
  const expected = await version();
  return async () => {
    if (await version() !== expected)
      throw new Error('저장할 파일이 변경되었습니다. 다른 이름으로 저장해 주세요.');
  };
}

async function checkVersion(filename, expected) {
  let actual;
  try {
    const stat = await fs.stat(filename);
    if (stat.isFile() && stat.size === expected.size) actual = digest(await fs.readFile(filename));
  } catch (error) {
    if (error.code !== 'ENOENT') throw error;
  }
  if (actual !== expected.hash)
    throw new Error('원본 파일이 변경되었거나 이동했습니다. 다른 이름으로 저장해 주세요.');
}

// Paths never cross the renderer boundary. A ticket can only refer to a file
// chosen by the OS or the native dialog and is consumed by its receiving window.
function createDocumentWindows() {
  const bindings = new Map();
  const tickets = new Map();
  const states = new Map();
  const owner = filename => {
    for (const [win, binding] of bindings)
      if (key(binding.filename) === key(filename)) return win;
    for (const ticket of tickets.values())
      if (key(ticket.filename) === key(filename)) return ticket.win;
  };
  function focus(win) {
    if (win.isMinimized()) win.restore();
    if (win.isVisible()) win.focus();
  }
  function ticketFor(win, id) {
    const ticket = tickets.get(id);
    if (!ticket || ticket.win !== win) throw new Error('파일 열기 요청이 만료되었습니다.');
    return ticket;
  }
  return {
    states,
    focus,
    binding: win => bindings.get(win),
    async verify(win) {
      // An unchanged editor does not imply the file is still on disk. Never
      // rewrite an untouched DOCX just to check it, especially a lossy import.
      const current = bindings.get(win);
      if (!current) return false;
      try {
        await checkVersion(current.filename, current);
        return bindings.get(win) === current;
      } catch {
        if (bindings.get(win) === current) current.protectOriginal = true;
        return false;
      }
    },
    async offer(win, filename, read) {
      const resolved = await canonical(filename);
      const existing = owner(resolved);
      if (existing) { focus(existing); return null; }
      const openId = randomUUID();
      const ticket = { win, filename: resolved };
      tickets.set(openId, ticket);
      try {
        const payload = await read(resolved);
        ticket.payload = { ...payload, openId };
        ticket.hash = digest(payload.data);
        return ticket.payload;
      } catch (error) {
        tickets.delete(openId);
        throw error;
      }
    },
    transfer(win, id, child) { ticketFor(win, id).win = child; },
    payload(win, id) { return ticketFor(win, id).payload; },
    finish(win, id, action) {
      const ticket = ticketFor(win, id);
      tickets.delete(id);
      if (action !== 'accept' && action !== 'protect') return;
      const { filename, hash, payload } = ticket;
      const extension = path.extname(filename).slice(1).toLowerCase();
      bindings.set(win, { filename, extension, hash, size: payload.data.length, protectOriginal: action === 'protect' });
    },
    clear(win) {
      bindings.delete(win);
      states.delete(win);
      for (const [id, ticket] of tickets) if (ticket.win === win) tickets.delete(id);
    },
    async write(win, file, selectedPath, bind, atomicWrite) {
      const previous = bindings.get(win);
      if (!selectedPath && (!previous || previous.extension !== file.extension || !directFormats.has(file.extension)))
        throw new Error('저장할 파일을 다시 선택하세요.');
      const filename = selectedPath ? await canonical(selectedPath) : previous.filename;
      const other = owner(filename);
      if (other && other !== win) throw new Error('다른 창에서 열려 있는 파일입니다. 다른 이름을 선택하세요.');
      const same = previous && key(previous.filename) === key(filename);
      if (same && previous.protectOriginal)
        throw new Error('원본 파일을 보존하려면 다른 이름으로 저장해 주세요.');
      if (same && previous.extension !== file.extension) throw new Error('원본과 같은 형식으로 저장하세요.');
      // Native Hancom and batch outputs are always separate, explicitly chosen copies.
      const exportCopy = selectedPath && !bind && !same && ['hwpx', 'hwp', 'zip'].includes(file.extension);
      if ((!directFormats.has(file.extension) && !exportCopy) || path.extname(filename).slice(1).toLowerCase() !== file.extension)
        throw new Error('선택한 형식에 맞는 확장자로 저장하세요.');
      const beforeReplace = same ? async () => {
        try { await checkVersion(filename, previous); }
        catch (error) {
          // After a conflict Ctrl+S must offer a copy, never keep retrying
          // a stale path or replace a file that reappears there later.
          if (bindings.get(win) === previous) previous.protectOriginal = true;
          throw error;
        }
      } : await guardDestination(filename);
      const update = bind || same;
      const hash = update && digest(file.data);
      await atomicWrite(filename, file.data, beforeReplace);
      if (update && !win.isDestroyed())
        bindings.set(win, { filename, extension: file.extension, hash, size: file.data.length });
      return filename;
    },
  };
}

module.exports = { createDocumentWindows, guardDestination };
