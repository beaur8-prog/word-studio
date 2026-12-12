'use strict';

const fs = require('node:fs/promises');
const path = require('node:path');
const { createHash, randomUUID } = require('node:crypto');

const digest = bytes => createHash('sha256').update(bytes).digest('hex');
const key = filename => process.platform === 'win32' ? filename.toLowerCase() : filename;
const directFormats = new Set(['wordstudio', 'docx']);

async function canonical(filename) {
  try { return await fs.realpath(filename); }
  catch (error) {
    if (error.code !== 'ENOENT') throw error;
    return path.join(await fs.realpath(path.dirname(filename)), path.basename(filename));
  }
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
    finish(win, id, accepted) {
      const ticket = ticketFor(win, id);
      tickets.delete(id);
      if (!accepted) return;
      const { filename, hash, payload } = ticket;
      const extension = path.extname(filename).slice(1).toLowerCase();
      bindings.set(win, { filename, extension, hash, size: payload.data.length });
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
      if (same && previous.extension !== file.extension) throw new Error('원본과 같은 형식으로 저장하세요.');
      if (bind && (!directFormats.has(file.extension) || path.extname(filename).slice(1).toLowerCase() !== file.extension))
        throw new Error('선택한 형식에 맞는 확장자로 저장하세요.');
      const update = bind || same;
      const hash = update && digest(file.data);
      await atomicWrite(filename, file.data, same ? () => checkVersion(filename, previous) : undefined);
      if (update && !win.isDestroyed())
        bindings.set(win, { filename, extension: file.extension, hash, size: file.data.length });
      return filename;
    },
  };
}

module.exports = { createDocumentWindows };
