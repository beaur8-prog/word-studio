'use strict';

// Exercise the same profile across real app restarts. Only the private test
// profile is modified and only after its owning process has exited.
const { _electron: electron, expect } = require('@playwright/test');
const assert = require('node:assert/strict');
const { mkdtemp, readFile, rm, writeFile } = require('node:fs/promises');
const { tmpdir } = require('node:os');
const path = require('node:path');
const { extractRawText } = require('mammoth');
const { layoutArgs, isolateLayoutWindows } = require('./native-layout-window.cjs');

const editor = page => page.locator('.office-shell .tiptap').first();
const previous = '직전 정상본 3400';
const current = '최근 정상본 3500';
const edited = '복구 후 편집 3600';

async function session(profile, check) {
  const env = { ...process.env, STUDIO_DISABLE_UPDATES: '1' };
  delete env.ELECTRON_RUN_AS_NODE;
  delete env.WORD_STUDIO_DEV;
  const packaged = env.WORD_STUDIO_EXECUTABLE;
  const app = await electron.launch({
    executablePath: packaged || require('electron'),
    args: [...(packaged ? [] : [path.resolve(__dirname, '../..')]), ...layoutArgs(profile)],
    env, timeout: 60000,
  });
  try {
    await isolateLayoutWindows(app, profile);
    const page = await app.firstWindow();
    await editor(page).waitFor({ timeout: 60000 });
    await expect(editor(page)).toHaveText('');
    return await check(app, page);
  } finally {
    // Bypass the save prompt, just as a sudden exit would. Never call exit
    // on a process that failed to adopt our isolated profile.
    const closed = app.waitForEvent('close', { timeout: 20000 });
    await Promise.all([closed, app.evaluate(({ app }, dir) => {
      if (app.getPath('userData') !== dir) throw Error('Unexpected profile');
      setImmediate(() => app.exit(0));
    }, profile).catch(error => {
      if (!/closed|destroyed/i.test(error.message)) throw error;
    })]);
  }
}

async function openRecent(app, page, expected) {
  await page.locator('[data-ribbon-tab="파일"]').click();
  const [child] = await Promise.all([
    app.waitForEvent('window', { timeout: 30000 }),
    page.locator('.recent-document').first().click(),
  ]);
  await expect(editor(child)).toHaveText(expected, { timeout: 30000 });
  return child;
}

async function run() {
  const profile = await mkdtemp(path.join(tmpdir(), 'word-studio-recovery-'));
  try {
    const id = await session(profile, async (_app, page) => {
      const record = () => page.evaluate(async () => (await window.wordDesktop.readRecovery())[0]);
      for (const text of [previous, current]) {
        await editor(page).fill(text);
        await expect.poll(async () => (await record())?.current, { timeout: 15000 }).toContain(text);
      }
      const pair = await record();
      assert(pair.previous.includes(previous));
      return JSON.parse(pair.current).id;
    });
    await session(profile, (app, page) => openRecent(app, page, current));

    assert.equal(typeof id, 'string');
    assert.match(id, /^[a-zA-Z0-9_-]{1,128}$/);
    const filename = path.join(profile, 'recovery', id + '.json');
    const record = JSON.parse(await readFile(filename, 'utf8'));
    assert(record.previous.includes(previous) && record.current.includes(current));
    const damaged = record.current.replace(current, '최근 정상본 9500');
    assert.equal(Buffer.byteLength(damaged), Buffer.byteLength(record.current));
    assert.notEqual(damaged, record.current);
    await writeFile(filename, JSON.stringify({ ...record, current: damaged }));

    const copy = path.join(profile, '복구 시험.docx');
    await session(profile, async (app, page) => {
      const child = await openRecent(app, page, previous);
      await editor(child).fill(edited);
      await app.evaluate(({ dialog }, filePath) => {
        dialog.showSaveDialog = async () => ({ canceled: false, filePath });
      }, copy);
      await child.keyboard.press('Control+s');
      await expect.poll(async () => {
        try { return (await extractRawText({ path: copy })).value.trim(); }
        catch (error) { if (error.code !== 'ENOENT') throw error; }
      }, { timeout: 20000 }).toBe(edited);
    });
    console.log('PASS clean restart, equal-length damage, previous generation, edit and DOCX save');
  } finally {
    await rm(profile, { recursive: true, force: true, maxRetries: 5 });
  }
}

run().catch(error => { console.error(error); process.exitCode = 1; });
