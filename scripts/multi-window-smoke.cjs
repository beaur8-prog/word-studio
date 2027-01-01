'use strict';
const { _electron, expect } = require('@playwright/test');
const { Document, Packer, Paragraph } = require('docx');
const fs = require('node:fs');
const path = require('node:path');
const assert = require('node:assert/strict');
const mammoth = require('mammoth');
const exe = process.env.WORD_STUDIO_EXECUTABLE;
const dir = fs.mkdtempSync(path.join(process.env.WORD_TEST_ROOT || require('node:os').tmpdir(), 'word-multi-'));
const profile = path.join(dir, 'profile');
const file = name => path.join(dir, name);
const body = w => w.locator('.document-stack .tiptap').first();
const read = f => fs.readFileSync(file(f));
const sleep = ms => new Promise(resolve => setTimeout(resolve, ms));

async function run() {
  for (const id of ['A','B','C']) fs.writeFileSync(file(id+'.docx'), await Packer.toBuffer(
    new Document({sections:[{children:[new Paragraph(id+' original')]}]})));
  const env = {...process.env};
  delete env.ELECTRON_RUN_AS_NODE;
  delete env.WORD_STUDIO_DEV;
  const app = await _electron.launch({executablePath:exe, args:[...(exe ? [] : [process.cwd()]), '--user-data-dir='+profile, file('A.docx')], env, timeout:50000});
  const cleanup = await require('./native-smoke-lifetime.cjs')(app, 'multiple documents', 160000);
  try {
    const w = await app.firstWindow();
    const errors = [];
    const observe = p => { p.setDefaultTimeout(9500); p.on('pageerror', e => errors.push(String(e))); };
    observe(w); app.on('window', observe);
    assert.equal(await app.evaluate(({app})=>app.getPath('userData')),profile);
    await body(w).waitFor();
    await app.evaluate(({dialog})=>{
      global.saves = []; global.closes = []; global.answer = 2;
      dialog.showOpenDialog = async (_win, options) => {
        global.properties = options.properties;
        return { canceled:false, filePaths:global.chosen };
      };
      dialog.showSaveDialog = async (win, options) => {
        global.saves.push([win.id,options.defaultPath]);
        return global.out ? {canceled:false,filePath:global.out} : {canceled:true};
      };
      dialog.showMessageBoxSync = (_win, options) => { global.closes.push(options.buttons); return global.answer; };
    });
    const open = async (win,...paths) => {
      await app.evaluate((_,paths)=>{global.chosen=paths;},paths);
      await win.bringToFront(); await win.keyboard.press('ControlOrMeta+o');
    };
    const save = async (win,filename) => {
      await app.evaluate((_,p)=>{global.out=p;},filename && file(filename));
      await win.bringToFront(); await win.keyboard.press('ControlOrMeta+s');
    };
    const windows = () => w.evaluate(()=>window.wordDesktop.listWindows());
    const child = async task => {
      const created = app.waitForEvent('window',{timeout:14000});
      await task();
      const p = await created;
      await body(p).waitFor();
      return p;
    };
    const requestClose = async (win,answer) => {
      const handle=await app.browserWindow(win);
      await app.evaluate((_,n)=>{global.answer=n;},answer);
      await handle.evaluate(win=>win.close());
      await handle.dispose();
    };
    const docText = async name => (await mammoth.extractRawText({path:file(name)})).value.trim();
    // The first file is passed as a shell argument, just like a double-click.
    await expect(body(w)).toHaveText('A original');
    await expect.poll(async()=> (await windows()).find(x=>x.title==='A')?.format).toBe('docx');
    await expect(w.locator('.toast')).toHaveCount(0);
    await body(w).fill('A unsaved');
    // A changed character can leave the XML well formed. The hidden file
    // window must reject it, free its ticket and leave A untouched.
    const originalB = read('B.docx');
    const damaged = await (await require('jszip').loadAsync(originalB)).generateAsync({
      type: 'nodebuffer', compression: 'STORE',
    });
    const offset = damaged.indexOf('B original');
    assert(offset >= 0);
    damaged[offset] = 'D'.charCodeAt(0);
    fs.writeFileSync(file('B.docx'), damaged);
    await open(w, file('B.docx'));
    await expect(w.locator('.toast')).toContainText('파일 형식이나 손상 여부', { timeout: 15000 });
    await expect.poll(() => app.windows().length).toBe(1);
    await expect(body(w)).toHaveText('A unsaved');
    assert.equal(await app.evaluate(() => global.closes.length), 0);
    assert.deepEqual(read('B.docx'), damaged);
    fs.writeFileSync(file('B.docx'), originalB);
    const b=await child(()=>open(w,file('B.docx')));
    await expect(body(b)).toHaveText('B original');
    console.log('PASS corrupt DOCX leaves the active edits intact and the corrected file opens on retry');
    await expect(body(w)).toHaveText('A unsaved');
    await body(b).fill('B edited');
    await expect.poll(async()=> (await windows()).filter(x=>x.dirty).length).toBe(2);
    await save(b);
    await expect.poll(()=>docText('B.docx'),{timeout:10000}).toBe('B edited');
    assert.equal(await docText('A.docx'),'A original');
    await w.bringToFront(); await w.keyboard.press('ControlOrMeta+z');
    await expect(body(w)).toHaveText('A original');
    await expect(body(b)).toHaveText('B edited');
    await expect.poll(async()=> (await windows()).filter(x=>x.dirty).length).toBe(0);
    console.log('PASS separate DOCX windows, document identity, undo and in-place save');
    await open(b,file('A.docx'));
    await expect.poll(async()=> (await windows()).find(x=>x.active)?.title).toBe('A');
    assert.equal(app.windows().length,2);
    assert.equal(await app.evaluate(()=>global.saves.length),0);
    // A native Save As dialog in one window must not consume a direct Save in
    // another. Hold it open until the other file is actually on disk.
    await body(w).fill('A simultaneous');
    await body(b).fill('B during dialog');
    await app.evaluate(({ dialog }) => {
      const original = dialog.showSaveDialog;
      dialog.showSaveDialog = () => new Promise(resolve => {
        global.cancelPanel = () => {
          dialog.showSaveDialog = original;
          delete global.cancelPanel;
          resolve({ canceled: true });
        };
      });
    });
    try {
      await w.keyboard.press('ControlOrMeta+Shift+s');
      await expect.poll(() => app.evaluate(() => !!global.cancelPanel)).toBe(true);
      await b.keyboard.press('ControlOrMeta+s');
      await expect.poll(() => docText('B.docx'), { timeout: 10000 }).toBe('B during dialog');
      assert.equal(await docText('A.docx'), 'A original');
    } finally {
      await app.evaluate(() => global.cancelPanel?.());
    }
    await expect(w.locator('.busy-indicator')).toHaveCount(0);
    await expect.poll(async () => (await windows()).filter(x => x.dirty).length).toBe(1);
    await body(b).fill('B edited');
    await Promise.all([w, b].map(view => view.keyboard.press('ControlOrMeta+s')));
    await expect.poll(() => Promise.all(['A.docx', 'B.docx'].map(docText)), { timeout: 10000 })
      .toEqual(['A simultaneous', 'B edited']);
    await expect.poll(async () => (await windows()).filter(x => x.dirty).length).toBe(0);
    console.log('PASS other-window dialog and simultaneous saves to two independent documents');
    await body(w).fill('A edited');
    fs.writeFileSync(file('A.docx'),read('C.docx'));
    await save(w);
    await expect(w.getByText(/원본 파일이 변경/)).toBeVisible();
    assert.equal(await docText('A.docx'),'C original');
    await app.evaluate((_,p)=>{global.out=p;},file('A-copy.docx'));
    // A detected external change turns even a plain Save into Save As.
    await w.keyboard.press('ControlOrMeta+s');
    await expect.poll(()=>fs.existsSync(file('A-copy.docx'))).toBe(true);
    await body(w).fill('A copy edit');
    await save(w);
    await expect.poll(()=>docText('A-copy.docx')).toContain('A copy edit');
    assert.equal(await docText('A.docx'),'C original');
    console.log('PASS duplicate focus, external change blocked, save as rebinding');
    const blank=await child(async()=>{
      await b.bringToFront();await b.keyboard.press('ControlOrMeta+n');
      await b.getByRole('button',{name:'빈 문서 자유롭게 시작하세요'}).click();
    });
    await body(blank).fill('New independent');
    await sleep(1100);
    await requestClose(blank,2); await sleep(300);
    assert(!blank.isClosed()); assert.equal(await app.evaluate(()=>global.closes.length),1);
    await app.evaluate((_,p)=>{global.out=p;},file('new.docx'));
    await requestClose(blank,0);
    await expect.poll(()=>blank.isClosed(),{timeout:8000}).toBe(true);
    assert((await docText('new.docx')).includes('New independent'));
    await expect(body(b)).toHaveText('B edited');
    console.log('PASS new document, recovery is not save, cancel close, save on close');
    const h=await child(()=>open(b,path.resolve('tests/fixtures/hwp/reader.hwp')));
    const convert=h.getByRole('button',{name:'Word 화면에서 편집',exact:true});
    await expect(convert).toBeEnabled({timeout:14000});await convert.click();
    await expect(convert).toBeHidden({timeout:20000});
    await expect(body(h)).toContainText('테이블 속 한글');
    await body(h).fill('HWP copy');
    await save(h,'converted.docx');
    await expect.poll(()=>fs.existsSync(file('converted.docx'))).toBe(true);
    assert((await docText('converted.docx')).includes('HWP copy'));
    await requestClose(h,2);
    await expect.poll(()=>h.isClosed()).toBe(true);
    console.log('PASS independent HWP copy, saved clean close');
    fs.copyFileSync(file('A-copy.docx'),file('twin.docx'));
    await open(w,file('twin.docx'),file('C.docx'));
    await expect.poll(()=>app.windows().length,{timeout:18000}).toBe(4);
    await expect.poll(async()=> (await windows()).some(x=>x.title==='C'),{timeout:15000}).toBe(true);
    const twin=app.windows().find(p=>p!==w && p!==b && !p.isClosed());
    await expect(body(twin)).toHaveText('A copy edit');
    await body(twin).fill('Twin edited');
    await body(w).fill('A again');
    await sleep(1450);
    const records=await w.evaluate(async()=> (await window.wordDesktop.readRecovery()).map(x=>x.current));
    assert(records.some(x=>x.includes('Twin edited')) && records.some(x=>x.includes('A again')));
    assert.equal(new Set((await windows()).map(x=>x.id)).size,4);
    assert((await app.evaluate(()=>global.properties)).includes('multiSelections'));
    console.log('PASS multi-select and independent recovery IDs even for copied files');
    await requestClose(twin,1);
    await expect.poll(()=>twin.isClosed()).toBe(true);
    assert(!(await docText('twin.docx')).includes('Twin edited'));
    await expect(body(w)).toHaveText('A again');
    assert.deepEqual(errors,[]);
    console.log('PASS discard and other windows preserved');
    fs.copyFileSync(file('B.docx'),file('shell-1.docx'));
    fs.copyFileSync(file('C.docx'),file('shell-2.docx'));
    await app.evaluate(({app},dir)=>app.emit('second-instance', {},
      ['Word Studio', 'shell-1.docx', 'shell-2.docx', 'shell-1.docx'], dir), dir);
    await expect.poll(async()=> (await windows()).map(x=>x.title).filter(t=>t.startsWith('shell-')).sort(),
      {timeout:25000}).toEqual(['shell-1','shell-2']);
    await expect(body(w)).toHaveText('A again');
    await expect(body(b)).toHaveText('B edited');
    assert.equal(app.windows().length,5);
    assert.deepEqual(errors,[]);
    for (const page of app.windows()) {
      if ((await page.title()).startsWith('shell-')) await expect(page.locator('.toast')).toHaveCount(0);
    }
    console.log('PASS two OS requests and a duplicate with five open windows');

    // Fail only the next Word temporary file in the disposable test folder.
    // This exercises the real Save and Close reply, including the IPC error
    // mapping, without changing disk permissions or exhausting the drive.
    const original = read('B.docx');
    for (const fault of ['short', 'changed', 'full', 'read', 'rename']) {
      const local = '저장 중 오류 ' + fault + ' 한글 🌿';
      await body(b).fill(local);
      await b.getByRole('button', { name: '알림 닫기' }).evaluateAll(buttons => buttons.forEach(button => button.click()));
      await app.evaluate(({ app }, { dir, profile, fault }) => {
        if (app.getPath('userData') !== profile) throw Error('Expected the test profile');
        const io = process.getBuiltinModule('node:fs/promises');
        const paths = process.getBuiltinModule('node:path');
        const target = name => typeof name === 'string' && paths.dirname(name) === dir &&
          paths.basename(name).startsWith('.word-studio-') && paths.extname(name) === '.tmp';
        const { open, rename } = io;
        global.injected = null;
        if (fault === 'rename') {
          io.rename = async (name, ...args) => {
            if (!target(name)) return rename(name, ...args);
            io.rename = rename; global.injected = fault;
            throw Error('EBUSY');
          };
        } else {
          io.open = async (name, ...args) => {
            const handle = await open(name, ...args);
            if (!target(name)) return handle;
            io.open = open; global.injected = fault;
            const write = handle.writeFile.bind(handle);
            if (fault === 'short') handle.writeFile = bytes => write(bytes.subarray(0, bytes.length - 1));
            if (fault === 'changed') handle.writeFile = bytes => {
              const copy = Buffer.from(bytes);
              copy[copy.length - 1] ^= 1;
              return write(copy);
            };
            if (fault === 'read') handle.read = async () => { throw Error('EIO'); };
            if (fault === 'full') handle.sync = async () => { throw Error('ENOSPC'); };
            return handle;
          };
        }
      }, { dir: fs.realpathSync(dir), profile, fault });
      await requestClose(b, 0);
      await expect(b.locator('.toast')).toContainText('저장 실패', { timeout: 12000 });
      assert.equal(await app.evaluate(() => global.injected), fault);
      await expect(body(b)).toHaveText(local);
      await expect(b.locator('.save-indicator')).toContainText('수정됨');
      assert.deepEqual(read('B.docx'), original);
      assert.deepEqual(fs.readdirSync(dir).filter(name => name.endsWith('.tmp')), []);
    }
    await body(b).fill('재시도 완료 😃');
    await save(b);
    await expect.poll(() => docText('B.docx')).toBe('재시도 완료 😃');
    await expect(body(w)).toHaveText('A again');
    assert.deepEqual(errors, []);
    console.log('PASS five failed Save and Close operations preserve the original and edits, retry succeeds');
  } catch(error) {
    console.log('failed',dir,await Promise.all(app.windows().map(async p=>[await p.title(),(await p.locator('body').innerText({timeout:1000})).slice(-225)])));
    throw error;
  } finally {
    await app.evaluate(()=>{global.answer=1;}).catch(()=>{});
    await cleanup();
  }
}
run().catch(error=>{ console.error(error);process.exitCode=1; });
