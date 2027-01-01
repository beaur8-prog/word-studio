'use strict';

const { app, BrowserWindow, clipboard, dialog, ipcMain, Menu, screen, session, shell, Notification, systemPreferences } = require('electron');
const fs = require('node:fs/promises');
const path = require('node:path');
const { atomicWrite } = require('./atomic-write.cjs');
const { fileURLToPath } = require('node:url');
const { editorBounds, fitEditor } = require('./window-bounds.cjs');
const { createRecoveryStore } = require('./recovery.cjs');
const { createFileDialogDirectory } = require('./file-dialog-directory.cjs');
const { createNativeFileDialogs } = require('./native-file-dialogs.cjs');
const { installedOutlineFonts } = require('./outline-fonts.cjs');
const { createStudioUpdater } = require('./studio-updater.cjs');
const { FileOpenRequests } = require('./file-open-requests.cjs');
const { OPEN_EXTENSIONS } = require('./document-types.cjs');

const PRODUCT_NAME = 'Word Studio';
const DEV_URL = 'http://127.0.0.1:5191';
const IS_DEV = !app.isPackaged && process.env.WORD_STUDIO_DEV === '1';
const DIST_PATH = path.resolve(__dirname, '..', 'dist');
const INDEX_PATH = path.join(DIST_PATH, 'index.html');
const MAX_FILE_BYTES = require('./document-limits.json').nativeFileBytes;
const FORMAT_NAMES = {
  wordstudio: '편집본 (.wordstudio)', docx: 'Word 문서 (.docx)',
  hwpx: '한글 표준 문서 (.hwpx)', hwp: '한글 문서 (.hwp)', zip: '일괄 변환 결과 (.zip)',
};
const CHROME_THEMES = {
  dark: { color: '#151515', symbolColor: '#f2f2f2', height: 40 },
  light: { color: '#f3f3f3', symbolColor: '#242424', height: 40 },
};

// Keep the focused editor for application menu and OS file requests only.
// IPC, keyboard shortcuts and printing always belong to their originating window.
let mainWindow = null;
const editors = new Map();
const { createDocumentWindows, guardDestination } = require('./document-windows.cjs');
const documents = createDocumentWindows();
const pendingCopies = new Map();
const fileOpenRequests = new FileOpenRequests();
let desktopReady = false;
let nativeOperationPending = false;
let chromeTheme = 'dark';
let printingWindow = null;

app.setName(PRODUCT_NAME);
const customUserData = app.commandLine.getSwitchValue('user-data-dir');
app.setPath('userData', customUserData && path.isAbsolute(customUserData)
  ? path.resolve(customUserData) : path.join(app.getPath('appData'), PRODUCT_NAME));
if (process.platform === 'win32') app.setAppUserModelId('local.wordstudio.app');
const updates = createStudioUpdater({ app, dialog, shell, Notification, id: 'word', getWindow: () => mainWindow });
updates.onChange(() => { installMenu(); publishUpdateState(); });
function publishUpdateState() {
  const state = updates.getState();
  const progress = state.phase === 'downloading' ? state.percent / 100
    : ['checking', 'verifying', 'installing'].includes(state.phase) ? 2 : -1;
  // Downloads belong to the app. Changing documents must not leave another
  // editor's status bar or taskbar stuck on the previous percentage.
  for (const [contents, win] of editors) {
    if (win.isDestroyed() || contents.isDestroyed()) continue;
    contents.send('word-studio:update-state', state);
    win.setProgressBar(progress);
  }
}
// Older portal file choosers ignore defaultPath; let Electron use GTK/KDE
// when the portal cannot honor the document's working folder.
if (process.platform === 'linux' && !app.commandLine.hasSwitch('xdg-portal-required-version')) {
  app.commandLine.appendSwitch('xdg-portal-required-version', '4');
}

function isTrustedURL(value) {
  try {
    const url = new URL(value);
    if (IS_DEV) return url.origin === DEV_URL && url.pathname === '/';
    return url.protocol === 'file:' && path.resolve(fileURLToPath(url)) === INDEX_PATH;
  } catch { return false; }
}

function requireTrustedSender(event) {
  const window = editors.get(event.sender);
  if (!window || window.isDestroyed() || event.sender !== window.webContents ||
      event.senderFrame !== window.webContents.mainFrame || !isTrustedURL(event.senderFrame.url)) {
    throw new Error('This operation is available only to the editor window.');
  }
  return window;
}

function safeFilename(input, extension) {
  let name = path.basename(String(input || 'Untitled document'))
    .replace(/[\x00-\x1f<>:"/\\|?*]/g, '-')
    .replace(/^\.+/, '').slice(0, 160).trim().replace(/[. ]+$/, '') || 'Untitled document';
  if (/^(?:CON|PRN|AUX|NUL|COM[1-9¹²³]|LPT[1-9¹²³])(?:\.|$)/i.test(name)) name = `_${name}`;
  return name.toLowerCase().endsWith(`.${extension}`) ? name : `${name}.${extension}`;
}

function decodeFilePayload(payload) {
  if (!payload || typeof payload !== 'object' || typeof payload.name !== 'string' ||
      !(payload.extension === 'docx' || (payload.mode === 'export' && ['hwpx', 'hwp', 'zip'].includes(payload.extension)))) throw new TypeError('Choose a supported document format.');
  if (!(payload.data instanceof Uint8Array) || payload.data.byteLength > MAX_FILE_BYTES) {
    throw new TypeError(`Choose a document no larger than ${MAX_FILE_BYTES / 1024 / 1024} MiB.`);
  }
  const data = Buffer.from(payload.data.buffer, payload.data.byteOffset, payload.data.byteLength);
  if (payload.extension !== 'docx') {
    const magic = payload.extension === 'hwp' ? 'd0cf11e0a1b11ae1' : '504b0304';
    if (data.subarray(0, magic.length / 2).toString('hex') !== magic)
      throw new TypeError('내보내는 데이터가 선택한 형식과 일치하지 않습니다.');
  }
  return { name: safeFilename(payload.name, payload.extension), extension: payload.extension, data };
}

async function withNativeDialog(event, task) {
  const window = requireTrustedSender(event);
  if (nativeOperationPending) throw new Error('다른 창의 파일 선택이나 인쇄를 마친 뒤 다시 시도하세요.');
  nativeOperationPending = true;
  try { return await task(window); }
  finally { nativeOperationPending = false; notifyFileOpenRequests(); }
}

function notifyFileOpenRequests() {
  if (fileOpenRequests.size && mainWindow && !mainWindow.isDestroyed())
    mainWindow.webContents.send('word-studio:open-requested');
}

function showEditorForFileOpen() {
  if (!desktopReady) return;
  if (!mainWindow) { void createWindow(); return; }
  if (mainWindow.isMinimized()) mainWindow.restore();
  mainWindow.show(); mainWindow.focus();
  notifyFileOpenRequests();
}

function sendMenuAction(action) {
  if (mainWindow && !mainWindow.isDestroyed()) mainWindow.webContents.send('word-studio:menu', action);
}

async function preparePrint(contents) {
  await contents.executeJavaScript(`(async () => {
    await document.fonts.ready;
    await Promise.all(Array.from(document.images, image => image.decode().catch(() => {})));
    await new Promise(resolve => requestAnimationFrame(() => requestAnimationFrame(resolve)));
  })()`);
}

async function withWhitePrintBackground(window, task) {
  let printStyle;
  printingWindow = window;
  // Chromium paints the native window color into the @page margin area.
  // A dark editor theme must never turn the exported paper margin black.
  window.setBackgroundColor('#ffffff');
  try {
    printStyle = await window.webContents.insertCSS('@media print { :root { color-scheme: only light !important; background: #ffffff !important; } }', { cssOrigin: 'user' });
    return await task();
  }
  finally {
    printingWindow = null;
    if (!window.isDestroyed()) {
      if (printStyle) await window.webContents.removeInsertedCSS(printStyle).catch(() => {});
      window.setBackgroundColor(CHROME_THEMES[chromeTheme].color);
    }
  }
}

function pdfOptions(payload) {
  if (payload.paginated === true) return { printBackground: true, preferCSSPageSize: true,
    margins: { top: 0, right: 0, bottom: 0, left: 0 }, displayHeaderFooter: false };
  const header = payload.header ?? '';
  const footer = payload.footer ?? '';
  const pageNumbers = payload.pageNumbers ?? false;
  const margin = payload.margin ?? 25.4;
  if (typeof header !== 'string' || typeof footer !== 'string' || header.length > 4096 || footer.length > 4096 ||
      typeof pageNumbers !== 'boolean' || typeof margin !== 'number' || !Number.isFinite(margin) || margin < 0 || margin > 80) {
    throw new TypeError('Invalid PDF header, footer, or page margin.');
  }
  const escapeHTML = value => value.replace(/[&<>"']/g, character => ({
    '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;',
  })[character]).replace(/\r?\n/g, '<br>');
  const horizontal = margin.toFixed(3);
  const vertical = Math.max(0, margin / 2 - 4).toFixed(3);
  const textHeight = Math.max(3, margin - 8).toFixed(3);
  const style = `width:100%;box-sizing:border-box;font-family:Arial,'Malgun Gothic',sans-serif;font-size:8pt;line-height:1.35;color:#737c86;`;
  return {
    printBackground: true, preferCSSPageSize: true,
    // @page owns the content margins. API margins must not add a second inset.
    margins: { top: 0, right: 0, bottom: 0, left: 0 },
    displayHeaderFooter: Boolean(header || footer || pageNumbers),
    headerTemplate: header ? `<div style="${style}padding:${vertical}mm ${horizontal}mm 0;"><div style="max-height:${textHeight}mm;overflow:hidden;overflow-wrap:anywhere;">${escapeHTML(header)}</div></div>` : '<span></span>',
    footerTemplate: footer || pageNumbers ? `<div style="${style}padding:0 ${horizontal}mm ${vertical}mm;display:flex;align-items:flex-end;gap:12px;"><div style="flex:1;max-height:${textHeight}mm;overflow:hidden;overflow-wrap:anywhere;">${escapeHTML(footer)}</div>${pageNumbers ? '<span class="pageNumber" style="flex-shrink:0;"></span>' : ''}</div>` : '<span></span>',
  };
}

function installMenu() {
  const template = [
    ...(process.platform === 'darwin' ? [{ label: PRODUCT_NAME, submenu: [
      { role: 'about' },
      { label: '업데이트 확인…', click: () => sendMenuAction('updates-check') },
      { type: 'separator' }, { role: 'services' }, { type: 'separator' },
      { role: 'hide' }, { role: 'hideOthers' }, { role: 'unhide' }, { type: 'separator' }, { role: 'quit' },
    ] }] : []),
    { label: 'File', submenu: [
      { label: 'New Document', accelerator: 'CmdOrCtrl+N', click: () => sendMenuAction('new') },
      { label: 'Open…', accelerator: 'CmdOrCtrl+O', click: () => sendMenuAction('open') },
      { type: 'separator' },
      { label: 'Save', accelerator: 'CmdOrCtrl+S', click: () => sendMenuAction('save') },
      { label: 'Save As…', accelerator: 'CmdOrCtrl+Shift+S', click: () => sendMenuAction('save-as') },
      { label: 'Export Word Document (.docx)…', accelerator: 'CmdOrCtrl+Shift+E', click: () => sendMenuAction('export-docx') },
      { label: 'Export Hangul (.hwpx)…', click: () => sendMenuAction('export-hwpx') },
      { label: 'Export Hangul (.hwp)…', click: () => sendMenuAction('export-hwp') },
      { label: 'Batch Convert Folder…', click: () => sendMenuAction('batch-convert') },
      { label: 'Export PDF…', click: () => sendMenuAction('export-pdf') },
      { label: 'Print…', accelerator: 'CmdOrCtrl+P', click: () => sendMenuAction('print') },
      { type: 'separator' }, process.platform === 'darwin' ? { role: 'close' } : { role: 'quit' },
    ] },
    { label: 'Edit', submenu: [
      { role: 'undo' }, { role: 'redo' }, { type: 'separator' },
      { role: 'cut' }, { role: 'copy' }, { role: 'paste' }, { role: 'selectAll' },
    ] },
    { label: 'View', submenu: [
      { role: 'togglefullscreen' },
      ...(IS_DEV ? [{ type: 'separator' }, { role: 'reload' }, { role: 'toggleDevTools' }] : []),
    ] },
    { label: 'Window', submenu: [{ role: 'minimize' }, { role: 'zoom' },
      ...(process.platform === 'darwin' ? [{ role: 'front' }] : [])] },
    { label: '도움말', submenu: updates.menuTemplate({ showUpdates: check => sendMenuAction(check ? 'updates-check' : 'updates') }) },
  ];
  Menu.setApplicationMenu(Menu.buildFromTemplate(template));
}

function installIPC() {
  const fileDialogs = createNativeFileDialogs({ app, dialog, systemPreferences, platform: process.platform });
  const recovery = createRecoveryStore(path.join(app.getPath('userData'), 'recovery'));
  const fileDirectory = createFileDialogDirectory(path.join(app.getPath('userData'), 'file-dialog-directory.json'), app.getPath('documents'));
  async function readDocumentFile(filename) {
    if (!OPEN_EXTENSIONS.has(path.extname(filename).slice(1).toLowerCase())) throw new Error('Choose a supported document file.');
    const handle = await fs.open(filename, 'r');
    try {
      const stat = await handle.stat();
      if (!stat.isFile() || stat.size > MAX_FILE_BYTES) throw new Error(`Choose a document no larger than ${MAX_FILE_BYTES / 1024 / 1024} MiB.`);
      const buffer = await handle.readFile();
      if (buffer.length > MAX_FILE_BYTES) throw new Error(`Choose a document no larger than ${MAX_FILE_BYTES / 1024 / 1024} MiB.`);
      await fileDirectory.rememberFile(filename);
      return { name: path.basename(filename), data: new Uint8Array(buffer.buffer, buffer.byteOffset, buffer.byteLength) };
    } finally { await handle.close(); }
  }
  ipcMain.handle('word-studio:get-update-state', (event, ...args) => {
    requireTrustedSender(event);
    if (args.length) throw new TypeError('업데이트 상태 조회에는 인수가 필요하지 않습니다.');
    return updates.getState();
  });
  ipcMain.handle('word-studio:update-action', async (event, action, value, ...args) => {
    requireTrustedSender(event);
    if (args.length || (action === 'automatic' ? typeof value !== 'boolean' : value !== undefined))
      throw new TypeError('업데이트 요청이 올바르지 않습니다.');
    switch (action) {
      case 'check': await updates.check(true, { downloadUpdate: false, prompt: false }); break;
      case 'download': await updates.downloadUpdate(); break;
      case 'install': await updates.installPrepared(); break;
      case 'cancel': updates.cancel(); break;
      case 'automatic': await updates.setAutomatic(value); break;
      case 'release-page': await updates.openReleasePage(); break;
      default: throw new TypeError('지원하지 않는 업데이트 요청입니다.');
    }
    return updates.getState();
  });
  ipcMain.on('word-studio:document-state', (event, state) => {
    let win;
    try { win = requireTrustedSender(event); } catch { return; }
    if (typeof state?.id !== 'string' || state.id.length > 128 || typeof state.title !== 'string') return;
    documents.states.set(win, { id: state.id, title: state.title.slice(0, 512), dirty: !!state.dirty });
  });
  ipcMain.handle('word-studio:list-windows', event => {
    requireTrustedSender(event);
    return [...documents.states].map(([win, state]) => ({
      ...state, windowId: win.id, active: win === mainWindow, format: documents.binding(win)?.extension,
    }));
  });
  ipcMain.handle('word-studio:focus-window', (event, id) => {
    requireTrustedSender(event);
    const target = [...documents.states.keys()].find(win => win.id === id);
    if (target) documents.focus(target);
    return !!target;
  });
  ipcMain.handle('word-studio:open-editor', (event, seed) => {
    requireTrustedSender(event);
    if (typeof seed?.serialized !== 'string' ||
        Buffer.byteLength(seed.serialized) > require('./document-limits.json').studioDocumentBytes)
      throw new TypeError('문서를 새 창에서 열 수 없습니다.');
    if (seed.recent) {
      const { id } = JSON.parse(seed.serialized);
      for (const [other, state] of documents.states) {
        if (id && id === state.id) { documents.focus(other); return; }
      }
    }
    return createWindow({ seed: seed.serialized, dirty: !!seed.dirty });
  });
  ipcMain.handle('word-studio:resolve-open', (event, id, action) => {
    const win = requireTrustedSender(event);
    if (action === 'forward') return createWindow({ ...documents.payload(win, id), child: true }, win);
    documents.finish(win, id, action);
  });
  ipcMain.handle('word-studio:open-hwp-copy', (event, payload) => {
    requireTrustedSender(event);
    const limits = require('./document-limits.json');
    if (typeof payload?.name !== 'string' || payload.name.length > 1024 || !/\.hwpx?$/i.test(payload.name) ||
        !(payload.data instanceof Uint8Array) || payload.data.byteLength > limits.documentFileBytes ||
        typeof payload.conversion !== 'string' || Buffer.byteLength(payload.conversion) > limits.studioDocumentBytes)
      throw new TypeError('새 창에서 열 수 없는 한글 문서입니다.');
    return createWindow({ name: payload.name, data: payload.data, conversion: payload.conversion });
  });
  ipcMain.handle('word-studio:window-ready', (event, success) => {
    const window = requireTrustedSender(event);
    const copy = pendingCopies.get(window);
    if (!copy || copy.file) throw new Error('잘못된 편집 창입니다.');
    copy.finish(success === true ? 'ready' : 'declined');
  });
  ipcMain.handle('word-studio:take-requested-file', (event, ...args) => {
    const window = requireTrustedSender(event);
    if (args.length) throw new TypeError('파일 열기 요청에는 경로나 인수가 필요하지 않습니다.');
    const copy = pendingCopies.get(window);
    if (copy) {
      const file = copy.file;
      copy.file = null;
      return file;
    }
    if (window !== mainWindow || !fileOpenRequests.size || nativeOperationPending) return null;
    return withNativeDialog(event, async () => {
      while (fileOpenRequests.size) {
        try {
          const request = await documents.offer(window, fileOpenRequests.take(), readDocumentFile);
          if (request) return request;
        } catch (error) {
          if (fileOpenRequests.size) setTimeout(notifyFileOpenRequests, 100);
          throw error;
        }
      }
      return null;
    });
  });
  ipcMain.handle('word-studio:copy-text', (event, text) => {
    requireTrustedSender(event);
    if (typeof text !== 'string' || Buffer.byteLength(text, 'utf8') > 4 * 1024 * 1024) throw new TypeError('Copy text no larger than 4 MiB.');
    clipboard.writeText(text);
  });
  ipcMain.handle('word-studio:paste', event => {
    requireTrustedSender(event);
    // Chromium delivers a normal paste event, including table HTML, through
    // the editor's existing sanitization path. No general clipboard API is exposed.
    event.sender.paste();
  });
  ipcMain.handle('word-studio:outline-fonts', event => { requireTrustedSender(event); return installedOutlineFonts(); });
  ipcMain.handle('word-studio:read-recovery', event => { requireTrustedSender(event); return recovery.list(); });
  ipcMain.handle('word-studio:save-recovery', (event, serialized) => { requireTrustedSender(event); return recovery.save(serialized); });
  ipcMain.on('word-studio:set-theme', (event, theme) => {
    try {
      const window = requireTrustedSender(event);
      if (theme !== 'dark' && theme !== 'light') return;
      chromeTheme = theme;
      if (process.platform === 'win32') window.setTitleBarOverlay(CHROME_THEMES[theme]);
      if (window !== printingWindow) window.setBackgroundColor(CHROME_THEMES[theme].color);
    } catch { /* Invalid frames cannot change window chrome. */ }
  });

  ipcMain.handle('word-studio:verify-document', event => documents.verify(requireTrustedSender(event)));

  ipcMain.handle('word-studio:save-file', (event, payload) => {
    const window = requireTrustedSender(event);
    const file = decodeFilePayload(payload);
    const binding = documents.binding(window);
    const write = async selectedPath => {
      const bind = payload.mode === 'save' || payload.mode === 'saveAs';
      const filename = await documents.write(window, file, selectedPath, bind, atomicWrite);
      await fileDirectory.rememberFile(filename);
      return bind ? { name: path.basename(filename) } : true;
    };
    // Preload serializes each window's file operations. An in-place save
    // already has an exclusive document owner and needs no native panel.
    if (payload.mode === 'save' && binding?.extension === file.extension && !binding.protectOriginal)
      return write();
    return withNativeDialog(event, async () => {
      const directory = await fileDirectory.current();
      const name = binding?.protectOriginal && file.extension === 'docx'
        ? path.parse(file.name).name + ' - 편집본.docx' : file.name;
      const result = await fileDialogs.save(window, {
        title: binding?.protectOriginal ? '원본 보존 · 편집본 저장' : `${FORMAT_NAMES[file.extension]} 저장`,
        defaultPath: directory ? path.join(directory, name) : name,
        filters: [{ name: FORMAT_NAMES[file.extension], extensions: [file.extension] }],
        properties: ['createDirectory', 'showOverwriteConfirmation'],
      });
      if (result.canceled || !result.filePath) return false;
      if (path.extname(result.filePath).toLowerCase() !== '.' + file.extension)
        throw new Error(file.extension === 'docx' ? 'Word 문서 확장자(.docx)로 저장하세요.' : `.${file.extension} 확장자로 저장하세요.`);
      return write(result.filePath);
    });
  });

  ipcMain.handle('word-studio:open-file', event => withNativeDialog(event, async window => {
    const result = await fileDialogs.open(window, {
      title: '문서 열기',
      defaultPath: await fileDirectory.current(),
      filters: [{ name: '지원하는 문서', extensions: [...OPEN_EXTENSIONS] },
        { name: FORMAT_NAMES.wordstudio, extensions: ['wordstudio'] },
        { name: FORMAT_NAMES.docx, extensions: ['docx'] },
        { name: '한글 문서 (.hwp, .hwpx)', extensions: ['hwp', 'hwpx'] },
        { name: 'HTML·텍스트 (.html, .htm, .txt)', extensions: ['html', 'htm', 'txt'] }],
      properties: ['openFile', 'multiSelections'],
    });
    if (result.canceled || !result.filePaths.length) return null;
    const [first, ...others] = result.filePaths;
    for (const filename of others) fileOpenRequests.add(filename);
    return documents.offer(window, first, readDocumentFile);
  }));

  ipcMain.handle('word-studio:export-pdf', (event, payload) => withNativeDialog(event, async window => {
    if (!payload || typeof payload.name !== 'string') throw new TypeError('The PDF is missing a name.');
    const options = pdfOptions(payload);
    const directory = await fileDirectory.current();
    const name = safeFilename(payload.name, 'pdf');
    const result = await fileDialogs.save(window, {
      title: 'PDF 문서 (.pdf) 저장', defaultPath: directory ? path.join(directory, name) : name,
      filters: [{ name: 'PDF 문서 (.pdf)', extensions: ['pdf'] }],
      properties: ['createDirectory', 'showOverwriteConfirmation'],
    });
    if (result.canceled || !result.filePath) return false;
    // Save-panel filters are hints. Never replace a source document with PDF
    // bytes, even if the native dialog returns the source path verbatim.
    if (path.extname(result.filePath).toLowerCase() !== '.pdf')
      throw new Error('PDF 확장자(.pdf)로 저장하세요.');
    const beforeReplace = await guardDestination(result.filePath);
    const data = await withWhitePrintBackground(window, async () => {
      await preparePrint(window.webContents);
      return window.webContents.printToPDF(options);
    });
    await atomicWrite(result.filePath, data, beforeReplace);
    await fileDirectory.rememberFile(result.filePath);
    return true;
  }));

  ipcMain.handle('word-studio:print', event => withNativeDialog(event, window => withWhitePrintBackground(window, async () => {
    await preparePrint(window.webContents);
    return new Promise((resolve, reject) => {
      window.webContents.print({ silent: false, printBackground: true }, (success, reason) => {
        if (success) resolve(true);
        else if (/cancel/i.test(reason || '')) resolve(false);
        else reject(new Error(reason || 'The document could not be printed.'));
      });
    });
  })));
}

function hardenSession() {
  const editorSession = session.defaultSession;
  editorSession.setPermissionRequestHandler((_contents, _permission, callback) => callback(false));
  editorSession.setPermissionCheckHandler(() => false);
  editorSession.on('will-download', event => event.preventDefault());
  editorSession.webRequest.onBeforeRequest((details, callback) => {
    try {
      const url = new URL(details.url);
      const localFile = url.protocol === 'file:' && path.resolve(fileURLToPath(url)).startsWith(DIST_PATH + path.sep);
      const localData = ['data:', 'blob:', 'devtools:'].includes(url.protocol);
      const development = IS_DEV && ['http:', 'ws:'].includes(url.protocol) && url.hostname === '127.0.0.1' && url.port === '5191';
      callback({ cancel: !(localFile || localData || development) });
    } catch { callback({ cancel: true }); }
  });
  editorSession.webRequest.onHeadersReceived((details, callback) => {
    if (!isTrustedURL(details.url)) return callback({ responseHeaders: details.responseHeaders });
    const policy = [
      "default-src 'self'", `script-src 'self' 'wasm-unsafe-eval'${IS_DEV ? " 'unsafe-inline'" : ''}`,
      "style-src 'self' 'unsafe-inline'", "img-src 'self' data: blob:", "font-src 'self' data:",
      `connect-src 'self' ${IS_DEV ? 'http://127.0.0.1:5191 ws://127.0.0.1:5191' : ''}`,
      "worker-src 'self' blob:",
      "object-src 'none'", "frame-src 'none'", "base-uri 'none'", "form-action 'none'",
    ].join('; ');
    callback({ responseHeaders: { ...details.responseHeaders, 'Content-Security-Policy': [policy] } });
  });
}

async function createWindow(file, sender) {
  const source = sender || mainWindow;
  const display = source && !source.isDestroyed() ? screen.getDisplayMatching(source.getBounds()) : screen.getPrimaryDisplay();
  const win = new BrowserWindow({
    ...editorBounds(display.workArea), title: PRODUCT_NAME,
    icon: path.join(__dirname, process.platform === 'linux' ? 'WordStudio.png' : 'WordStudio.ico'),
    backgroundColor: CHROME_THEMES[chromeTheme].color, show: false,
    autoHideMenuBar: process.platform === 'win32',
    ...(process.platform === 'win32' ? { titleBarStyle: 'hidden', titleBarOverlay: CHROME_THEMES[chromeTheme] } : {}),
    webPreferences: {
      preload: path.join(__dirname, 'preload.cjs'), contextIsolation: true, nodeIntegration: false,
      sandbox: true, webSecurity: true, allowRunningInsecureContent: false,
      navigateOnDragDrop: false, webviewTag: false, spellcheck: true,
    },
  });
  // Wait for a completed move. Do not snap the window back during dragging.
  let displayId = display.id;
  win.on('moved', () => {
    const next = screen.getDisplayMatching(win.getBounds());
    if (displayId === next.id) return;
    displayId = next.id;
    fitEditor(win, screen);
  });
  win.on('restore', () => fitEditor(win, screen));
  win.on('unmaximize', () => fitEditor(win, screen));
  if (sender) documents.transfer(sender, file.openId, win);
  editors.set(win.webContents, win);
  const contents = win.webContents;
  if (!file) mainWindow = win;
  win.on('focus', () => {
    mainWindow = win;
    notifyFileOpenRequests();
  });
  // The initiating document stays open until the new renderer has accepted
  // its own copy. Never put the transfer in the shared shell-open queue.
  const ready = file && new Promise(resolve => {
    const finish = outcome => {
      if (!pendingCopies.delete(win)) return;
      clearTimeout(timer);
      contents.removeListener('render-process-gone', failed);
      resolve(outcome);
    };
    const failed = () => finish('failed');
    const timer = setTimeout(failed, 120000);
    pendingCopies.set(win, { file, finish });
    contents.once('render-process-gone', failed);
  });
  if (process.platform === 'win32') win.setMenuBarVisibility(false);
  win.webContents.setWindowOpenHandler(() => ({ action: 'deny' }));
  win.webContents.on('before-input-event', (event, input) => {
    const primaryModifier = process.platform === 'darwin' ? input.meta : input.control;
    if (input.type !== 'keyDown' || !primaryModifier || input.alt) return;
    const key = input.key.toLowerCase();
    const action = input.shift ? { s: 'save-as', e: 'export-docx' }[key]
      : { n: 'new', o: 'open', s: 'save', p: 'print' }[key];
    if (!action) return;
    // Consume the key before both the DOM shortcut and the native accelerator
    // can handle it, then dispatch one shared renderer action.
    event.preventDefault();
    if (!input.isAutoRepeat) contents.send('word-studio:menu', action);
  });
  win.webContents.on('will-navigate', (event, url) => { if (!isTrustedURL(url)) event.preventDefault(); });
  win.webContents.on('will-attach-webview', event => event.preventDefault());
  win.webContents.on('will-prevent-unload', event => {
    const response = dialog.showMessageBoxSync(win, {
      type: 'warning', title: 'Close Word Studio?', message: '변경 사항을 저장하시겠습니까?',
      detail: `‘${documents.states.get(win)?.title || PRODUCT_NAME}’의 변경 내용을 파일에 저장할 수 있습니다.`,
      buttons: ['저장', '저장하지 않음', '취소'], defaultId: 0, cancelId: 2, noLink: true,
    });
    if (response === 1) event.preventDefault();
    else {
      void updates.cancelInstall();
      if (response === 0) setImmediate(() => {
        if (!win.isDestroyed()) contents.send('word-studio:save-and-close');
      });
    }
  });
  win.on('closed', () => {
    documents.clear(win);
    editors.delete(contents);
    pendingCopies.get(win)?.finish('failed');
    if (mainWindow === win) {
      mainWindow = [...editors.values()].find(other => !pendingCopies.has(other)) ?? null;
      notifyFileOpenRequests();
    }
  });
  if (!file) win.once('ready-to-show', () => { if (!win.isDestroyed()) win.show(); });
  try {
    if (IS_DEV) await win.loadURL(DEV_URL);
    else await win.loadFile(INDEX_PATH);
    if (file) {
      const outcome = await ready;
      // The hidden renderer can start normally and still reject a broken
      // file. Its own notice disappears when we close it, so notify the owner.
      if (outcome === 'declined' && file.child)
        throw new Error('문서를 열지 못했습니다. 파일 형식이나 손상 여부를 확인하세요.');
      if (outcome !== 'ready' || win.isDestroyed()) throw new Error('문서를 열 수 없습니다. 다시 시도하세요.');
      win.show();
      win.focus();
    }
  } catch (error) {
    if (file) {
      if (!win.isDestroyed()) win.destroy();
      throw error;
    }
    dialog.showErrorBox('Word Studio could not start', IS_DEV
      ? 'Start the development server with npm run dev, then run npm start -- --dev.'
      : `The editor could not be loaded. Rebuild with npm run build.\n\n${error.message}`);
    app.quit();
  }
}

if (!app.requestSingleInstanceLock()) app.quit();
else {
  // Finder may deliver a document before Electron or the renderer is ready.
  app.on('open-file', (event, filename) => {
    event.preventDefault();
    fileOpenRequests.add(filename);
    showEditorForFileOpen();
  });
  fileOpenRequests.addArguments(process.argv, process.cwd());
  app.on('second-instance', (_event, argv, workingDirectory) => {
    fileOpenRequests.addArguments(argv, workingDirectory);
    showEditorForFileOpen();
  });
  app.whenReady().then(async () => {
    if (process.platform === 'darwin') app.dock.setIcon(path.join(__dirname, 'WordStudio.png'));
    app.setAboutPanelOptions({ applicationName: PRODUCT_NAME, applicationVersion: app.getVersion(),
      copyright: 'An independent document editor. Not affiliated with Microsoft.' });
    hardenSession(); installIPC(); installMenu();
    const fitWindows = () => { for (const win of editors.values()) fitEditor(win, screen); };
    screen.on('display-removed', fitWindows);
    screen.on('display-metrics-changed', (_event, _display, metrics) => {
      if (metrics.some(metric => ['bounds', 'workArea', 'scaleFactor', 'rotation'].includes(metric))) fitWindows();
    });
    desktopReady = true;
    await createWindow();
    await updates.start();
    app.on('activate', () => { if (!mainWindow) void createWindow(); });
  });
  app.on('window-all-closed', () => { if (process.platform !== 'darwin') app.quit(); });
}
