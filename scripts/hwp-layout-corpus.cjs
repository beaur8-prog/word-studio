'use strict';

// Opt-in, local-only HWP/HWPX benchmark. No changes to the normal test suite.
const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const os = require('node:os');
const { createHash } = require('node:crypto');
const { execFileSync } = require('node:child_process');

const root = path.resolve(__dirname, '..');
const fixtures = path.join(root, 'tests/fixtures/hwp');
const corpus = require('../tests/fixtures/hwp/layout-corpus.json');
const docxDir = path.join(root, '.cache/hwp-layout/docx10');
const quick = new Set(['standard-lease.hwp', 'deposit-guarantee-consent.hwp',
  'landscape-pagination.hwp', 'landscape-pagination.hwpx']);
const hash = bytes => createHash('sha256').update(bytes).digest('hex');

function verify() {
  const files = new Set(), digests = new Set();
  for (const item of corpus) {
    assert.match(item.file, /^(public\/)?[a-z0-9-]+\.hwpx?$/);
    const bytes = fs.readFileSync(path.join(fixtures, item.file));
    assert.equal(bytes.length, item.bytes, item.file);
    assert.equal(hash(bytes), item.sha256, item.file);
    assert(!files.has(item.file) && !digests.has(item.sha256), 'Duplicate ' + item.file);
    assert(['convert', 'tracked-changes', 'unsupported-header'].includes(item.expected));
    if (item.expected !== 'unsupported-header') assert(Number.isInteger(item.pages) && item.pages > 0);
    if (item.minSourceMatches !== undefined)
      assert(item.expected === 'convert' && Number.isSafeInteger(item.minSourceMatches) && item.minSourceMatches > 0);
    files.add(item.file);
    digests.add(item.sha256);
  }
  const found = fs.readdirSync(fixtures, { recursive: true }).filter(f => /\.hwpx?$/i.test(f))
    .map(f => f.split(path.sep).join('/'));
  assert.deepEqual(found.sort(), [...files].sort(), 'Unlisted or missing HWP fixture');
  for (const file of quick) assert(files.has(file), file);
  const valid = corpus.filter(x => x.expected === 'convert');
  console.log('Verified %d inputs, %d convertible, %d reader pages, %d expected blocks',
    corpus.length, valid.length, valid.reduce((n, x) => n + x.pages, 0), corpus.length - valid.length);
}

// The archived Word web PDF page counts only apply to those exact inputs.
// Keep the Microsoft Press samples local and opt-in.
function docxInputs(checkLocal = true) {
  const source = require('./windows-qa/public-sources.json');
  const reference = require('../analysis/word-docx-priority-8h-2026-11-14/baseline.json');
  assert.equal(source.word.length, 10);
  return source.word.map(item => {
    assert.match(item.id, /^[a-z0-9-]+$/);
    const file = item.id + '.docx';
    const row = reference.rows.find(r => r.id === item.id && r.inputSHA256 === item.sha256);
    assert(row && row.wordPages > 0, 'Missing Word web reference for ' + file);
    if (checkLocal) {
      const target = path.join(docxDir, file);
      assert(fs.existsSync(target), 'Fetch the verified Word samples first. See doc/CROSS_PLATFORM_LAYOUT.md');
      assert.equal(hash(fs.readFileSync(target)), item.sha256, file);
    }
    return { file, sha256: item.sha256, pages: row.wordPages, expected: 'docx' };
  });
}

function different(a, b) {
  const content = [], lines = [];
  for (let i = 0; i < Math.max(a.length, b.length); i++) {
    if (!a[i] || !b[i] || ['text', 'rows', 'images'].some(key => a[i][key] !== b[i][key])) content.push(i + 1);
    if (a[i]?.lines !== b[i]?.lines) lines.push(i + 1);
  }
  return { content, lines };
}

function verifyPage(page) {
  assert.match(page.text, /^[a-f0-9]{64}$/);
  assert.match(page.lines, /^[a-f0-9]{64}$/);
  assert(Number.isInteger(page.rows) && page.rows >= 0 && Number.isInteger(page.images) && page.images >= 0);
}

function verifyBaseline(items, report) {
  assert.equal(report.version, 1);
  assert.equal(report.platform, 'win32');
  assert.equal(report.documents.length, items.length);
  const records = items.map(item => {
    const row = report.documents.find(r => r.file === item.file);
    assert(row && !row.error, 'Missing Windows baseline ' + item.file);
    assert.equal(row.sha256, item.sha256, item.file);
    assert.equal(row.result, item.expected, item.file);
    assert.equal(row.result === 'docx' ? row.wordWebPages : row.reader, item.pages, item.file);
    if (row.result === 'convert') assert.equal(row.preview, item.pages, item.file);
    if (row.result === 'convert' || row.result === 'docx') {
      assert.equal(row.before.length, item.pages, item.file);
      assert.equal(row.after.length, item.pages, item.file);
      for (const page of [...row.before, ...row.after]) verifyPage(page);
      assert.deepEqual(different(row.before, row.after).content, [], item.file);
    } else assert(!row.before && !row.after);
    return row;
  });
  summarize(items, records);
}

function traceFirstChange(a, b, page) {
  const left = a[page - 1]?.paragraphs, right = b[page - 1]?.paragraphs;
  if (!left || !right) return;
  for (let i = 0; i < Math.max(left.length, right.length); i++) {
    if (left[i]?.text !== right[i]?.text) {
      console.log('  First paragraph text or boundary change at page %d, paragraph %d', page, i + 1);
      return;
    }
    if (String(left[i].starts) !== String(right[i].starts)) {
      console.log('  First line change at page %d, paragraph %d, UTF-16 starts', page, i + 1,
        left[i].starts, '->', right[i].starts);
      return;
    }
  }
}

// Compare two local runs without rerunning the browser. Keep the three paths
// separate, so improving a DOCX cannot cancel a change in a converted HWP.
function compareReports(files, guard = false) {
  assert.equal(files.length, 2, 'Supply before.json and after.json');
  const [left, right] = files.map(file => {
    const report = JSON.parse(fs.readFileSync(file, 'utf8'));
    assert.equal(report.version, 1, 'Incompatible report version');
    const docs = new Map(report.documents.map(d => [d.file, d]));
    assert(docs.size > 0 && docs.size === report.documents.length, 'Empty report or duplicate inputs');
    console.log('%s %s, source %s, %d inputs', report.platform, report.startedUtc, report.sourceTree, docs.size);
    if (guard) for (const [name, d] of docs) if (d.result === 'docx') docs.delete(name);
    return docs;
  });
  if (guard) assert([...left.values()].some(d => d.result === 'convert'), 'No converted HWP inputs');
  assert.deepEqual([...right.keys()].sort(), [...left.keys()].sort(), 'Different input sets');
  const counts = { 'A DOCX': 0, 'B HWP import': 0, 'C HWP saved DOCX': 0, blocked: 0 };
  let changes = 0;
  for (const [file, a] of left) {
    const b = right.get(file);
    assert.match(a.sha256, /^[a-f0-9]{64}$/);
    assert.equal(b.sha256, a.sha256, 'Input bytes changed ' + file);
    if (a.error || b.error || ['result', 'reader', 'preview', 'wordWebPages'].some(k => a[k] !== b[k])) {
      console.log('%s: failure or changed conversion/page counts', file, a.error || a.result, '->', b.error || b.result);
      changes++;
      continue;
    }
    if (a.result === 'tracked-changes' || a.result === 'unsupported-header') {
      counts.blocked++;
      continue;
    }
    assert(a.result === 'docx' || a.result === 'convert', 'Missing conversion outcome ' + file);
    for (const stage of ['before', 'after']) {
      for (const row of [a, b]) {
        assert(Array.isArray(row[stage]) && row[stage].length, 'Missing pages ' + file);
        for (const page of row[stage]) verifyPage(page);
      }
      if (guard) continue;
      const label = a.result === 'docx' ? 'A DOCX' : stage === 'before' ? 'B HWP import' : 'C HWP saved DOCX';
      const diff = different(a[stage], b[stage]);
      if (!diff.content.length && !diff.lines.length) continue;
      console.log('%s %s %s, first changed pages: content %s, paragraph/line %s',
        label, file, stage, diff.content[0] || '-', diff.lines[0] || '-');
      if (diff.lines.length) traceFirstChange(a[stage], b[stage], diff.lines[0]);
      changes++;
    }
    if (guard) require('./hwp-layout-guard.cjs').guardHwpLines(a, b);
    if (a.result === 'docx') counts['A DOCX']++;
    else { counts['B HWP import']++; counts['C HWP saved DOCX']++; }
  }
  console.log('Compared documents:', counts);
  console.log(guard ? 'HWP regressions or failed stages: %d' : 'Changes or failed stages: %d', changes);
  if (changes) process.exitCode = 1;
}

// Optional diagnostic, never treat a lack of matched paragraphs as a pass.
// Only use simple text. Repeated boilerplate is paired in source order when
// occurrence counts match in all three versions. These pairs are candidates.
// Keep the original text out of the report, including for the source paragraphs.
async function traceOriginal(item, record) {
  const { default: init, HwpDocument } = await import('../vendor/rhwp-core/rhwp.js');
  await init({ module_or_path: fs.readFileSync(path.join(root, 'vendor/rhwp-core/rhwp_bg.wasm')) });
  const doc = new HwpDocument(fs.readFileSync(path.join(fixtures, item.file)));
  const source = new Map();
  function put(map, key, value) {
    if (!map.has(key)) map.set(key, []);
    map.get(key).push(value);
  }
  let total = 0, cellTotal = 0;
  function collect(text, n, m, location) {
    total++;
    if (location.cellPath) cellTotal++;
    if (!text.trim() || text.length !== n || /[\u0000-\u001f\ud800-\udfff]/.test(text)) return;
    const key = (location.cellPath ? 'cell:' : 'body:') + hash(JSON.stringify(text));
    const offsets = m.lines?.map(line => line.textStart) || [];
    const plain = m.stored && !m.controlCount && offsets[0] === 0 &&
      offsets.every((x, i) => Number.isInteger(x) && x < n && (!i || x > offsets[i - 1]));
    put(source, key, plain ? { ...location, starts: offsets.slice(1) } : null);
  }
  try {
    for (let s = 0; s < doc.getSectionCount(); s++) {
      for (let p = 0; p < doc.getParagraphCount(s); p++) {
        const location = { section: s + 1, paragraph: p + 1 };
        const n = doc.getParagraphLength(s, p);
        const m = JSON.parse(doc.getParagraphLineMetrics(s, p, '[]'));
        collect(doc.getTextRange(s, p, 0, n), n, m, location);
        // First-level cells only. Preserve the reader's zero-based path for replay.
        for (const { index: t } of m.tables || []) {
          const { cellCount } = JSON.parse(doc.getTableDimensions(s, p, t));
          for (let c = 0; c < cellCount; c++) {
            const count = doc.getCellParagraphCount(s, p, t, c);
            for (let q = 0; q < count; q++) {
              const cellPath = [{ controlIndex: t, cellIndex: c, cellParaIndex: q }];
              const addr = JSON.stringify(cellPath);
              const length = doc.getCellParagraphLength(s, p, t, c, q);
              collect(doc.getTextInCellByPath(s, p, addr, 0, length), length,
                JSON.parse(doc.getParagraphLineMetrics(s, p, addr)), { ...location, cellPath });
            }
          }
        }
      }
    }
  } finally {
    doc.free();
  }
  function index(pages) {
    const out = new Map();
    pages.forEach((page, i) => page.paragraphs.forEach((p, j) =>
      put(out, (p.inCell ? 'cell:' : 'body:') + p.text,
        p.simple ? { page: i + 1, paragraph: j + 1, starts: p.starts } : null)));
    return out;
  }
  const before = index(record.before), after = index(record.after);
  const trace = { total, cellTotal, matched: 0, cellsMatched: 0, beforeDifferent: 0, afterDifferent: 0, differences: [] };
  for (const [key, originals] of source) {
    const left = before.get(key), right = after.get(key);
    if (originals.length !== left?.length || originals.length !== right?.length) continue;
    for (const [i, original] of originals.entries()) {
      const a = left[i], b = right[i];
      if (!original || !a || !b) continue;
      trace.matched++;
      if (original.cellPath) trace.cellsMatched++;
      const aDiff = String(a.starts) !== String(original.starts);
      const bDiff = String(b.starts) !== String(original.starts);
      if (aDiff) trace.beforeDifferent++;
      if (bDiff) trace.afterDifferent++;
      if (aDiff || bDiff) trace.differences.push({ text: key.split(':')[1], occurrence: i + 1,
        copies: originals.length, original, before: a, after: b });
    }
  }
  trace.differences.sort((a, b) => a.original.section - b.original.section ||
    a.original.paragraph - b.original.paragraph);
  console.log('  Source plain paragraphs matched %d/%d, differences before %d, after %d',
    trace.matched, total, trace.beforeDifferent, trace.afterDifferent);
  const first = trace.differences[0];
  if (first) console.log('  Source section %d, paragraph %d, path %j, original / print / reopened starts',
    first.original.section, first.original.paragraph, first.original.cellPath || [],
    first.original.starts, first.before.starts, first.after.starts);
  return trace;
}

function summarize(items, results) {
  for (const kind of ['convert', 'docx', 'tracked-changes', 'unsupported-header']) {
    const rows = results.filter((_, i) => items[i].expected === kind);
    if (!rows.length) continue;
    console.log('%s: %d/%d passed', kind, rows.filter(row => !row.error).length, rows.length);
    const measured = rows.filter(row => row.before && row.after);
    if (!measured.length) continue;
    const deltas = measured.map(row => different(row.before, row.after));
    console.log('  Saved/reopened DOM line probes differ in %d/%d documents, %d pages',
      deltas.filter(d => d.lines.length > 0).length, measured.length,
      deltas.reduce((n, d) => n + d.lines.length, 0));
    const traces = measured.map(row => row.sourceTrace).filter(Boolean);
    if (traces.length) {
      const sum = fn => traces.reduce((n, t) => n + fn(t), 0);
      const changed = sum(t => t.differences.length);
      const before = sum(t => t.beforeDifferent), after = sum(t => t.afterDifferent);
      console.log('  Source paragraphs paired %d/%d (including %d cell paragraphs), same line starts at both stages %d',
        sum(t => t.matched), sum(t => t.total), sum(t => t.cellsMatched), sum(t => t.matched) - changed);
      console.log('  Different from source only before %d, only after %d, at both stages %d',
        changed - after, changed - before, before + after - changed);
    }
  }
}

async function run(browser, base, item, exportDir, traceLines, proofDir, windowsOutlines) {
  const page = await browser.newPage({ viewport: { width: 1440, height: 1000 }, deviceScaleFactor: 1 });
  const errors = [];
  page.on('pageerror', e => errors.push(e.name));
  let timer;
  try {
    await page.route('**/*', route => {
      const url = new URL(route.request().url());
      return url.origin === base || ['data:', 'blob:'].includes(url.protocol) ? route.continue() : route.abort();
    });
    await page.goto(base, { timeout: 120000 });
    await page.locator('.ProseMirror').first().waitFor({ state: 'attached' });
    if (windowsOutlines) {
      const { loadWindowsOutlines } = require('./windows-qa/outline-fonts.cjs');
      assert(await loadWindowsOutlines(page), 'Windows DotumChe outlines did not load');
    }
    await page.evaluate(() => {
      const input = document.createElement('input');
      input.type = 'file';
      input.id = 'layout-sample';
      document.body.append(input);
    });
    await page.locator('#layout-sample').setInputFiles(path.join(item.expected === 'docx' ? docxDir : fixtures, item.file));
    const value = await Promise.race([page.evaluate(async options => {
      const { measure } = await import('/scripts/hwp-layout-probe.js');
      return measure(document.getElementById('layout-sample').files[0], options);
    }, { keepDocx: !!exportDir, traceLines, proofPdf: !!proofDir }), new Promise((_, reject) => {
      timer = setTimeout(() => reject(Error('Measurement timed out')), 1800000);
    })]);
    assert.deepEqual(errors, [], 'Unexpected browser error ' + errors.join(', '));
    if (exportDir && value.before) {
      const bytes = Buffer.from(value.docx, 'base64');
      delete value.docx;
      assert.equal(bytes.readUInt32LE(0), 0x04034b50, 'Expected a DOCX package');
      const name = path.basename(item.file, '.docx') + '.docx';
      fs.writeFileSync(path.join(exportDir, name), bytes, { flag: 'wx' });
      value.docxSha256 = hash(bytes);
    }
    if (proofDir && value.before) {
      const name = path.basename(item.file, '.docx') + '.pdf';
      const pdf = await page.pdf({ preferCSSPageSize: true, printBackground: true, displayHeaderFooter: false });
      fs.writeFileSync(path.join(proofDir, name), pdf, { flag: 'wx' });
    }
    return value;
  } finally {
    clearTimeout(timer);
    await page.close();
  }
}

function check(item, result, baseline, strictLines) {
  assert.equal(result.result, item.expected, 'Conversion policy');
  const docx = item.expected === 'docx';
  if (!docx) assert.equal(result.reader, item.pages, 'Reader pages');
  if (baseline) {
    assert.equal(baseline.sha256, item.sha256, 'Windows input mismatch');
    assert.equal(baseline.result, result.result, 'Windows conversion policy');
    assert.equal(baseline.reader, result.reader, 'Windows reader pages');
  }
  if (!docx && result.result !== 'convert') return;
  const delta = different(result.before, result.after);
  if (delta.lines.length) traceFirstChange(result.before, result.after, delta.lines[0]);
  if (docx) {
    console.log('  Word web reference/print/reopen', [item.pages, result.before.length, result.after.length].join('/'),
      'round-trip DOM line differences', delta.lines.length);
  } else {
    console.log('  reader/preview/print/reopen', [result.reader, result.preview,
      result.before.length, result.after.length].join('/'), 'convert', result.timingsMs.convert,
      'ms, round-trip DOM line differences', delta.lines.length);
    assert.equal(result.preview, item.pages, 'Conversion preview pages');
  }
  assert.equal(result.before.length, item.pages, 'Print pages');
  assert.equal(result.after.length, item.pages, 'Reopened pages');
  assert(!delta.content.length, 'DOCX page content differs at ' + delta.content[0]);
  if (strictLines) assert(!delta.lines.length, 'DOCX line probe differs at ' + delta.lines[0]);
  if (baseline) {
    for (const stage of ['before', 'after']) {
      const diff = different(baseline[stage], result[stage]);
      if (diff.content.length || diff.lines.length)
        throw Error('Windows ' + stage + ' first differences, content page ' + (diff.content[0] || '-') +
          ', paragraph/line page ' + (diff.lines[0] || '-'));
    }
  }
}

async function main() {
  verify();
  const args = process.argv.slice(2);
  if (args[0] === '--compare-reports') return compareReports(args.slice(1));
  if (args[0] === '--guard-hwp') return compareReports(args.slice(1), true);
  if (!args.length || args.length === 1 && args[0] === '--verify') {
    console.log('Stored Windows results (no browser run):');
    verifyBaseline(corpus, require('../tests/fixtures/hwp/windows-layout.json'));
    verifyBaseline(docxInputs(false), require('../tests/fixtures/hwp/windows-docx-layout.json'));
    return;
  }
  const withWord = args.includes('--docx10');
  const windowsOutlines = args.includes('--windows-outlines');
  if (windowsOutlines) {
    assert(process.platform === 'win32', '--windows-outlines requires Windows');
    const { installedOutlineFonts } = require('../electron/outline-fonts.cjs');
    assert((await installedOutlineFonts()).length, 'Missing Windows Korean supplemental fonts');
  }
  const strictSource = args.includes('--strict-source-lines');
  const traceLines = strictSource || args.includes('--trace-lines');
  const selection = args.filter(x => !['--compare-windows', '--strict-lines', '--docx10', '--emit-docx',
    '--trace-lines', '--strict-source-lines', '--proof-pdf', '--windows-outlines'].includes(x));
  let items;
  if (selection.length === 1 && selection[0] === '--quick')
    items = corpus.filter(x => quick.has(x.file) || x.expected !== 'convert');
  else if (selection.length === 1 && selection[0] === '--all') items = [...corpus];
  else {
    assert(selection.length || withWord, 'Select --quick, --all, --docx10 or a list of fixture names');
    items = selection.map(name => {
      const item = corpus.find(x => x.file === name || path.basename(x.file) === name);
      assert(item, 'Unknown fixture ' + name);
      return item;
    });
    assert.equal(new Set(items).size, items.length, 'Repeated input');
  }
  if (strictSource) assert(items.some(item => item.expected === 'convert'),
    'Select a convertible HWP or HWPX fixture for --strict-source-lines');
  if (withWord) items.push(...docxInputs());
  const windows = args.includes('--compare-windows') ? require('../tests/fixtures/hwp/windows-layout.json') : null;
  const wordWindows = windows && withWord ? require('../tests/fixtures/hwp/windows-docx-layout.json') : null;
  const { chromium } = require('@playwright/test');
  const { createServer } = await import('vite');
  const server = await createServer({ root, cacheDir: 'node_modules/.vite-layout-corpus' + (withWord ? '-word' : ''), logLevel: 'error',
    server: { host: '127.0.0.1', port: 5198, strictPort: false, hmr: false, watch: null } });
  let browser;
  try {
    await server.listen();
    const base = new URL(server.resolvedUrls.local[0]).origin;
    browser = await chromium.launch({ channel: process.env.PLAYWRIGHT_CHANNEL || 'chrome', headless: true,
      args: ['--disable-renderer-backgrounding', '--disable-background-timer-throttling'] });
    const dir = path.join(root, '.cache/hwp-layout');
    fs.mkdirSync(dir, { recursive: true });
    const output = path.join(dir, process.platform + '-' + Date.now() + '.json');
    const exportDir = args.includes('--emit-docx') ? output.slice(0, -5) : undefined;
    if (exportDir) fs.mkdirSync(exportDir);
    const proofDir = args.includes('--proof-pdf') ? output.slice(0, -5) + '-pdf' : undefined;
    if (proofDir) fs.mkdirSync(proofDir);
    const report = { version: 1, startedUtc: new Date().toISOString(),
      sourceTree: execFileSync('git', ['rev-parse', 'HEAD:src'], { cwd: root, encoding: 'utf8' }).trim(),
      platform: process.platform, arch: process.arch, os: os.release(), cpu: os.cpus()[0].model.trim(),
      ramGiB: Math.round(os.totalmem() / 1024 ** 3), node: process.version, browser: browser.version(),
      ...(windowsOutlines && { windowsOutlines: true }),
      documents: [] };
    if (windows) assert.equal(windows.version, report.version, 'Incompatible baseline');
    if (wordWindows) assert.equal(wordWindows.version, report.version, 'Incompatible Word baseline');
    console.log(path.relative(root, output));
    let failures = 0;
    for (const item of items) {
      const record = { file: item.file, sha256: item.sha256 };
      console.log(item.file);
      try {
        Object.assign(record, await run(browser, base, item, exportDir, traceLines, proofDir, windowsOutlines));
        if (record.result === 'convert' && traceLines)
          record.sourceTrace = await traceOriginal(item, record);
        if (item.expected === 'docx') record.wordWebPages = item.pages;
        const reference = item.expected === 'docx' ? wordWindows : windows;
        const baseline = reference?.documents.find(x => x.file === item.file);
        if (windows) assert(baseline && !baseline.error, 'Missing Windows baseline');
        check(item, record, baseline, args.includes('--strict-lines'));
        // Identical DOCX round trips can still disagree with the HWP. Lost
        // pairs must not turn that disagreement into a successful comparison.
        if (strictSource && item.expected === 'convert') {
          const { matched, differences } = record.sourceTrace;
          const minimum = item.minSourceMatches ?? 1;
          assert(matched >= minimum, 'Too few HWP paragraphs to compare: ' + matched + ' of ' + minimum);
          assert(!differences.length, 'HWP source line starts differ in ' + differences.length + ' paired paragraphs');
        }
      } catch (error) {
        failures++;
        record.error = error.message.split('\n')[0].slice(0, 180);
        console.error(' ', record.error);
      }
      report.documents.push(record);
      fs.writeFileSync(output, JSON.stringify(report, null, 2) + '\n');
    }
    summarize(items, report.documents);
    console.log('%d/%d passed', items.length - failures, items.length);
    if (failures) process.exitCode = 1;
  } finally {
    try { await browser?.close(); } finally { await server.close(); }
  }
}

main().catch(error => { console.error(error); process.exitCode = 1; });
