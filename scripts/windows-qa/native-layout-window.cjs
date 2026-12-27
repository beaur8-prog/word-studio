'use strict';

const { strict: assert } = require('node:assert');

const scale = process.env.WORD_STUDIO_TEST_SCALE;
if (scale !== undefined)
  assert(/^(1(?:\.\d{1,3})?|[23](?:\.\d{1,3})?|4)$/.test(scale), 'Expected a test scale between 1 and 4');

function layoutArgs(profile) {
  const args = ['--user-data-dir=' + profile, '--disable-background-timer-throttling'];
  if (scale !== undefined) args.push('--force-device-scale-factor=' + scale);
  return args;
}

// Exercise the packaged app's own save, print and new-window paths in
// a separate profile without stealing focus from the user's desktop.
async function isolateLayoutWindows(application, profile) {
  await application.evaluate(({ app, BrowserWindow }, directory) => {
    if (app.getPath('userData') !== directory) throw new Error('Test profile unavailable');
    const hide = window => {
      window.setSkipTaskbar(true);
      window.setFocusable(false);
      window.webContents.setBackgroundThrottling(false);
      window.show = () => {};
      window.focus = () => {};
      if (window.isVisible()) window.hide();
    };
    BrowserWindow.getAllWindows().forEach(hide);
    app.on('browser-window-created', (_, window) => hide(window));
  }, profile);
}

async function checkDisplayScale(page) {
  const ratio = await page.evaluate(() => window.devicePixelRatio);
  if (scale !== undefined)
    assert(Math.abs(ratio - Number(scale)) < .001, 'Unexpected display scale');
  return ratio;
}

// Use the Word reference only for the exact public inputs. Other DOCX
// files are still usable for exploratory runs without --strict-pages.
async function checkNativePages(item, metrics) {
  let expected = metrics.readerPages;
  if (item.ext === 'docx') {
    const { createHash } = require('node:crypto');
    const { readFile } = require('node:fs/promises');
    const { documents } = require('../../tests/fixtures/hwp/windows-docx-layout.json');
    const hash = createHash('sha256').update(await readFile(item.path)).digest('hex');
    const row = documents.find(d => d.file === item.id + '.docx' && d.sha256 === hash);
    expected = row?.wordWebPages;
  }
  assert(Number.isSafeInteger(expected) && expected > 0, 'Missing reference page count');
  for (const stage of ['editorPages', 'previewPages', 'pdfPages', 'resumedPages'])
    assert.equal(metrics[stage], expected, stage);
}

module.exports = { layoutArgs, isolateLayoutWindows, checkDisplayScale, checkNativePages };
