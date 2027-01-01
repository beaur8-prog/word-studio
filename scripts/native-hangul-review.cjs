'use strict';

// Native conversion opens a progress dialog right away. The readback
// comparison and Save button arrive only after the worker has reopened
// the actual bytes. The Windows release check also runs on older builds.
async function openHancomReview(app, page, format, timeout) {
  await app.evaluate(({ Menu }, ext) => {
    const file = Menu.getApplicationMenu().items.find(item => item.label === 'File');
    const names = ['Export Hangul (.' + ext + ')…', 'Export Hangul Document (' + ext.toUpperCase() + ')…'];
    const entry = file?.submenu?.items.find(item => names.includes(item.label));
    if (!entry) throw Error('Native Hangul command unavailable');
    entry.click();
  }, format);
  const upper = format.toUpperCase();
  const dialog = page.getByRole('dialog', { name: upper + '로 내보내기', exact: true })
    .or(page.getByRole('dialog', { name: '한글 문서로 내보내기', exact: true }));
  const comparison = dialog.getByText(/^쪽 수 비교:/);
  const failure = dialog.getByRole('alert').or(page.locator('.toast span').filter({ hasText: /^저장 실패:/ }));
  const status = comparison.or(failure).first();
  await status.waitFor({ state: 'visible', timeout });
  const text = await status.innerText();
  if (!text.startsWith('쪽 수 비교:')) throw Error(/시간이 초과/.test(text) ? 'native-worker-timeout' : 'engine-or-bridge-error');
  const counts = text.match(/Word(?: Studio)? 인쇄 (\d+)쪽.*?원본 보기 (\d+)쪽/);
  if (!counts || Number(counts[1]) < 1 || Number(counts[2]) < 1) throw Error('Missing readback comparison');
  return { dialog, button: dialog.getByRole('button', { name: upper + ' 파일 저장', exact: true }),
    inputPages: Number(counts[1]), outputPages: Number(counts[2]) };
}

module.exports = { openHancomReview };
