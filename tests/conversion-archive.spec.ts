import { expect, test } from '@playwright/test';
import { readFile } from 'node:fs/promises';
import JSZip from 'jszip';
import { archiveNames, safeFileStem } from '../src/conversion-archive';

test('a volume can be extracted on a case-insensitive filesystem even with colliding file and folder names', () => {
  const reserve = archiveNames();
  expect(reserve('a.hwp', 'docx')).toBe('a.docx');
  expect(reserve('A.docx/원본.hwpx', 'docx')).toBe('A.docx (2)/원본.docx');
  expect(reserve('A.docx/원본.hwp', 'docx')).toBe('A.docx (2)/원본 (2).docx');
  expect(reserve('conversion-report.json/test.docx', 'hwpx')).toBe('conversion-report.json (2)/test.hwpx');
  expect(reserve('보고서/CON.docx', 'hwp')).toBe('보고서/_CON.hwp');
  expect(reserve('보고서.hwp', 'docx')).toBe('보고서.docx');
  expect(reserve('n.hwpx/report.docx', 'hwpx')).toBe('n.hwpx/report.hwpx');
  expect(reserve('n.docx', 'hwpx')).toBe('n (2).hwpx');
  expect(reserve('가/요약.hwp', 'docx')).toBe('가/요약.docx');
  expect(reserve('가/요약'.normalize('NFD') + '.hwpx', 'docx')).toBe('가 (2)/요약.docx');
  const long = '가'.repeat(76) + '📝'.repeat(50);
  expect(Buffer.byteLength(reserve(long + '.docx', 'hwpx'))).toBeLessThan(256);
  expect(safeFileStem(long)).toBe('가'.repeat(76));
  for (const path of ['../..//../휴지통.hwpx', 'C:\\..\\파일.hwp', 'aux /__proto__.hwp']) {
    const output = reserve(path, 'docx');
    expect(output).not.toMatch(/(^\/|(^|\/)\.\.(\/|$)|\\|:|(^|\/)__proto__(?:\.|\/|$))/);
  }
});

test('large folder jobs produce independently extractable ZIPs and a report for each, with no skipped results', async ({
  page,
}) => {
  await page.goto('/');
  // Exercise the same rollover at a tiny memory threshold.
  await page.evaluate(async () => {
    const { ConversionArchive } = await import('/src/conversion-archive.ts');
    const add = ConversionArchive.prototype.add;
    ConversionArchive.prototype.add = function (...args) {
      this.limit = 1;
      return add.apply(this, args);
    };
  });
  await page.locator('[data-ribbon-tab="파일"]').click();
  await page.locator('.format-cards').getByText('폴더 일괄 변환').click();
  const dialog = page.getByRole('dialog', { name: '폴더 일괄 변환' });
  await dialog
    .getByLabel('여러 파일 선택')
    .setInputFiles(['tests/fixtures/hwp/reader.hwp', 'tests/fixtures/hwp/reader.hwpx']);
  await dialog.getByRole('button', { name: '변환 시작' }).click();
  await expect(dialog).toContainText('성공 2개 · 실패 0개', { timeout: 40_000 });
  const choice = dialog.getByLabel('저장할 ZIP');
  await expect(choice.locator('option')).toHaveCount(2);
  for (let i = 0; i < 2; i++) {
    await expect(choice).toHaveValue(String(i));
    const pending = page.waitForEvent('download');
    await dialog.getByText('ZIP 파일 저장').click();
    const file = await pending;
    expect(file.suggestedFilename()).toContain(i + 1 + '-2.zip');
    const zip = await JSZip.loadAsync(await readFile(await file.path()), { checkCRC32: true });
    const report = JSON.parse(await zip.file('conversion-report.json')!.async('string'));
    expect(report.part).toBe(i + 1);
    expect(report.converted).toBe(1);
    expect(report.records).toHaveLength(1);
    const name = i ? 'reader (2).docx' : 'reader.docx';
    expect(report.records[0].output).toBe(name);
    const docx = await JSZip.loadAsync(await zip.file(name)!.async('nodebuffer'), { checkCRC32: true });
    expect(docx.file('word/document.xml')).toBeTruthy();
  }
  await expect(dialog).toContainText('2개 중 2개');
});

test('cancelling a folder job stops packaging and discards the pending archive', async ({ page }) => {
  await page.goto('/');
  expect(
    await page.evaluate(async () => {
      const { ConversionArchive } = await import('/src/conversion-archive.ts');
      const controller = new AbortController();
      const job = new ConversionArchive('docx', 2048, controller.signal);
      await job.add(
        { source: 'source.hwp', status: 'skipped', warnings: [] },
        { extension: 'docx', blob: new Blob(['abc']) },
      );
      const result = job.finish();
      controller.abort();
      return result.then(
        () => '',
        (err) => err.name,
      );
    }),
  ).toBe('AbortError');
});
