import { test, expect } from '@playwright/test';
import { readFile } from 'node:fs/promises';
import { Document, Packer, Paragraph } from 'docx';
import JSZip from 'jszip';

// Keep the XML and ZIP directory readable. Only the stored check value
// distinguishes these files from documents containing the other number.
async function changeNumber(original: Buffer, path: string, amount: string) {
  const zip = await JSZip.loadAsync(original);
  const text = await zip.file(path)!.async('string');
  expect(text).toContain('>' + amount + '<');
  const good = await zip.generateAsync({ type: 'nodebuffer', compression: 'STORE' });
  const damaged = Buffer.from(good);
  const index = damaged.indexOf('>' + amount + '<');
  expect(index).toBeGreaterThan(0);
  damaged[index + 1] = '9'.charCodeAt(0);
  const edited = await (await JSZip.loadAsync(damaged)).file(path)!.async('string');
  expect(edited).toContain('>9' + amount.slice(1) + '<');
  return { good, damaged };
}

test('a one-digit error in DOCX cannot replace the active edit or its undo history', async ({ page }) => {
  const original = await Packer.toBuffer(new Document({
    sections: [{ children: [new Paragraph('3400')] }],
  }));
  const { good, damaged } = await changeNumber(original, 'word/document.xml', '3400');
  await page.goto('/');
  const body = page.getByRole('textbox', { name: '문서 편집 영역', exact: true });
  await body.fill('기존 편집');
  const open = (buffer: Buffer) => page.locator('input[type=file]').first().setInputFiles({
    name: '숫자.docx', mimeType: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document', buffer,
  });
  await open(damaged);
  await expect(page.locator('.toast')).toContainText('DOCX 내부 데이터가 손상');
  await expect(body).toHaveText('기존 편집');
  await body.press('ControlOrMeta+z');
  await expect(body).toHaveText('');
  await open(good);
  await expect(body).toHaveText('3400');
});

test('the HWPX reader rejects a changed amount and accepts the intact source on retry', async ({ page }) => {
  const { good, damaged } = await changeNumber(await readFile('tests/fixtures/hwp/reader.hwpx'),
    'Contents/section0.xml', '1200');
  await page.goto('/');
  const outcome = await page.evaluate(async ({ good, damaged }) => {
    const { HwpReaderSession } = await import('/src/hwp/reader.ts');
    const reader = new HwpReaderSession();
    const open = (data: number[]) => reader.open(new File([new Uint8Array(data)], '금액.hwpx'));
    try {
      await open(good);
      const original = await reader.pageText(0);
      const malformed = await open([1, 2, 3]).then(() => '', e => e.message);
      const error = await open(damaged).then(() => '', e => e.message);
      const retained = await reader.pageText(0);
      const result = await open(good);
      return { original, retained, malformed, error, pages: result.count };
    } finally { reader.close(); }
  }, { good: [...good], damaged: [...damaged] });
  expect(outcome.malformed).toContain('파일 형식이나 손상 여부');
  expect(outcome.error).toContain('HWPX 내부 데이터가 손상');
  expect(outcome.original).toContain('1200');
  expect(outcome.retained).toEqual(outcome.original);
  expect(outcome.pages).toBeGreaterThan(0);
});

test('archive size limits are checked before any CRC decompression', async ({ page }) => {
  const zip = new JSZip();
  zip.file('word/document.xml', '<data/>', { createFolders: false });
  zip.file('[Content_Types].xml', '<types/>');
  const bytes = await zip.generateAsync({ type: 'nodebuffer' });
  // The first central directory entry claims a large size but its actual
  // contents remain tiny. Inflation would yield a different error.
  const index = bytes.indexOf(Buffer.from([0x50, 0x4b, 0x01, 0x02]));
  expect(index).toBeGreaterThan(0);
  bytes.writeUInt32LE(512 * 1024 * 1024 + 1, index + 24);
  await page.goto('/');
  const error = await page.evaluate(async data => {
    const { readDocumentArchive } = await import('/src/document-archive.ts');
    return readDocumentArchive(new Uint8Array(data), 'DOCX').then(() => '', e => e.message);
  }, [...bytes]);
  expect(error).toContain('압축을 푼 DOCX 크기');
});
