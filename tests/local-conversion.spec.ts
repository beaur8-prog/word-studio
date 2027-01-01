import { expect, test } from '@playwright/test';
import { Document, Paragraph, Packer } from 'docx';
import JSZip from 'jszip';
import { mkdtemp, mkdir, readFile, rm, writeFile } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import path from 'node:path';

const makeDocx = () => Packer.toBuffer(new Document({ sections: [{ children: [new Paragraph('Local body 123')] }] }));
const openMenu = async (page: import('@playwright/test').Page) => page.locator('[data-ribbon-tab="파일"]').click();

test('both native exports are separate copies, including after a cancelled dialog', async ({ page }) => {
  await page.addInitScript(() => {
    const copies: any[] = [];
    Object.assign(window, { copies, wordDesktop: {
      platform: 'linux', readRecovery: async () => [], saveRecovery: async () => true,
      onMenu: () => () => {}, setTheme() {},
      saveFile: async (file: any) => { copies.push(file); return copies.length !== 1; },
    } });
  });
  await page.goto('/');
  const editor = page.getByLabel('문서 편집 영역', { exact: true });
  await editor.fill('내보내기 검사 · local copy');
  for (const format of ['hwpx', 'hwp']) {
    await openMenu(page);
    await page.locator('.format-cards').getByText('(.' + format + ')').click();
    const dialog = page.getByRole('dialog', { name: format.toUpperCase() + '로 내보내기' });
    const confirm = dialog.getByRole('button', { name: format.toUpperCase() + ' 파일 저장' });
    await expect(confirm).toBeEnabled({ timeout: 12000 });
    await expect(dialog.locator('strong')).toContainText('Word Studio 인쇄 1쪽');
    await expect(dialog.getByText(/^쪽 수 비교:/)).toContainText('Word Studio 인쇄 1쪽');
    if (format === 'hwpx') { await confirm.click(); await expect(confirm).toBeEnabled(); }
    await confirm.click();
    await expect(dialog).toHaveCount(0);
    await expect(editor).toContainText('local copy');
    const result = await page.evaluate(async () => {
      const { HwpReaderSession } = await import('/src/hwp/reader.ts');
      const copy = (window as any).copies.at(-1);
      const reader = new HwpReaderSession();
      try {
        const info = await reader.open(new File([copy.data], copy.name));
        return [copy.mode, copy.extension, info.count, await reader.text()];
      } finally { reader.close(); }
    });
    expect(result.slice(0, 3)).toEqual(['export', format, 1]);
    expect(result[3]).toContain('local copy');
  }
  await page.keyboard.press('Control+s');
  await expect.poll(() => page.evaluate(() => (window as any).copies.at(-1).extension)).toBe('docx');
});

test('directory selection retains subfolders, collision-safe names and failures without replacing the editor', async ({ page }) => {
  test.setTimeout(90000);
  const dir = await mkdtemp(path.join(tmpdir(), 'word-batch-'));
  const remote: string[] = [];
  page.on('request', request => { if (/^https?:/.test(request.url()) && !request.url().startsWith('http://127.0.0.1:')) remote.push(request.url()); });
  try {
    const nested = path.join(dir, '양식');
    await mkdir(nested);
    for (const extension of ['hwp', 'hwpx']) {
      await writeFile(path.join(nested, 'form.' + extension), await readFile('tests/fixtures/hwp/reader.' + extension));
    }
    await writeFile(path.join(dir, 'valid.docx'), await makeDocx());
    await writeFile(path.join(dir, 'bad.docx'), 'damaged');
    await writeFile(path.join(dir, 'skip.txt'), 'private');
    await page.goto('/');
    const editor = page.getByLabel('문서 편집 영역', { exact: true });
    await editor.fill('유지할 문서');
    await openMenu(page);
    await page.locator('.format-cards').getByText('폴더 일괄 변환').click();
    const dialog = page.getByRole('dialog', { name: '폴더 일괄 변환' });
    await dialog.getByLabel('폴더 선택', { exact: true }).setInputFiles(dir);
    await dialog.getByRole('button', { name: '변환 시작' }).click();
    await expect(dialog).toContainText('성공 3개 · 실패 1개', { timeout: 40000 });
    const download = page.waitForEvent('download');
    await dialog.getByText('ZIP 파일 저장').click();
    const zip = await JSZip.loadAsync(await readFile(await (await download).path()), { checkCRC32: true });
    const prefix = path.basename(dir) + '/';
    for (const item of ['양식/form.docx', '양식/form (2).docx']) {
      const docx = await JSZip.loadAsync(await zip.file(prefix + item)!.async('nodebuffer'));
      expect(docx.file('word/document.xml')).toBeTruthy();
    }
    const hwpx = await JSZip.loadAsync(await zip.file(prefix + 'valid.hwpx')!.async('nodebuffer'));
    expect(await hwpx.file('Contents/section0.xml')!.async('string')).toContain('Local body 123');
    const report = JSON.parse(await zip.file('conversion-report.json')!.async('string'));
    expect(report.records.find((r: any) => r.status === 'failed').source).toContain('bad.docx');
    expect(report.records.filter((r: any) => r.output && r.sourcePages && r.outputPages)).toHaveLength(3);
    expect(Object.keys(zip.files)).toHaveLength(4);
    await expect(editor).toContainText('유지할 문서');
    expect(await readFile(path.join(dir, 'bad.docx'), 'utf8')).toBe('damaged');
    expect(remote).toEqual([]);
  } finally { await rm(dir, { recursive: true, force: true }); }
});
