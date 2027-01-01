import { test, expect } from '@playwright/test';
import { readFile } from 'node:fs/promises';
import { Document, Packer, Paragraph } from 'docx';
import JSZip from 'jszip';

test('a bad central directory, ambiguous paths and empty Word stories are rejected without replacing a document', async ({ page }) => {
  const docx = await Packer.toBuffer(new Document({ sections: [{ children: [new Paragraph('ok')] }] }));
  async function altered(key: string, value: string) {
    const archive = await JSZip.loadAsync(docx);
    archive.file(key, value, { createFolders: false });
    return archive.generateAsync({ type:'nodebuffer', compression:'DEFLATE' });
  }
  const duplicate = await altered('word/documenu.xml', 'extra');
  const last = Buffer.from('word/documenu.xml');
  let count = 0;
  for (let i = duplicate.indexOf(last); i !== -1; i = duplicate.indexOf(last, i+last.length)) {
    duplicate.write('word/document.xml',i);
    count++;
  }
  expect(count).toBe(2);
  const samples = [duplicate, await altered('../extra.xml','x'), await altered('word/document.xml','<document/>'),
    await altered('word/document.xml','<document><body/><body/></document>'),docx];
  await page.goto('/');
  const result = await page.evaluate(async (data:number[][]) => {
    const { importFile } = await import('/src/document-io.ts');
    const values: string[] = [];
    for (const bytes of data) values.push(await importFile(new File([new Uint8Array(bytes)], 'test.docx'))
      .then(() => 'ok', (e:Error) => e.message));
    return values;
  }, samples.map(data=>[...data]));
  expect(result).toEqual([expect.stringContaining('중복'),expect.stringContaining('경로'),
    expect.stringContaining('본문'),expect.stringContaining('본문'),'ok']);
});

test('good CRCs cannot hide a truncated or missing HWPX section, previous session remains readable', async ({ page }) => {
  const good = await readFile('tests/fixtures/hwp/reader.hwpx');
  const bad: number[][] = [];
  for (const xml of [undefined,'<hs:sec><hp:p>partial</hp:p>', '<!DOCTYPE sec><sec/>','<unrelated/>']) {
    const archive = await JSZip.loadAsync(good);
    if (xml) archive.file('Contents/section0.xml',xml);
    else archive.remove('Contents/section0.xml');
    bad.push([...(await archive.generateAsync({type:'nodebuffer',compression:'DEFLATE'}))]);
  }
  await page.goto('/');
  const outcome = await page.evaluate(async ({good,bad})=>{
    const { HwpReaderSession } = await import('/src/hwp/reader.ts');
    const session = new HwpReaderSession();
    const open = (data:number[]) => session.open(new File([new Uint8Array(data)],'copy.hwpx'));
    try {
      await open(good);
      const original = await session.pageText(0);
      const failures = [];
      for (const input of bad) {
        const message = await open(input).then(() => '', (e:Error) => e.message);
        failures.push({ message, original: (await session.pageText(0)) === original });
      }
      return { failures, pages: (await open(good)).count };
    } finally { session.close(); }
  },{good:[...good],bad});
  for (const issue of outcome.failures) {
    expect(issue.message).toMatch(/구역/);
    expect(issue.original).toBe(true);
  }
  expect(outcome.pages).toBeGreaterThan(0);
});
