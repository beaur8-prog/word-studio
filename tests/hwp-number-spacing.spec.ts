import { test, expect } from '@playwright/test';
import { strFromU8, unzipSync } from 'fflate';

for (const format of ['hwpx', 'hwp'] as const) {
  test('fixed-pitch figures retain Word twips and native HWP letter spacing: ' + format, async ({ page }) => {
    await page.goto('/');
    const rounds = await page.evaluate(async (format) => {
      const { parseDocumentHtml } = await import('/src/extensions.ts');
      const { defaultPage } = await import('/src/types.ts');
      const { exportDocx } = await import('/src/document-io.ts');
      const { readLocalDocument } = await import('/src/local-conversion.ts');
      const { exportEditableHwp } = await import('/src/hwp/editing.ts');
      const { HwpReaderSession } = await import('/src/hwp/reader.ts');
      const cell = (tracking: number) =>
        '<td colwidth="140"><p style="font-family:굴림체;font-size:9pt;text-align:right;line-height:12px;margin:0">' +
        '<span style="font-family:굴림체;font-size:9pt;letter-spacing:' +
        tracking +
        'pt">17,545,630</span></p></td>';
      let doc = {
        format: 'word-studio' as const,
        version: 1 as const,
        title: 'Numbers',
        comments: [],
        updatedAt: new Date().toISOString(),
        page: defaultPage,
        content: parseDocumentHtml(
          '<table style="width:420px"><tr>' + [-0.4, -0.8, 0.4].map(cell).join('') + '</tr></table>',
        ),
      };
      const output = [];
      const controller = new AbortController();
      for (let i = 0; i <= 2; i++) {
        const word = await exportDocx(doc);
        doc = (await readLocalDocument(new File([word], 'numbers.docx'), controller.signal)).document;
        const data = await exportEditableHwp(doc, format);
        const file = new File([data.blob], 'numbers.' + format);
        const session = new HwpReaderSession();
        try {
          const info = await session.open(file);
          const { runs } = await session.layoutPage(0);
          output.push({
            pages: info.count,
            width: runs.filter((r) => r.text === '17,545,630').map((r) => r.w),
            bytes: [...new Uint8Array(await word.arrayBuffer())],
          });
        } finally {
          session.close();
        }
        doc = (await readLocalDocument(file, controller.signal)).document;
      }
      return output;
    }, format);
    for (const result of rounds) {
      expect(result.pages).toBe(1);
      expect(result.width).toHaveLength(3);
      for (const [i, width] of result.width.entries())
        expect(Math.abs(Number(width) - [54.6, 49.2, 65.4][i])).toBeLessThan(0.4);
      const xml = strFromU8(unzipSync(Uint8Array.from(result.bytes))['word/document.xml']);
      const runs = [...xml.matchAll(/<w:r\b[^>]*>(.*?)<\/w:r>/gs)].filter((m) => m[1].includes('17,545,630'));
      expect(runs.map((r) => Number(/<w:spacing w:val="(-?\d+)"/.exec(r[1])?.[1]))).toEqual([-8, -16, 8]);
      expect(runs.every((r) => r[1].includes('굴림체'))).toBe(true);
    }
  });
}
test('moving the caret and resizing do not compound the correction on a missing monospace face', async ({
  page,
}) => {
  await page.goto('/');
  const doc = await page.evaluate(async () => {
    const { parseDocumentHtml } = await import('/src/extensions.ts');
    const { defaultPage } = await import('/src/types.ts');
    return {
      format: 'word-studio',
      version: 1,
      title: 'Figures',
      updatedAt: new Date().toISOString(),
      page: defaultPage,
      comments: [],
      content: parseDocumentHtml(
        '<table><tr><td colwidth="160"><p data-hwp-source-spaces="true" style="font-family:굴림체;font-size:12pt;text-align:right;line-height:18px"><span style="font-family:굴림체;font-size:12pt;letter-spacing:-.4pt">11,111,111</span></p></td></tr></table>',
      ),
    };
  });
  await page
    .locator('input[type=file]')
    .first()
    .setInputFiles({
      name: 'figures.wordstudio',
      mimeType: 'application/json',
      buffer: Buffer.from(JSON.stringify(doc)),
    });
  const run = page.locator('.document-stack .tiptap td p').first();
  await expect(run).toHaveText('11,111,111');
  const measured = () =>
    run.evaluate(async (el) => {
      const { documentScale } = await import('/src/document-scale.ts');
      const range = document.createRange();
      range.selectNodeContents(el);
      const { fontUnavailable } = await import('/src/hwp/source-fonts.ts');
      const absent = await fontUnavailable('굴림체', ['굴림체', 'GulimChe']);
      return absent
        ? Math.abs(
            range.getBoundingClientRect().width / documentScale(el as HTMLElement) - (8 - (0.4 * 4) / 3) * 10,
          )
        : el.querySelectorAll('[data-hwp-source-advance-run]').length;
    });
  for (const scale of [100, 160, 100]) {
    await page.getByRole('slider', { name: '확대 축소' }).fill(String(scale));
    await expect.poll(measured).toBeLessThan(0.35);
    await run.click();
    await page.keyboard.press('ArrowLeft');
    await expect.poll(measured).toBeLessThan(0.35);
  }
  await run.fill('Edited');
  await expect(run.locator('[data-hwp-source-advance-run]')).toHaveCount(0);
  await page.keyboard.press('ControlOrMeta+z');
  await expect(run).toHaveText('11,111,111');
  await expect.poll(measured).toBeLessThan(0.35);
});
