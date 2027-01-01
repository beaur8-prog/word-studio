import { expect, test } from '@playwright/test';
import JSZip from 'jszip';

for (const tablet of [false, true])
  test(
    'Android ' +
      (tablet ? 'tablet' : 'phone') +
      ' exports the live editor and converts both local Hancom documents to Word',
    async ({ page, baseURL }) => {
      const unexpected: string[] = [];
      await page.route(/^https?:/, (route) => {
        if (new URL(route.request().url()).origin === new URL(baseURL!).origin) return route.continue();
        unexpected.push(route.request().url());
        return route.abort();
      });
      await page.setViewportSize({ width: tablet ? 768 : 360, height: tablet ? 900 : 640 });
      await page.addInitScript((tablet) => {
        const host = window as any;
        host.__studioHostConfig = { studio: 'word', tablet };
        host.saved = [];
        let cancel = true;
        host.wordAndroid = {
          saveFile: async (file: { name: string; type: string; data: Uint8Array }) => {
            if (cancel) {
              cancel = false;
              return 'cancelled';
            }
            host.saved.push({ name: file.name, type: file.type, data: [...file.data] });
            return 'completed';
          },
        };
      }, tablet);
      await page.goto('/');
      const button = (name: string) => page.getByRole('button', { name, exact: true });
      await button('새 문서').tap();
      const live = page.getByLabel(tablet ? '문서 편집 영역' : 'Android 문서 편집 영역', { exact: true });
      await live.tap();
      const literal = tablet ? 'LIVE-TABLET-73' : 'LIVE-PHONE-73';
      await page.keyboard.type(literal);
      await expect(live).toContainText(literal);
      const read = async (index: number) =>
        page.evaluate(
          (index) => (window as any).saved[index] as { name: string; type: string; data: number[] },
          index,
        );
      const inputs = [];
      const dialog = page.locator('dialog.conversion-dialog');
      for (const [i, suffix] of ['hwpx', 'hwp'].entries()) {
        if (tablet) {
          await button('파일').tap();
          await page.locator('.format-cards').getByText('(.' + suffix + ')').tap();
        } else {
          await button('공유·저장').tap();
          await button(i ? '한글 문서 (.hwp) 내보내기' : '한글 표준 문서 (.hwpx) 내보내기').tap();
        }
        const save = button(suffix.toUpperCase() + ' 파일 저장');
        await expect(save).toBeVisible({ timeout: 20000 });
        if (!i) {
          await save.tap();
          await expect(save).toBeEnabled();
          await expect(dialog).toBeVisible();
          expect(await read(0)).toBeUndefined();
        }
        await save.tap();
        await expect(dialog).toHaveCount(0);
        const file = await read(i);
        expect(file.name.toLowerCase().endsWith('.' + suffix)).toBe(true);
        const buffer = Buffer.from(file.data);
        expect(buffer.subarray(0, i ? 8 : 4).toString('hex')).toBe(i ? 'd0cf11e0a1b11ae1' : '504b0304');
        inputs.push({ name: '같은 이름.' + suffix, mimeType: file.type, buffer });
        await expect(live).toContainText(literal);
      }
      await button('문서 메뉴').tap();
      await button('폴더 일괄 변환').tap();
      await dialog.getByLabel('여러 파일 선택').setInputFiles(inputs);
      await button('변환 시작').tap();
      const save = button('ZIP 파일 저장');
      await expect(save).toBeVisible({ timeout: 20000 });
      expect(
        await dialog.evaluate(
          (el) => el.scrollWidth <= el.clientWidth + 1 && el.getBoundingClientRect().bottom <= innerHeight + 1,
        ),
      ).toBe(true);
      await save.tap();
      await expect(dialog).toHaveCount(0);
      const zip = await JSZip.loadAsync(Buffer.from((await read(2)).data));
      const report = JSON.parse(await zip.file('conversion-report.json')!.async('string'));
      expect(report.records).toHaveLength(2);
      const copies = zip.file(/\.docx$/i);
      expect(copies).toHaveLength(2);
      for (const file of copies) {
        const doc = await JSZip.loadAsync(await file.async('nodebuffer'));
        expect((await doc.file('word/document.xml')!.async('string')).replace(/<[^>]*>/g, '')).toContain(literal);
      }
      await expect(live).toContainText(literal);
      expect(unexpected).toEqual([]);
    },
  );
