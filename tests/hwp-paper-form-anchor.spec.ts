import { test, expect, type Locator } from '@playwright/test';
import { strFromU8, unzipSync } from 'fflate';
import { readFile } from 'node:fs/promises';

async function positions(root: Locator) {
  return root.evaluate(async (node) => {
    const { documentScale } = await import('/src/document-scale.ts');
    const sheet = node.closest<HTMLElement>('.document-stack');
    const scale = documentScale(node as HTMLElement);
    const stride = Number(sheet?.dataset.pageHeight || 0) + 24;
    return [...node.querySelectorAll('table[data-table-anchor]')].map((table, index) => {
      const paper = (sheet ?? table.closest('.print-page'))!.getBoundingClientRect();
      const rect = table.getBoundingClientRect();
      return [(rect.left - paper.left) / scale, (rect.top - paper.top) / scale - (sheet ? index * stride : 0)];
    });
  });
}
test('front-of-paper form tables keep their painted origin, edits and all authored rows through two Word saves', async ({
  page,
}, info) => {
  test.setTimeout(90000);
  await page.goto('/');
  const file = 'tests/fixtures/hwp/public/05-complex-table.hwp';
  const open = page.locator('input[type=file]').first();
  await open.setInputFiles(file);
  await expect(page.getByTestId('hwp-page-count')).toHaveText('/ 4', { timeout: 20000 });
  await page.getByRole('button', { name: 'Word 화면에서 편집' }).click();
  const editor = page.getByRole('textbox', { name: '문서 편집 영역' });
  // Reader control origins in CSS px. The source model also has four
  // trailing rows beyond its printed cell boxes. Do not discard those.
  const expected = [
    [75.6, 185.2],
    [75.6, 75.6],
    [75.6, 75.6],
    [75.6, 75.6],
  ];
  const deviation = async (root: Locator) => {
    const rows = await positions(root);
    if (rows.length !== expected.length) return Infinity;
    return Math.max(...rows.flatMap((row, i) => row.map((v, j) => Math.abs(v - expected[i][j]))));
  };
  for (let pass = 0; pass <= 2; pass++) {
    await expect(editor.locator('table')).toHaveCount(4, { timeout: 20000 });
    await expect(page.getByRole('button', { name: /\/4 페이지$/ })).toBeVisible({ timeout: 15000 });
    await expect.poll(() => deviation(editor), { timeout: 7500 }).toBeLessThan(0.6);
    expect(await editor.locator('table').evaluateAll((tables) => tables.map((t) => t.rows.length))).toEqual([
      15, 8, 18, 8,
    ]);
    const cell = editor.locator('table').last().locator('td p').last();
    if (!pass) await cell.fill('QA');
    await expect(cell).toHaveText('QA');
    if (pass === 2) break;
    const next = page.waitForEvent('download');
    await page.keyboard.press('ControlOrMeta+s');
    const title = 'form-save-' + (pass + 1);
    const path = info.outputPath(title + '.docx');
    await (await next).saveAs(path);
    const xml = strFromU8(unzipSync(await readFile(path))['word/document.xml']);
    const floats = xml.match(/<w:tblpPr\b[^>]+>/g) ?? [];
    expect(floats).toHaveLength(4);
    for (const tag of floats) {
      expect(tag).toContain('w:horzAnchor="page"');
      expect(tag).toContain('w:vertAnchor="page"');
    }
    await open.setInputFiles(path);
    await expect(page.getByRole('textbox', { name: '문서 제목' })).toHaveValue(title, { timeout: 20000 });
  }
  await page.getByRole('button', { name: '보기', exact: true }).click();
  await page.getByRole('button', { name: '인쇄 미리보기', exact: true }).click();
  const preview = page.locator('.print-layout.preview');
  await expect(preview.locator('.print-page')).toHaveCount(4);
  await expect.poll(() => deviation(preview)).toBeLessThan(0.6);
});

test('paper form anchors need matching control geometry and no running body text', async ({ page }) => {
  await page.goto('/');
  expect(
    await page.evaluate(async () => {
      const { hwpPaperFormAnchor } = await import('/src/hwp/table-position.ts');
      const p = {
        textWrap: 'InFrontOfText',
        horzRelTo: 'Paper',
        vertRelTo: 'Paper',
        horzAlign: 'Left',
        vertAlign: 'Top',
        horzOffset: 7500,
        vertOffset: 9000,
        tableHeight: 7500,
        tableWidth: 45000,
      };
      const position = { type: 'table', page: 0, x: 100, y: 120, w: 600, h: 100, stableIndex: [0, 0, 1] };
      const probe = (props = {}, runs: object[] = [], controls = [position]) =>
        !!hwpPaperFormAnchor(
          {
            getPageInfo: () =>
              JSON.stringify({
                bodyLeft: 50,
                bodyRight: 750,
                marginTop: 65,
                marginHeader: 0,
                footerArea: { y: 1050 },
              }),
            getPageControlLayout: () => JSON.stringify({ controls }),
            getPageTextLayout: () => JSON.stringify({ runs }),
          } as any,
          { ...p, ...props },
          position,
        );
      return [
        probe(),
        probe({ horzOffset: 7520 }),
        probe({}, [{ text: 'Body' }]),
        probe({}, [], [position, position]),
        probe({ tableHeight: 76000 }),
        probe({ treatAsChar: true }),
        probe({ textWrap: 'Square' }),
      ];
    }),
  ).toEqual([true, false, false, false, false, false, false]);
});
