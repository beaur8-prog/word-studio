import { expect, test } from '@playwright/test';
import { readFile } from 'node:fs/promises';
import { createRequire } from 'node:module';
import { dirname, join } from 'node:path';
import { pathToFileURL } from 'node:url';

for (const format of ['hwpx', 'hwp'] as const) {
  test(format + ': a spanning cell uses one live column grid on all its printed fragments', async ({ page }) => {
    await page.goto('/');
    const bytes = await page.evaluate(async (format) => {
      const { HwpReaderSession } = await import('/src/hwp/reader.ts');
      const { defaultPage } = await import('/src/types.ts');
      const reader = new HwpReaderSession();
      try {
        const cell = (text: string, w: number[], rows = 1) =>
          '<td colwidth="' +
          w.join(',') +
          '" colspan="' +
          w.length +
          '" rowspan="' +
          rows +
          '" style="width:' +
          w.reduce((x, y) => x + y) +
          'px"><p>' +
          text +
          '</p></td>';
        const row = (s: string) => '<tr>' + s + '</tr>';
        const long = Array.from({ length: 48 }, (_, i) => 'Line' + i).join('</p><p>');
        const html =
          '<p>Before</p><table>' +
          row(cell('First', [80, 60]) + cell('Two', [18, 22])) +
          row(cell('Next', [80]) + cell('Body', [60]) + cell('End', [18, 22], 2)) +
          row(cell('Row', [80]) + cell('Last', [60])) +
          row(cell(long, [80, 60, 18, 22])) +
          row(cell('Footer', [80]) + cell('Stop', [60, 18, 22])) +
          '</table><p>After</p>';
        const saved = await reader.export(
          html,
          { ...defaultPage, size: 'Custom', width: 110, height: 160, margin: 15 },
          format,
        );
        return [...saved.bytes];
      } finally {
        reader.close();
      }
    }, format);
    const path = dirname(createRequire(import.meta.url).resolve('@rhwp/core'));
    const { default: init, HwpDocument } = await import(pathToFileURL(join(path, 'rhwp.js')).href);
    await init({ module_or_path: await readFile(join(path, 'rhwp_bg.wasm')) });
    const d = new HwpDocument(Uint8Array.from(bytes));
    try {
      const owner = JSON.parse(d.getControls()).find((c) => !c.list && c.ctrlId === 'tbl');
      const cells = JSON.parse(d.getTableCellBboxes(0, owner.para, owner.controlIndex));
      expect(cells.filter((c) => c.row === 3).length).toBeGreaterThan(1);
      const cols = [80, 60, 18, 22];
      for (const cell of cells)
        expect(cell.w).toBeCloseTo(
          cols.slice(cell.col, cell.col + cell.colSpan).reduce((a, b) => a + b),
          0,
        );
      const visible = Array.from({ length: d.pageCount() }, (_, i) =>
        JSON.parse(d.getPageTextLayout(i))
          .runs.map((r) => r.text)
          .join(''),
      )
        .join('')
        .replace(/\s/g, '');
      expect(visible.match(/Line\d+/g)).toEqual(Array.from({ length: 48 }, (_, i) => 'Line' + i));
      expect(visible).toContain('FooterStopAfter');
    } finally {
      d.free();
    }
  });
}
