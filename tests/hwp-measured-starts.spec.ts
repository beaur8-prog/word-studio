import { expect, test } from '@playwright/test';
import { packFlowGrid, type FlowGrid } from '../src/hwp-flow-grid';
import { measuredRowStarts } from '../src/hwp-flow-starts';
import { parseHwpTableContinuation } from '../src/hwp-table-continuation';

function source(): FlowGrid {
  const grid: FlowGrid = [
    45128,
    69788,
    ['811c9dc59e3779b9', [], [[0, 0, 1000, 1000, 830, 450, 0, 0, 393216]]],
    [[5, 2, 45000, 25000, 120, 120, 120, 120, 140, 140, 140, 140, 0, 0]],
    [],
    [[['0123456789abcdef', [], [[0, 0, 1000, 1000, 850, 100, 0, 22000, 393216]]], 0, 0]],
    [],
  ];
  for (let row = 0; row < 5; row++) {
    for (let col = 0; col < 2; col++) {
      grid[4].push([row, col, 1, 1, 22500, 5000, 140, 140, 140, 140, 1]);
      grid[6].push([row, col, row < 3 ? 0 : 1, row === 0 || row >= 3 ? 1 : 0]);
    }
  }
  return grid;
}

const proof = JSON.stringify({
  row: 2,
  rows: 5,
  bodyWidth: 601.7,
  bodyHeight: 930.5,
  tableTop: 0,
  cells: ['a'.repeat(16), 'b'.repeat(16)],
});

test('an untouched repeated grid needs agreement across both adjoining rows and the page body', () => {
  const continuation = parseHwpTableContinuation(proof);
  const read = (grid: FlowGrid, width = 602, height = 931, heads = 1) =>
    measuredRowStarts(packFlowGrid(grid), continuation, 5, heads, width, height)?.get(3);
  expect(read(source())).toBe(1);
  expect(read(source(), 595)).toBeUndefined();
  expect(read(source(), 602, 936)).toBeUndefined();
  expect(read(source(), 602, 931, 0)).toBeUndefined();
  const partial = source();
  partial[6].splice(4, 1);
  expect(read(partial)).toBeUndefined();
  const crossing = source();
  crossing[6][5][3] = 1;
  expect(read(crossing)).toBeUndefined();
  const staggered = source();
  staggered[6][7][2] = 0;
  expect(read(staggered)).toBeUndefined();
  const changed = source();
  changed[0] -= 300;
  expect(read(changed)).toBeUndefined();
  const heading = source();
  heading[6][1][3] = 0;
  expect(read(heading)).toBeUndefined();
});

test('editor and print keep a witnessed cut at a real row, then reflow on edit and restore on undo', async ({
  page,
}) => {
  await page.goto('/');
  const root = page.getByRole('textbox', { name: '문서 편집 영역', exact: true });
  const result = await root.evaluate(
    async (el, { raw, proof }) => {
      const { createPrintLayout } = await import('/src/print-layout.ts');
      const { defaultPage } = await import('/src/types.ts');
      const { editor } = el as HTMLElement & { editor: import('@tiptap/core').Editor };
      const table = document.createElement('table');
      table.dataset.hwpTableContinuation = proof;
      table.dataset.hwpFlowGrid = raw;
      for (let i = 0; i < 5; i++) {
        const row = table.insertRow();
        for (const side of ['L', 'R']) {
          const cell = document.createElement(i ? 'td' : 'th');
          cell.innerHTML = '<p>' + side + i + '</p>';
          row.append(cell);
        }
      }
      editor.chain().setContent(table.outerHTML).setMeta('addToHistory', false).run();
      const print = async (margin: number) => {
        const out = await createPrintLayout(editor.getHTML(), { ...defaultPage, margin });
        try {
          return Array.from(out.element.querySelectorAll('.print-content'), (part) =>
            Array.from(part.querySelectorAll('tr'), (r) => r.querySelector('th,td')?.textContent),
          );
        } finally {
          out.dispose();
        }
      };
      return { natural: await print(20), recovered: await print(25.4) };
    },
    { raw: packFlowGrid(source())!, proof },
  );
  expect(result).toEqual({
    natural: [['L0', 'L1', 'L2', 'L3', 'L4']],
    recovered: [
      ['L0', 'L1', 'L2'],
      ['L0', 'L3', 'L4'],
    ],
  });
  const pages = page.locator('.document-stack');
  await expect(pages).toHaveAttribute('data-pages', '2');
  const gap = root.locator('tr.pagination-row-gap + tr');
  await expect(gap).toHaveCount(1);
  await expect(gap.locator('td').first()).toHaveText('L3');
  await root.evaluate((el) => {
    const { editor } = el as HTMLElement & { editor: import('@tiptap/core').Editor };
    const cell = el.querySelector('td p')!;
    editor.commands.insertContentAt(editor.view.posAtDOM(cell, 0), 'edited-');
  });
  await expect(pages).toHaveAttribute('data-pages', '1');
  await expect(gap).toHaveCount(0);
  await root.evaluate((el) =>
    (el as HTMLElement & { editor: import('@tiptap/core').Editor }).editor.commands.undo(),
  );
  await expect(gap.locator('td').first()).toHaveText('L3');
  await expect(pages).toHaveAttribute('data-pages', '2');
});
