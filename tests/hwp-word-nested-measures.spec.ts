import { expect, test } from '@playwright/test';

test('a nested grid measure is bounded and exclusive to its cell', async ({ page }) => {
  await page.goto('/');
  const checked = await page.evaluate(async () => {
    const { parseHwpSourceWrap } = await import('/src/hwp-text-advances.ts');
    const measure = { outer: 128, text: 120.25 };
    const valid = { fingerprint: '0123456789abcdef', ends: [10, 20], nestedMeasure: measure };
    return [{}, { fixedCell: measure }, { cellWidth: measure }, { ends: [10] },
      { nestedMeasure: { ...measure, outer: 128.5 } }, { nestedMeasure: { ...measure, text: 130 } },
      { nestedMeasure: { ...measure, text: '120' } }, { nestedMeasure: null },
    ].map(extra => !!parseHwpSourceWrap(JSON.stringify({ ...valid, ...extra })));
  });
  expect(checked).toEqual([true, false, false, false, false, false, false, false]);
});

for (const [fixture, counts, pages] of [
  ['standard-lease.hwp', [92, 72], 6],
  ['deposit-guarantee-consent.hwp', [34, 34], 2],
  ['public/01-employment-contract.hwp', [20, 9], 7],
] as const) {
  test(`Windows preserves independently measured cell lines in ${fixture} through DOCX`, async ({ page }) => {
    test.setTimeout(120000);
    await page.goto('/');
    const proof = await page.evaluate(async pathName => {
      const { useWindowsHwpMetrics } = await import('/src/hwp/layout-platform.ts');
      const ctx = document.createElement('canvas').getContext('2d')!;
      ctx.font = '10pt 돋움체';
      if (!useWindowsHwpMetrics() || ctx.measureText('가').width !== 14 || ctx.measureText(' ').width !== 7) return;
      const { measure } = await import('/scripts/hwp-layout-probe.js');
      const { default: init, HwpDocument } = await import('/vendor/rhwp-core/rhwp.js');
      const { paragraphLineOffsets } = await import('/src/paragraph-fragments.ts');
      const { normalizeHwpWrapText: normalize } = await import('/src/hwp-text-advances.ts');
      const response = await fetch('/tests/fixtures/hwp/' + pathName);
      if (!response.ok) throw Error('Missing public fixture ' + pathName);
      const file = new File([await response.blob()], pathName.split('/').at(-1)!);
      await init();
      const doc = new HwpDocument(new Uint8Array(await file.arrayBuffer()));
      type Cell = { controlIndex: number; cellIndex: number; cellParaIndex: number };
      type Sample = { depth: number; offsets: number[] };
      const source = new Map<string, Sample | null>();
      // Read stored line positions directly from the HWP. Neither the
      // converted wrap attributes nor their estimates are the reference.
      const visit = (s: number, p: number, parents: Cell[], controlIndex: number) => {
        const cell = { controlIndex, cellIndex: 0, cellParaIndex: 0 };
        const path = [...parents, cell], address = () => JSON.stringify(path);
        const count = JSON.parse(doc.getTableDimensionsByPath(s, p, address())).cellCount;
        for (cell.cellIndex = 0; cell.cellIndex < count; cell.cellIndex++) {
          cell.cellParaIndex = 0;
          const paragraphs = doc.getCellParagraphCountByPath(s, p, address());
          for (; cell.cellParaIndex < paragraphs; cell.cellParaIndex++) {
            const id = address(), m = JSON.parse(doc.getParagraphLineMetrics(s, p, id));
            if (path.length < 2) for (const table of m.tables ?? []) visit(s, p, path, table.index);
            if (!m.stored || m.controlCount) continue;
            const text = doc.getTextInCellByPath(s, p, id, 0, doc.getCellParagraphLengthByPath(s, p, id));
            const key = text.trim();
            if (key.length <= 3) continue;
            const offsets = m.lines.slice(1).map(({ textStart }: { textStart: number }) => normalize(text.slice(0, textStart)).length);
            source.set(key, source.has(key) ? null : { depth: path.length, offsets });
          }
        }
      };
      try {
        for (let s = 0; s < doc.getSectionCount(); s++) for (let p = 0; p < doc.getParagraphCount(s); p++) {
          const m = JSON.parse(doc.getParagraphLineMetrics(s, p, '[]'));
          for (const table of m.tables ?? []) visit(s, p, [], table.index);
        }
      } finally { doc.free(); }
      // The proof layout left mounted by the harness is the reopened DOCX.
      const result = await measure(file, { proofPdf: true });
      const printed = new Map<string, HTMLElement | null>();
      for (const p of document.querySelectorAll<HTMLElement>('.print-page .print-content p')) {
        const key = p.textContent!.trim();
        printed.set(key, printed.has(key) ? null : p);
      }
      const counts = [0, 0], differences: string[] = [];
      for (const [text, original] of source) {
        const p = printed.get(text);
        if (!original || !p) continue;
        const offsets = paragraphLineOffsets(p).map((i: number) => normalize(p.textContent!.slice(0, i)).length);
        counts[original.depth - 1]++;
        if (String(offsets) !== String(original.offsets)) differences.push(text.slice(0, 12));
      }
      return { counts, differences, pages: result.after.length, stable: JSON.stringify(result.before) === JSON.stringify(result.after) };
    }, fixture);
    test.skip(!proof, 'Requires the measured Windows DotumChe bitmap strikes.');
    expect(proof).toEqual({ counts, differences: [], pages, stable: true });
  });
}
