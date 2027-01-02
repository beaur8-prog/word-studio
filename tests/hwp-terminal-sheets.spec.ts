import { expect, test } from '@playwright/test';

test('a page cut inferred across a terminal blank is distinct from an explicit Word break after two saves', async ({
  page,
}) => {
  await page.goto('/');
  const result = await page.evaluate(async () => {
    const { captureFlowLines, terminalGuide } = await import('/src/hwp-flow-line.ts');
    const { hwpWrapFingerprint } = await import('/src/hwp-text-advances.ts');
    const { parseDocumentHtml } = await import('/src/extensions.ts');
    const { exportDocx, importFile } = await import('/src/document-io.ts');
    const root = document.createElement('div');
    const block = (idx: number, y: number, text: string, hard = 0) => {
      const p = document.createElement('p');
      p.textContent = text;
      p.dataset.hwpFlowLine = JSON.stringify([
        42520,
        65762,
        2,
        0,
        idx,
        text.length,
        hard,
        [hwpWrapFingerprint(text), [], [[0, y, 1000, 1000, 850, 600, 0, 42520, 393216]]],
        [0, 0, 0, 0, 0, 0, 160],
      ]);
      return p;
    };
    const last = block(3, 64760, ''),
      after = block(4, 0, 'After');
    const guide = terminalGuide(last, after);
    const invalid = [
      terminalGuide(last, block(4, 0, 'After', 1)),
      terminalGuide(last, block(8, 0, 'After')),
      terminalGuide(block(3, 62100, ''), after),
      terminalGuide(block(3, 64760, 'Changed'), after),
    ];
    const split = document.createElement('div');
    split.dataset.pageBreak = 'true';
    split.dataset.hwpMeasuredCut = guide;
    root.append(last, split, after);
    const doc = {
      format: 'word-studio',
      version: 1,
      title: 'test',
      comments: [],
      updatedAt: new Date().toISOString(),
      page: { size: 'A4', orientation: 'portrait', margin: 20, header: '', footer: '', pageNumbers: false },
    };
    const collect = () => {
      const keys: string[] = [];
      captureFlowLines(root, keys);
      return keys;
    };
    const observations = [collect()];
    for (let i = 0; i < 2; i++) {
      const file = await exportDocx({ ...doc, content: parseDocumentHtml(root.innerHTML) });
      const read = await importFile(new File([file], 'again.docx'));
      root.innerHTML = read.html;
      observations.push(collect());
    }
    const marker = root.querySelector('[data-page-break]') as HTMLElement;
    const text = marker.nextElementSibling!;
    text.textContent = 'Retyped';
    observations.push(collect());
    text.textContent = 'After';
    delete marker.dataset.hwpMeasuredCut;
    observations.push(collect());
    return { valid: !!guide, invalid: invalid.some(Boolean), observations, hash: hwpWrapFingerprint('After') };
  });
  expect(result.valid).toBe(true);
  expect(result.invalid).toBe(false);
  expect(result.observations).toEqual([[result.hash], [result.hash], [result.hash], [], []]);
});

test('only a lone spilled spacer and a matching automatic guide can release a redundant sheet', async ({
  page,
}) => {
  await page.goto('/');
  const result = await page.evaluate(async () => {
    const { default: init, HwpDocument } = await import('/node_modules/@rhwp/core/rhwp.js');
    await init({ module_or_path: new URL('/node_modules/@rhwp/core/rhwp_bg.wasm', location.origin) });
    const { hwpWrapFingerprint } = await import('/src/hwp-text-advances.ts');
    const { reclaimTerminalSheets } = await import('/src/hwp/export-terminal-sheets.ts');
    const { unzipSync, zipSync, strFromU8, strToU8 } = await import('/node_modules/.vite/deps/fflate.js');
    const make = (n: number, label = '', space = '') => {
      const doc = HwpDocument.createEmpty();
      doc.createBlankDocument();
      const p = (s: string) => '<p style="font-size:10pt;line-height:20px;margin:0">' + s + '</p>';
      doc.pasteHtml(0, 0, 0, Array.from({ length: n }, (_, i) => p('L' + i)).join('') + p(label) + p('After'));
      for (let i = 0; i < n + 2; i++)
        doc.applyParaFormat(
          0,
          i,
          JSON.stringify({ lineSpacingType: 'Fixed', lineSpacing: 3000, pageBreakBefore: i === n + 1 }),
        );
      const bytes = doc.exportHwpx();
      doc.free();
      if (!space) return new HwpDocument(bytes);
      const files = unzipSync(bytes);
      const path = 'Contents/section0.xml';
      files[path] = strToU8(strFromU8(files[path]).replace('After', 'Af<hp:' + space + '/>ter'));
      return new HwpDocument(zipSync(files));
    };
    const lead = make(66);
    const limit = JSON.parse(lead.getPageTextLayout(0)).runs.filter((r: any) => r.paraIdx < 10000).length;
    lead.free();
    return ['guide', 'explicit', 'changed', 'duplicate', 'ink', 'no-extra', 'fwSpace', 'nbSpace', 'edited'].map((mode) => {
      const space = mode === 'edited' ? 'fwSpace' : mode.endsWith('Space') ? mode : '';
      const after = mode === 'fwSpace' ? 'Af\u2005ter' : mode === 'nbSpace' ? 'Af ter' : 'After';
      const key = hwpWrapFingerprint(after);
      const doc = make(limit, mode === 'ink' ? 'content' : '', space);
      const proof = [
        42520,
        65762,
        2,
        0,
        limit + 1,
        after.length,
        1,
        [key, [], [[0, 0, 1000, 1000, 850, 600, 0, 42520, 393216]]],
        [0, 0, 0, 0, 0, 0, 160],
      ];
      const flowLines = mode === 'duplicate' ? [proof, proof] : [proof];
      const out = reclaimTerminalSheets(
        HwpDocument,
        doc,
        {
          pages: mode === 'no-extra' ? 3 : 2,
          flowLines,
          measuredCuts: mode === 'explicit' ? [] : mode === 'changed' ? [hwpWrapFingerprint('Other')] : [key],
        },
        'hwpx',
      );
      const saved = new HwpDocument(out.exportHwpx());
      try {
        return [
          doc.pageCount(),
          saved.pageCount(),
          doc.getParagraphCount(0) === saved.getParagraphCount(0),
          saved.getTextRange(0, limit + 1, 0, space ? 6 : 5) === doc.getTextRange(0, limit + 1, 0, space ? 6 : 5),
          !space || strFromU8(unzipSync(saved.exportHwpx())['Contents/section0.xml']).includes('<hp:' + space),
        ];
      } finally {
        saved.free();
        if (out !== doc) out.free();
        doc.free();
      }
    });
  });
  expect(result).toEqual([
    [3, 2, true, true, true],
    ...Array(5).fill([3, 3, true, true, true]),
    [3, 2, true, true, true],
    [3, 2, true, true, true],
    [3, 3, true, true, true],
  ]);
});
