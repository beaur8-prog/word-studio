import { expect, test } from '@playwright/test';
import { parseHwpInsets, projectedHwpInsets, retainedHwpInsets } from '../src/hwp-cell-insets';

const insets = '1 225:30 - 150:15 375:60';

test('cell allowances use bounded native units and expire per side on a one-twip edit', () => {
  expect(
    projectedHwpInsets({ paddingTop: 225, paddingRight: 150, paddingBottom: 150, paddingLeft: 375 }, [2, 2, 1, 4]),
  ).toBe(insets);
  expect(retainedHwpInsets(insets, { paddingTop: '1.5pt', paddingBottom: '1.067px', paddingLeft: '4px' })).toBe(
    '1 225:30 - - 375:60',
  );
  for (const raw of [
    '0 225:30 - - -',
    '1 - - - -',
    '1 500:20 - - -',
    '1 225:45 - - -',
    '1 225:46 - - -',
    '1 225:30 - -',
    '1 225:30 - 0:0 -',
    '1 225:30 - - <w:t>',
    '1 99999:9999 - - -',
  ])
    expect(parseHwpInsets(raw)).toBeUndefined();
});

test('DOCX keeps native margins across two saves and respects an external Word cell edit', async ({ page }) => {
  await page.goto('/');
  const result = await page.evaluate(async (data) => {
    const { default: JSZip } = await import('/node_modules/.vite/deps/jszip.js');
    const { parseDocumentHtml } = await import('/src/extensions.ts');
    const { exportDocx, importFile } = await import('/src/document-io.ts');
    const { defaultPage } = await import('/src/types.ts');
    const { restoreHwpInsets } = await import('/src/hwp-cell-insets.ts');
    const input = {
      format: 'word-studio',
      version: 1,
      title: '표 여백',
      comments: [],
      updatedAt: new Date().toISOString(),
      page: defaultPage,
      content: parseDocumentHtml(
        '<table><tr><td data-hwp-cell-insets="' +
          data +
          '" style="padding:2px 2px 1px 4px"><p>Alpha</p></td></tr></table>',
      ),
    };
    const reopen = async (blob: Blob) => {
      const doc = await importFile(new File([blob], 'copy.docx'));
      return doc.html ? parseDocumentHtml(doc.html) : doc.document.content;
    };
    const first = await exportDocx(input);
    const second = await exportDocx({ ...input, content: await reopen(first) });
    const zip = await JSZip.loadAsync(await second.arrayBuffer());
    const part = 'word/document.xml';
    const xml = await zip.file(part).async('string');
    const doc = new DOMParser().parseFromString(xml, 'application/xml');
    const tc = doc.getElementsByTagName('w:tc')[0];
    const top = tc.getElementsByTagName('w:tcMar')[0].getElementsByTagName('w:top')[0];
    const old = top.getAttribute('w:w');
    top.setAttributeNS(top.namespaceURI, 'w:w', '31');
    zip.file(part, new XMLSerializer().serializeToString(doc));
    const changed = await reopen(await zip.generateAsync({ type: 'blob' }));
    const attrs = changed.content[0].content[0].content[0].attrs;
    const td = document.createElement('td');
    for (const side of ['paddingTop', 'paddingBottom', 'paddingLeft'] as const) td.style[side] = attrs[side];
    td.setAttribute('data-hwp-cell-insets', attrs.hwpCellInsets);
    restoreHwpInsets(td);
    return {
      old,
      saved: tc.getAttribute('wci:insets'),
      ignore: tc.getAttribute('mc:Ignorable'),
      edited: attrs.hwpCellInsets,
      top: parseFloat(td.style.paddingTop),
      bottom: td.style.paddingBottom,
      left: td.style.paddingLeft,
      cleared: !td.hasAttribute('data-hwp-cell-insets'),
    };
  }, insets);
  expect(result.old).toBe('30');
  expect(result.saved).toBe(insets);
  expect(result.ignore?.split(' ')).toContain('wci');
  expect(result.edited).toBe('1 - - 150:15 375:60');
  expect(result.top).toBeCloseTo(31 / 15, 2);
  expect(result).toMatchObject({ bottom: '2px', left: '5px', cleared: true });
});

test('same-page line recovery preserves soft breaks and ignores stale measurements in either writer', async ({
  page,
}) => {
  await page.goto('/');
  const result = await page.evaluate(async () => {
    const { default: init, HwpDocument } = await import('/node_modules/@rhwp/core/rhwp.js');
    await init({ module_or_path: new URL('/node_modules/@rhwp/core/rhwp_bg.wasm', location.origin) });
    const { strFromU8, strToU8, zipSync, unzipSync } = await import('/node_modules/.vite/deps/fflate.js');
    const { readFlowLines, restoreFlowLines } = await import('/src/hwp/native-flow-lines.ts');
    const { captureFlowLines } = await import('/src/hwp-flow-line.ts');
    const seed = HwpDocument.createEmpty();
    seed.createBlankDocument();
    const fixture = unzipSync(seed.exportHwpx());
    seed.free();
    const key = 'Contents/section0.xml',
      section = strFromU8(fixture[key]);
    const line = (start: number, y: number) =>
      '<hp:lineseg textpos="' +
      start +
      '" vertpos="' +
      y +
      '" vertsize="1000" textheight="1000" baseline="850" spacing="600" horzpos="0" horzsize="42520" flags="393216"/>';
    const make = (text: string, wrap = false) => {
      const p =
        '<hp:p id="7" paraPrIDRef="0" styleIDRef="0" pageBreak="0" columnBreak="0" merged="0"><hp:run charPrIDRef="0"><hp:t>' +
        text +
        '</hp:t></hp:run><hp:linesegarray>' +
        line(0, 1600) +
        (wrap ? line(6, 3200) : '') +
        '</hp:linesegarray></hp:p>';
      return new HwpDocument(zipSync({ ...fixture, [key]: strToU8(section.replace('</hs:sec>', p + '</hs:sec>')) }));
    };
    const original = make('Alpha Beta', true);
    const element = document.createElement('div');
    element.innerHTML = '<p' + readFlowLines(original)(0, 1) + '>Alpha Beta</p>';
    const samples = captureFlowLines(element);
    original.free();
    const records = [];
    for (const value of ['Alpha Beta', 'Alpha Zeta', 'Alpha<hp:lineBreak/>Beta']) {
      const live = make(value);
      try {
        for (const format of ['hwp', 'hwpx'] as const) {
          const next = restoreFlowLines(HwpDocument, live, samples, format);
          const saved = new HwpDocument(format === 'hwp' ? next.exportHwp() : next.exportHwpx());
          try {
            const runs = JSON.parse(saved.getPageTextLayout(0)).runs.filter((r: any) => r.paraIdx === 1);
            records.push({
              changed: next !== live,
              count: saved.pageCount(),
              text: saved.getTextRange(0, 1, 0, 0xffffffff),
              lines: new Set(runs.map((r: any) => r.y)).size,
            });
          } finally {
            saved.free();
            if (next !== live) next.free();
          }
        }
      } finally {
        live.free();
      }
    }
    return records;
  });
  for (const row of result.slice(0, 2)) expect(row).toEqual({ changed: true, count: 1, text: 'Alpha Beta', lines: 2 });
  for (const row of result.slice(2, 4)) expect(row).toMatchObject({ changed: false, text: 'Alpha Zeta', count: 1 });
  for (const row of result.slice(4)) expect(row.changed).toBe(false);
});

test('a justified HWP paragraph uses bounded word spaces only on verified lines, then reflows after editing', async ({
  page,
}) => {
  await page.goto('/');
  const out = await page.evaluate(async () => {
    const { printFlowSpacing, editorFlowSpacing } = await import('/src/hwp-flow-spacing.ts');
    const { hwpWrapFingerprint } = await import('/src/hwp-text-advances.ts');
    const { paragraphLineOffsets } = await import('/src/paragraph-fragments.ts');
    const host = document.createElement('div');
    host.className = 'tiptap';
    host.style.cssText = 'position:fixed;top:0;left:0;padding:0;';
    const p = document.createElement('p');
    p.style.cssText = 'text-align:justify;font:16px/21px monospace;white-space:pre-wrap;';
    const first = 'red dog one fox two six five four';
    const second = 'a blue house has six tall doors';
    const text = first + ' ' + second + ' outside';
    const starts = [first.length + 1, first.length + second.length + 2];
    const draw = document.createElement('canvas').getContext('2d')!;
    draw.font = '16px monospace';
    const w = draw.measureText(first).width - 5;
    p.style.width = w + 'px';
    p.innerHTML = '<span>' + text.slice(0, 8) + '</span><span>' + text.slice(8) + '</span>';
    p.dataset.hwpFlowLine = JSON.stringify([
      46800,
      64800,
      2,
      0,
      0,
      text.length,
      0,
      [
        hwpWrapFingerprint(text),
        [],
        [0, ...starts].map((start, i) => [start, i * 1581, 1200, 1200, 1020, 381, 0, Math.round(w * 75), 393216]),
      ],
      [0, 0, 0, 0, 600, 0, 132],
    ]);
    host.append(p);
    document.body.append(host);
    try {
      const before = paragraphLineOffsets(p);
      const editor = editorFlowSpacing();
      const html = p.innerHTML;
      const fit = editor({}, p);
      const clean = html === p.innerHTML;
      const print = printFlowSpacing(host)!;
      print(host);
      print(host);
      const after = paragraphLineOffsets(p);
      const spaceRuns = p.querySelectorAll('[data-hwp-flow-space-run]').length;
      const intact = p.textContent === text && !p.querySelector('br');
      const stale = p.cloneNode(false) as HTMLParagraphElement;
      stale.removeAttribute('data-hwp-flow-spacing');
      stale.textContent = 'tan' + text.slice(3);
      host.append(stale);
      print(host);
      return {
        before,
        after,
        starts,
        clean,
        spaceRuns,
        intact,
        runs: fit?.runs,
        edited: editor({}, stale) || stale.dataset.hwpFlowSpacing || null,
      };
    } finally {
      host.remove();
    }
  });
  expect(out.before).not.toEqual(out.starts);
  expect(out.after).toEqual(out.starts);
  expect(out.runs).toHaveLength(1);
  expect(out.spaceRuns).toBe(2);
  expect(out.clean && out.intact).toBe(true);
  expect(out.edited).toBeNull();
});
test('an explicit page break before an inline table preserves the same margins as an unbroken table', async ({
  page,
}) => {
  await page.goto('/');
  const result = await page.evaluate(async () => {
    const { default: init, HwpDocument } = await import('/node_modules/@rhwp/core/rhwp.js');
    await init({ module_or_path: new URL('/node_modules/@rhwp/core/rhwp_bg.wasm', location.origin) });
    const { serializeHwp } = await import('/src/hwp/conversion');
    const { defaultPage } = await import('/src/types');
    const grid =
      '<table data-hwp-inline-table-top="150" data-hwp-inline-table-bottom="150" ' +
      'style="width:360px;margin-left:3px;margin-bottom:8px"><tr><td style="width:360px">표 제목</td></tr></table>';
    const html = '<p>본문</p>' + grid + '<p>두 번째</p><div data-page-break="true"></div>' + grid;
    return ['hwpx', 'hwp'].map((fmt) => {
      const { bytes } = serializeHwp(HwpDocument, html, defaultPage, fmt);
      const doc = new HwpDocument(bytes);
      try {
        return {
          pages: doc.pageCount(),
          margins: JSON.parse(doc.getControls())
            .filter((c) => c.ctrlId === 'tbl')
            .map((c) => {
              const p = JSON.parse(doc.getTableProperties(0, c.para, c.controlIndex));
              return [p.outerLeft, p.outerRight];
            }),
        };
      } finally {
        doc.free();
      }
    });
  });
  for (const state of result)
    expect(state).toEqual({
      pages: 2,
      margins: [
        [225, 0],
        [225, 0],
      ],
    });
});
test('only full-width image stacks in a nested illustrated sheet recover their baseline', async ({ page }) => {
  await page.goto('/');
  const result = await page.evaluate(async () => {
    const { alignIllustratedSheet } = await import('/src/hwp/illustrated-tables.ts');
    const sample = document.createElement('table');
    sample.dataset.tableAnchor = JSON.stringify({
      x: 0,
      y: 0,
      bottom: 0,
      reference: 'paragraph',
      horizontal: 'margin',
    });
    sample.innerHTML =
      '<tr><td><p>heading</p></td></tr>' +
      '<tr><td><table><tr><td colwidth="510" style="padding:1px 5px">' +
      '<p>caption<img width="500"><img width="500"></p><p><img width="60"></p>' +
      '</td></tr></table></td></tr><tr><td><p>next</p></td></tr>';
    function inspect(change?: (copy: HTMLTableElement) => void) {
      const copy = sample.cloneNode(true) as HTMLTableElement;
      change?.(copy);
      const before = copy.textContent;
      alignIllustratedSheet(copy);
      return [
        copy.textContent === before,
        copy.querySelectorAll('img').length,
        ...[...copy.querySelectorAll('p')].map((p) => p.dataset.wordTextAlignment || '-'),
      ];
    }
    return [
      inspect(),
      inspect((t) => (t.querySelector('img')!.width = 480)),
      inspect((t) => (t.querySelector('img')!.dataset.imageFloating = '{}')),
      inspect((t) => delete t.dataset.tableAnchor),
      inspect((t) => t.querySelector('tr')!.insertCell()),
    ];
  });
  const unchanged = [true, 3, '-', '-', '-', '-'];
  expect(result).toEqual([[true, 3, '-', 'top', '-', '-'], unchanged, unchanged, unchanged, unchanged]);
});

test('a measured discretionary hyphen never becomes text or a saved break', async ({ page }) => {
  await page.goto('/');
  const result = await page.evaluate(async () => {
    const { editorFlowSpacing, printFlowSpacing } = await import('/src/hwp-flow-spacing.ts');
    const { hwpWrapFingerprint } = await import('/src/hwp-text-advances.ts');
    const { paragraphLineOffsets } = await import('/src/paragraph-fragments.ts');
    const { justifiedLine, measureSpaces } = await import('/src/word-justification.ts');
    const host = document.createElement('div');
    host.className = 'tiptap';
    host.style.cssText = 'position:fixed;top:0;left:0;margin:0;padding:0;';
    const p = document.createElement('p');
    p.style.cssText = 'text-align:justify;font:16px/21px monospace;';
    const text = 'One possible explanation for the difference between the two lines involves a discretionary division.';
    p.textContent = text;
    host.append(p);
    document.body.append(host);
    try {
      const profile = measureSpaces(getComputedStyle(p), text, true)!;
      const width = Math.round(profile.measure(0, 19) + profile.hyphen! + 2);
      p.style.width = width + 'px';
      const starts: number[] = [],
        expected: number[] = [];
      let from = 0;
      while (from < text.length) {
        const line = justifiedLine(text, from, width, profile, profile.measure, false)!;
        if (line.next <= from) throw Error('stalled test');
        from = line.next;
        if (from < text.length) starts.push(from);
        if (line.hyphen) expected.push(from);
      }
      const proof = (offsets: number[]) =>
        JSON.stringify([
          46800,
          64800,
          2,
          0,
          0,
          text.length,
          0,
          [
            hwpWrapFingerprint(text),
            [],
            [0, ...offsets].map((start, i) => [start, i * 1575, 1200, 1200, 1020, 375, 0, width * 75, 393216]),
          ],
          [0, 0, 0, 0, 600, 0, 132],
        ]);
      p.dataset.hwpFlowLine = proof(starts);
      const live = p.outerHTML;
      const editor = editorFlowSpacing();
      const fit = editor({}, p);
      const clean = p.outerHTML === live;
      const edited = p.cloneNode(true) as HTMLElement;
      edited.textContent = text.replace('One', 'New');
      const stale = p.cloneNode(true) as HTMLElement;
      stale.dataset.hwpFlowLine = proof(starts.map((offset) => (offset === expected[0] ? offset + 1 : offset)));
      host.append(edited, stale);
      const print = printFlowSpacing(host)!;
      print(host);
      print(host);
      return {
        expected,
        starts,
        actual: paragraphLineOffsets(p),
        clean,
        preview: fit?.hyphens,
        visible: p.querySelectorAll('[data-hwp-flow-hyphen]').length,
        intact: p.textContent === text && !p.querySelector('br') && !p.lang,
        rejected: [edited, stale].every((q) => !q.dataset.hwpFlowSpacing && !q.querySelector('[data-hwp-flow-hyphen]')),
      };
    } finally {
      host.remove();
    }
  });
  expect(result.expected.length).toBeGreaterThan(0);
  expect(result.actual).toEqual(result.starts);
  expect(result.visible).toBe(result.expected.length);
  expect(result.preview).toEqual(result.expected);
  expect(result.clean && result.intact && result.rejected).toBe(true);
});

test('deferred border fitting spends a stroke once and never restores over an edited side', async ({ page }) => {
  await page.goto('/');
  const value = await page.evaluate(async () => {
    const { measuredFit } = await import('/src/hwp/measured-flow.ts');
    const { restoreHwpInsets } = await import('/src/hwp-cell-insets.ts');
    const grid = document.createElement('table');
    grid.innerHTML =
      '<tr><td style="padding:2.4px 3px 0.8px 4px" data-hwp-cell-insets="1 - - - 375:60">row</td></tr>'.repeat(5);
    measuredFit(grid, { reserveBorders: true });
    measuredFit(grid, { reserveBorders: true });
    const cell = grid.rows[2].cells[0];
    const proof = cell.dataset.hwpCellInsets;
    const before = cell.style.padding;
    cell.style.paddingBottom = '1px';
    restoreHwpInsets(cell);
    return { before, proof, after: cell.style.padding, consumed: !cell.dataset.hwpCellInsets };
  });
  expect(value).toEqual({
    before: '1.4px 3px 0px 4px',
    proof: '1 180:21 - 60:0 375:60',
    after: '2.4px 3px 1px 5px',
    consumed: true,
  });
});
