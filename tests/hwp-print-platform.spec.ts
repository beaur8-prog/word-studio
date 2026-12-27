import JSZip from 'jszip';
import { test, expect } from '@playwright/test';

test('only a Windows print clone may measure an intact continued cell with the DOCX paragraph face', async ({ page }) => {
  await page.goto('/');
  const values = await page.evaluate(async () => {
    const { createPrintLayout } = await import('/src/print-layout.ts');
    const { hwpWrapFingerprint } = await import('/src/hwp-text-advances.ts');
    const { defaultPage } = await import('/src/types.ts');
    const text = '한글과 영문 문단';
    const proof = { row: 1, rows: 3, bodyWidth: 600, bodyHeight: 700, tableTop: 0, cells: ['0'.repeat(16), '1'.repeat(16)] };
    const root = document.createElement('div');
    root.innerHTML = '<table><tr><th>제목</th><th>내용</th></tr><tr><td><p data-hwp-cell-line="1 Percent 16 22.4 16 22.4" ' +
      'style="line-height:22.4px;font-family:휴먼명조,Palatino Linotype"><span style="font-family:휴먼명조">' +
      text + '</span></p></td><td>2</td></tr><tr><td>3</td><td>4</td></tr></table>';
    const table = root.querySelector('table')!, p = root.querySelector('p')!;
    p.dataset.hwpSourceWrap = JSON.stringify({ fingerprint: hwpWrapFingerprint(text), ends: [3, 7] });
    const inspect = async (platform: string, mode: string) => {
      Object.defineProperty(window, 'wordDesktop', { value: platform === 'android' ? undefined : { platform }, configurable: true });
      Object.defineProperty(navigator, 'userAgent', { value: platform === 'android' ? 'Android 14' : 'Mozilla/5.0', configurable: true });
      if (mode === 'unrelated') delete table.dataset.hwpTableContinuation;
      else table.dataset.hwpTableContinuation = JSON.stringify(proof);
      p.firstElementChild!.textContent = mode === 'edited' ? text + ' 수정' : text;
      const nested = root.cloneNode(true) as HTMLDivElement;
      const holder = nested.querySelector('td')!;
      holder.innerHTML = '<table><tbody><tr><td>' + holder.innerHTML + '</td></tr></tbody></table>';
      const layout = await createPrintLayout(root.innerHTML + nested.innerHTML, defaultPage);
      try {
        const printed = layout.element.querySelector<HTMLParagraphElement>('td p[data-hwp-source-wrap]')!;
        const example = layout.element.querySelector<HTMLParagraphElement>('td td p[data-hwp-source-wrap]')!;
        if (example.style.fontFamily !== printed.style.fontFamily) throw new Error('Nested cell used a different paragraph face');
        return [printed.style.fontFamily.includes('Palatino'), p.style.fontFamily.includes('Palatino'),
          printed.textContent === p.textContent, printed.querySelector('span[style*="휴먼명조"]') !== null];
      } finally { layout.dispose(); }
    };
    return [await inspect('win32', ''), await inspect('win32', 'edited'), await inspect('win32', 'unrelated'),
      await inspect('darwin', ''), await inspect('linux', ''), await inspect('android', '')];
  });
  expect(values).toEqual([false, true, true, true, true, true].map(original => [original, true, true, true]));
});

test('the gap before a continued table needs a matching page frame and the measured preceding lines', async ({ page }) => {
  await page.goto('/');
  const values = await page.evaluate(async () => {
    const { applyHwpFlow } = await import('/src/hwp/import-flow.ts');
    return ['source', 'windows', 'changed', 'wide', 'prior', 'moved'].map(mode => {
      const t = document.createElement('template');
      t.innerHTML = '<p data-hwp-guide="0 500 20 550 3 50 600" style="line-height:30px">설문</p>' +
        '<table data-hwp-body-bottom="750" data-hwp-guide="0 596 145 600 0 50 600">' +
        '<tr><th>질문</th><th>답</th></tr><tr><td>내용</td><td>1</td></tr><tr><td>내용</td><td>2</td></tr></table>';
      const p = t.content.querySelector('p')!, table = t.content.querySelector('table')!;
      table.dataset.hwpTableContinuation = JSON.stringify({ row: 1, rows: 3, bodyHeight: 700,
        bodyWidth: mode === 'wide' ? 650 : 600, tableTop: mode === 'moved' ? 550 : 546, cells: ['0'.repeat(16), '1'.repeat(16)] });
      if (mode === 'prior') p.style.marginBottom = '4px';
      if (mode === 'changed') p.style.lineHeight = '28px';
      applyHwpFlow(t.content, mode === 'windows');
      return parseFloat(p.style.marginBottom) || 0;
    });
  });
  expect(values).toEqual([6, 6, 0, 0, 4, 0]);
});

test('a following blank paragraph keeps its own spacing after a paragraph-anchored DOCX table', async ({ page }) => {
  await page.goto('/');
  const gaps = await page.evaluate(async () => {
    const { defaultPage } = await import('/src/types.ts');
    const { importEditableHwp } = await import('/src/hwp/editing.ts');
    const { exportDocx, importFile } = await import('/src/document-io.ts');
    const { parseDocumentHtml } = await import('/src/extensions.ts');
    const table = document.createElement('table');
    table.dataset.tableAnchor = JSON.stringify({ reference: 'paragraph', horizontal: 'margin', x: 2, y: 0, bottom: 2 });
    table.innerHTML = '<tr><td colwidth="600"><p>표</p></td></tr>';
    table.style.marginBottom = '2px';
    const html = '<p>앞</p>' + table.outerHTML + '<p style="margin:13px 0 0;line-height:22px"></p><p>뒤</p>';
    let doc = importEditableHwp({ html, page: defaultPage, warnings: [] }, 'test.hwp');
    const result = [];
    for (let i = 0; i < 2; i++) {
      const file = await importFile(new File([await exportDocx(doc)], 'test.docx'));
      const root = document.createElement('div');
      root.innerHTML = file.html!;
      const p = root.querySelector<HTMLElement>('table[data-table-anchor] + p')!;
      result.push([parseFloat(p.style.marginTop), p.textContent]);
      doc = { ...file.document, content: parseDocumentHtml(file.html!) };
    }
    return result;
  });
  expect(gaps).toEqual([[13, ''], [13, '']]);
});

test('a fractional HWP grid height survives two saves and yields to Word row edits', async ({ page }) => {
  await page.goto('/');
  const result = await page.evaluate(async () => {
    const { defaultPage } = await import('/src/types.ts');
    const { importEditableHwp } = await import('/src/hwp/editing.ts');
    const { exportDocx, importFile } = await import('/src/document-io.ts');
    const { parseDocumentHtml } = await import('/src/extensions.ts');
    const html = '<table><tr data-hwp-grid-row="true" style="height:49.71px"><td colwidth="260" ' +
      'style="padding:1.88px 6.8px;border:0.12mm solid black"><p>1행</p></td></tr>' +
      '<tr style="height:49.71px"><td colwidth="260"><p>2행</p></td></tr></table>';
    let doc = importEditableHwp({ html, page: defaultPage, warnings: [] }, 'grid.hwpx');
    const generations = [];
    let bytes: number[] = [];
    for (let i = 0; i < 2; i++) {
      const blob = await exportDocx(doc);
      bytes = Array.from(new Uint8Array(await blob.arrayBuffer()));
      const saved = await importFile(new File([blob], 'grid.docx'));
      const t = document.createElement('template');
      t.innerHTML = saved.html!;
      generations.push([...t.content.querySelectorAll('tr')].map(row =>
        [row.style.height, row.hasAttribute('data-hwp-grid-row')]));
      doc = { ...saved.document, content: parseDocumentHtml(saved.html!) };
    }
    return { generations, bytes };
  });
  for (const rows of result.generations) {
    expect(rows[0]).toEqual(['49.71px', true]);
    expect(rows[1][1]).toBe(false);
  }
  const zip = await JSZip.loadAsync(Uint8Array.from(result.bytes));
  const xml = await zip.file('word/document.xml')!.async('string');
  expect(xml.match(/wsr:sourceMinimum=/g)).toHaveLength(1);
  const changed = xml.replace(/(<w:trHeight\b[^>]*\bw:val=")(\d+)"/, (_, start, raw) =>
    start + (Number(raw) + 1) + '"');
  expect(changed).not.toBe(xml);
  zip.file('word/document.xml', changed);
  const updated = await page.evaluate(async data => {
    const { importFile } = await import('/src/document-io.ts');
    const saved = await importFile(new File([new Uint8Array(data)], 'word-edit.docx'));
    const t = document.createElement('template');
    t.innerHTML = saved.html!;
    const row = t.content.querySelector('tr')!;
    return [row.style.height, row.hasAttribute('data-hwp-grid-row')];
  }, Array.from(await zip.generateAsync({ type: 'uint8array' })));
  expect(updated[0]).not.toBe('49.71px');
  expect(updated[1]).toBe(false);
});

test('a measured blank sheet before a section is different from a leading paragraph on its last page', async ({ page }) => {
  await page.goto('/');
  const result = await page.evaluate(async () => {
    const { applyHwpFlow } = await import('/src/hwp/import-flow.ts');
    return [false, true].map(windows => ['sheet', 'spacer', 'samePage', 'noSection', 'explicit'].map(mode => {
      const t = document.createElement('template');
      t.innerHTML = '<p data-hwp-guide="0 700 18 400 1 50 600">목차</p>' +
        (mode === 'explicit' ? '<div data-page-break="true"></div>' : '') +
        '<p data-hwp-guide="1 50 20 0 0 50 600"></p>' +
        (mode === 'spacer' ? '<p data-hwp-guide="1 80 20 150 1 50 600">추가 항목</p>' : '') +
        (mode === 'noSection' ? '' : '<div data-section-page="{}"></div>') +
        '<p data-hwp-guide="' + (mode === 'samePage' ? 1 : 2) + ' 50 18 200 1 50 600">부록</p>';
      const targets = applyHwpFlow(t.content, windows);
      return [targets?.includes(2) ?? false, t.content.querySelectorAll('[data-page-break]').length];
    }));
  });
  for (const values of result) expect(values).toEqual([[true, 1], [false, 0], [false, 0], [false, 1], [false, 1]]);
});

test('only splittable HWP grids use the DOCX vertical margin quantum during import', async ({ page }) => {
  await page.goto('/');
  const result = await page.evaluate(async () => {
    const { defaultPage } = await import('/src/types.ts');
    const { importEditableHwp } = await import('/src/hwp/editing.ts');
    const html = '<table>' + ['data-hwp-grid-row="true" data-row-split="allow"', 'data-hwp-grid-row="true"',
      'data-row-split="allow"'].map((attr, i) =>
      '<tr ' + attr + '><td style="padding:1.88px 2.11px"><p>' + i + '</p></td></tr>').join('') + '</table>';
    const doc = importEditableHwp({ html, page: defaultPage, warnings: [] }, 'grid.hwp');
    const rows = doc.content.content!.find(node => node.type === 'table')!.content!;
    return rows.map(row => ['paddingTop', 'paddingBottom', 'paddingLeft'].map(
      side => parseFloat(row.content![0].attrs![side])));
  });
  expect(result[0][0]).toBeCloseTo(28 / 15, 4);
  expect(result[0][1]).toBeCloseTo(28 / 15, 4);
  expect(result[0][2]).toBe(2.11);
  expect(result.slice(1)).toEqual([[1.88, 1.88, 2.11], [1.88, 1.88, 2.11]]);
});

test('a short Windows grid measures a scaled heading only against its own intact source cell', async ({ page }) => {
  await page.goto('/');
  const result = await page.evaluate(async () => {
    const { applyHwpFlow } = await import('/src/hwp/import-flow.ts');
    const { hwpWrapFingerprint } = await import('/src/hwp-text-advances.ts');
    return ['win', 'other', 'edited', 'wider', 'split', 'unscaled', 'offset', 'noWrap', 'badPadding'].map(mode => {
      const text = '예상 비용 평가 방법 공통 기준';
      const t = document.createElement('template');
      t.innerHTML = '<table data-hwp-guide="0 585 161 595 0 50 600" data-hwp-body-bottom="750" data-hwp-inline-table-top="283">' +
        '<tr data-hwp-grid-row="true"><td colwidth="70"><p data-hwp-fit-line="56.4 3" style="text-align:center">\n' +
        '<span style="font-size:10.5pt"><span style="--word-character-scale:90">' + text + '</span></span></p></td>' +
        '<td colwidth="525"><p>세부 내용</p></td></tr>' +
        '<tr data-hwp-grid-row="true"><td><p>예시</p></td><td><p>1</p></td></tr>'.repeat(4) + '</table>' +
        '<p data-hwp-guide="1 50 16 120 1 50 600">다음 쪽</p>';
      const p = t.content.querySelector('p')!;
      p.dataset.hwpSourceWrap = JSON.stringify({ fingerprint: hwpWrapFingerprint(text), ends: [4, 8, 12],
        cellWidth: { outer: 70, text: 56.4 } });
      if (mode === 'noWrap' || mode === 'badPadding') {
        delete p.dataset.hwpSourceWrap;
        p.style.setProperty('--hwp-cell-line', '1 Percent 14 18.2 14 18.2');
        p.parentElement!.style.padding = mode === 'noWrap' ? '2px 6.8px' : '2px 4px';
      }
      if (mode === 'edited') p.querySelector('span span')!.textContent += ' 변경';
      if (mode === 'wider') p.parentElement!.setAttribute('colwidth', '90');
      if (mode === 'offset') p.dataset.hwpFitLine = '53 3';
      if (mode === 'split') p.closest('tr')!.dataset.rowSplit = 'allow';
      if (mode === 'unscaled') p.querySelector('span span')!.removeAttribute('style');
      applyHwpFlow(t.content, mode !== 'other');
      return p.dataset.hwpFitLine;
    });
  });
  const scaled = 56.4 * 100 / 90 + ' 3';
  expect(result).toEqual([scaled, '56.4 3', '56.4 3', '56.4 3', '56.4 3', '56.4 3', '53 3', scaled, '56.4 3']);
});

test('print keeps one expressly blank HWP sheet at an unnumbered section boundary', async ({ page }) => {
  await page.goto('/');
  const result = await page.evaluate(async () => {
    const { createPrintLayout } = await import('/src/print-layout.ts');
    const { defaultPage } = await import('/src/types.ts');
    const out = [];
    for (const mode of ['hwp', 'noLine', 'ordinary', 'noAdvance', 'continuous']) {
      const next = { ...defaultPage, hideEmptyLines: true,
        ...(mode === 'ordinary' ? {} : { hwpHorizontalMargins: [4818, 4818] }),
        breakType: mode === 'continuous' ? 'continuous' : 'nextPage' };
      const section = document.createElement('div');
      section.dataset.sectionPage = JSON.stringify(next);
      const html = '<p>목차</p>' + (mode === 'noAdvance' ? '' : '<div data-page-break="true"></div>') +
        (mode === 'noLine' ? '' : '<p data-exact-line-height="true" style="line-height:32px"></p>') +
        section.outerHTML + '<p>부록</p>';
      const layout = await createPrintLayout(html, defaultPage);
      try {
        out.push([...layout.element.querySelectorAll('.print-content')].map(c => c.textContent));
      } finally { layout.dispose(); }
    }
    return out;
  });
  expect(result).toEqual([['목차', '', '부록'], ...Array.from({ length: 4 }, () => ['목차', '부록'])]);
});


test('an opaque caption stays above its frame after DOCX import and follows a Word layer edit', async ({ page }) => {
  await page.goto('/');
  const result = await page.evaluate(async () => {
    const { importEditableHwp } = await import('/src/hwp/editing.ts');
    const { defaultPage } = await import('/src/types.ts');
    const { exportDocx, importFile } = await import('/src/document-io.ts');
    const { parseDocumentHtml } = await import('/src/extensions.ts');
    const { createPrintLayout } = await import('/src/print-layout.ts');
    const { imageFloating } = await import('/src/image-floating.ts');
    const img = document.createElement('img');
    img.src = 'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO+jRZkAAAAASUVORK5CYII=';
    img.width = 180;
    img.height = 36;
    img.dataset.inlineImage = 'true';
    const geometry = { horizontalPosition: { relative: 'page', offset: 952500 },
      verticalPosition: { relative: 'page', offset: 952500 }, wrap: { type: 0 }, layoutInCell: false, zIndex: 17 };
    const html = [17, 10].map(zIndex => {
      img.dataset.imageFloating = JSON.stringify({ ...geometry, zIndex });
      return '<p>' + img.outerHTML + '</p>';
    }).join('');
    const invalid = [{ zIndex: 0 }, { zIndex: 2.5 }, { zIndex: 2147483648 }, { layoutInCell: true },
      { behindDocument: true }, { wrap: { type: 1 } }].map(change =>
      imageFloating(JSON.stringify({ ...geometry, ...change }))?.zIndex ?? null);
    let doc = importEditableHwp({ html, page: defaultPage, warnings: [] }, 'frames.hwp');
    const layers = [];
    let bytes: number[] = [];
    for (let i = 0; i < 2; i++) {
      const blob = await exportDocx(doc);
      bytes = Array.from(new Uint8Array(await blob.arrayBuffer()));
      const saved = await importFile(new File([blob], 'frames.docx'));
      const layout = await createPrintLayout(saved.html!, saved.document.page);
      try {
        layers.push([...layout.element.querySelectorAll<HTMLImageElement>('.print-content img')].map(img => img.style.zIndex));
      } finally { layout.dispose(); }
      doc = { ...saved.document, content: parseDocumentHtml(saved.html!) };
    }
    return { invalid, layers, bytes };
  });
  expect(result.invalid).toEqual(Array(6).fill(null));
  expect(result.layers).toEqual([['17', '10'], ['17', '10']]);
  const file = await JSZip.loadAsync(Uint8Array.from(result.bytes));
  const xml = await file.file('word/document.xml')!.async('string');
  expect(xml).toContain('relativeHeight="17"');
  file.file('word/document.xml', xml.replace('relativeHeight="17"', 'relativeHeight="4"'));
  const layers = await page.evaluate(async bytes => {
    const { importFile } = await import('/src/document-io.ts');
    const saved = await importFile(new File([new Uint8Array(bytes)], 'changed.docx'));
    const root = document.createElement('div');
    root.innerHTML = saved.html!;
    return [...root.querySelectorAll('img')].map(img => JSON.parse(img.dataset.imageFloating!).zIndex);
  }, Array.from(await file.generateAsync({ type: 'uint8array' })));
  expect(layers).toEqual([4, 10]);
});

test('stroke padding can borrow from the right margin only for a witnessed full-width inline image', async ({ page }) => {
  await page.goto('/');
  const result = await page.evaluate(async () => {
    const { applyHwpFlow } = await import('/src/hwp/import-flow.ts');
    return ['fit', 'windows', 'wrongHeight', 'indent', 'tight', 'text', 'wrapped'].map(mode => {
      const t = document.createElement('template');
      t.innerHTML = '<p data-hwp-guide="0 100 30 580 -1 50 600" data-word-text-alignment="top" style="margin-right:10px">' +
        '<span> </span><img data-inline-image="true" width="586" height="36"></p>' +
        '<p data-hwp-guide="0 ' + (mode === 'tight' ? 131 : 138) + ' 18 80 1 50 600">다음 문단</p>';
      const p = t.content.querySelector('p')!, img = t.content.querySelector('img')!;
      if (mode === 'wrongHeight') img.height = 40;
      if (mode === 'indent') p.style.textIndent = '3px';
      if (mode === 'text') p.prepend('글자');
      if (mode === 'wrapped') img.dataset.imageFloating = '{}';
      applyHwpFlow(t.content, mode === 'windows');
      return p.style.marginRight;
    });
  });
  expect(result).toEqual(['4px', '4px', '10px', '10px', '10px', '10px', '10px']);
});

test('Windows fills short form gaps with the original spaces and leaves visible text untouched', async ({ page }) => {
  await page.goto('/');
  const result = await page.evaluate(async () => {
    const { fitMeasuredHwpLines } = await import('/src/hwp/editing.ts');
    return ['win32', 'darwin', 'linux', 'android', 'short', 'tight', 'noCell'].map(mode => {
      const platform = ['short', 'tight', 'noCell'].includes(mode) ? 'win32' : mode;
      Object.defineProperty(window, 'wordDesktop', { value: { platform }, configurable: true });
      const text = mode === 'short' ? '기간   금액   원' : '기간         금액           원';
      const p = document.createElement('p');
      p.style.cssText = 'white-space:pre;width:max-content';
      p.innerHTML = '<span style="font-size:10pt;letter-spacing:0px"><span>' + text + '</span></span>';
      const root = document.createElement('div');
      root.innerHTML = mode === 'noCell' ? p.outerHTML : '<table><tr><td>' + p.outerHTML + '</td></tr></table>';
      document.body.append(root);
      const target = root.querySelector('p')!, width = target.getBoundingClientRect().width;
      const ink = mode === 'tight' ? width - 1 : width + 40;
      target.dataset.hwpFitLine = [ink + 30, 1, 'fields', ink].join(' ');
      fitMeasuredHwpLines(root);
      const spans = [...target.children] as HTMLElement[];
      const ok = target.textContent === text && spans.filter(s => s.textContent?.trim()).every(
        s => s.style.letterSpacing === '0px');
      const widened = spans.some(s => !s.textContent?.trim() && parseFloat(s.style.letterSpacing) > 0);
      root.remove();
      return [ok, widened];
    });
  });
  expect(result).toEqual(Array.from({ length: 7 }, (_, i) => [true, i === 0]));
});

test('shared form cover restores the last title before its grid only with a matching paragraph anchor', async ({ page }) => {
  await page.goto('/');
  const values = await page.evaluate(async () => {
    const { applyHwpFlow } = await import('/src/hwp/import-flow.ts');
    const { formCoverGuide } = await import('/src/hwp/table-position.ts');
    const image = (y: number, width: number, height: number, type: number) => {
      const pos = { horizontalPosition: { relative: 'page', offset: 30 * 9525 },
        verticalPosition: { relative: 'page', offset: y * 9525 }, wrap: { type } };
      return '<img width="' + width + '" height="' + height + '" data-image-floating=\'' + JSON.stringify(pos) + '\'>';
    };
    return ['common', 'win32', 'otherPage', 'wrongShape', 'caption', 'text', 'misaligned'].map(mode => {
      const mock = {
        getPageInfo: () => JSON.stringify({ bodyLeft: 15, bodyRight: 615 }),
        getShapeProperties: () => JSON.stringify({ vertRelTo: mode === 'wrongShape' ? 'Paper' : 'Para', vertAlign: 'Top',
          textWrap: 'Square', horzRelTo: 'Column', vertOffset: 64 * 75 }),
        getTableProperties: () => JSON.stringify({ vertRelTo: 'Para', vertAlign: 'Top', textWrap: 'TopAndBottom',
          vertOffset: 24 * 75, outerTop: 3 * 75 }),
      };
      const table = { type: 'table', page: 0, x: 30, y: 184, w: 555, h: 530 };
      const origin = { type: 'shape', page: 1, x: 31, y: 555, w: 85, h: 20 };
      const cover = formCoverGuide(mock as never, 0, 5, 1, table, 0, origin, 160);
      const t = document.createElement('template');
      t.innerHTML = '<p>' + image(18, 555, 80, 0) + '</p><p style="line-height:8px"></p><p style="line-height:12px"></p>' +
        '<p data-hwp-guide="0 102 20 210 1 20 600" style="text-align:center;line-height:30px">제목</p>' +
        '<p data-hwp-guide="0 132 20 190 1 20 600" style="text-align:center;line-height:28px">Middle</p>' +
        '<p>' + image(553, 89, 24, 1) + '</p><table data-hwp-guide="0 184 530 555 0 20 600" data-hwp-body-bottom="750"' +
        cover + '><tr style="height:30px"><td>a</td><td>b</td></tr><tr style="height:45px"><td colspan="2"><p>' +
        (mode === 'caption' ? '' : '            ') + 'Area</p></td></tr></table>' +
        '<p data-hwp-guide="0 160 20 165 1 20 600" style="text-align:center;line-height:28px">Last</p>';
      const root = t.content, last = root.lastElementChild! as HTMLElement, grid = root.querySelector('table')!;
      if (mode === 'otherPage') last.dataset.hwpGuide = '1 160 20 165 1 20 600';
      if (mode === 'misaligned') last.dataset.hwpGuide = '0 164 20 165 1 20 600';
      if (mode === 'text') root.children[5].prepend('extra text');
      const label = root.querySelectorAll('img')[1];
      applyHwpFlow(root, mode === 'win32');
      return [grid.previousElementSibling === last, grid.style.marginLeft, last.style.lineHeight,
        JSON.parse(label.dataset.imageFloating!).verticalPosition.offset / 9525, grid.hasAttribute('data-hwp-cover')];
    });
  });
  expect(values).toEqual(Array.from({ length: 7 }, (_, i) => i < 2
    ? [true, '15px', '27px', 222, false] : [false, '', '28px', 553, false]));
});

test('a first-page notice and square labels reserve separate baselines on all platforms', async ({ page }) => {
  await page.goto('/');
  const values = await page.evaluate(async () => {
    const { applyHwpFlow } = await import('/src/hwp/import-flow.ts');
    const image = (y: number, width: number, height: number, type: number) => {
      const pos = { horizontalPosition: { relative: 'page', offset: 30 * 9525 },
        verticalPosition: { relative: 'page', offset: y * 9525 }, wrap: { type } };
      return '<img width="' + width + '" height="' + height + '" data-image-floating=\'' + JSON.stringify(pos) + '\'>';
    };
    return ['common', 'win32', 'narrow', 'noAnchor', 'otherPage', 'far'].map(mode => {
      const t = document.createElement('template');
      t.innerHTML = '<p>' + image(18, mode === 'narrow' ? 310 : 560, 66, 0) + '</p>' +
        '<p style="line-height:8px"></p><p style="line-height:12px" data-hwp-guide="0 72 12 0 0 20 600"></p>' +
        '<p style="text-align:center;line-height:36px">제목 ' + image(127, 150, 22, 1) + '</p>' +
        '<p data-hwp-guide="0 138 10 0 0 20 600" style="margin-top:6px;line-height:2px"></p>' +
        '<div data-section-page="{}"></div>' +
        '<table data-hwp-guide="0 146 530 555 0 20 600" data-hwp-body-bottom="750" data-hwp-cover="10 -1 0 0">' +
        '<tr style="height:30px"><td>a</td></tr></table>';
      const root = t.content, grid = root.querySelector('table')!, paragraphs = root.querySelectorAll('p');
      if (mode === 'otherPage') paragraphs[2].dataset.hwpGuide = '1 72 12 0 0 20 600';
      if (mode === 'far') paragraphs[4].dataset.hwpGuide = '0 108 10 0 0 20 600';
      if (mode === 'noAnchor') delete grid.dataset.hwpCover;
      applyHwpFlow(root, mode === 'win32');
      return [grid.style.marginLeft, paragraphs[1].style.lineHeight, paragraphs[4].style.lineHeight];
    });
  });
  expect(values).toEqual(Array.from({ length: 6 }, (_, i) => i < 2 ? ['10px', '52px', '24px'] : ['', '8px', '2px']));
});

test('only a narrow centred Windows label reserves the fractional column edge and remains editable', async ({ page }) => {
  await page.goto('/');
  const results = await page.evaluate(async () => {
    const { fitMeasuredHwpLines } = await import('/src/hwp/editing.ts');
    return ['win32', 'darwin', 'linux', 'android', 'left', 'unmeasured'].map(mode => {
      const platform = ['left', 'unmeasured'].includes(mode) ? 'win32' : mode;
      Object.defineProperty(window, 'wordDesktop', { value: { platform }, configurable: true });
      const root = document.createElement('div');
      root.innerHTML = '<table><tr><td><p style="margin:0;width:max-content"><span ' +
        'style="font:16px Arial;letter-spacing:-0.4px">ADDRESS</span></p></td></tr></table>';
      document.body.append(root);
      const p = root.querySelector('p')!, run = p.querySelector('span')!;
      p.style.textAlign = mode === 'left' ? 'left' : 'center';
      const width = p.getBoundingClientRect().width;
      if (mode !== 'unmeasured') p.dataset.hwpFitLine = (width + 1.5) + ' 1';
      fitMeasuredHwpLines(root);
      const adjusted = parseFloat(run.style.letterSpacing) < -.41;
      p.style.width = width + 'px';
      const old = p.getBoundingClientRect().height;
      run.append(' / SECOND ADDRESS');
      const grew = p.getBoundingClientRect().height > old;
      root.remove();
      return { adjusted, grew };
    });
  });
  expect(results.map(r => r.adjusted)).toEqual([true, false, false, false, false, false]);
  expect(results.every(r => r.grew)).toBe(true);
});

test('Windows relaxes compressed Latin fields only with measured source width or a verified missing line', async ({ page }) => {
  await page.goto('/');
  const results = await page.evaluate(async () => {
    const { fitMeasuredHwpLines } = await import('/src/hwp/editing.ts');
    const { hwpWrapFingerprint, normalizeHwpWrapText } = await import('/src/hwp-text-advances.ts');
    return ['win32', 'darwin', 'linux', 'android', 'edited', 'narrow', 'unverified'].map(mode => {
      const platform = ['edited', 'narrow', 'unverified'].includes(mode) ? 'win32' : mode;
      Object.defineProperty(window, 'wordDesktop', { value: { platform }, configurable: true });
      const text = 'Owner (      ) and tenant (      ) agree to renew the existing apartment rental contract';
      const root = document.createElement('div');
      root.innerHTML = '<table><tr><td><p style="white-space:pre;width:max-content"><span ' +
        'style="font-family:Arial;font-size:16px">' + text + '</span></p></td></tr></table>';
      document.body.append(root);
      const p = root.querySelector('p')!, full = p.getBoundingClientRect().width;
      p.querySelector('span')!.style.letterSpacing = '-1.6px';
      const other = p.cloneNode(true) as HTMLElement;
      p.after(other);
      p.dataset.hwpFitLine = [full + 45, 1, 'fields', mode === 'unverified' ? full - 55 : full].join(' ');
      const width = full - 75;
      other.dataset.hwpFitLine = width + ' 2';
      if (mode !== 'unverified') other.dataset.hwpSourceWrap = JSON.stringify({
        fingerprint: hwpWrapFingerprint(mode === 'edited' ? text + 'e' : text),
        ends: [53, normalizeHwpWrapText(text).length],
        cellWidth: { outer: width + 5, text: mode === 'narrow' ? width - 5 : width },
      });
      fitMeasuredHwpLines(root);
      const restored = [p, other].map(el => el.textContent === text && el.querySelector('span')!.style.letterSpacing === '0px');
      root.remove();
      return restored;
    });
  });
  expect(results).toEqual([[true, true], [false, false], [false, false], [false, false], [true, false], [true, false], [false, false]]);
});

test('a scaled mixed-font hanging line keeps the same advance across a DOCX save with a fallback symbol', async ({ page }) => {
  await page.goto('/');
  const values = await page.evaluate(async () => {
    const { defaultPage } = await import('/src/types.ts');
    const { importEditableHwp, previewEditableHwp } = await import('/src/hwp/editing.ts');
    const { exportDocx, importFile } = await import('/src/document-io.ts');
    const cases = ['scaled', 'oneFace', 'noIndent', 'noScale', 'noLine', 'noLatin'];
    const html = cases.map(mode => {
      const family = mode === 'oneFace' ? 'Arial' : 'Arial,Georgia';
      const scale = mode === 'noScale' ? '' : '--word-character-scale:98';
      const line = mode === 'noLine' ? '' : '--hwp-body-line:2 110 14 15.4';
      const text = mode === 'noLatin' ? '계약 내용' : 'Điều kiện thuê';
      return '<p style="font-family:' + family + ';font-size:10.5pt;text-indent:' +
        (mode === 'noIndent' ? 0 : -14) + 'px;line-height:15.4px;' + line + '">' +
        '<span style="letter-spacing:-1.1px"><span style="font-family:Arial">① </span>' +
        '<span style="font-family:Georgia;' + scale + '">' + text + '</span></span></p>';
    }).join('');
    const source = { html, page: defaultPage, warnings: [] };
    const preview = await previewEditableHwp(source, 'sample.hwp');
    const saved = await exportDocx(importEditableHwp(source, 'sample.hwp'));
    const reopened = await importFile(new File([saved], 'sample.docx'));
    return [preview.html, reopened.html!].map(markup => {
      const t = document.createElement('template');
      t.innerHTML = markup;
      return [...t.content.querySelectorAll('p')].map(p => {
        const spacing = p.querySelector<HTMLElement>('span:last-child')!.style.letterSpacing;
        return Math.round(parseFloat(spacing) * (spacing.endsWith('pt') ? 20 : 15) * 10) / 10;
      });
    });
  });
  expect(values[0]).toEqual([-17, -16.5, -16.5, -16.5, -16.5, -16.5]);
  expect(values[1][0]).toBe(-17);
});

test('a Windows terminal line can use measured empty space only before the corresponding automatic cut', async ({ page }) => {
  await page.goto('/');
  const values = await page.evaluate(async () => {
    const { fitWindowsTerminalSpacing } = await import('/src/hwp/windows-flow.ts');
    const { hwpWrapFingerprint } = await import('/src/hwp-text-advances.ts');
    const text = '원본에서 마지막 한 줄이던 문단입니다';
    const source = document.createElement('div');
    source.innerHTML = '<p>앞쪽</p><div data-page-break="true"></div><p style="line-height:14px"></p>' +
      '<p style="line-height:12px"></p>'.repeat(4) + '<p>앞 문장</p><p></p><div data-page-break="true"></div>';
    const end = source.querySelector<HTMLParagraphElement>('p:last-of-type')!;
    end.textContent = text;
    end.style.lineHeight = '26px';
    const proof = { fingerprint: hwpWrapFingerprint(text), ends: [text.replace(/\s/g, '').length],
      authoredNativeLine: { origin: { page: 2, x: 80, y: 720 }, width: 640, hanging: 24, size: 16,
        pitch: 26, ascent: 13, top: 684, typography: 'a'.repeat(16) } };
    end.dataset.hwpSourceWrap = JSON.stringify(proof);
    const print = document.createElement('div');
    print.innerHTML = '<div class="print-page"><div class="print-content"></div></div>'.repeat(3);
    document.body.append(print);
    try {
      const sheets = print.querySelectorAll<HTMLElement>('.print-content');
      const prior = sheets[1], spill = sheets[2];
      prior.style.cssText = 'width:640px;height:700px;display:flow-root';
      prior.innerHTML = '<p style="margin:0;height:12px"></p>'.repeat(5) + '<p style="margin:0;height:624px">앞 문장</p>';
      spill.append(end.cloneNode(true));
      return ['source', 'hard', 'different', 'wide', 'wrap', 'noRoom'].map(mode => {
        const marker = spill.firstElementChild as HTMLElement;
        marker.textContent = mode === 'different' ? text + ' 변경' : text;
        marker.style.height = mode === 'wrap' ? '52px' : '26px';
        prior.style.width = mode === 'wide' ? '641.5px' : '640px';
        const markup = mode === 'noRoom' ? source.innerHTML.replaceAll('12px', '2px') : source.innerHTML;
        const adjusted = fitWindowsTerminalSpacing(markup, print, [0, mode === 'hard' ? 0 : 3]);
        if (!adjusted) return false;
        const t = document.createElement('div');
        t.innerHTML = adjusted;
        return t.textContent === source.textContent && t.querySelectorAll('[data-page-break]').length === 2 &&
          t.querySelector<HTMLParagraphElement>('p:last-of-type')!.style.lineHeight === '26px' &&
          [...t.querySelectorAll<HTMLParagraphElement>('p:empty')].every(p => parseFloat(p.style.lineHeight) < 12);
      });
    } finally { print.remove(); }
  });
  expect(values).toEqual([true, false, false, false, false, false]);
});

test('the stored paragraph face of a measured cell survives separate Latin runs and another Word save', async ({ page }) => {
  await page.goto('/');
  const result = await page.evaluate(async () => {
    const { defaultPage } = await import('/src/types.ts');
    const { importEditableHwp } = await import('/src/hwp/editing.ts');
    const { exportDocx, importFile } = await import('/src/document-io.ts');
    const { parseDocumentHtml } = await import('/src/extensions.ts');
    const html = '<table><tr><td colwidth="96"><p style="text-align:center;line-height:21.3px;' +
      '--hwp-cell-line:1 Percent 13.3333 21.3 13.3 21.3;font-size:10pt;font-family:Gulim,Georgia">' +
      '<span style="font-family:Georgia;font-size:10pt"><strong>Chi phí cho thuê</strong></span></p></td></tr></table>';
    let doc = importEditableHwp({ html, page: defaultPage, warnings: [] }, 'sample.hwp');
    const marks = [];
    for (let i = 0; i < 2; i++) {
      const opened = await importFile(new File([await exportDocx(doc)], 'sample.docx'));
      const root = document.createElement('div');
      root.innerHTML = opened.html!;
      const p = root.querySelector('td p') as HTMLElement;
      marks.push([p.style.fontFamily, p.querySelector('span')!.style.fontFamily, p.textContent,
        p.hasAttribute('data-hwp-cell-line')]);
      doc = { ...opened.document, content: parseDocumentHtml(opened.html!) };
    }
    return marks;
  });
  expect(result).toEqual(Array(2).fill(['Gulim', 'Georgia', 'Chi phí cho thuê', true]));
});

test('an HWP column uses its original horizontal units until the user changes that margin', async ({ page }) => {
  await page.goto('/');
  const result = await page.evaluate(async () => {
    const { defaultPage } = await import('/src/types.ts');
    const { importEditableHwp } = await import('/src/hwp/editing.ts');
    const { exportDocx, importFile } = await import('/src/document-io.ts');
    const margins = { left: 31, right: 31, top: 40, bottom: 45 };
    const doc = importEditableHwp({ html: '<p>단 사이 여백</p>', warnings: [], page: {
      ...defaultPage, margins, hwpHorizontalMargins: [8788, 8788], columns: { count: 2, space: 37.81, balance: false },
    } }, 'columns.hwp');
    const read = async () => {
      const opened = await importFile(new File([await exportDocx(doc)], 'columns.docx'));
      return opened.document.page.hwpHorizontalMargins;
    };
    const intact = await read();
    doc.page.margins = { ...margins, left: 32 };
    return [intact, await read()];
  });
  expect(result).toEqual([[8788, 8788], [null, 8788]]);
});

test('only the duplicate Hangul fallback on a measured Windows label resolves to the DOCX family', async ({ page }) => {
  await page.goto('/');
  const faces = await page.evaluate(async () => {
    const { fitMeasuredHwpLines } = await import('/src/hwp/editing.ts');
    return ['win32', 'darwin', 'android', 'linux', 'bilingual', 'unmeasured', 'pair'].map(mode => {
      const platform = ['bilingual', 'unmeasured', 'pair'].includes(mode) ? 'win32' : mode;
      Object.defineProperty(window, 'wordDesktop', { value: { platform }, configurable: true });
      const root = document.createElement('div');
      const p = document.createElement('p'), span = document.createElement('span');
      span.style.fontSize = '15pt';
      p.style.fontFamily = span.style.fontFamily = mode === 'pair' ? '휴먼명조, Georgia' : '휴먼명조, "휴먼명조,한컴바탕"';
      span.textContent = mode === 'bilingual' ? '본문 Latin' : '문서 제목';
      p.append(span);
      if (mode !== 'unmeasured') p.dataset.hwpFitLine = '100 1 88';
      root.append(p);
      fitMeasuredHwpLines(root);
      return p.style.fontFamily === '휴먼명조' && span.style.fontFamily === '휴먼명조';
    });
  });
  expect(faces).toEqual([true, false, false, false, false, false, false]);
});

test('large HWP signature spaces retain their size without enlarging the paragraph mark', async ({ page }) => {
  await page.goto('/');
  const result = await page.evaluate(async () => {
    const { defaultPage } = await import('/src/types.ts');
    const { importEditableHwp } = await import('/src/hwp/editing.ts');
    const { exportDocx, importFile } = await import('/src/document-io.ts');
    const { parseDocumentHtml } = await import('/src/extensions.ts');
    const line = (field: string) => '<p data-hwp-source-spaces="true" style="font-size:9pt;line-height:13.2px;font-family:Gulim">' +
      '<span style="font-size:9pt">서명</span><span style="font-size:11pt">' + field +
      '</span><span style="font-size:9pt">(인)</span></p>';
    const html = '<table><tr><td colwidth="280">' + line('             ') + line('   이름   ') + '</td></tr></table>';
    let doc = importEditableHwp({ html, page: defaultPage, warnings: [] }, 'forms.hwp');
    const generations = [];
    for (let i = 0; i < 2; i++) {
      const opened = await importFile(new File([await exportDocx(doc)], 'fields.docx'));
      const root = document.createElement('div');
      root.innerHTML = opened.html!;
      const [blank, filled] = root.querySelectorAll<HTMLParagraphElement>('td p');
      const middle = [...blank.querySelectorAll('span')].find(span => /^ +$/.test(span.textContent ?? ''));
      generations.push([blank.style.fontSize, middle?.style.fontSize, middle?.textContent?.length, filled.style.fontSize]);
      doc = { ...opened.document, content: parseDocumentHtml(opened.html!) };
    }
    return generations;
  });
  expect(result).toEqual(Array(2).fill(['9pt', '11pt', 13, '11pt']));
});

test('a Windows column can hang the final blank while preserving the tab and the last visible word', async ({ page }) => {
  await page.goto('/');
  const results = await page.evaluate(async () => {
    const { fitMeasuredHwpLines } = await import('/src/hwp/editing.ts');
    const { layoutTabs } = await import('/src/document-tabs.ts');
    return ['win32', 'darwin', 'linux', 'android', 'wide', 'narrow', 'pair', 'right', 'plain'].map(mode => {
      const platform = ['darwin', 'linux', 'android'].includes(mode) ? mode : 'win32';
      Object.defineProperty(window, 'wordDesktop', { value: { platform }, configurable: true });
      const root = document.createElement('div');
      root.className = 'tiptap';
      root.dataset.columnCount = mode === 'plain' ? '1' : '2';
      root.style.cssText = 'position:fixed;left:-10000px;width:450px';
      root.innerHTML = '<p style="white-space:pre; margin:0 0 0 32px; text-indent:-16px; text-align:left">' +
        '<span style="font-family:Arial;font-size:16px">item<span data-docx-tab="true">\t</span></span>' +
        '<span style="font-family:Arial;font-size:16px;letter-spacing:.5pt">answer </span></p>';
      document.body.append(root);
      const p = root.querySelector('p')!;
      p.dataset.tabStops = JSON.stringify([{ position: 160, type: mode === 'right' ? 'right' : 'left' }]);
      const last = p.lastElementChild as HTMLElement;
      layoutTabs(root);
      const before = last.getBoundingClientRect(), content = p.textContent;
      const width = before.right - p.getBoundingClientRect().left - (mode === 'wide' ? -6 : mode === 'narrow' ? 9 : 1);
      p.dataset.hwpFitLine = [width, mode === 'pair' ? 2 : 1, 'tab'].join(' ');
      p.style.width = width + 'px';
      fitMeasuredHwpLines(root);
      layoutTabs(root);
      const after = p.lastElementChild as HTMLElement;
      const ok = p.textContent === content && p.querySelectorAll('[data-docx-tab]').length === 1 &&
        last.style.letterSpacing === '0.5pt' && Math.abs(before.x - last.getBoundingClientRect().x) < .1;
      const changed = last !== after;
      const fits = last.textContent === 'answer' && after.textContent === ' ' &&
        after.getBoundingClientRect().right <= p.getBoundingClientRect().right;
      root.remove();
      return { ok, changed, fits };
    });
  });
  expect(results.every(item => item.ok)).toBe(true);
  expect(results[0]).toEqual({ ok: true, changed: true, fits: true });
  expect(results.slice(1).every(item => !item.changed)).toBe(true);
});

test('Windows accepts different font box tops only when the intact column has one measured baseline', async ({ page }) => {
  await page.goto('/');
  const result = await page.evaluate(async () => {
    const { layoutHwpBodyLines } = await import('/src/hwp-body-line-metrics.ts');
    const { encodeHwpBodyLine } = await import('/src/hwp-body-line.ts');
    const { hwpWrapFingerprint } = await import('/src/hwp-text-advances.ts');
    const { paragraphLineOffsets } = await import('/src/paragraph-fragments.ts');
    const file = 'url("/src/assets/fonts/texgyreadventor-regular.otf")';
    const high = new FontFace('Mixed High', file, { ascentOverride: '115%', descentOverride: '34%', lineGapOverride: '0%' });
    const low = new FontFace('Mixed Low', file, { ascentOverride: '78%', descentOverride: '22%', lineGapOverride: '0%' });
    const root = document.createElement('div');
    root.className = 'tiptap print-content';
    root.style.cssText = 'position:fixed;left:-10000px;width:840px;padding:0';
    root.innerHTML = '<div data-column-count="2" style="column-count:2;column-gap:12px">' +
      '<p style="margin:0 0 0 15px;text-align:justify;text-indent:-15px;font-family:Mixed High;font-size:18px">' +
      '<span style="font-family:Mixed High;font-size:18px">19.</span>' +
      '<span style="font-family:Mixed Low;font-size:15.33px"> Which of the following?</span></p></div>';
    document.body.append(root);
    try {
      for (const face of [high, low]) { document.fonts.add(face); await face.load(); }
      const p = root.querySelector('p')!;
      const text = p.textContent!, width = p.getBoundingClientRect().width + 15;
      const format = { percent: 130, font: 18, base: 23.4 };
      p.dataset.hwpBodyLine = encodeHwpBodyLine({ ...format, columnSingle: { width, fingerprint: hwpWrapFingerprint(text) } });
      const checks = ['darwin', 'linux', 'android', 'win32', 'edited', 'wrapped'].map(mode => {
        const platform = ['edited', 'wrapped'].includes(mode) ? 'win32' : mode;
        Object.defineProperty(window, 'wordDesktop', { value: { platform }, configurable: true });
        if (mode === 'edited') p.append('x');
        if (mode === 'wrapped') {
          p.append(' Real line break'.repeat(5));
          p.dataset.hwpBodyLine = encodeHwpBodyLine({ ...format, columnSingle: { width, fingerprint: hwpWrapFingerprint(p.textContent!) } });
        }
        layoutHwpBodyLines(root, true);
        return { applied: p.dataset.hwpStoredMixedPitch === 'true', breaks: paragraphLineOffsets(p).length,
          height: p.getBoundingClientRect().height, preserved: p.textContent === text };
      });
      return checks;
    } finally {
      root.remove();
      document.fonts.delete(high);
      document.fonts.delete(low);
    }
  });
  expect(result[0].breaks).toBe(1);
  expect(result[3].height).toBeCloseTo(23.4, 1);
  expect(result[3].preserved).toBe(true);
  expect(result.map(check => check.applied)).toEqual([false, false, false, true, false, false]);
});

test('a grid that crosses its source frame uses the next sheet as proof on every platform', async ({ page }) => {
  await page.goto('/');
  const results = await page.evaluate(async () => {
    const { applyHwpFlow } = await import('/src/hwp/import-flow.ts');
    return [false, true].map(windows => ['crosses', 'shorter', 'ordinary', 'noGrid', 'noNext', 'samePage', 'tooTall'].map(mode => {
      const root = document.createElement('template');
      const height = mode === 'ordinary' ? 630 : mode === 'shorter' ? 680 : mode === 'tooTall' ? 755 : 714;
      root.innerHTML = `<table data-hwp-guide="0 50 ${height} 598 0 50 600" data-hwp-body-bottom="750"
        data-hwp-native-grid="9000" data-hwp-inline-table-top="100">` +
        '<tr><td><p>양식</p></td></tr>'.repeat(5) + '</table>' +
        (mode === 'noNext' ? '' : `<p data-hwp-guide="${mode === 'samePage' ? 0 : 1} 50 16 0 0 50 600"></p>`);
      const table = root.content.querySelector('table')!;
      if (mode === 'noGrid') delete table.dataset.hwpNativeGrid;
      applyHwpFlow(root.content, windows);
      return table.dataset.hwpFitTable ?? '';
    }));
  });
  expect(results[0]).toEqual(['690 form', '', '', '', '', '', '']);
  expect(results[1]).toEqual(['690 form', '690 form', '', '', '', '', '']);
});

test('hanging items use the original line only with a matching advance and an actual overflow', async ({ page }) => {
  await page.goto('/');
  const result = await page.evaluate(async () => {
    const { applyHwpFlow } = await import('/src/hwp/import-flow.ts');
    const { fitMeasuredHwpLines } = await import('/src/hwp/editing.ts');
    return ['win32', 'darwin', 'linux', 'android'].map(platform => {
      Object.defineProperty(window, 'wordDesktop', { value: { platform }, configurable: true });
      return ['actual', 'fits', 'changedGap', 'missingWidth', 'break'].map(mode => {
        const root = document.createElement('template');
        const text = mode === 'fits' ? '11. text' : '11. a full width hanging item';
        const sample = document.createElement('span');
        sample.style.cssText = 'font:16px Arial;position:fixed;white-space:pre;top:-1000px';
        sample.textContent = text;
        document.body.append(sample);
        const width = Math.max(120, sample.getBoundingClientRect().width - 3);
        sample.remove();
        const ink = mode === 'missingWidth' ? 0 : width;
        root.innerHTML = `<p data-hwp-guide="0 100 16 ${ink} 1 50 ${width}" style="margin:0 0 0 20px;text-align:left;text-indent:-20px;line-height:24px;font-size:16px;font-family:Arial"><span style="font-family:Arial;font-size:16px">${text}</span></p>
          <p data-hwp-guide="0 ${mode === 'changedGap' ? 150 : 128} 16 80 1 50 ${width}" style="margin-top:4px">next</p>`;
        const p = root.content.querySelector('p')!;
        if (mode === 'break') p.append(document.createElement('br'));
        applyHwpFlow(root.content, platform === 'win32');
        const parent = document.createElement('div');
        parent.append(root.content);
        fitMeasuredHwpLines(parent);
        return [p.textContent === text, parseFloat(p.querySelector('span')!.style.letterSpacing) < 0];
      });
    });
  });
  expect(result.every(platform => platform.every(([preserved]) => preserved))).toBe(true);
  expect(result.map(platform => platform.map(([, adjusted]) => adjusted))).toEqual([
    [true, false, true, false, false],
    ...Array(3).fill([true, false, false, false, false]),
  ]);
});

test('a reserved HWP heading above a grid does not take another line on DOCX reopen', async ({ page }) => {
  await page.goto('/');
  const result = await page.evaluate(async () => {
    const { createPrintLayout } = await import('/src/print-layout.ts');
    const { defaultPage } = await import('/src/types.ts');
    const settings = { ...defaultPage, margins: { top: 7.3, right: 7, bottom: 12, left: 7 }, headerDistance: 7 };
    const headerHtml = '<p data-word-paragraph-style="Normal" style="line-height:18px"></p><p style="line-height:18px">별지</p>';
    const section = document.createElement('div');
    section.dataset.sectionPage = JSON.stringify({ ...settings, breakType: 'continuous', header: '별지', headerHtml });
    const out = [];
    for (const mode of ['grid', 'short', 'ordinary', 'typed']) {
      const html = '<p>본문</p><div data-page-break="true"></div><p data-exact-line-height="true" style="line-height:' +
        (mode === 'short' ? 12 : 26) + 'px">' + (mode === 'typed' ? '본문' : '') + '</p>' + section.outerHTML +
        '<table><tr' + (mode === 'ordinary' ? '' : ' data-hwp-grid-row="true"') + '><td>서식</td></tr></table>';
      const layout = await createPrintLayout(html, settings);
      try {
        const sheets = layout.element.querySelectorAll('.print-page'), header = sheets[1].querySelector('.print-header')!;
        out.push([sheets.length, sheets[0].querySelector('.print-header')!.textContent, header.textContent,
          header.childElementCount, header.getBoundingClientRect().height, header.getBoundingClientRect().bottom <=
          sheets[1].querySelector('table')!.getBoundingClientRect().top]);
      } finally { layout.dispose(); }
    }
    return out;
  });
  expect(result[0]).toEqual([2, '', '별지', 2, 18, true]);
  expect(result.slice(1).map(row => row[4])).toEqual([36, 36, 36]);
});

test('a uniform HWP body grid keeps its actual pitch when a page gap splits the paragraph', async ({ page }) => {
  await page.goto('/');
  const observed = await page.evaluate(async () => {
    const { measureParagraphLines } = await import('/src/editor-lines.ts');
    const root = document.createElement('div');
    root.className = 'tiptap';
    root.style.cssText = 'position:fixed;left:-10000px;top:0;width:180px;padding:0';
    root.innerHTML = '<p data-hwp-body-layout="mixed-top" data-hwp-body-line="3 155 18.6667 29" ' +
      'style="margin:0;line-height:0;--hwp-body-ratio:1.55;--hwp-body-ink-offset:-5.16665px;font-size:14pt">' +
      '<span data-hwp-body-run="true">' + '일정한 줄 간격 '.repeat(10) + '</span></p>';
    document.body.append(root);
    try {
      const p = root.querySelector('p')!;
      const inspect = () => {
        const lines = measureParagraphLines({ posAtDOM: () => 0 }, p, (v: number) => v);
        const box = p.getBoundingClientRect(), pitch = box.height / lines.length;
        const error = Math.max(...lines.map((l, i) => Math.abs(l.top - l.before - box.top - i * pitch)));
        return { count: lines.length, pitch, error };
      };
      const fixed = inspect();
      p.dataset.hwpBodyLine = '3 155 18.6667 35';
      const changed = inspect();
      p.dataset.hwpBodyLine = '3 155 18.6667 29';
      p.style.paddingTop = '6px';
      return [fixed, changed, inspect()];
    } finally { root.remove(); }
  });
  expect(observed[0].count).toBeGreaterThan(2);
  expect(observed[0].pitch).toBeCloseTo(28.93, 1);
  expect(observed[0].error).toBeLessThan(.01);
  for (const changed of observed.slice(1)) expect(changed.error).toBeGreaterThan(1);
});

test('Windows editor releases the measured two-column heading as soon as the user types', async ({ page }) => {
  await page.goto('/');
  const root = page.locator('.document-stack .ProseMirror');
  const result = await root.evaluate(async element => {
    const { encodeHwpBodyLine } = await import('/src/hwp-body-line.ts');
    const { hwpWrapFingerprint } = await import('/src/hwp-text-advances.ts');
    const editor = (element as HTMLElement & { editor: import('@tiptap/core').Editor }).editor;
    const file = 'url("/src/assets/fonts/texgyreadventor-regular.otf")';
    const high = new FontFace('Mixed High', file, { ascentOverride: '115%', descentOverride: '34%', lineGapOverride: '0%' });
    const low = new FontFace('Mixed Low', file, { ascentOverride: '78%', descentOverride: '22%', lineGapOverride: '0%' });
    const prior = Object.getOwnPropertyDescriptor(window, 'wordDesktop');
    const settle = async () => { for (let i = 0; i < 7; i++) await new Promise(requestAnimationFrame); };
    try {
      Object.defineProperty(window, 'wordDesktop', { value: { platform: 'win32' }, configurable: true });
      for (const face of [high, low]) { document.fonts.add(face); await face.load(); }
      const runs = [['Mixed High', '18px', '19.'], ['Mixed Low', '15.33px', ' Which of the following?']];
      const text = runs.map(r => r[2]).join('');
      const write = (width: number) => {
        const measured = { width, fingerprint: hwpWrapFingerprint(text) };
        const attrs = { hwpBodyLine: encodeHwpBodyLine({ percent: 130, font: 18, base: 23.4, columnSingle: measured }),
          firstLineIndent: '-15px', textAlign: 'justify', paragraphSize: '18px', lineSpacing: '23.4px', spaceBefore: '0px', spaceAfter: '0px' };
        const content = runs.map(([fontFamily, fontSize, text]) => ({ type: 'text', text,
          marks: [{ type: 'textStyle', attrs: { fontFamily, fontSize } }] }));
        editor.chain().setMeta('addToHistory', false).setContent({ type: 'doc', content: [
          { type: 'columnGroup', attrs: { count: 2, space: 12, balance: false }, content: [
            { type: 'paragraph', attrs, content }, { type: 'columnBreak' }, { type: 'paragraph' },
          ] },
        ] }).run();
      };
      write(500);
      await settle();
      const title = () => element.querySelector<HTMLElement>('[data-column-count] > p')!;
      write(parseFloat(getComputedStyle(title()).width) + 15);
      await settle();
      const before = title().dataset.hwpEditorMixedPitch, height = title().style.height;
      const selection = editor.state.selection.from;
      editor.view.dispatch(editor.state.tr.insertText('x', 3).setMeta('addToHistory', false));
      const immediate = title().style.height;
      await settle();
      return { before, height, selection, immediate, after: title().style.height, edited: title().textContent };
    } finally {
      if (prior) Object.defineProperty(window, 'wordDesktop', prior);
      else Reflect.deleteProperty(window, 'wordDesktop');
      document.fonts.delete(high);
      document.fonts.delete(low);
    }
  });
  expect(result).toMatchObject({ before: 'true', height: '23.4px', immediate: '', after: '', edited: '1x9. Which of the following?' });
});

test('a continuous section needs a measured line at each page edge to advance before the new story', async ({ page }) => {
  await page.goto('/');
  const result = await page.evaluate(async () => {
    const { applyHwpFlow } = await import('/src/hwp/import-flow.ts');
    return [false, true].map(windows => ['next', 'same', 'space', 'blank', 'lower', 'explicit', 'width', 'other'].map(mode => {
      const t = document.createElement('template');
      const section = document.createElement('div');
      section.dataset.sectionPage = JSON.stringify({ breakType: mode === 'other' ? 'nextPage' : 'continuous' });
      t.innerHTML = '<p data-hwp-guide="0 710 14 340 1 30 610">기존 조항</p>' +
        '<p data-hwp-guide="0 ' + (mode === 'space' ? 745 : 780) + ' 15 0 0 30 610" data-hwp-body-bottom="800"></p>' +
        (mode === 'explicit' ? '<div data-page-break="true"></div>' : '') + section.outerHTML +
        '<p data-hwp-guide="' + (mode === 'same' ? 0 : 1) + ' ' + (mode === 'lower' ? 50 : 32) +
        ' 15 570 2 30 ' + (mode === 'width' ? 650 : 610) + '">' + (mode === 'blank' ? '' : '다음 쪽 서명 안내') + '</p>';
      const cuts = applyHwpFlow(t.content, windows);
      return [cuts ?? [], t.content.querySelectorAll('[data-page-break]').length,
        !!t.content.querySelector('[data-page-break] + [data-section-page]')];
    }));
  });
  for (const values of result) {
    expect(values[0]).toEqual([[2], 1, true]);
    expect(values[5]).toEqual([[], 1, true]);
    for (const i of [1, 2, 3, 4, 6, 7]) expect(values[i]).toEqual([[], 0, false]);
  }
});

test('the blank start of an HWP title cell stays on the previous sheet without its heading', async ({ page }) => {
  await page.goto('/');
  const result = await page.evaluate(async () => {
    const { applyHwpFlow } = await import('/src/hwp/import-flow.ts');
    return [false, true].map(windows => ['source', 'noProof', 'border', 'typed', 'short', 'picture', 'unmerged'].map(mode => {
      const t = document.createElement('template');
      t.innerHTML = '<p data-hwp-guide="0 704 14 450 1 30 610">이전 양식</p>' +
        '<table data-hwp-guide="0 ' + (mode === 'short' ? 720 : 760) + ' 25 600 0 30 610" data-hwp-body-bottom="800"' +
        (mode === 'noProof' ? '' : ' data-hwp-blank-title="true"') + '><tr data-row-split="allow">' +
        '<td colspan="' + (mode === 'unmerged' ? 1 : 2) + '" style="border:none;border-bottom:1px solid black;' +
        (mode === 'border' ? 'border-top:1px solid black' : '') + '"><p style="line-height:16px">' +
        (mode === 'typed' ? '기입' : '') + '</p><p>부록</p><p>제목' + (mode === 'picture' ? '<img>' : '') +
        '</p></td></tr><tr><td>왼쪽</td><td>오른쪽</td></tr></table>';
      const original = t.content.textContent;
      const targets = applyHwpFlow(t.content, windows);
      return [targets ?? [], !!t.content.querySelector('p:empty + [data-page-break] + table'),
        t.content.querySelectorAll('p').length, t.content.textContent === original, !!t.content.querySelector('[data-hwp-blank-title]')];
    }));
  });
  for (const values of result) {
    expect(values[0]).toEqual([[2], true, 4, true, false]);
    for (const rejected of values.slice(1)) expect(rejected).toEqual([[], false, 4, true, false]);
  }
});

test('a scaled number with one trailing space in a right-aligned HWP grid retains its literal and one baseline on Windows', async ({ page }) => {
  await page.goto('/');
  const result = await page.evaluate(async () => {
    const { layoutHwpCellLines } = await import('/src/hwp-cell-line-metrics.ts');
    const target = document.createElement('div');
    const prior = Object.getOwnPropertyDescriptor(window, 'wordDesktop');
    const run = document.createElement('span');
    run.style.cssText = 'font:14px monospace;white-space:pre';
    run.textContent = '22,286';
    document.body.append(run, target);
    try {
      const width = run.getBoundingClientRect().width + 2;
      return ['win32', 'darwin', 'linux', 'android'].map(platform => {
        Object.defineProperty(window, 'wordDesktop', { value: { platform }, configurable: true });
        return ['plain', 'left', 'typed', 'scale', 'underline', 'more', 'narrow'].map(mode => {
          const text = mode === 'typed' ? '22 286 ' : mode === 'more' ? '22,286  ' : '22,286 ';
          target.innerHTML = '<table><tr><td><p data-hwp-cell-line="1 Percent 14 22.4 14 14" style="margin:0;font:14px monospace;' +
            'word-break:break-all;white-space:break-spaces;width:' + (mode === 'narrow' ? width / 2 : width) +
            'px;text-align:' + (mode === 'left' ? 'left' : 'right') + '"><span style="--word-character-scale:' +
            (mode === 'scale' ? 100 : 90) + '">' + (mode === 'underline' ? '<u>' + text + '</u>' : text) + '</span></p></td></tr></table>';
          const p = target.querySelector('p')!;
          const initial = p.offsetHeight;
          layoutHwpCellLines(target);
          layoutHwpCellLines(target);
          return { literal: p.textContent === text, fold: p.style.whiteSpace === 'normal', height: p.offsetHeight, initial };
        });
      });
    } finally {
      target.remove();
      run.remove();
      if (prior) Object.defineProperty(window, 'wordDesktop', prior);
      else Reflect.deleteProperty(window, 'wordDesktop');
    }
  });
  for (const row of result) expect(row.every(r => r.literal)).toBe(true);
  const [windows, ...others] = result;
  expect(windows.map(r => r.fold)).toEqual([true, false, false, false, false, false, true]);
  expect(windows[0].initial).toBeGreaterThan(14);
  expect(windows[0].height).toBe(14);
  expect(windows[6].height).toBeGreaterThan(14);
  expect(others.flat().some(r => r.fold)).toBe(false);
});

test('only a Windows split cell matches the leading face when setting a measured soft break', async ({ page }) => {
  await page.goto('/');
  const result = await page.evaluate(async () => {
    const { preserveHwpCellLinesBeforeSplit } = await import('/src/hwp-source-cell-lines');
    const { hwpWrapFingerprint } = await import('/src/hwp-text-advances');
    const root = document.createElement('div');
    root.className = 'print-page';
    const text = 'abcdefghijklmnopq';
    root.innerHTML = '<table data-hwp-table-continuation="true" style="table-layout:fixed;width:94px;border-collapse:collapse">' +
      '<tr><td style="padding:0;border:0"><p data-hwp-source-spaces="true" ' +
      'style="font:16px/24px 휴먼명조,HY견명조;word-break:break-all;margin:0"><span style="font-family:휴먼명조"><span style="font-family:Courier New,monospace">' +
      text + '</span></span></p></td></tr></table>';
    const p = root.querySelector('p')!, row = root.querySelector('tr')!;
    p.dataset.hwpSourceWrap = JSON.stringify({ fingerprint: hwpWrapFingerprint(text), ends: [8, text.length],
      cellWidth: { outer: 94, text: 94 } });
    document.body.append(root);
    try {
      return ['win32', 'darwin', 'linux', 'android', 'regular', 'edited'].map(mode => {
        const platform = ['edited', 'regular'].includes(mode) ? 'win32' : mode;
        Object.defineProperty(window, 'wordDesktop', { value: platform === 'android' ? undefined : { platform }, configurable: true });
        Object.defineProperty(navigator, 'userAgent', { value: platform === 'android' ? 'Android 14' : 'Mozilla/5.0', configurable: true });
        if (mode === 'regular') delete row.dataset.hwpSplitRowMinimum;
        else row.dataset.hwpSplitRowMinimum = JSON.stringify({ height: 48, fragment: 24, widths: [94], fingerprint: '1'.repeat(16) });
        if (mode === 'edited') p.firstElementChild!.textContent = text + '!';
        const original = p.innerHTML, undo = preserveHwpCellLinesBeforeSplit(p);
        const wrapped = p.querySelector('wbr') !== null;
        const family = wrapped ? p.querySelector('span')!.style.fontFamily : '';
        undo?.();
        return [wrapped, family, original === p.innerHTML];
      });
    } finally { root.remove(); }
  });
  expect(result).toEqual([[true, '휴먼명조', true], ...Array(4).fill([true, '', true]), [false, '', true]]);
});

test('a measured continuation without a fixed page split keeps the first authored run face on Windows', async ({ page }) => {
  await page.goto('/');
  const output = await page.evaluate(async () => {
    const { createPrintLayout } = await import('/src/print-layout.ts');
    const { defaultPage } = await import('/src/types.ts');
    const { hwpWrapFingerprint } = await import('/src/hwp-text-advances.ts');
    const text = 'Alpha Beta';
    const proof = { fingerprint: hwpWrapFingerprint(text), ends: [5, 9],
      cellInk: { outer: 90, textWidth: 80, scale: 95, indent: 0, fonts: ['Palatino Linotype', '휴먼명조'],
        styles: [[6, 0, 24, 0], [10, 1, 24, 0]], words: [[5, 300], [6, 40], [10, 240]], lines: [6, 10] } };
    const values = [];
    for (const mode of ['win32', 'darwin', 'linux', 'android', 'text', 'grid', 'font']) {
      const platform = ['text', 'grid', 'font'].includes(mode) ? 'win32' : mode;
      Object.defineProperty(window, 'wordDesktop', { value: platform === 'android' ? undefined : { platform }, configurable: true });
      Object.defineProperty(navigator, 'userAgent', { value: platform === 'android' ? 'Android 14' : 'Mozilla/5.0', configurable: true });
      const root = document.createElement('div');
      root.innerHTML = '<table><tr><th>구분</th></tr><tr><td><p data-hwp-cell-line="1 Percent 16 22.4 16 22.4" ' +
        'style="line-height:22.4px;font-family:휴먼명조,Palatino Linotype"><span style="font-family:Palatino Linotype">Alpha </span>' +
        '<span style="font-family:휴먼명조">Beta</span></p></td></tr></table>';
      if (mode !== 'grid') root.querySelector('table')!.dataset.hwpCenteredBorders = 'continuation';
      const p = root.querySelector('p')!;
      if (mode === 'text') p.lastElementChild!.textContent = 'Delta';
      if (mode === 'font') p.querySelector('span')!.style.fontFamily = 'Arial';
      p.dataset.hwpSourceWrap = JSON.stringify(proof);
      const layout = await createPrintLayout(root.innerHTML, defaultPage);
      try {
        const copy = layout.element.querySelector<HTMLParagraphElement>('.print-content td p')!;
        values.push([copy.style.fontFamily.includes(','), copy.style.fontFamily.includes('Palatino'), copy.textContent === p.textContent]);
      } finally { layout.dispose(); }
    }
    return values;
  });
  expect(output).toEqual([[false, true, true], ...Array(6).fill([true, true, true])]);
});

test('shared HWP body gaps use DOCX twips without rounding a measured pitch, a column or cell', async ({ page }) => {
  await page.goto('/');
  const values = await page.evaluate(async () => {
    const { applyHwpFlow } = await import('/src/hwp/import-flow.ts');
    return [false, true].map(windows => {
      const root = document.createElement('template');
      const normal = '<p style="text-align:justify;margin:5.32px 0 6.65px;line-height:34.13px">일반 문단</p>';
      root.innerHTML = normal + normal.replace('<p ', '<p data-hwp-body-line="2 160 20 34.13" ') +
        '<table><tr><td>' + normal + '</td></tr></table><div data-column-count="2">' + normal + '</div>';
      applyHwpFlow(root.content, windows);
      return [...root.content.querySelectorAll('p')].map(p =>
        [p.style.marginTop, p.style.marginBottom, p.style.lineHeight].map(s => Number(parseFloat(s).toFixed(4))));
    });
  });
  for (const initial of values) expect(initial).toEqual([
    [5.3333, 6.6667, 34.1333], [5.3333, 6.6667, 34.13], [5.32, 6.65, 34.13], [5.32, 6.65, 34.13],
  ]);
});

test('moving a whole HWP paragraph keeps collapsed margins from accumulating on later sheets', async ({ page }) => {
  await page.goto('/');
  const results = await page.evaluate(async () => {
    const { paginateParagraph } = await import('/src/editor-paragraph-pagination.ts');
    const root = document.createElement('div');
    root.innerHTML = '<p style="margin:0 0 8px">앞 문단</p>' +
      '<p style="margin:5px 0 0;font:14px/20px sans-serif">첫 줄<br>둘째 줄</p>';
    document.body.append(root);
    const paragraph = root.lastElementChild as HTMLParagraphElement;
    const view = { posAtDOM: () => 2 } as unknown as import('@tiptap/pm/view').EditorView;
    const measure = (display: string) => {
      root.style.cssText = 'display:' + display + ';flex-direction:column';
      const before = paragraph.getBoundingClientRect().top;
      const flow = paginateParagraph(view, paragraph, { origin: before - 144, scale: 1, top: 10, bottom: 10,
        height: 160, extra: 0, removed: [], wrappingAnchors: true })!;
      const spacer = (flow.decorations[0] as any).type.toDOM() as HTMLElement;
      paragraph.before(spacer);
      const displacement = paragraph.getBoundingClientRect().top - before;
      spacer.remove();
      return { displacement, expected: flow.extra };
    };
    try { return [measure('block'), measure('flex')]; } finally { root.remove(); }
  });
  for (const result of results) {
    expect(result.expected).toBeGreaterThan(40);
    expect(result.displacement).toBeCloseTo(result.expected, 1);
  }
});

test('Windows editor measures a continued serif label without altering the saved font pair', async ({ page }) => {
  await page.goto('/');
  const values = await page.locator('.document-stack .ProseMirror').evaluate(async element => {
    const { hwpWrapFingerprint } = await import('/src/hwp-text-advances.ts');
    const editor = (element as HTMLElement & { editor: import('@tiptap/core').Editor }).editor;
    const prior = Object.getOwnPropertyDescriptor(window, 'wordDesktop');
    const proof = JSON.stringify({ row: 1, rows: 3, bodyWidth: 600, bodyHeight: 700, tableTop: 0, cells: ['0'.repeat(16), '1'.repeat(16)] });
    const text = '예산의 편성과 집행';
    const paragraph = (value: string, wrapped = false) => ({
      type: 'paragraph', attrs: {
        paragraphFont: '휴먼명조, Palatino Linotype', paragraphSize: '16px', lineSpacing: '22.4px',
        hwpCellLine: '1 Percent 16 22.4 16 22.4',
        hwpSourceWrap: wrapped ? JSON.stringify({ fingerprint: hwpWrapFingerprint(text), ends: [3, 8] }) : null,
      }, content: [{ type: 'text', text: value, marks: [{ type: 'textStyle', attrs: { fontFamily: '휴먼명조',
        fontSize: '16px', hwpLatinFont: JSON.stringify(['휴먼명조', 'HCI Poppy']) } }] }],
    });
    const run = async (platform: string, continued: boolean, edited = false) => {
      Object.defineProperty(window, 'wordDesktop', { value: { platform }, configurable: true });
      const label = paragraph(edited ? '항목 A' : '항목'), body = paragraph(edited ? text + ' 추가' : text, true);
      const rows = [label, body, paragraph('총계')].map((p, i) => ({ type: 'tableRow',
        content: [p, paragraph('비고')].map(content => ({ type: i ? 'tableCell' : 'tableHeader', content: [content] })) }));
      editor.chain().setMeta('addToHistory', false).setContent({ type: 'doc', content: [
        { type: 'table', attrs: { hwpTableContinuation: continued ? proof : null }, content: rows }, { type: 'paragraph' },
      ] }).run();
      for (let i = 0; i < 7; i++) await new Promise(requestAnimationFrame);
      const first = element.querySelector<HTMLElement>('th p')!, other = element.querySelector<HTMLElement>('td p')!;
      const original = editor.getJSON().content![0].content![0].content![0].content![0].attrs?.paragraphFont;
      return [first.hasAttribute('data-hwp-cell-serif'), other.hasAttribute('data-hwp-cell-serif'),
        original, first.style.fontFamily.includes('Palatino'), first.textContent === label.content[0].text];
    };
    try {
      return [await run('win32', true), await run('win32', true, true), await run('win32', false),
        await run('darwin', true), await run('linux', true), await run('android', true)];
    } finally {
      if (prior) Object.defineProperty(window, 'wordDesktop', prior);
      else Reflect.deleteProperty(window, 'wordDesktop');
    }
  });
  expect(values).toEqual([true, false, false, false, false, false].map(v =>
    [v, v, '휴먼명조, Palatino Linotype', true, true]));
});

test('exact cell text above a small blank keeps its Word pitch across conversion', async ({ page }) => {
  await page.goto('/');
  const result = await page.evaluate(async () => {
    const { defaultPage } = await import('/src/types.ts');
    const { importEditableHwp } = await import('/src/hwp/editing.ts');
    const { editorExtensions } = await import('/src/extensions.ts');
    const { generateHTML } = await import('/node_modules/@tiptap/core/dist/index.js');
    const html = '<table>' + ['source', 'ordinary', 'typed', 'forced', 'fixed', 'plain'].map(mode =>
      '<tr ' + (mode === 'plain' ? '' : 'data-hwp-grid-row="true"') +
      (mode === 'fixed' ? '' : ' data-row-split="allow"') + '><td>' +
      '<p style="line-height:16.7px">본문</p><p style="line-height:' + (mode === 'ordinary' ? '16' : '1.3') + 'px">' +
      (mode === 'typed' ? '편집' : mode === 'forced' ? '<br>' : '') + '</p></td></tr>').join('') + '</table>';
    const doc = importEditableHwp({ html, page: defaultPage, warnings: [] }, 'table.hwpx');
    const root = document.createElement('div');
    root.innerHTML = generateHTML(doc.content, editorExtensions);
    return [...root.querySelectorAll<HTMLElement>('td > p:first-child')].map(p => parseFloat(p.style.lineHeight));
  });
  expect(result[0]).toBeCloseTo(251 / 15, 4);
  expect(result.slice(1)).toEqual(Array(5).fill(16.7));
});

test('Windows uses the DOCX paragraph face for a verified one-line cell and repeated Korean header', async ({ page }) => {
  await page.goto('/');
  const values = await page.evaluate(async () => {
    const { createPrintLayout } = await import('/src/print-layout');
    const { defaultPage } = await import('/src/types');
    const { hwpWrapFingerprint } = await import('/src/hwp-text-advances');
    const run = '<span data-hwp-latin-font=\'["휴먼명조","HCI Poppy"]\' style="font-family:휴먼명조">';
    const opening = '<p data-hwp-korean-serif-strut="true" data-hwp-cell-line="1 Percent 16 22.4 16 22.4" ' +
      'style="font-family:휴먼명조,Palatino Linotype;line-height:22.4px">';
    const result = [];
    for (const mode of ['win32', 'darwin', 'linux', 'android', 'unverified', 'changed']) {
      const platform = ['unverified', 'changed'].includes(mode) ? 'win32' : mode;
      Object.defineProperty(window, 'wordDesktop', { value: platform === 'android' ? undefined : { platform }, configurable: true });
      Object.defineProperty(navigator, 'userAgent', { value: platform === 'android' ? 'Android 14' : 'Mozilla/5.0', configurable: true });
      const root = document.createElement('div');
      root.innerHTML = '<table data-hwp-centered-borders="continuation"><tr><th>' + opening + run + '항목</span></p></th></tr>' +
        '<tr><td>' + opening + run + 'Alpha Beta</span></p></td></tr></table>';
      if (mode !== 'unverified') root.querySelector('table')!.dataset.hwpHeaderEdge = 'true';
      const p = root.querySelector<HTMLParagraphElement>('td p')!;
      p.dataset.hwpSourceWrap = JSON.stringify({ fingerprint: hwpWrapFingerprint('Alpha Beta'), ends: [9],
        cellInk: { outer: 90, textWidth: 80, scale: 95, indent: 0, fonts: ['휴먼명조'], lines: [10],
          styles: [[10, 0, 24, 0]], words: [[5, 300], [6, 40], [10, 240]] } });
      if (mode === 'changed') {
        p.firstElementChild!.textContent = 'Alpha Delta';
        root.querySelector('th span')!.textContent = 'Title';
      }
      const layout = await createPrintLayout(root.innerHTML, defaultPage);
      try {
        result.push([...layout.element.querySelectorAll<HTMLParagraphElement>('.print-content :is(td,th) > p')]
          .map(e => e.style.fontFamily === '휴먼명조'));
      } finally { layout.dispose(); }
    }
    return result;
  });
  expect(values).toEqual([[true, true], ...Array(5).fill([false, false])]);
});

test('a one-line HWP paragraph retains its own top gap only on the recorded sheet after DOCX', async ({ page }) => {
  await page.goto('/');
  const result = await page.evaluate(async () => {
    const { hwpWrapFingerprint, normalizeHwpWrapText } = await import('/src/hwp-text-advances.ts');
    const { editorLineTopGap } = await import('/src/hwp-body-end-editor.ts');
    const { defaultPage } = await import('/src/types.ts');
    const { importEditableHwp } = await import('/src/hwp/editing.ts');
    const { exportDocx, importFile } = await import('/src/document-io.ts');
    const text = '이 문장은 새 쪽의 첫 줄로 시작합니다';
    const p = document.createElement('p');
    p.textContent = text;
    p.dataset.exactLineHeight = 'true';
    p.dataset.hwpBodyLine = '1 150 20 30';
    p.dataset.hwpSourceWrap = JSON.stringify({ fingerprint: hwpWrapFingerprint(text),
      ends: [normalizeHwpWrapText(text).length], authoredNativeLine: {
        origin: { page: 2, x: 75, y: 106 }, hanging: 40, width: 600, size: 20,
        pitch: 30, ascent: 16, top: 6, typography: 'a'.repeat(16),
      } });
    p.style.cssText = 'font-size:15pt;margin:6px 0 0 40px;text-indent:-40px;line-height:30px;text-align:justify';
    const doc = importEditableHwp({ html: p.outerHTML, page: defaultPage, warnings: [] }, 'first-line.hwp');
    const saved = await importFile(new File([await exportDocx(doc)], 'first-line.docx'));
    const root = document.createElement('div');
    root.className = 'tiptap';
    root.style.cssText = 'position:absolute;top:0;left:0;width:600px;padding:0;transform:scale(.8)';
    root.innerHTML = saved.html!;
    document.body.append(root);
    try {
      const line = root.querySelector('p')!;
      const gap = (sheet = 2, top = 100) => editorLineTopGap(line, sheet, top, .8);
      const output = [gap(), gap(1), gap(2, 90)];
      root.style.width = '590px';
      output.push(gap());
      root.style.width = '600px';
      line.append(' 수정');
      return [...output, gap()];
    } finally { root.remove(); }
  });
  expect(result).toEqual([6, 0, 0, 0, 0]);
});

test('page gaps ignore a single layout unit until either content or geometry changes', async ({ page }) => {
  await page.goto('/');
  const result = await page.locator('.document-stack .ProseMirror').evaluate(async root => {
    const { documentScale } = await import('/src/document-scale');
    const editor = (root as HTMLElement & { editor: import('@tiptap/core').Editor }).editor;
    editor.chain().setMeta('addToHistory', false).setContent({ type: 'doc', content: [
      { type: 'paragraph', content: [{ type: 'text', text: '앞쪽' }] }, { type: 'pageBreak' },
      { type: 'paragraph', content: [{ type: 'text', text: '뒤쪽' }] },
    ] }).run();
    await document.fonts.ready;
    const settle = async () => { for (let i = 0; i < 5; i++) await new Promise(requestAnimationFrame); };
    await settle();
    const original = Element.prototype.getBoundingClientRect;
    const gap = () => parseFloat(root.querySelector<HTMLElement>('.page-break')!.style.height);
    const scale = documentScale(root as HTMLElement);
    let shift = 0, probes = 0;
    Element.prototype.getBoundingClientRect = function () {
      const box = original.call(this);
      if (!this.classList.contains('page-break') || !root.contains(this) ||
          !root.classList.contains('pagination-measuring-cells')) return box;
      probes++;
      return new DOMRect(box.x, box.y + shift * scale, box.width, box.height);
    };
    try {
      const values = [gap()];
      for (const delta of [1 / 64, 0, 1 / 64, 2, 2 + 1 / 64]) {
        shift = delta;
        editor.view.dispatch(editor.state.tr.setMeta('addToHistory', false));
        await settle();
        values.push(gap());
      }
      // Editing the trailing paragraph keeps the page break at the same
      // position. Its next measurement should still discard the old gap.
      editor.view.dispatch(editor.state.tr.insertText('!', editor.state.doc.content.size - 1));
      await settle();
      return { values, edited: gap(), probes };
    } finally {
      Element.prototype.getBoundingClientRect = original;
    }
  });
  expect(result.probes).toBeGreaterThanOrEqual(6);
  const [initial, low, high, again, changed, tiny] = result.values;
  expect(initial).toBeGreaterThan(100);
  expect([low, high, again]).toEqual([initial, initial, initial]);
  expect(initial - changed).toBeCloseTo(2, 1);
  expect(tiny).toBe(changed);
  expect(result.edited).toBeLessThan(changed);
});

test('portable continued-row struts require an intact multi-line cell and its own source width', async ({ page }) => {
  await page.goto('/');
  const values = await page.evaluate(async () => {
    const { matchHwpCellStruts } = await import('/src/hwp-cell-line-metrics');
    const { hwpWrapFingerprint } = await import('/src/hwp-text-advances');
    const text = '작업 범위 첨부 자료';
    const modes = ['original', 'wider', 'edited', 'first face', 'no cut', 'one line', 'nested'];
    return ['darwin', 'linux', 'android'].map(platform => {
      Object.defineProperty(window, 'wordDesktop', { value: { platform }, configurable: true });
      return modes.map(mode => {
        const root = document.createElement('div');
        root.innerHTML = '<table data-hwp-table-continuation="1"><tr><td></td></tr></table>';
        if (mode === 'nested') root.querySelector('td')!.innerHTML = '<table><tr><td></td></tr></table>';
        const row = [...root.querySelectorAll('tr')].at(-1)!;
        if (mode !== 'no cut') row.dataset.hwpSplitRowMinimum = '1';
        const cell = row.cells[0];
        cell.setAttribute('colwidth', mode === 'wider' ? '125' : '110');
        cell.innerHTML = '<p data-hwp-cell-line="1 Percent 16 22.4 16 22.4" ' +
          'style="font-family:휴먼명조, Palatino Linotype;line-height:22.4px"><span style="font-family:' +
          (mode === 'first face' ? '바탕' : '휴먼명조') + '">' + text + (mode === 'edited' ? ' 추가' : '') + '</span></p>';
        const p = cell.querySelector('p')!;
        p.dataset.hwpSourceWrap = JSON.stringify({ fingerprint: hwpWrapFingerprint(text),
          ends: mode === 'one line' ? [8] : [4, 8], cellWidth: { outer: 110, text: 100 } });
        const initial = p.innerHTML;
        matchHwpCellStruts(root);
        return [!p.style.fontFamily.includes('Palatino'), p.innerHTML === initial];
      });
    });
  });
  for (const byMode of values) expect(byMode).toEqual([true, false, false, false, false, false, false].map(v => [v, true]));
});
