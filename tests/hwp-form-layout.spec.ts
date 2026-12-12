import { test, expect } from '@playwright/test';

test('a heading can start after a page-relative picture or a short leading empty line', async ({ page }) => {
  await page.goto('/');
  const result = await page.evaluate(async () => {
    const { applyHwpFlow } = await import('/src/hwp/import-flow.ts');
    const t = document.createElement('template');
    t.innerHTML = '<p data-hwp-guide="0 790 16 250 1 50 640">Question</p>' +
      '<p data-hwp-guide="1 50 16 240 1 50 640" data-hwp-prior-picture="true">' +
      '<img data-image-floating="{}"><span>New chapter</span></p>' +
      '<p data-hwp-guide="2 50 10 0 0 50 640"></p><p data-hwp-guide="2 60 16 200 1 50 640">Next title</p>';
    const targets = applyHwpFlow(t.content);
    return [targets, [...t.content.children].map(el => el.hasAttribute('data-page-break') ? 'break' :
      el.querySelector('img') ? 'picture' : el.textContent), t.innerHTML.includes('data-hwp-prior-picture')];
  });
  expect(result).toEqual([[2, 3], ['Question', 'picture', 'break', 'New chapter', 'break', '', 'Next title'], false]);
});

test('headings stored after a table move only with matching native baselines', async ({ page }) => {
  await page.goto('/');
  const result = await page.evaluate(async () => {
    const { applyHwpFlow } = await import('/src/hwp/import-flow.ts');
    return [700, 730, 815].map(y => {
      const t = document.createElement('template');
      t.innerHTML = '<table data-hwp-guide="0 730 70 640 0 50 640" data-hwp-body-bottom="800">' +
        '<tr><td>Content</td></tr></table><p style="line-height:30px" data-hwp-guide="0 ' +
        y + ' 16 200 1 50 640">Heading</p>';
      applyHwpFlow(t.content);
      return t.content.textContent;
    });
  });
  expect(result).toEqual(['HeadingContent', 'ContentHeading', 'ContentHeading']);
});

test('a page-sized worksheet keeps its full-width scan inside the host cell', async ({ page }) => {
  await page.goto('/');
  const result = await page.evaluate(async () => {
    const { applyHwpFlow } = await import('/src/hwp/import-flow.ts');
    const t = document.createElement('template');
    t.innerHTML = '<table data-hwp-guide="0 100 600 640 0 50 640" data-table-anchor="{}">' +
      '<tr style="height:590px"><td><p>Caption</p><p><img width="620" height="525"></p></td></tr></table>';
    const img = t.content.querySelector('img')!;
    img.dataset.imageFloating = JSON.stringify({ horizontalPosition: {relative:'page', offset:0},
      verticalPosition: {relative:'page', offset:10000}, wrap: { type:3 }, layoutInCell:false,
      allowOverlap:false, behindDocument:false, margins:{left:0,right:0,top:0,bottom:0} });
    applyHwpFlow(t.content);
    return [img.hasAttribute('data-image-floating'), t.content.textContent, img.closest('p')?.dataset.wordTextAlignment,
      Number(img.getAttribute('width')) / Number(img.getAttribute('height'))];
  });
  expect(result).toEqual([false, 'Caption', 'top', expect.closeTo(620 / 525, 5)]);
});

test('only a matching picture occupies a separate sheet between editable grids', async ({ page }) => {
  await page.goto('/');
  const result = await page.evaluate(async () => {
    const { applyHwpFlow } = await import('/src/hwp/import-flow.ts');
    return [[50, ''], [50, ' 1 300 35'], [80, ' 1 300 35']].map(([y, title]) => {
      const t = document.createElement('template');
      t.innerHTML = '<table data-hwp-guide="0 60 810 640 0 50 640" data-hwp-scan-sheet="2 620 250 50' + title + '">' +
        '<tr style="height:1800px"><td colspan="2"><p>Intro</p>' +
        '<table style="width:300px"><tr style="height:35px"><td>Title</td></tr></table>' +
        '<p><img width="620" height="250"></p>' +
        '<table><tr><td>Caption</td></tr></table><table><tr><td>Next</td></tr></table></td></tr></table>';
      const img = t.content.querySelector('img')!;
      img.dataset.imageFloating = JSON.stringify({ horizontalPosition: { relative: 'page', offset: 0 },
        verticalPosition: { relative: 'page', offset: Number(y) * 9525 }, wrap: { type: 3 }, layoutInCell: false,
        allowOverlap: false, behindDocument: false, margins: { left: 0, right: 0, top: 0, bottom: 0 } });
      const targets = applyHwpFlow(t.content);
      return [targets ?? [], [...t.content.children].filter(el => el.matches('table')).map(el => el.textContent),
        img.hasAttribute('data-image-floating'), t.content.querySelectorAll('img').length];
    });
  });
  expect(result).toEqual([
    [[3, 4], ['IntroTitleCaption', '', 'Next'], false, 1],
    [[2, 3, 4], ['Intro', 'TitleCaption', '', 'Next'], false, 1],
    [[], ['IntroTitleCaptionNext'], true, 1],
  ]);
});

test('a boxed heading is isolated from a following float only at a verified nested grid', async ({ page }) => {
  await page.goto('/');
  const result = await page.evaluate(async () => {
    const { applyHwpFlow } = await import('/src/hwp/import-flow.ts');
    return [90, 150].map(height => {
      const t = document.createElement('template');
      t.innerHTML = '<table data-hwp-guide="0 60 810 640 0 50 640" data-hwp-scan-sheet="3 620 250 50 1 300 35 1 600 90 210">' +
        '<tr style="height:2200px"><td colspan="2"><p>Intro</p>' +
        '<table style="width:300px"><tr style="height:35px"><td>Title</td></tr></table><p></p><p>Body</p>' +
        '<table style="width:600px"><tr style="height:' + height + 'px"><td>Grid</td></tr></table>' +
        '<p><img width="620" height="250"></p><table><tr><td>Caption</td></tr></table>' +
        '<table><tr><td>Next</td></tr></table></td></tr></table>';
      t.content.querySelector('img')!.dataset.imageFloating = JSON.stringify({
        horizontalPosition: { relative: 'page', offset: 0 }, verticalPosition: { relative: 'page', offset: 50 * 9525 },
        wrap: { type: 3 }, layoutInCell: false, allowOverlap: false, behindDocument: false,
        margins: { left: 0, right: 0, top: 0, bottom: 0 } });
      const targets = applyHwpFlow(t.content);
      return [targets, [...t.content.children].filter(el => el.matches('table')).map(el => el.textContent)];
    });
  });
  expect(result).toEqual([
    [[2, 3, 4, 5], ['Intro', 'TitleBody', 'GridCaption', '', 'Next']],
    [[2, 4, 5], ['Intro', 'TitleBodyGridCaption', '', 'Next']],
  ]);
});

test('native paragraph guides keep a title with the next page and never double an explicit break', async ({ page }) => {
  await page.goto('/');
  const result = await page.evaluate(async () => {
    const { applyHwpFlow } = await import('/src/hwp/import-flow.ts');
    const { previewEditableHwp } = await import('/src/hwp/editing.ts');
    const { defaultPage } = await import('/src/types.ts');
    const t = document.createElement('template');
    t.innerHTML = '<p data-hwp-guide="0 80 20 100 1 80 600">First</p>' +
      '<p data-hwp-guide="1 80 20 100 1 80 600" style="line-height:26px"><span style="font-size:16px">Second title</span></p>' +
      '<p data-hwp-guide="1 106 20 100 1 80 600">Second body</p>' +
      '<div data-page-break="true"></div><p data-hwp-guide="2 80 20 100 1 80 600">Third</p>';
    const pageTargets = applyHwpFlow(t.content);
    const title = t.content.querySelectorAll('p')[1];
    const source = { pageTargets, page: defaultPage, html: t.innerHTML, originalPages: 3, warnings: [] };
    const preview = await previewEditableHwp(source, 'headings.hwp');
    const redundant = await previewEditableHwp({ ...source, originalPages: 2, pageTargets: [1, 0] }, 'already.hwp');
    return [pageTargets, title.style.lineHeight, title.style.marginBottom, preview.editorPages, redundant.editorPages,
      preview.html.includes('data-hwp-guide'), redundant.html.match(/data-page-break/g)?.length];
  });
  expect(result).toEqual([[2, 0], '20px', '6px', 3, 2, false, 1]);
});

test('a native line boundary inside cell padding spaces preserves the text and indent', async ({ page }) => {
  await page.goto('/');
  const result = await page.evaluate(async () => {
    const { applyHwpFlow } = await import('/src/hwp/import-flow.ts');
    const t = document.createElement('template');
    const text = '가나다' + ' '.repeat(16) + '라마바';
    t.innerHTML = '<table><tr><td><p data-hwp-space-break="8 120"><span>' + text + '</span></p></td></tr></table>';
    applyHwpFlow(t.content);
    const p = t.content.querySelector('p')!;
    return [p.textContent === text, p.querySelector('br')?.nextSibling?.textContent, p.dataset.hwpSpaceBreak ?? null,
      p.dataset.hwpFitLine];
  });
  expect(result).toEqual([true, ' '.repeat(11) + '라마바', null, '120 2 spaces']);
});

test('inline tables preserve both measured gaps without changing unrelated drawing paragraphs', async ({ page }) => {
  await page.goto('/');
  const result = await page.evaluate(async () => {
    const { applyHwpFlow, alignStackedIllustrations, restoreCellBackdrop } = await import('/src/hwp/import-flow.ts');
    const t = document.createElement('template');
    t.innerHTML = '<p data-hwp-guide="0 130 12 80 1 80 600" style="line-height:18px">Label</p>' +
      '<table data-hwp-inline-table-top="300" style="margin-bottom:5px" data-hwp-guide="0 152 40 500 0 80 600">' +
      '<tr><td><p><img height="100"></p></td></tr></table>' +
      '<p data-hwp-guide="0 200 12 80 1 80 600" style="margin-top:3px">After</p>' +
      '<p><img height="150" width="450"><img height="350" width="475"></p>';
    const root = t.content;
    applyHwpFlow(root);
    const pic = root.querySelector('td img') as HTMLImageElement;
    restoreCellBackdrop(pic);
    alignStackedIllustrations(root.lastElementChild!.firstElementChild as HTMLImageElement);
    return [root.querySelector('p')!.style.marginBottom, root.querySelector('table')!.style.marginBottom,
      !!pic.dataset.imageFloating, root.lastElementChild?.getAttribute('data-word-text-alignment')];
  });
  expect(result).toEqual(['4px', '8px', false, 'top']);
});

test('redrawing an anchored picture table keeps its resolved margins until the anchor changes', async ({ page }) => {
  await page.goto('/');
  const result = await page.evaluate(async () => {
    const { StudioTableView } = await import('/src/imported-format.ts');
    const { layoutTableAnchors } = await import('/src/table-anchor.ts');
    const root = document.createElement('div');
    root.className = 'document-stack';
    root.style.cssText = 'position:absolute;left:0;top:0;width:700px;padding-left:32px;zoom:1.25';
    root.innerHTML = '<div class="tableWrapper"><table><tbody><tr><td><p><img width="60" height="30"/></p></td></tr></tbody></table></div>';
    document.body.append(root);
    try {
      const dom = root.firstElementChild as HTMLElement, table = root.querySelector('table')!;
      const attrs = { tableAnchor: { x: 3.81, y: 2, bottom: 3.77, horizontal: 'margin', reference: 'paragraph' } };
      const apply = () => StudioTableView.prototype.applyFormat.call({ dom, table, node: { attrs } } as any);
      apply(); layoutTableAnchors(root);
      const initial = dom.style.cssText;
      const positions = new Set<number>();
      for (let i = 0; i < 5; i++) {
        apply(); positions.add(table.getBoundingClientRect().x);
        layoutTableAnchors(root); positions.add(table.getBoundingClientRect().x);
      }
      const stable = initial === dom.style.cssText && positions.size === 1;
      attrs.tableAnchor.x = 14;
      apply(); layoutTableAnchors(root);
      return [stable, parseFloat(dom.style.marginLeft), parseFloat(dom.style.marginTop)];
    } finally { root.remove(); }
  });
  expect(result).toEqual([true, 14, 2]);
});

test('a single HWP scan may extend into its own cell padding without consuming a neighbouring cell', async ({ page }) => {
  await page.goto('/');
  const result = await page.evaluate(async () => {
    const { cellRelativePicture, hwpPictureFitsCell } = await import('/src/floating-cell-relative.ts');
    const table = document.createElement('table');
    table.dataset.pageHeight = '1122';
    table.style.cssText = 'position:absolute;table-layout:fixed;width:638px;border-spacing:0';
    table.innerHTML = '<tr data-hwp-grid-row="true"><td style="padding:2px 7px"><p><img width="626" height="448"></p></td></tr>';
    document.body.append(table);
    try {
      const img = table.querySelector('img')!;
      img.dataset.imageFloating = JSON.stringify({ layoutInCell: true, wrap: { type: 1 },
        horizontalPosition: { relative: 'column', offset: 0 }, verticalPosition: { relative: 'page', offset: 0 } });
      const testWidth = (w: number) => { img.width = w; return !!cellRelativePicture(img, table); };
      const widths = [626, 631, 642].map(testWidth);
      const offsets = [-7, -12, 0].map(offset => hwpPictureFitsCell(img, table.rows[0].cells[0], 636, offset));
      img.after('caption');
      return [...widths, ...offsets, testWidth(626)];
    } finally { table.remove(); }
  });
  expect(result).toEqual([true, true, false, true, false, false, false]);
});

test('a page-anchored scan touching its HWP cell does not split the preceding heading', async ({ page }) => {
  await page.goto('/');
  const result = await page.evaluate(async () => {
    const { planFloatingLayout } = await import('/src/floating-layout.ts');
    const root = document.createElement('div');
    root.dataset.pageHeight = '1122';
    root.dataset.margin = '0';
    root.style.cssText = 'width:670px';
    root.innerHTML = '<p style="margin:0;line-height:20px">3. 교과서 20~21쪽(25분)</p>' +
      '<table style="table-layout:fixed;width:670px;border-spacing:0"><tr data-hwp-grid-row="true">' +
      '<td style="width:32px;padding:0"></td><td style="padding:2px 7px;height:480px">' +
      '<p style="margin:0"><img width="631" height="416"></p></td></tr></table>';
    document.body.append(root);
    try {
      const img = root.querySelector('img')!;
      img.dataset.imageFloating = JSON.stringify({ layoutInCell: false, wrap: { type: 1 },
        horizontalPosition: { relative: 'page', offset: 39 * 9525 },
        verticalPosition: { relative: 'page', offset: 19 * 9525 } });
      const plan = planFloatingLayout(root);
      const picture = plan.flatMap(p => p.pictures)[0];
      return [picture?.wrapCell?.tagName, plan.find(p => !p.index)?.widgets.length ?? 0];
    } finally { root.remove(); }
  });
  expect(result).toEqual(['TD', 0]);
});

test('native advances recover a narrow fallback heading and adjust only the padding of a label', async ({ page }) => {
  await page.goto('/');
  const result = await page.evaluate(async () => {
    const { fitMeasuredHwpLines } = await import('/src/hwp/editing.ts');
    const root = document.createElement('div');
    document.body.append(root);
    const text = ' '.repeat(40) + 'Name';
    root.innerHTML = '<p style="text-align:center;font:26px monospace;width:max-content"><span style="font-size:26px">Heading</span></p>' +
      '<p style="font:16px monospace;white-space:pre;width:max-content"><span style="font-size:16px">' + text + '</span></p>';
    const [heading, label] = root.querySelectorAll('p');
    const target = heading.getBoundingClientRect().width + 21;
    heading.dataset.hwpFitLine = '600 1 ' + target;
    label.dataset.hwpFitLine = '600 1 ' + (label.getBoundingClientRect().width + 120);
    fitMeasuredHwpLines(root);
    const ok = Math.abs(heading.getBoundingClientRect().width - target) < 1;
    root.remove();
    return [ok, label.textContent === text, label.children.length, label.lastElementChild?.textContent];
  });
  expect(result).toEqual([true, true, 2, 'Name']);
});

test('measured HWP lines only tighten a small overflow and remain editable', async ({ page }) => {
  await page.goto('/');
  const result = await page.evaluate(async () => {
    const { fitMeasuredHwpLines } = await import('/src/hwp/editing.ts');
    const root = document.createElement('div');
    document.body.append(root);
    const sample = document.createElement('span');
    sample.style.cssText = 'font-family:monospace;font-size:20px';
    sample.textContent = 'MMMMMMMMMM';
    root.append(sample);
    const width = sample.getBoundingClientRect().width / 2;
    sample.remove();
    const check = (space: number, lines: number, hardBreak = false) => {
      const p = document.createElement('p');
      p.style.cssText = `font:20px/32px monospace;width:${space}px;overflow-wrap:break-word;margin:0`;
      p.dataset.hwpFitLine = `${space} ${lines}`;
      p.append(sample.cloneNode(true));
      if (hardBreak) p.append(document.createElement('br'));
      root.replaceChildren(p);
      const before = p.offsetHeight;
      fitMeasuredHwpLines(root);
      const after = p.offsetHeight;
      const span = p.querySelector('span')!;
      const spacing = parseFloat(span.style.letterSpacing) || 0;
      span.textContent += sample.textContent;
      return { before, after, spacing, grew: p.offsetHeight > after, hint: p.hasAttribute('data-hwp-fit-line') };
    };
    const checks = [check(width - 3, 2), check(width + 3, 2), check(width / 2, 2),
      check(width - 3, 2, true), check(width - 3, 0)];
    root.remove();
    return checks;
  });
  expect(result[0]).toMatchObject({ before: 96, after: 64, grew: true });
  expect(result[0].spacing).toBeLessThan(0);
  expect(result[0].spacing).toBeGreaterThanOrEqual(-2.1);
  expect(result.slice(1).every(r => r.spacing === 0 && r.before === r.after)).toBe(true);
  expect(result.every(r => !r.hint)).toBe(true);
});

test('empty link ranges leave the original cell text unlinked and retain an empty paragraph', async ({ page }) => {
  await page.goto('/');
  const result = await page.evaluate(async () => {
    const { cellUrlHtml } = await import('/src/hwp/cell-content.ts');
    const start = { kind: 'fieldBegin', fieldType: 'HYPERLINK', offset: 0, fieldId: '4' };
    const end = { kind: 'fieldEnd', offset: 0, fieldId: '4' };
    const marker = '<!-- rhwp: 셀 안 Field -->';
    const line = '<p><span>Next line</span></p>';
    return [
      cellUrlHtml(marker, '', [start, end]),
      cellUrlHtml(line + marker, 'Next line', [start, end]),
      !!cellUrlHtml(line + marker, 'Different', [start, end]),
      !!cellUrlHtml(marker, '', [start, { ...end, fieldId: '5' }]),
      !!cellUrlHtml(marker + marker, '', [start, end]),
    ];
  });
  expect(result).toEqual(['<p></p>', '<p><span>Next line</span></p>', false, false, false]);
});

test('brightness and contrast affect only the requested copy of an embedded picture', async ({ page }) => {
  await page.goto('/');
  const pixels = await page.evaluate(async () => {
    const { rasterizeHwpObject } = await import('/src/hwp/object-preview.ts');
    const canvas = document.createElement('canvas');
    canvas.width = 20; canvas.height = 10;
    const ctx = canvas.getContext('2d')!;
    ctx.fillStyle = '#888'; ctx.fillRect(0, 0, 20, 10);
    const base64 = canvas.toDataURL().split(',')[1];
    const raw = JSON.stringify({ kind: 'leaf', bounds: { x: 0, y: 0, width: 20, height: 10 },
      previewPadding: 0, ops: [0, 1].map(i => ({
        type: 'image', mime: 'image/png', base64, brightness: i ? 0 : -25, contrast: i ? 0 : 55,
        bbox: { x: i * 10, y: 0, width: 10, height: 10 },
      })) });
    const image = new Image();
    image.src = await rasterizeHwpObject(raw, 20, 10);
    await image.decode();
    ctx.drawImage(image, 0, 0, 20, 10);
    return [5, 15].map(x => [...ctx.getImageData(x, 5, 1, 1).data]);
  });
  expect(pixels).toEqual([[0, 0, 0, 255], [136, 136, 136, 255]]);
});

test('two crops reuse one embedded scan without fetching external images', async ({ page }) => {
  await page.goto('/');
  const result = await page.evaluate(async () => {
    const { rasterizeHwpObject } = await import('/src/hwp/object-preview.ts');
    const scan = document.createElement('canvas');
    scan.width = 20;
    scan.height = 10;
    const paint = scan.getContext('2d')!;
    paint.fillStyle = 'red';
    paint.fillRect(0, 0, 10, 10);
    paint.fillStyle = 'blue';
    paint.fillRect(10, 0, 10, 10);
    const raw = JSON.stringify({ kind: 'leaf', bounds: { x: 0, y: 0, width: 20, height: 10 },
      previewPadding: 0, ops: [10, 0].map((left, i) => ({
        type: 'image', mime: 'image/png', sharedPng: true, originalSizeHu: [20, 10],
        bbox: { x: i * 10, y: 0, width: 10, height: 10 },
        crop: { left, top: 0, right: left + 10, bottom: 10 },
      })) });
    const image = new Image();
    image.src = await rasterizeHwpObject(raw, 20, 10, undefined, scan.toDataURL());
    await image.decode();
    paint.drawImage(image, 0, 0, 20, 10);
    const invalid = await Promise.all(['https://example.org/scan.png', 'data:image/png;base64,AAAA'].map(
      source => rasterizeHwpObject(raw, 20, 10, undefined, source).then(() => false, () => true)));
    return [[...paint.getImageData(5, 5, 1, 1).data], [...paint.getImageData(15, 5, 1, 1).data], invalid];
  });
  expect(result).toEqual([[0, 0, 255, 255], [255, 0, 0, 255], [true, true]]);
});

test('a verified one-line heading precedes an intact floating grid, but overlapping text does not', async ({ page }) => {
  await page.goto('/');
  const results = await page.evaluate(async () => {
    const { sourceHostBeforeFloatingTable } = await import('/src/hwp/paragraph-layout.ts');
    const pitches = new Map([['page:0:1', 1], ['top:0:1', 90], ['lines:0:1', 1]]);
    return [110, 99, 138].map(y => {
      const doc = {
        getTableProperties: () => JSON.stringify({ vertRelTo: 'Para', vertAlign: 'Top', textWrap: 'TopAndBottom', vertOffset: 1350 }),
        getParagraphLineMetrics: () => JSON.stringify({ stored: true, controlCount: 1, tables: [{ inline: false, outerTop: 2 }],
          lines: [{ baseline: 12, height: 15, spacing: 8, verticalPosition: 0 }] }),
        getTableCellBboxes: () => JSON.stringify([{ pageIndex: 1, y }, { pageIndex: 1, y: y + 40 }]),
        getPageInfo: () => JSON.stringify({ columns: [{}], marginTop: 60, marginHeader: 30 }),
      };
      return sourceHostBeforeFloatingTable(doc as any, 0, 1, 0, pitches);
    });
  });
  expect(results).toEqual([true, false, false]);
});

test('a URL field keeps a single visible label and rejects ambiguous commands', async ({ page }) => {
  await page.goto('/');
  const result = await page.evaluate(async () => {
    const { cellUrlHtml } = await import('/src/hwp/cell-content.ts');
    const url = 'https://example.org/?a=1&b=2';
    const source = '<p><span>https://example.org/?a=1&amp;b=2</span></p><!-- rhwp: 셀 안 Field -->';
    const begin = { offset: 0, kind: 'fieldBegin', fieldType: 'HYPERLINK', fieldId: '5', fieldArgument: url.replace(':', '\\:').replace('?', '\\?') + ';1;0;0;' };
    const end = { offset: url.length, kind: 'fieldEnd', fieldId: '5' };
    const target = document.createElement('div');
    target.innerHTML = cellUrlHtml(source, url, [begin, end]) ?? '';
    return [target.textContent === url, target.querySelector('a')?.getAttribute('href') === url,
      !!cellUrlHtml(source, url, [{ ...begin, fieldArgument: 'https://other.example/;1;0;0;' }, end]),
      !!cellUrlHtml(source, url, [begin, { ...end, fieldId: '7' }]),
      !!cellUrlHtml(source, url, [begin, { ...end, offset: 1 }])];
  });
  expect(result).toEqual([true, true, false, false, false]);
});

test('only verified cached field results replace cell object markers', async ({ page }) => {
  await page.goto('/');
  const result = await page.evaluate(async () => {
    const { cachedCellField, cellUrlHtml } = await import('/src/hwp/cell-content.ts');
    const marker = '<!-- rhwp: 셀 안 Field -->';
    const plain = '<p><span>1,234</span></p>';
    const start = { offset: 0, kind: 'fieldBegin', fieldId: '7', fieldType: 'FORMULA' };
    const end = { offset: 5, kind: 'fieldEnd', fieldId: '7' };
    const cached = (s: string, text = '1,234', id = '7') =>
      cachedCellField(s, text, [start, { ...end, fieldId: id }]);
    const url = 'https://example.org/';
    const linked = cellUrlHtml('<p><span>URL </span><span>' + url + '</span></p>' + marker, 'URL ' + url,
      [{ ...start, offset: 4, fieldType: 'HYPERLINK', fieldArgument: url + ';1;0;0;' }, { ...end, offset: 4 + url.length }]);
    return [cached(plain + marker) === plain, !!cached(plain), !!cached(plain + marker, '1,235'),
      !!cached(plain + marker, '1,234', '8'), !!cached(plain + marker + marker),
      linked === '<p><span>URL </span><a href="' + url + '"><span>' + url + '</span></a></p>',
      cachedCellField(plain + marker, '1,234', [{ ...start, fieldType: 'CLICK_HERE' }, end]) === plain];
  });
  expect(result).toEqual([true, false, false, false, false, true, true]);
});

test('inline labels share a line only if both painted grids fit the stored line', async ({ page }) => {
  await page.goto('/');
  const result = await page.evaluate(async () => {
    const { hwpSideBySideTableAnchor } = await import('/src/hwp/table-position.ts');
    const positions = [10, 130].map((x, i) => ({ x, y: 60, w: 100, h: i ? 90 : 100, page: 0, type: 'table' }));
    const doc = {
      getPageInfo: () => JSON.stringify({ columns: [{}], marginTop: 30, marginHeader: 10, bodyLeft: 10,
        bodyRight: 240, footerArea: { y: 200 } }),
      getParagraphLineMetrics: () => JSON.stringify({ stored: true, controlCount: 4,
        lines: [{ width: 230, height: 100, verticalPosition: 20 }] }),
      getTableProperties: () => JSON.stringify({ treatAsChar: true, allowOverlap: true, restrictInPage: true,
        textWrap: 'InFrontOfText', pageBreak: 0, outerTop: 0, outerBottom: 0, vertRelTo: 'Para',
        horzRelTo: 'Para', vertAlign: 'Top', horzAlign: 'Left' }),
      getTableDimensions: () => JSON.stringify({ colCount: 2, rowCount: 2, cellCount: 4 }),
      getTableCellBboxes: (_s: number, _p: number, c: number) => {
        const { x, y, h } = positions[c - 2];
        return JSON.stringify([0, 1, 2, 3].map(i => ({ cellIdx: i, pageIndex: 0, x: x + i % 2 * 50,
          y: y + Math.floor(i / 2) * h / 2, w: 50, h: h / 2 })));
      },
    };
    return [{}, { x: 90 }, { page: 1 }, { h: 120 }, { x: 140 }].map(change =>
      !!hwpSideBySideTableAnchor(doc as any, 0, 0, [2, 3], [positions[0], { ...positions[1], ...change }]));
  });
  expect(result).toEqual([true, false, false, false, false]);
});
