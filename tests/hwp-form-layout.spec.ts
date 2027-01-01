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
    let label = true, restrictInPage = true;
    const positions = [10, 130].map((x, i) => ({ x, y: 60, w: 100, h: i ? 90 : 100, page: 0, type: 'table' }));
    const doc = {
      getPageInfo: () => JSON.stringify({ columns: [{}], marginTop: 30, marginHeader: 10, bodyLeft: 10,
        bodyRight: 240, footerArea: { y: 200 } }),
      getParagraphLineMetrics: () => JSON.stringify({ stored: true, controlCount: 4,
        lines: [{ width: 230, height: 100, verticalPosition: 20 }] }),
      getTableProperties: () => JSON.stringify({ treatAsChar: true, allowOverlap: label, restrictInPage,
        textWrap: label ? 'InFrontOfText' : 'TopAndBottom', pageBreak: 0, outerTop: 0, outerBottom: 0, vertRelTo: 'Para',
        horzRelTo: 'Para', vertAlign: 'Top', horzAlign: 'Left' }),
      getTableDimensions: () => JSON.stringify({ colCount: 2, rowCount: 2, cellCount: 4 }),
      getTableCellBboxes: (_s: number, _p: number, c: number) => {
        const { x, y, h } = positions[c - 2];
        return JSON.stringify([0, 1, 2, 3].map(i => ({ cellIdx: i, pageIndex: 0, x: x + i % 2 * 50,
          y: y + Math.floor(i / 2) * h / 2, w: 50, h: h / 2 })));
      },
    };
    const check = (change = {}) =>
      !!hwpSideBySideTableAnchor(doc as any, 0, 0, [2, 3], [positions[0], { ...positions[1], ...change }]);
    const labels = [{}, { x: 90 }, { page: 1 }, { h: 120 }, { x: 140 }].map(check);
    label = false;
    const unequal = check();
    positions[1].h = positions[0].h;
    const aligned = check();
    restrictInPage = false;
    return [...labels, unequal, aligned, check({ y: 61 }), check(), check({ h: 85 }), check({ page: 1 })];
  });
  expect(result).toEqual([true, false, false, false, false, false, true, false, true, false, false]);
});

test('inline conversion consumes only the empty lines that a floating table actually covered', async ({ page }) => {
  await page.goto('/');
  const result = await page.evaluate(async () => {
    const { applyHwpFlow } = await import('/src/hwp/import-flow.ts');
    return ['', '<span>수정 내용</span>', '<img alt="인장">', '<a id="bookmark"></a>'].map(content => {
      const t = document.createElement('template');
      t.innerHTML = '<table data-hwp-guide="0 130 60 640 0 50 640"><tr><td>표</td></tr></table>' +
        '<p data-hwp-guide="0 100 20 110 1 50 640" style="line-height:30px">제목</p>' +
        '<p data-hwp-guide="0 130 16 0 0 50 640">' + content + '</p>' +
        '<p data-hwp-guide="0 160 16 0 0 50 640"></p><p data-hwp-guide="0 190 20 430 1 50 640">본문</p>';
      applyHwpFlow(t.content);
      return [t.content.childElementCount, t.content.textContent, !!t.content.querySelector('img,a')];
    });
  });
  expect(result).toEqual([[3, '제목표본문', false], [5, '표제목수정 내용본문', false],
    [5, '표제목본문', true], [5, '표제목본문', true]]);
});

test('the last line must fit above the source footer before any leading is reclaimed', async ({ page }) => {
  await page.goto('/');
  const result = await page.evaluate(async () => {
    const { applyHwpFlow } = await import('/src/hwp/import-flow.ts');
    return [751, 755, 762].map(y => {
      const t = document.createElement('template');
      t.innerHTML = '<p data-hwp-guide="0 ' + y + ' 16 614 2 50 640" data-hwp-body-bottom="800" ' +
        'style="margin-top:10px;line-height:24px"><span>본문<br>끝</span></p><div data-page-break="true"></div>';
      applyHwpFlow(t.content, true);
      const p = t.content.querySelector('p')!;
      return [parseFloat(p.style.marginTop), p.style.lineHeight, p.textContent, t.content.querySelectorAll('br').length,
        t.content.querySelectorAll('[data-page-break]').length, p.hasAttribute('data-hwp-body-bottom')];
    });
  });
  expect(result).toEqual([[10, '24px', '본문끝', 1, 1, false],
    [expect.any(Number), '24px', '본문끝', 1, 1, false], [10, '24px', '본문끝', 1, 1, false]]);
  expect(result[1][0]).toBeLessThanOrEqual(7);
  expect(result[1][0]).toBeGreaterThanOrEqual(0);
});

test('a legend uses inline colour samples only with two matching gaps and no nested content', async ({ page }) => {
  await page.goto('/');
  const result = await page.evaluate(async () => {
    const { applyHwpFlow } = await import('/src/hwp/import-flow.ts');
    return ['ok', 'text', 'gap', 'below'].map(mode => {
      const t = document.createElement('template');
      const sample = (style: string, text = '') => '<table style="width:22px"><tr style="height:12px">' +
        '<td style="' + style + '"><p>' + text + '</p></td></tr></table>';
      t.innerHTML = '<table data-hwp-guide="0 100 22 170 0 50 640" data-hwp-legend="6 1 24 3 ' +
        (mode === 'gap' ? 54 : 24) + '"><tr><td><p><span>*</span><span>계획</span><span>확정</span></p>' +
        sample('background-color:#fff3da;border:none') + sample('border:1px solid blue', mode === 'text' ? '값' : '') +
        '</td></tr></table><p data-hwp-guide="0 ' + (mode === 'below' ? 160 : 102) +
        ' 16 230 1 50 640" style="text-align:center">비교표</p>';
      applyHwpFlow(t.content);
      const images = [...t.content.querySelectorAll<HTMLImageElement>('img[data-inline-image]')];
      return [t.content.querySelectorAll('table').length, images.map(i => [i.width, i.height, i.src.startsWith('data:image/png;')]),
        t.content.textContent?.replace(/\s/g, ''), t.content.querySelectorAll('[data-hwp-legend]').length];
    });
  });
  expect(result).toEqual([[0, [[22, 12, true], [22, 12, true]], '비교표*계획확정', 0],
    [3, [], '*계획확정값비교표', 0], [3, [], '*계획확정비교표', 0], [3, [], '*계획확정비교표', 0]]);
});

test('mixed body lines keep authored breaks and use the smallest viable whole-twip adjustment', async ({ page }) => {
  await page.goto('/');
  const result = await page.evaluate(async () => {
    const { fitMeasuredHwpLines } = await import('/src/hwp/editing.ts');
    await document.fonts.ready;
    const root = document.createElement('div');
    const run = '<span style="font:20px monospace">ABCDEFGHIJKLMNOP</span>';
    root.innerHTML = '<p>' + run + '</p>';
    document.body.append(root);
    const natural = root.querySelector('span')!.getBoundingClientRect().width;
    const actual = [natural * 1.2, natural * .94, natural / 2].map(width => {
      root.innerHTML = '<p data-hwp-fit-line="' + width + ' 2 body">' + run + '<br>' + run + '</p>';
      fitMeasuredHwpLines(root);
      const p = root.querySelector('p')!, span = p.querySelector('span')!;
      return [parseFloat(span.style.letterSpacing) || 0, p.querySelectorAll('br').length,
        span.style.fontSize, p.textContent?.length, p.hasAttribute('data-hwp-fit-line')];
    });
    root.remove();
    return actual;
  });
  const narrowed = Number(result[1][0]);
  expect(narrowed).toBeLessThan(0);
  expect(narrowed).toBeGreaterThanOrEqual(-2.2);
  expect(narrowed * 15).toBeCloseTo(Math.round(narrowed * 15), 3);
  expect(result).toEqual([0, narrowed, 0].map(value => [value, 1, '20px', 32, false]));
});

test('desktop platform takes precedence and Android tablets never use Windows font corrections', async ({ page }) => {
  await page.goto('/');
  const result = await page.evaluate(async () => {
    const { useWindowsHwpMetrics } = await import('/src/hwp/layout-platform.ts');
    const { applyHwpFlow } = await import('/src/hwp/import-flow.ts');
    function check(platform: string, browser: string, android = false) {
      const define = (object: object, key: string, value: unknown) =>
        Object.defineProperty(object, key, { value, configurable: true });
      define(window, 'wordDesktop', platform ? { platform } : undefined);
      define(navigator, 'platform', browser);
      define(window, 'Capacitor', android ? { isNativePlatform: () => true, getPlatform: () => 'android' } : undefined);
      define(navigator, 'userAgent', 'Mozilla/5.0');
      const t = document.createElement('template');
      t.innerHTML = '<p data-hwp-guide="0 755 16 614 2 50 640" data-hwp-body-bottom="800" ' +
        'style="margin-top:10px;line-height:24px"><span>제목<br>다음 줄</span></p><div data-page-break="true"></div>';
      applyHwpFlow(t.content);
      const p = t.content.querySelector('p')!;
      return [useWindowsHwpMetrics(), parseFloat(p.style.marginTop) < 10, p.hasAttribute('data-hwp-fit-line')];
    }
    return [check('win32', 'MacIntel'), check('darwin', 'Win32'), check('linux', 'Win32'),
      check('', 'Win32', true), check('', 'Linux armv8l'), check('', 'MacIntel'), check('', 'Win32')];
  });
  expect(result).toEqual([true, false, false, false, false, false, true].map(win => [win, win, win]));
});

test('a painted split line may reclaim only spare leading in an uninterrupted Windows paragraph run', async ({ page }) => {
  await page.goto('/');
  const result = await page.evaluate(async () => {
    const { applyHwpFlow } = await import('/src/hwp/import-flow.ts');
    return ['fit', 'otherOS', 'oversize', 'edited', 'differentPitch', 'newSection'].map(mode => {
      const t = document.createElement('template');
      const guide = '0 940 18 0 0 50 640';
      t.innerHTML = '<p data-hwp-guide="' + guide + '" data-hwp-body-bottom="1004" style="line-height:' +
        (mode === 'differentPitch' ? 36 : 34) + 'px">' + (mode === 'edited' ? '내용' : '') + '</p>' +
        (mode === 'newSection' ? '<div data-section-page="true"></div>' : '') +
        '<p data-hwp-split-line="0 974 974 ' + (mode === 'oversize' ? 32 : 18) +
        ' 50" style="line-height:34px">두 쪽에 걸친 문단</p>' +
        '<p data-hwp-guide="1 84 18 402 1 50 640" style="line-height:34px">다음 문단</p>';
      applyHwpFlow(t.content, mode !== 'otherOS');
      return [parseFloat(t.content.querySelector('p')!.style.lineHeight),
        t.content.querySelectorAll('p').length, !!t.content.querySelector('[data-hwp-split-line]')];
    });
  });
  expect(result[0][0]).toBeLessThan(34);
  expect(result[0][0]).toBeGreaterThan(18);
  expect(result).toEqual([result[0][0], 34, 34, 34, 36, 34].map(height => [height, 3, false]));
});

test('a print job reuses only unchanged HWP cell metrics and matches a fresh measurement after editing', async ({ page }) => {
  await page.goto('/');
  const result = await page.evaluate(async () => {
    const { layoutHwpCellLines } = await import('/src/hwp-cell-line-metrics.ts');
    const root = document.createElement('div');
    root.innerHTML = '<table style="table-layout:fixed;width:320px"><tr><td>' +
      '<p style="font-size:16px;margin:0;word-break:break-all" data-hwp-cell-line="1 Percent 16 24 16 16">' +
      '<span style="font-size:16px">한 줄</span></p></td></tr></table>';
    document.body.append(root);
    await document.fonts.ready;
    const p = root.querySelector('p')!, table = root.querySelector('table')!;
    const cache = new WeakMap();
    const measure = () => {
      layoutHwpCellLines(root, cache);
      return cache.get(p);
    };
    const first = measure();
    const reused = !!first && first === measure();
    p.querySelector('span')!.textContent = '가나다라마바사아자차카타파하';
    const edited = measure();
    table.style.width = '88px';
    const narrow = measure();
    p.parentElement!.style.padding = '5px';
    const padded = measure();
    const before = [p.getBoundingClientRect().height, p.style.lineHeight, p.textContent];
    layoutHwpCellLines(root);
    const after = [p.getBoundingClientRect().height, p.style.lineHeight, p.textContent];
    const dynamic = document.createElement('span');
    dynamic.dataset.pageNumber = 'true';
    p.append(dynamic);
    const excluded = !measure();
    root.remove();
    return { reused, changed: !!edited && first !== edited && !!narrow && narrow !== edited &&
      !!padded && padded !== narrow, before, after, excluded };
  });
  expect(result.reused).toBe(true);
  expect(result.changed).toBe(true);
  expect(result.after).toEqual(result.before);
  expect(result.excluded).toBe(true);
});

test('a printed contents number with a right inset stays on its authored line on every platform', async ({ page }) => {
  await page.goto('/');
  const result = await page.evaluate(async () => {
    const { applyHwpFlow } = await import('/src/hwp/import-flow.ts');
    return ['plain', 'windows', 'differentStop', 'differentInk', 'leftTab', 'moreText'].map(mode => {
      const template = document.createElement('template');
      const stops = [{ position: mode === 'differentStop' ? 600 : 640, type: mode === 'leftTab' ? 'left' : 'right',
        leader: 'dot' }, { position: 660, type: 'left' }];
      template.innerHTML = '<p data-hwp-guide="0 750 18 ' + (mode === 'differentInk' ? 550 : 600) +
        ' 1 50 640" data-hwp-body-bottom="800" style="line-height:54px;margin-left:10px;margin-right:30px">' +
        '<span>1. 개요\t 43' + (mode === 'moreText' ? '쪽 설명' : '') + '</span></p>';
      const p = template.content.querySelector('p')!;
      p.dataset.tabStops = JSON.stringify(stops);
      applyHwpFlow(template.content, mode === 'windows');
      const [first, second] = JSON.parse(p.dataset.tabStops!);
      return [first.position, first.leader, second.position, p.style.lineHeight, p.textContent!.includes('\t')];
    });
  });
  const right = Math.floor((640 - 30 - .5) * 15) / 15;
  expect(result).toEqual([right, right, 600, 640, 640, 640].map((x, i) =>
    [x, 'dot', 660, i < 2 ? '49px' : '54px', true]));
});

test('cell borders of a one-line floating label do not occupy the second line on Windows', async ({ page }) => {
  await page.goto('/');
  const result = await page.evaluate(async () => {
    const { applyHwpFlow } = await import('/src/hwp/import-flow.ts');
    return ['match', 'otherOS', 'lower', 'moved', 'multirow'].map(mode => {
      const t = document.createElement('template');
      const row = '<tr style="height:27.55px"><td style="height:27.55px">구분</td></tr>';
      t.innerHTML = '<table data-hwp-guide="0 100 27.5 195 0 50 640" data-hwp-body-bottom="840">' +
        row + (mode === 'multirow' ? row : '') + '</table>' +
        '<p data-hwp-guide="0 ' + (mode === 'lower' ? 128 : 100) +
        ' 20 630 2 50 640" style="line-height:28px;margin-left:30px">본문</p>' +
        '<p data-hwp-guide="0 164 12 0 0 50 640"></p>';
      const table = t.content.querySelector('table')!;
      table.dataset.tableAnchor = JSON.stringify({ x: mode === 'moved' ? 20 : 0, y: 0, bottom: 0,
        reference: 'paragraph', horizontal: 'margin', wrap: 'right', right: 0 });
      applyHwpFlow(t.content, mode !== 'otherOS');
      const p = t.content.querySelector('p')!;
      return [table.rows[0].style.height, table.rows[0].cells[0].style.height,
        p.dataset.hwpFitLine ?? '', p.style.lineHeight, p.textContent];
    });
  });
  expect(result).toEqual(['26.8px', '27.55px', '27.55px', '27.55px', '27.55px'].map((h, i) =>
    [h, h, i ? '' : '610 2 body 166', '28px', '본문']));
});

test('a single return across sheets preserves the blank on each side without duplicating an anchor', async ({ page }) => {
  await page.goto('/');
  const result = await page.evaluate(async () => {
    const { applyHwpFlow } = await import('/src/hwp/import-flow.ts');
    return ['match', 'id', 'break', 'otherY'].map(mode => {
      const t = document.createElement('template');
      t.innerHTML = '<p data-hwp-guide="0 775 16 0 0 50 600" data-hwp-body-bottom="800" style="line-height:25px">' +
        '<br></p><p data-hwp-guide="1 ' + (mode === 'otherY' ? 50 : 75) + ' 16 50 1 50 600">다음 쪽</p>';
      const p = t.content.querySelector('p')!;
      if (mode === 'id') p.id = 'bookmark';
      if (mode === 'break') p.firstElementChild!.setAttribute('data-page-break', 'true');
      applyHwpFlow(t.content, false);
      return [t.content.querySelectorAll('p').length, !!p.querySelector('br'), t.content.textContent];
    });
  });
  expect(result).toEqual([3, 2, 2, 2].map(n => [n, n === 2, '다음 쪽']));
});

test('a continued illustration table splits only on verified nested row boundaries, retaining its caption and every image', async ({ page }) => {
  await page.goto('/');
  const result = await page.evaluate(async () => {
    const { applyHwpFlow } = await import('/src/hwp/import-flow.ts');
    return ['ok', 'windows', 'unconfirmed', 'merged', 'outside', 'extra'].map(mode => {
      const t = document.createElement('template');
      const nested = '<table><tr><td>앞<img width="420" height="200" alt="1"></td></tr>' +
        '<tr><td>뒤<img width="420" height="200" alt="2"></td></tr></table>';
      t.innerHTML = '<table data-hwp-guide="0 100 700 590 0 50 600" data-hwp-body-bottom="800" ' +
        'data-hwp-illustrated="0 0 100 400;0 1 500 300;1 1 50 300;1 2 350 200">' +
        '<tr><td>시작</td></tr><tr><td>' + nested + (mode === 'outside' ? '<p>비고</p>' : '<p></p>') +
        '</td></tr><tr><td>끝</td></tr></table>' +
        '<p data-hwp-guide="0 70 20 220 1 50 600" data-hwp-tail-page="1" style="line-height:30px">' +
        '제목<img data-image-floating="true" alt="주석"></p>';
      if (mode === 'unconfirmed') t.content.querySelector('p[data-hwp-guide]')!.removeAttribute('data-hwp-tail-page');
      if (mode === 'merged') t.content.querySelector('table table td')!.setAttribute('rowspan', '2');
      if (mode === 'extra') t.content.querySelector('table table')!.insertRow().insertCell().textContent = '추가';
      const cuts = applyHwpFlow(t.content, mode === 'windows');
      return [Array.from(t.content.children, el => el.textContent).join('/'),
        Array.from(t.content.querySelectorAll('img'), im => im.alt).join(''), cuts ?? []];
    });
  });
  expect(result).toEqual([
    ['제목/시작앞//뒤끝', '주석12', [2]], ['제목/시작앞//뒤끝', '주석12', [2]],
    ['시작앞뒤끝/제목', '12주석', []], ['시작앞뒤끝/제목', '12주석', []],
    ['시작앞뒤비고끝/제목', '12주석', []], ['시작앞뒤추가끝/제목', '12주석', []],
  ]);
});

test('a Windows table can use spare leading in trailing blank lines but must preserve visible text', async ({ page }) => {
  await page.goto('/');
  const result = await page.evaluate(async () => {
    const { applyHwpFlow } = await import('/src/hwp/import-flow.ts');
    return ['match', 'otherOS', 'text', 'gap'].map(mode => {
      const t = document.createElement('template');
      t.innerHTML = '<table data-hwp-guide="0 100 622 580 0 50 600" data-hwp-body-bottom="800" data-hwp-inline-table-top="150">' +
        '<tr><td>항목</td></tr></table><p style="line-height:0.1px">  </p>' +
        [728, 754, 780].map(y => '<p data-hwp-guide="0 ' + y + ' 16 0 0 50 600" style="line-height:26px">' +
          (y === 754 && mode === 'text' ? '내용' : '') + '</p>').join('') +
        '<p data-hwp-guide="1 ' + (mode === 'gap' ? 60 : 50) + ' 16 120 1 50 600">제목</p>';
      applyHwpFlow(t.content, mode !== 'otherOS');
      return [...t.content.querySelectorAll('p')].slice(1, 4).map(p => p.style.lineHeight);
    });
  });
  expect(result).toEqual(['16px', '26px', '26px', '26px'].map(v => [v, v, v]));
});


test('HWPX bitmap clips use the image dimensions only when a single unambiguous source agrees', async ({ page }) => {
  await page.goto('/');
  const result = await page.evaluate(async () => {
    const { readHwpxPictureCrops, pictureCrop } = await import('/src/hwp/object-image-sizes.ts');
    const p = { width: 50, height: 100, originalWidth: 100, originalHeight: 100,
      cropLeft: 20, cropTop: 10, cropRight: 0, cropBottom: 20 };
    const xml = (right: number) => '<hp:pic><hp:sz height="100" width="50"/><hp:orgSz width="100" height="100"/>' +
      '<hp:imgClip left="20" right="' + right + '" top="10" bottom="80"/>' +
      '<hp:imgDim dimwidth = \'200\' dimheight="100"/><!-- <hp:imgDim dimwidth="1" dimheight="1"/> --></hp:pic>';
    const crops = new Map();
    readHwpxPictureCrops('<!--' + xml(150).split('<!--')[0] + '</hp:pic>-->' + xml(201) + xml(130).replace('top="10"', ''), crops);
    const invalid = crops.size;
    readHwpxPictureCrops(xml(160) + xml(160), crops);
    const matched = pictureCrop(p, crops);
    const unrelated = pictureCrop({ ...p, height: 200 }, crops);
    readHwpxPictureCrops(xml(180), crops);
    return [invalid, matched, unrelated, pictureCrop(p, crops)];
  });
  expect(result).toEqual([0, [.1, .1, .2, .2], [.2, .1, 0, .2], [.2, .1, 0, .2]]);
});

test('a hidden cover with consecutive centred page numbers yields a live footer only for verified pages', async ({ page }) => {
  await page.goto('/');
  const checks = await page.evaluate(async () => {
    const { pageNumberAfterCover } = await import('/src/hwp/header-stories.ts');
    const controls = ['pgnp', 'pghd'].map(ctrlId => ({ ctrlId, list: 0, para: 0 }));
    return ['valid', 'gap', 'cover', 'footer', 'moved', 'missing', 'field'].map(mode => {
      const source = {
        getSectionCount: () => 1,
        pageCount: () => 4,
        getPageInfo: (i: number) => JSON.stringify({ footerArea: { x: 100, y: 800, width: 600, height: 40 },
          pageNumber: i === 0 ? 1 : mode === 'gap' && i === 3 ? 5 : i }),
        getPageTextLayout: (i: number) => JSON.stringify({ runs: i === 0 && mode !== 'cover' ? [] : [
          { x: mode === 'moved' && i === 2 ? 360 : 380, y: 810, w: 40, h: 14, fontSize: 40 / 3, textColor: '#000000',
            fontFamily: mode === 'missing' ? undefined : '함초롬돋움', text: '- ' + i + ' -' },
          ...(mode === 'footer' ? [{ y: 815, text: '부록' }] : [])] }),
      };
      const html = pageNumberAfterCover(source as any, mode === 'field' ?
        [...controls, { ctrlId: 'foot', list: 0, para: 1 }] : controls);
      return !!html && html.includes('data-page-number="PAGE"') && html.includes('함초롬돋움');
    });
  });
  expect(checks).toEqual([true, false, false, false, false, false, false]);
});

test('a small inline label cannot increase DOCX paragraph pitch outside its own line in column text', async ({ page }) => {
  await page.goto('/');
  const values = await page.evaluate(async () => {
    const { importEditableHwp } = await import('/src/hwp/editing.ts');
    const { defaultPage } = await import('/src/types.ts');
    const image = document.createElement('canvas').toDataURL();
    return ['fitting', 'full', 'large', 'break', 'single', 'existing'].map(mode => {
      const p = '<p style="line-height:24px"' + (mode === 'existing' ? ' data-word-line-rule="atLeast"' : '') +
        '>지문' + (mode === 'break' ? '<br>' : '') + '<img src="' + image + '" data-inline-image="true" width="40" height="' +
        (mode === 'large' ? '32' : mode === 'full' ? '24' : '21') + '">본문</p>';
      const html = mode === 'single' ? p : '<div data-column-count="2" data-column-space="36">' + p + '</div>';
      const { content } = importEditableHwp({ html, originalPages: 1, page: defaultPage, warnings: [] }, 'test.hwp');
      const node = mode === 'single' ? content.content![0] : content.content![0].content![0];
      return node.attrs?.wordLineRule ?? null;
    });
  });
  expect(values).toEqual(['exact', null, null, null, null, 'atLeast']);
});

test('overhanging body lines need source width and a matching blank on each desktop platform', async ({ page }) => {
  await page.goto('/');
  const result = await page.evaluate(async () => {
    const { applyHwpFlow } = await import('/src/hwp/import-flow.ts');
    const { hwpWrapFingerprint } = await import('/src/hwp-text-advances.ts');
    const trial = (mode: string, windows = false) => {
      const t = document.createElement('template');
      t.innerHTML = '<p data-hwp-guide="0 740 20 609 2 80 600" data-hwp-body-bottom="800" ' +
        'style="line-height:32px;--hwp-body-line:2 160 20 32;text-align:justify"><span>두 줄로 작성된 원본의 본문입니다</span></p>' +
        '<p data-hwp-guide="1 80 20 0 0 80 600"></p>';
      const [p, next] = t.content.querySelectorAll('p');
      if (mode === 'wrap' || mode === 'stale') {
        p.dataset.hwpSourceWrap = JSON.stringify({ bodyWidth: 600, ends: [8, 14], fingerprint: hwpWrapFingerprint(p.textContent!) });
        if (mode === 'stale') p.append('수정');
      }
      if (mode === 'missing') p.style.removeProperty('--hwp-body-line');
      if (mode === 'pitch') p.style.lineHeight = '31px';
      if (mode === 'indent') p.style.marginRight = '4px';
      if (mode === 'same') next.dataset.hwpGuide = '0 804 20 0 0 80 600';
      if (mode === 'later') next.dataset.hwpGuide = '1 105 20 0 0 80 600';
      if (mode === 'space') p.dataset.hwpBodyBottom = '850';
      if (mode === 'image') next.append(document.createElement('img'));
      if (mode === 'wide') p.dataset.hwpGuide = '0 740 20 675 2 80 600';
      applyHwpFlow(t.content, windows);
      return p.dataset.hwpFitLine;
    };
    return [trial('wrap'), trial('noOffsets'), trial('same'), trial('wrap', true), trial('noOffsets', true),
      ...['stale', 'missing', 'pitch', 'indent', 'later', 'space', 'image', 'wide'].map(mode => trial(mode) ?? '')];
  });
  expect(result).toEqual([...Array(5).fill('600 2 body 0 9'), ...Array(8).fill('')]);
});

test('overhanging text uses only proven spare width when normal tracking cannot restore the original lines', async ({ page }) => {
  await page.goto('/');
  const result = await page.evaluate(async () => {
    const { fitMeasuredHwpLines } = await import('/src/hwp/editing.ts');
    const root = document.createElement('div');
    document.body.append(root);
    const run = document.createElement('span');
    run.style.cssText = 'font-family:monospace;font-size:20px';
    run.textContent = 'M'.repeat(20);
    root.append(run);
    const natural = run.getBoundingClientRect().width / 2;
    const measure = (short: number, overhang: number) => {
      const p = document.createElement('p');
      p.style.cssText = 'font:20px/32px monospace;overflow-wrap:break-word;margin:0';
      root.style.width = natural - short + 'px';
      p.dataset.hwpFitLine = [natural - short, 2, 'body', 0, overhang].join(' ');
      p.append(run);
      root.replaceChildren(p);
      run.style.letterSpacing = '';
      const before = p.offsetHeight;
      fitMeasuredHwpLines(root);
      return [parseFloat(p.style.marginRight), p.offsetHeight === 64, p.offsetHeight === before, p.textContent === 'M'.repeat(20)];
    };
    const samples = [measure(0, 9), measure(5, 9), measure(26, 9), measure(36, 9), measure(26, 12)];
    root.remove();
    return samples;
  });
  expect(result).toEqual([[0, true, true, true], [0, true, false, true], [-9, true, false, true],
    [0, false, true, true], [0, false, true, true]]);
});

test('a floating grid may overrun its empty reservation by one following line without changing the text order', async ({ page }) => {
  await page.goto('/');
  const result = await page.evaluate(async () => {
    const { applyHwpFlow } = await import('/src/hwp/import-flow.ts');
    return ['native', 'windows', 'content', 'id', 'otherPage', 'gap', 'minima', 'inline', 'large'].map(mode => {
      const t = document.createElement('template');
      t.innerHTML = '<table data-hwp-guide="1 200 80 590 0 40 600" data-hwp-body-bottom="880">' +
        '<tr data-row-split="allow" style="height:28px"><td>표</td></tr><tr style="height:28px"><td>내용</td></tr></table>' +
        '<p data-hwp-guide="1 156 14 560 2 40 600" style="line-height:20px">설명</p>' +
        [201, 221, 241].map(y => '<p data-hwp-guide="1 ' + y + ' 14 0 0 40 600" style="margin-top:4px;line-height:16px"></p>').join('') +
        '<p data-hwp-guide="1 261 14 300 1 40 600" style="margin-top:4px;line-height:16px">다음</p>';
      const table = t.content.querySelector('table')!;
      const [, first, second, , after] = t.content.querySelectorAll('p');
      if (mode === 'content') second.textContent = '남겨야 할 글자';
      if (mode === 'id') first.id = 'anchor';
      if (mode === 'otherPage') after.dataset.hwpGuide = '2 261 14 300 1 40 600';
      if (mode === 'gap') second.style.lineHeight = '12px';
      if (mode === 'minima') table.rows[0].style.height = '45px';
      if (mode === 'inline') table.dataset.hwpInlineTableTop = '0';
      if (mode === 'large') table.dataset.hwpGuide = '1 200 91 590 0 40 600';
      applyHwpFlow(t.content, mode === 'windows');
      return [...t.content.children].filter(el => el.matches('p,table')).map(el => el.textContent).join('/');
    });
  });
  expect(result).toEqual(['설명/표내용/다음', '설명/표내용/다음', '표내용/설명//남겨야 할 글자//다음',
    ...Array(6).fill('표내용/설명////다음')]);
});

test('page-only drawing anchors omit the editor separator until a real character is typed', async ({ page }) => {
  await page.goto('/');
  const surface = page.getByRole('textbox', { name: '문서 편집 영역', exact: true });
  const result = await surface.evaluate(async element => {
    const editor = (element as HTMLElement & { editor: import('@tiptap/core').Editor }).editor;
    const { parseDocumentHtml } = await import('/src/extensions.ts');
    const canvas = document.createElement('canvas');
    canvas.width = canvas.height = 4;
    const image = (type: number, top: number) => {
      const pos = { horizontalPosition: { relative: 'page', offset: 952500 },
        verticalPosition: { relative: 'page', offset: top * 9525 }, wrap: { type }, allowOverlap: true };
      return '<img data-inline-image="true" src="' + canvas.toDataURL() + '" width="20" height="12" ' +
        'data-image-floating="' + JSON.stringify(pos).replaceAll('"', '&quot;') + '">';
    };
    const line = (content: string, pitch: string) => '<p data-exact-line-height="true" ' +
      'style="margin:0;line-height:' + pitch + '">' + content + '</p>';
    editor.commands.setContent(parseDocumentHtml(
      line(image(0, 65) + image(0, 80), '1px') + line(image(0, 100), '0.75pt') +
      line(image(0, 120), '18px') + line(image(0, 140) + '글', '1px') + '<p>본문</p>'));
    const heights = async () => {
      for (let i = 0; i < 6; i++) await new Promise(requestAnimationFrame);
      return [...element.querySelectorAll<HTMLParagraphElement>(':scope > p')].slice(0, 4).map(p => p.offsetHeight);
    };
    const original = editor.state.doc;
    const before = await heights(), unmodified = original.eq(editor.state.doc);
    editor.commands.insertContentAt(1, '입력');
    const after = await heights();
    return { before, after, unmodified, images: element.querySelectorAll('img[data-image-floating]').length };
  });
  expect(result.before).toEqual([0, 0, 18, 1]);
  expect(result.after[0]).toBeGreaterThan(0);
  expect(result.unmodified).toBe(true);
  expect(result.images).toBe(5);
});

test('a hanging paragraph asks for width measurement on any platform only with matching authored geometry', async ({ page }) => {
  await page.goto('/');
  const result = await page.evaluate(async () => {
    const { applyHwpFlow } = await import('/src/hwp/import-flow');
    const { hwpWrapFingerprint } = await import('/src/hwp-text-advances');
    return ['multiple', 'one', 'page', 'width', 'pitch', 'indent', 'text', 'unknown', 'windows'].map(mode => {
      const t = document.createElement('template');
      const count = mode === 'one' ? 1 : 2;
      t.innerHTML = '<p data-hwp-guide="1 240 16 610 ' + count + ' 40 640" ' +
        'style="line-height:26px;margin-left:24px;text-indent:-24px;text-align:justify">' +
        '<span>원본과 같은 너비로 안내 사항을 적는 문단입니다</span></p>' +
        '<p data-hwp-guide="1 292 16 100 1 40 640">다음 문장</p>';
      const p = t.content.querySelector('p')!;
      const line = { origin: { page: mode === 'page' ? 1 : 2, x: 75, y: 240 }, width: mode === 'width' ? 620 : 640,
        pitch: mode === 'pitch' ? 25 : 26, hanging: mode === 'indent' ? 20 : 24, size: 16 };
      const end = p.textContent!.replace(/\s/g, '').length;
      if (mode !== 'unknown' && mode !== 'windows') {
        p.dataset.hwpSourceWrap = JSON.stringify({ fingerprint: hwpWrapFingerprint(p.textContent!),
          ...(count === 1 ? { ends: [end], authoredNativeLine: { ...line, top: 200, ascent: 13, typography: 'a'.repeat(16) } }
            : { ends: [10, end], authoredBodyLines: line }) });
      }
      if (mode === 'text') p.append('수정');
      applyHwpFlow(t.content, mode === 'windows');
      return p.dataset.hwpFitLine ?? '';
    });
  });
  expect(result).toEqual(['616 2 body', '616 1 body', ...Array(6).fill(''), '616 2 body']);
});

test('a hanging footnote needs both the original marker and a matching next baseline on every platform', async ({ page }) => {
  await page.goto('/');
  const result = await page.evaluate(async () => {
    const { applyHwpFlow } = await import('/src/hwp/import-flow');
    return ['one', 'three', 'drift', 'other-page', 'changed', 'lost', 'smaller', 'no-line'].map(mode => {
      const t = document.createElement('template');
      const n = mode === 'one' ? 1 : 3, next = 100 + 30 * n + (mode === 'drift' ? 9 : 6);
      const mark = '<span data-note-reference="f1" data-note-kind="footnote" data-hwp-footnote-mark="1)">' +
        (mode === 'changed' ? '2)' : '1)') + '</span>';
      t.innerHTML = '<p data-hwp-guide="1 100 ' + (mode === 'smaller' ? 18 : 20) + ' 604 ' + n + ' 40 640" ' +
        'style="line-height:30px;margin-left:50px;text-indent:-50px;text-align:justify;' +
        (mode === 'no-line' ? '' : '--hwp-body-line:1 150 20 30') + '"><span>• 지원 조건</span>' +
        (mode === 'lost' ? '' : mark) + '<span>을 확인하세요.</span></p>' +
        '<p style="margin-top:6px" data-hwp-guide="' + (mode === 'other-page' ? 2 : 1) + ' ' + next +
        ' 20 630 1 40 640">다음 문단</p>';
      const p = t.content.querySelector('p')!;
      applyHwpFlow(t.content, false);
      return p.dataset.hwpFitLine ?? '';
    });
  });
  expect(result).toEqual(['590 1 body', '590 3 body', ...Array(6).fill('')]);
});

test('a framed inline cell counts only the two measured outer half borders once', async ({ page }) => {
  await page.goto('/');
  const result = await page.evaluate(async () => {
    const { fitMeasuredHwpLines } = await import('/src/hwp/editing');
    return ['intact', 'already adjusted', 'other text', 'wrong height', 'no border', 'large border', 'unmarked'].map(mode => {
      const root = document.createElement('div');
      const border = mode === 'no border' ? 'none' : (mode === 'large border' ? 4 : 1) + 'px solid black';
      const inner = mode === 'already adjusted' ? 6 : 7;
      root.innerHTML = '<table ' + (mode === 'unmarked' ? '' : 'data-hwp-inline-table-top="0"') + '>' +
        '<tr><td colspan="2" style="border-top:' + border + '">' + (mode === 'other text' ? '표제' : '') + '</td></tr>' +
        '<tr><td rowspan="2" style="vertical-align:middle;border:none;padding:' + inner + 'px 0;height:' +
        (mode === 'wrong height' ? 56 : 54) + 'px"><p data-hwp-fit-line="180 2" ' +
        'data-hwp-cell-line="1 Percent 16 24 16 24" style="line-height:24px">' +
        '<span style="font-size:12pt">테두리 안의 본문이 다음 줄에도 이어집니다.</span></p></td><td></td></tr>' +
        '<tr><td></td></tr><tr><td colspan="2" style="border-bottom:' + border + '"></td></tr></table>';
      fitMeasuredHwpLines(root);
      const cell = root.querySelector<HTMLElement>('td[rowspan]')!;
      return [cell.style.paddingTop, cell.style.paddingBottom];
    });
  });
  expect(result).toEqual([['6.5px', '6.5px'], ['6px', '6px'], ...Array(5).fill(['7px', '7px'])]);
});

test('a multiline list split across pages needs matching stored and painted line starts on both sheets', async ({ page }) => {
  await page.goto('/');
  const values = await page.evaluate(async () => {
    const { sourceSplitBodyWidth } = await import('/src/hwp/paragraph-layout');
    return ['matching', 'width', 'indent', 'ink', 'stored', 'offset', 'spacing', 'gap', 'columns', 'control'].map(mode => {
      const lines = [0, 15, 42, 61].map((textStart, i) => ({
        textStart, width: 640, height: 16, textHeight: 16, spacing: mode === 'spacing' && i === 2 ? 10 : 9,
      }));
      const doc = {
        getPageInfo: (i: number) => JSON.stringify({
          columns: mode === 'columns' && i ? [{}, {}] : [{}], marginTop: 60, marginHeader: 10,
          bodyLeft: 80, bodyRight: mode === 'width' && i ? 710 : 720,
        }),
        getParagraphLineMetrics: () => JSON.stringify({ stored: mode !== 'stored', controlCount: mode === 'control' ? 1 : 0, lines }),
      };
      const ink = lines.map((line, i) => ({
        page: i < 2 ? 0 : 1, y: (i < 2 ? 900 : 70) + (i % 2) * 25 + (i === 2 && mode === 'gap' ? 4 : 0),
        h: mode === 'ink' && i === 3 ? 14 : 16, charStart: line.textStart + (mode === 'offset' && i === 1 ? 1 : 0),
      }));
      return sourceSplitBodyWidth(doc as never, 0, 3, ink, 16, 25, mode === 'indent' ? 0 : 40) ?? null;
    });
  });
  expect(values).toEqual([600, ...Array(9).fill(null)]);
});

test('a spill in one run of HWP guides preserves an independent later heading and every explicit break', async ({ page }) => {
  await page.goto('/');
  const result = await page.evaluate(async () => {
    const { previewEditableHwp } = await import('/src/hwp/editing.ts');
    const { defaultPage } = await import('/src/types.ts');
    const p = (text: string) => '<p data-exact-line-height="true" style="line-height:360px;--exact-line-height:360px;margin:0">' + text + '</p>';
    const cut = '<div data-page-break="true"></div>';
    // Two lines fit on a sheet. Forcing B onto the next one would
    // push F onto a fourth sheet and skip the guide before H.
    const html = p('A') + cut + p('B') + p('C') + p('D') + cut + p('E') + p('F') +
      cut + p('G') + cut + p('H') + p('I');
    const source = { pageTargets: [2, 3, 0, 5], page: defaultPage, html, originalPages: 5, warnings: [] };
    const preview = await previewEditableHwp(source, 'flow.hwp');
    const tree = document.createElement('div');
    tree.innerHTML = preview.html;
    const starts = [...tree.querySelectorAll('[data-page-break]')].map(cut => cut.nextElementSibling?.textContent);
    return { pages: preview.editorPages, starts, text: [...tree.querySelectorAll('p')].map(p => p.textContent).join('') };
  });
  expect(result).toEqual({ pages: 5, starts: ['G', 'H'], text: 'ABCDEFGHI' });
});

test('only verified inline table gaps combine object leading with paragraph spacing', async ({ page }) => {
  await page.goto('/');
  const gaps = await page.evaluate(async () => {
    const { applyHwpFlow } = await import('/src/hwp/import-flow.ts');
    return ['default', 'windows', 'prior', 'gap', 'body', 'top', 'next', 'anchor'].map(mode => {
      const t = document.createElement('template');
      t.innerHTML = '<table data-hwp-guide="1 75.6 32.2 638.7 0 75.6 642.5" data-hwp-inline-table-top="0" style="margin-bottom:11.79px">' +
        '<tr><td>제목</td></tr></table>' +
        '<p data-hwp-guide="1 136.9 20 600 3 75.6 642.5" style="margin-top:17.33px;line-height:33.6px">본문</p>' +
        '<p data-hwp-guide="1 292.6 20 606 1 75.6 642.5" style="margin-top:17.33px;line-height:20px">항목</p>' +
        '<table data-hwp-guide="1 333.7 53 579.1 0 75.6 642.5" data-hwp-inline-table-top="283" style="margin-bottom:17.37px">' +
        '<tr><td>세부사항</td></tr></table>' +
        '<p data-hwp-guide="1 421.4 20 600 1 75.6 642.5" style="margin-top:17.33px;line-height:20px">다음 항목</p>';
      const [heading, , label, grid, after] = [...t.content.children] as HTMLElement[];
      if (mode === 'prior') label.style.marginTop = '16px';
      if (mode === 'gap') after.dataset.hwpGuide = '1 424 20 600 1 75.6 642.5';
      if (mode === 'body') heading.dataset.hwpGuide = '1 75.6 32.2 400 0 75.6 642.5';
      if (mode === 'top') heading.dataset.hwpGuide = '1 75.6 32.2 638.7 0 70 642.5';
      if (mode === 'next') after.dataset.hwpGuide = '2 421.4 20 600 1 75.6 642.5';
      if (mode === 'anchor') grid.dataset.tableAnchor = 'true';
      applyHwpFlow(t.content, mode === 'windows');
      return [heading, label, grid].map(el => parseFloat(el.style.marginBottom) || 0);
    });
  });
  const full = [29.12, 21.1, 34.7], first = [29.12, 0, 17.37], middle = [11.79, 21.1, 34.7];
  expect(gaps).toEqual([full, full, first, first, middle, middle, first, first]);
});

test('a page-leading inline title restores the advance only up to a witnessed grid', async ({ page }) => {
  await page.goto('/');
  const result = await page.evaluate(async () => {
    const { applyHwpFlow } = await import('/src/hwp/import-flow');
    return ['native', 'windows', 'edit', 'leading', 'otherPage', 'changed', 'pitch', 'unmeasured'].map(mode => {
      const t = document.createElement('template');
      t.innerHTML = '<table data-hwp-guide="2 43.8 39 600 0 40 602" data-hwp-body-bottom="940" ' +
        'data-hwp-inline-table-top="285" style="margin-bottom:16px"><tr><td>별표</td></tr></table>' +
        '<p data-hwp-guide="2 98.8 11 0 0 40 602" style="line-height:17px"></p>' +
        '<p data-hwp-guide="2 115.8 20 200 1 40 602" style="line-height:32px">항목</p>' +
        '<table data-hwp-guide="2 147.8 760 600 0 40 602"><tr><th>분류</th><th>내용</th></tr></table>';
      const [title, spacer, label, grid] = [...t.content.children] as HTMLElement[];
      if (mode !== 'unmeasured') grid.dataset.hwpTableContinuation = JSON.stringify({
        row: 3, rows: 7, bodyWidth: 602, bodyHeight: 900, tableTop: mode === 'changed' ? 110 : 107.8,
        cells: ['a'.repeat(16), 'b'.repeat(16)],
      });
      if (mode === 'edit') spacer.textContent = '내용';
      if (mode === 'leading') title.dataset.hwpInlineTableTop = '0';
      if (mode === 'otherPage') grid.dataset.hwpGuide = '3 147.8 760 600 0 40 602';
      if (mode === 'pitch') label.style.lineHeight = '20px';
      applyHwpFlow(t.content, mode === 'windows');
      return parseFloat(title.style.marginBottom);
    });
  });
  expect(result).toEqual([19.8, 19.8, ...Array(6).fill(16)]);
});

test('a new sheet starting with a spacer must also match the previous terminal blank', async ({ page }) => {
  await page.goto('/');
  const starts = await page.evaluate(async () => {
    const { applyHwpFlow } = await import('/src/hwp/import-flow');
    return ['plain', 'windows', 'space', 'ink', 'text', 'line', 'pitch', 'width', 'sheet'].map(mode => {
      const t = document.createElement('template');
      t.innerHTML = '<p data-hwp-guide="0 922 16 0 0 40 600" data-hwp-body-bottom="940" style="line-height:26px"></p>' +
        '<p data-hwp-guide="1 40 16 0 0 40 600" style="line-height:26px"></p>' +
        '<p data-hwp-guide="1 66 16 440 1 40 600" style="line-height:32px">다음 쪽 제목</p>';
      const [last, spacer, title] = [...t.content.children] as HTMLElement[];
      if (mode === 'space') last.dataset.hwpBodyBottom = '950';
      if (mode === 'ink') last.dataset.hwpBodyBottom = '936';
      if (mode === 'text') last.textContent = '변경';
      if (mode === 'line') spacer.append(document.createElement('br'));
      if (mode === 'pitch') spacer.style.lineHeight = '25px';
      if (mode === 'width') last.dataset.hwpGuide = '0 922 16 0 0 40 500';
      if (mode === 'sheet') title.dataset.hwpGuide = '2 66 16 440 1 40 600';
      applyHwpFlow(t.content, mode === 'windows');
      return spacer.previousElementSibling?.hasAttribute('data-page-break') ?? false;
    });
  });
  expect(starts).toEqual([true, true, ...Array(7).fill(false)]);
});

test('a mixed final paragraph is measured only at a verified natural page cut', async ({ page }) => {
  await page.goto('/');
  const result = await page.evaluate(async () => {
    const { applyHwpFlow } = await import('/src/hwp/import-flow');
    const { hwpWrapFingerprint } = await import('/src/hwp-text-advances');
    return ['stored', 'mixed', 'windows', 'edit', 'short', 'earlier', 'pitch', 'top', 'manual'].map(mode => {
      const t = document.createElement('template');
      t.innerHTML = '<p data-hwp-guide="1 810 16 0 0 40 600" style="line-height:25px"></p>' +
        '<p data-hwp-guide="1 835 20 600 4 40 600" data-hwp-body-bottom="960" ' +
        'style="line-height:30px;--hwp-body-line:3 150 20 30">가나다라<span>마바사아</span></p>' +
        '<p data-hwp-guide="2 40 20 600 2 40 600" style="line-height:30px">다음 쪽</p>';
      const [blank, body, following] = [...t.content.children] as HTMLElement[];
      if (mode === 'stored' || mode === 'edit') body.dataset.hwpSourceWrap = JSON.stringify({
        fingerprint: hwpWrapFingerprint(body.textContent!), ends: [2, 4, 6, 8], bodyWidth: 600,
      });
      if (mode === 'edit') body.append('수정');
      if (mode === 'short') body.dataset.hwpBodyBottom = '950';
      if (mode === 'earlier') blank.textContent = '이전';
      if (mode === 'pitch') blank.style.lineHeight = '23px';
      if (mode === 'top') following.dataset.hwpGuide = '2 46 20 600 2 40 600';
      if (mode === 'manual') body.append(document.createElement('br'));
      applyHwpFlow(t.content, mode === 'windows');
      return body.dataset.hwpFitLine ?? null;
    });
  });
  expect(result).toEqual([...Array(3).fill('600 4 body'), ...Array(6).fill(null)]);
});

test('a merged title does not force equal column widths in a nested full-sheet form', async ({ page }) => {
  await page.goto('/');
  const results = await page.evaluate(async () => {
    const { applyHwpFlow } = await import('/src/hwp/import-flow');
    const { importEditableHwp } = await import('/src/hwp/editing');
    const { defaultPage } = await import('/src/types');
    const nested = '<table><tr><td><p>안쪽 표</p></td></tr></table>';
    const text = '<p style="font-size:12pt;line-height:20px;margin:0">' + '문서 양식'.repeat(6) + '</p>';
    return ['shared', 'windows', 'notFull', 'gap', 'otherPage'].map(mode => {
      const t = document.createElement('template');
      t.innerHTML = '<table data-hwp-guide="0 40 905 620 0 40 710" data-hwp-body-bottom="940" ' +
        'data-hwp-inline-table-top="0" style="width:620px;border-collapse:collapse">' +
        '<tr style="height:32px"><td colspan="3" colwidth="40,540,40"><p>신청서</p></td></tr>' +
        '<tr style="height:841px"><td colwidth="40"><p></p></td><td colwidth="540">' + nested +
        text.repeat(32) + nested + '</td><td colwidth="40"><p></p></td></tr>' +
        '<tr style="height:32px"><td colspan="3" colwidth="40,540,40"><p>용지 규격</p></td></tr></table>' +
        '<p data-hwp-guide="0 945 14 0 0 40 710" style="line-height:20px"></p>' +
        '<table data-hwp-guide="1 40 850 620 0 40 710"><tr><td>다음 쪽</td></tr></table>';
      const [table, gap, after] = [...t.content.children] as HTMLElement[];
      if (mode === 'notFull') table.dataset.hwpGuide = '0 40 810 620 0 40 710';
      if (mode === 'gap') gap.textContent = '추가 문구';
      if (mode === 'otherPage') after.dataset.hwpGuide = '2 40 850 620 0 40 710';
      applyHwpFlow(t.content, mode === 'windows');
      if (!table.dataset.hwpFitTable) return null;
      const { content } = importEditableHwp({ html: t.innerHTML, originalPages: 2, page: defaultPage, warnings: [] }, 'form.hwp');
      const rows = content.content!.find(n => n.type === 'table')!.content!;
      return [rows[1].attrs!.rowHeight, rows[0].content![0].attrs!.colwidth, rows[2].content![0].content![0].content![0].text];
    });
  });
  expect(results[0]).toEqual(results[1]);
  expect(results[0]![0]).toBeGreaterThan(808);
  expect(results[0]![0]).toBeLessThan(841);
  expect(results[0]!.slice(1)).toEqual([[40, 540, 40], '용지 규격']);
  expect(results.slice(2)).toEqual([null, null, null]);
});

test('a spacer run crossing sheets needs matching pitch on both sides and a full last line', async ({ page }) => {
  await page.goto('/');
  const starts = await page.evaluate(async () => {
    const { applyHwpFlow } = await import('/src/hwp/import-flow');
    return ['plain', 'windows', 'space', 'ink', 'text', 'line', 'pitch', 'width', 'sheet', 'short', 'gap', 'margin'].map(mode => {
      const t = document.createElement('template');
      t.innerHTML = '<p data-hwp-guide="0 886 16 0 0 40 600" style="line-height:26px"></p>' +
        '<p data-hwp-guide="0 912 16 0 0 40 600" data-hwp-body-bottom="940" style="line-height:26px"></p>' +
        '<p data-hwp-guide="1 40 16 0 0 40 600" style="line-height:26px"></p>' +
        '<p data-hwp-guide="1 66 16 0 0 40 600" style="line-height:26px"></p>' +
        '<p data-hwp-guide="1 92 16 440 1 40 600" style="line-height:32px">다음 쪽 제목</p>';
      const [previous, last, spacer, next, title] = [...t.content.children] as HTMLElement[];
      if (mode === 'space') last.dataset.hwpBodyBottom = '954';
      if (mode === 'ink') last.dataset.hwpBodyBottom = '926';
      if (mode === 'text') previous.textContent = '변경';
      if (mode === 'line') next.append(document.createElement('br'));
      if (mode === 'pitch') spacer.style.lineHeight = '25px';
      if (mode === 'width') last.dataset.hwpGuide = '0 912 16 0 0 40 500';
      if (mode === 'sheet') title.dataset.hwpGuide = '2 92 16 440 1 40 600';
      if (mode === 'short') previous.remove();
      if (mode === 'gap') title.dataset.hwpGuide = '1 94 16 440 1 40 600';
      if (mode === 'margin') last.style.marginBottom = '3px';
      applyHwpFlow(t.content, mode === 'windows');
      return spacer.previousElementSibling?.hasAttribute('data-page-break') ?? false;
    });
  });
  expect(starts).toEqual([true, true, ...Array(10).fill(false)]);
});

test('an adjacent inline grid can corroborate the first spacer but a floating or overflowing one cannot', async ({ page }) => {
  await page.goto('/');
  const starts = await page.evaluate(async () => {
    const { applyHwpFlow } = await import('/src/hwp/import-flow');
    return ['before', 'after', 'floating', 'overlap', 'far', 'room', 'afterOffset', 'afterFloating', 'afterHeight'].map(mode => {
      const t = document.createElement('template');
      const before = !mode.startsWith('after');
      const grid = (guide: string) => '<table data-hwp-guide="' + guide + '" data-hwp-body-bottom="940"><tbody><tr><td>표</td></tr></tbody></table>';
      t.innerHTML = (before ? grid('0 700 200 600 0 40 600') : '') +
        '<p data-hwp-guide="0 912 16 0 0 40 600" data-hwp-body-bottom="940" style="line-height:26px"></p>' +
        '<p data-hwp-guide="1 40 16 0 0 40 600" style="line-height:26px"></p>' +
        (before ? '<p data-hwp-guide="1 66 16 440 1 40 600">제목</p>' : grid('1 68 200 600 0 40 600'));
      const [last, spacer] = [...t.content.querySelectorAll('p')];
      const table = t.content.querySelector('table')!;
      if (mode.toLowerCase().includes('floating')) table.dataset.tableAnchor = '{}';
      if (mode === 'overlap') table.dataset.hwpGuide = '0 717 200 600 0 40 600';
      if (mode === 'far') table.dataset.hwpGuide = '0 670 200 600 0 40 600';
      if (mode === 'room') last.dataset.hwpBodyBottom = '956';
      if (mode === 'afterOffset') table.dataset.hwpGuide = '1 58 200 600 0 40 600';
      if (mode === 'afterHeight') table.dataset.hwpGuide = '1 68 900 600 0 40 600';
      applyHwpFlow(t.content, false);
      return spacer.previousElementSibling?.hasAttribute('data-page-break') ?? false;
    });
  });
  expect(starts).toEqual([true, true, ...Array(7).fill(false)]);
});
