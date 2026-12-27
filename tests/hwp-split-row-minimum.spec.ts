import { expect, test } from '@playwright/test';
import JSZip from 'jszip';

test('a split HWP body row exports its physical minimum and retains its editable height', async ({ page }) => {
  await page.goto('/');
  const editor = page.getByRole('textbox', { name: '문서 편집 영역', exact: true });
  const results = await editor.evaluate(async root => {
    const { sourceSplitRowMinimum } = await import('/src/hwp/source-table-continuation.ts');
    const { exportDocx, importFile } = await import('/src/document-io.ts');
    const { parseDocumentHtml } = await import('/src/extensions.ts');
    const cells = [0, 1].map(col => ({ index: col, row: 1, col, rowSpan: 1, colSpan: 1 }));
    const boxes = [0, 1].flatMap(pageIndex => cells.map(c => ({ cellIdx: c.index, row: 1,
      pageIndex, y: pageIndex ? 20 : 160, w: 100, h: pageIndex ? 80 : 28 })));
    const literals = ['Editable\nline', 'Body cell'];
    const reader = { getCellParagraphCount: () => 1,
      getTextInCellByPath: (_s, _p, path) => literals[JSON.parse(path)[0].cellIndex] };
    const proof = sourceSplitRowMinimum(reader,0,2,0,cells,boxes,108);
    const merged = sourceSplitRowMinimum(reader,0,2,0,[{ ...cells[0], rowSpan:2 },cells[1]],boxes,108);
    const incomplete = sourceSplitRowMinimum(reader,0,2,0,cells,boxes.slice(1),108);
    const fixedSpaceReader = { ...reader, getTextInCellByPath: () => 'a\u2007b\u2007c' };
    const convertedSpaceReader = { ...reader, getTextInCellByPath: () => 'a\u2005b\u2007c' };
    const literalSpace = sourceSplitRowMinimum(fixedSpaceReader,0,2,0,cells,boxes,108);
    const nativeSpace = sourceSplitRowMinimum(fixedSpaceReader,0,2,0,cells,boxes,108,() => [1]);
    const convertedSpace = sourceSplitRowMinimum(convertedSpaceReader,0,2,0,cells,boxes,108);
    const encoded = JSON.stringify(proof);
    const cell = (header: boolean, html: string) => header
      ? '<th colwidth="100"><p>'+html+'</p></th>'
      : '<td colwidth="100" style="padding:0;border:0"><p>'+html+'</p></td>';
    const html = '<table style="width:200px"><tbody><tr>'+cell(true,'Left')+cell(true,'Right')+'</tr>' +
      "<tr data-row-split='allow' style='height:108px' data-hwp-split-row-minimum='"+encoded+"'>" +
      cell(false,'Editable<br>line')+cell(false,'Body cell')+'</tr></tbody></table>';
    const view = (root as HTMLElement & { editor: import('@tiptap/core').Editor }).editor;
    view.chain().setMeta('addToHistory', false).setContent(parseDocumentHtml(html)).run();
    const setup = { size:'A4', orientation:'portrait', margin:12, header:'', footer:'', pageNumbers:false };
    const saves = [];
    async function save(content = view.getJSON()) {
      const blob = await exportDocx({ format:'word-studio', version:1, title:'Editable split row',
        id:'fixture', updatedAt:new Date().toISOString(), page:setup, comments:[], content });
      saves.push([...new Uint8Array(await blob.arrayBuffer())]);
      return blob;
    }
    const first = await save();
    const opened = await importFile(new File([first],'split.docx'));
    const again = parseDocumentHtml(opened.html), row = again.content[0].content[1];
    await save(again);
    let pos = 0;
    view.state.doc.descendants((n, start) => { if (n.isText && n.text==='Body cell') pos = start + 2; });
    if (!pos) throw Error('Missing editable cell');
    view.commands.setTextSelection(pos);
    view.commands.insertContent('!');
    await save();
    view.commands.undo();
    await save();
    view.commands.redo();
    await save();
    const resized = structuredClone(again);
    resized.content[0].content[1].attrs.rowHeight = 130;
    await save(resized);
    return { proof, merged:!!merged, incomplete:!!incomplete, rowAttrs:row.attrs, saves,
      spaces:[literalSpace.fingerprint,nativeSpace.fingerprint,convertedSpace.fingerprint] };
  });
  expect(results.proof.fragment).toBe(28);
  expect([results.merged,results.incomplete]).toEqual([false,false]);
  expect(results.spaces[1]).toBe(results.spaces[2]);
  expect(results.spaces[0]).not.toBe(results.spaces[1]);
  expect(results.rowAttrs.rowHeight).toBeCloseTo(108);
  expect(results.rowAttrs.hwpSplitRowMinimum).toBeTruthy();
  const measured = [];
  for (const bytes of results.saves) {
    const z = await JSZip.loadAsync(new Uint8Array(bytes));
    const xml = await z.file('word/document.xml')!.async('string');
    const rows = xml.match(/<w:tr\b[^>]*>[\s\S]*?<\/w:tr>/g)!;
    const height = Number(rows[1].match(/<w:trHeight\b[^>]*w:val="(\d+)"/)?.[1]);
    measured.push({ height, witnessed: rows[1].includes('wsr:splitMinimum=') });
  }
  expect(measured.map(x=>x.witnessed)).toEqual([true,true,false,true,false,false]);
  expect(measured[0]).toEqual(measured[1]);
  expect(measured[0]).toEqual(measured[3]);
  expect(measured[2].height - measured[0].height).toBe(1200);
  expect(measured[5].height - measured[2].height).toBe(330);
  const zip = await JSZip.loadAsync(new Uint8Array(results.saves[0]));
  const xml = await zip.file('word/document.xml')!.async('string');
  const changed = xml.replace(/(<w:trHeight[^>]*?w:val=")\d+(")/, (_match, before, after) => before+'1970'+after);
  expect(changed).not.toBe(xml);
  zip.file('word/document.xml',changed);
  const external = await editor.evaluate(async (_node, bytes) => {
    const { importFile }=await import('/src/document-io.ts');
    const { parseDocumentHtml }=await import('/src/extensions.ts');
    const result=await importFile(new File([new Uint8Array(bytes)],'external.docx'));
    return parseDocumentHtml(result.html).content[0].content[1].attrs;
  }, [...await zip.generateAsync({type:'uint8array'})]);
  expect(external.hwpSplitRowMinimum).toBeNull();
  expect(external.rowHeight).toBeGreaterThan(130);
});

test('a witnessed two-page minimum follows both column widths, the current paper and the full row text', async ({ page }) => {
  await page.goto('/');
  const results = await page.evaluate(async () => {
    const { parseHwpSplitRowMinimum, measuredSplitRowParts } = await import('/src/hwp-split-row-minimum');
    const { sourceSplitRowMinimum } = await import('/src/hwp/source-table-continuation');
    const { tableFragmenter } = await import('/src/table-fragments');
    const cells = [0, 1].map(col => ({ index: col, row: 1, col, rowSpan: 1, colSpan: 1 }));
    const boxes = [0, 1].flatMap(pageIndex => cells.map(c => ({
      pageIndex, cellIdx: c.index, row: 1, y: pageIndex ? 40 : 300, w: 200, h: pageIndex ? 54 : 296,
    })));
    const reader = {
      getCellParagraphCount: () => 2,
      getTextInCellByPath: (_s, _p, path) => {
        const c = JSON.parse(path)[0];
        return c.cellParaIndex ? '끝' : c.cellIndex ? '내용' : '구분';
      },
    };
    const proof = sourceSplitRowMinimum(reader, 0, 0, 0, cells, boxes, 370, undefined, true);
    const invalid = [[54, 100], [200, 170], [296, -54], [296, 54, 1], ['296', 54]];
    const rejected = invalid.map(parts => !parseHwpSplitRowMinimum(JSON.stringify({ ...proof, parts })));
    const cases = ['original', 'width', 'body', 'height', 'text', 'header', 'exact', 'split', 'manual', 'space', 'short'].map(mode => {
      const t = document.createElement('table');
      t.style.cssText = 'border-collapse:collapse;table-layout:fixed;width:400px';
      t.dataset.hwpTableContinuation = JSON.stringify({ row: 1, rows: 4, bodyWidth: 400, bodyHeight: 600,
        tableTop: 3, cells: ['a'.repeat(16), 'b'.repeat(16)] });
      t.innerHTML = '<tr><th>항목</th><th>설명</th></tr><tr style="height:370px" data-row-split="allow">' +
        '<td><p>구분</p><p>끝</p></td><td><p>내용</p><p>끝</p></td></tr>';
      for (const c of t.rows[1].cells) {
        c.style.cssText = 'padding:0;vertical-align:top';
        c.firstElementChild!.setAttribute('style', 'height:284px;margin:0');
        c.lastElementChild!.setAttribute('style', 'height:52px;margin:0;line-height:52px');
        if (mode === 'space') c.firstElementChild!.setAttribute('style', 'height:180px;margin:0');
      }
      const r = t.rows[1];
      r.dataset.hwpSplitRowMinimum = JSON.stringify(proof);
      document.body.append(t);
      if (mode === 'width') t.style.width = '410px';
      if (mode === 'height') r.style.height = '365px';
      if (mode === 'text') r.cells[0].firstChild!.textContent = '다른 구분';
      if (mode === 'header') t.rows[0].innerHTML = '<td>항목</td><td>설명</td>';
      if (mode === 'exact') r.dataset.wordRowRule = 'exact';
      if (mode === 'split') r.dataset.rowSplit = 'avoid';
      if (mode === 'manual') r.cells[1].firstElementChild!.append(document.createElement('br'));
      const bodyHeight = () => mode === 'body' ? 615 : 600;
      const heights = measuredSplitRowParts(r, bodyHeight()) ?? null;
      const { splitElement } = tableFragmenter({ bodyHeight, hasDeferredNote: () => false, deferredNotes: () => new Set() });
      const tail = splitElement(r, r.getBoundingClientRect().top + (mode === 'short' ? 286 : 300));
      const answer = [heights, tail?.style.height ?? null];
      t.remove();
      return answer;
    });
    return { rejected, cases };
  });
  expect(results.rejected).toEqual(Array(5).fill(true));
  expect(results.cases[0][0]).toEqual([296, 54]);
  // The last full line ends at 284. Unused space up to 300 remains
  // on this sheet, and the original 54px continuation survives.
  expect(parseFloat(results.cases[0][1])).toBeCloseTo(54);
  expect(parseFloat(results.cases[4][1])).toBeCloseTo(86);
  expect(results.cases.slice(1, 9).map(v => v[0])).toEqual(Array(8).fill(null));
  expect(parseFloat(results.cases[9][1])).toBeCloseTo(54);
  expect(parseFloat(results.cases[10][1])).toBeCloseTo(64);
});

test('a blank split-row continuation in the editor counts the full head and one paper gap', async ({ page }) => {
  await page.goto('/');
  const editor = page.getByRole('textbox', { name: '문서 편집 영역', exact: true });
  const result = await editor.evaluate(async root => {
    const { paginateCellRow } = await import('/src/editor-cell-pagination');
    const { hwpWrapFingerprint } = await import('/src/hwp-text-advances');
    const { parseDocumentHtml } = await import('/src/extensions');
    const { documentScale } = await import('/src/document-scale');
    const tiptap = (root as HTMLElement & { editor: import('@tiptap/core').Editor }).editor;
    return ['original', 'text', 'width', 'body', 'header'].map(mode => {
      const t = document.createElement('table');
      t.style.width = '400px';
      t.dataset.hwpTableContinuation = JSON.stringify({ row: 1, rows: 4, bodyWidth: 400, bodyHeight: 600,
        tableTop: 3, cells: ['a'.repeat(16), 'b'.repeat(16)] });
      const th = mode === 'header' ? 'td' : 'th';
      t.innerHTML = '<tr>' + ['항목', '본문'].map(label =>
        '<' + th + ' colwidth="200"><p>' + label + '</p></' + th + '>').join('') + '</tr>' +
        '<tr style="height:370px" data-row-split="allow"><td colwidth="200"><p>구분</p></td>' +
        '<td colwidth="200"><p>내용</p></td></tr>';
      const tr = t.rows[1];
      tr.dataset.hwpSplitRowMinimum = JSON.stringify({
        height: 370, fragment: 54, widths: [200, mode === 'width' ? 215 : 200], parts: [296, 54],
        fingerprint: hwpWrapFingerprint(JSON.stringify([['구분'], ['내용']])),
      });
      const first = tr.querySelector('p')!;
      first.dataset.hwpSourceSpaces = 'true';
      first.dataset.hwpSourceWrap = JSON.stringify({ ends: [1, 2], fingerprint: hwpWrapFingerprint('구분') });
      if (mode === 'text') tr.cells[1].firstElementChild!.textContent = '수정';
      tiptap.chain().setMeta('addToHistory', false).setContent(parseDocumentHtml(t.outerHTML)).run();
      const row = root.querySelector('tr[data-hwp-split-row-minimum]') as HTMLTableRowElement;
      for (const cell of row.cells) cell.style.verticalAlign = 'top';
      const scale = documentScale(row), height = mode === 'body' ? 700 : 680;
      const origin = row.getBoundingClientRect().top - (height - 40 - 300) * scale;
      const pos = tiptap.view.posAtDOM(row, 0) - 1;
      const flow = paginateCellRow(tiptap.view, row, pos, { height, top: 40, bottom: 40,
        extra: 0, origin, scale, removed: [] });
      return flow && Math.round(flow.extra);
    });
  });
  // 300 + 54 + (40 + 24 + 40) - 370. Edited rows retain their full minimum.
  expect(result).toEqual([88, 104, 104, 104, 104]);
});
