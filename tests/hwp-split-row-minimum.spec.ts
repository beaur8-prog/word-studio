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
