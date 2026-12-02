import { expect, test } from '@playwright/test';

test('merged source cuts use the authored grid, original paragraph breaks and visible footer', async ({ page }) => {
  await page.goto('/');
  const result = await page.evaluate(async () => {
    const { authoredMergedCuts, visibleMergedCut } = await import('/src/hwp-merged-overhang.ts');
    const { hwpOverhangCellFingerprint, parseHwpTableContinuation } = await import('/src/hwp-table-continuation.ts');
    const { hwpWrapFingerprint } = await import('/src/hwp-text-advances.ts');
    const sheet = document.createElement('div');
    sheet.className = 'print-page';
    sheet.innerHTML = '<div class="body"><table><tbody>' +
      '<tr><th>A</th><th>B</th><th>C</th></tr>' +
      '<tr><td rowspan="2"><p></p></td><td><p>First</p></td><td><p>Label</p></td></tr>' +
      '<tr><td><p>Text</p></td><td><p>Other</p></td></tr>' +
      '<tr><td>1</td><td>2</td><td>3</td></tr></tbody></table></div><div class="print-footer"><span>2</span></div>';
    const table = sheet.querySelector('table')!, body = sheet.querySelector<HTMLElement>('.body')!;
    const story = sheet.querySelector<HTMLElement>('.print-footer')!, digit = story.firstElementChild as HTMLElement;
    const row = table.rows[2], texts = ['Text','Other'], prefixes = texts.map(hwpWrapFingerprint);
    const proof = { row:2, rows:4, bodyWidth:300, bodyHeight:160, tableTop:0,
      cells:texts.map(text => hwpOverhangCellFingerprint([text])),
      overhang:{ page:2, end:180, merged:{number:2, ownerTop:110, rowTop:145, left:0, widths:[90,90],
        prefixes, preceding:['','First','Label'].map(text => hwpOverhangCellFingerprint([text])) } } };
    table.dataset.hwpTableContinuation = JSON.stringify(proof);
    const clean = authoredMergedCuts(sheet).has(table);
    const p = row.cells[0].firstElementChild!;
    p.append(document.createElement('br'));
    const afterBreak = authoredMergedCuts(sheet).has(table);
    p.lastElementChild!.remove();
    p.append(' changed');
    const afterTyping = authoredMergedCuts(sheet).has(table);
    p.textContent = 'Text';
    proof.overhang.merged.prefixes = ['invalid'];
    const malformed = !!parseHwpTableContinuation(JSON.stringify(proof));
    sheet.style.cssText = 'position:fixed;top:0;left:0;width:300px;height:250px';
    table.style.cssText = 'width:300px;border-collapse:collapse;table-layout:fixed';
    story.style.cssText = 'position:absolute;inset:0 auto auto 0;width:100%;height:100%';
    digit.style.cssText = 'position:absolute;font:16px Arial';
    document.body.append(sheet);
    try {
      table.deleteRow(3);
      const box = row.getBoundingClientRect(), tableBox = table.getBoundingClientRect();
      const cut = {table,body,rowIndex:2,bottom:box.bottom,boundary:tableBox.bottom,prefixes,rowTop:box.top};
      digit.style.left = '2px'; digit.style.top = (box.top - sheet.getBoundingClientRect().top) + 'px';
      const clear = visibleMergedCut(cut,table,body) !== undefined;
      const range = document.createRange(); range.selectNodeContents(p);
      const text = range.getBoundingClientRect(), paper = sheet.getBoundingClientRect();
      digit.style.left = (text.left-paper.left)+'px'; digit.style.top = (text.top-paper.top)+'px';
      const touching = visibleMergedCut(cut,table,body) !== undefined;
      digit.style.left = '2px';
      const movedText = visibleMergedCut({...cut,prefixes:['different',prefixes[1]]},table,body) !== undefined;
      return {clean,afterBreak,afterTyping,malformed,clear,touching,movedText};
    } finally { sheet.remove(); }
  });
  expect(result).toEqual({clean:true,afterBreak:false,afterTyping:false,malformed:false,clear:true,touching:false,movedText:false});
});
