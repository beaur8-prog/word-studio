import { expect, test } from '@playwright/test';

test('fractional grid lines in a fixed HWP frame use reversible Word insets', async ({ page }) => {
  await page.goto('/');
  const result = await page.evaluate(async () => {
    const { W, all, child, val } = await import('/src/docx-format.ts');
    const { projectHwpGridInsets, restoreHwpGridInsets } = await import('/src/hwp-word-grid-insets.ts');
    const { hwpSourceSpacesNamespace: A } = await import('/src/hwp-text-advances.ts');
    const { paragraphTableNamespace: P } = await import('/src/table-anchor-data.ts');
    const row = '<w:tr><w:trPr><w:cantSplit/><w:trHeight w:hRule="atLeast" w:val="180"/></w:trPr><w:tc>' +
      '<w:tcPr><w:tcW w:type="dxa" w:w="3200"/><w:tcBorders><w:top w:val="single" w:sz="3"/>' +
      '<w:bottom w:val="dotted" w:sz="2"/></w:tcBorders><w:tcMar>' +
      '<w:top w:w="45" w:type="dxa"/><w:left w:w="25" w:type="dxa"/><w:bottom w:w="45" w:type="dxa"/>' +
      '</w:tcMar></w:tcPr><w:p wsa:fixed="1"><w:pPr><w:spacing w:lineRule="exact" w:line="210"/></w:pPr>' +
      '<w:r><w:t>표의 내용</w:t></w:r></w:p></w:tc></w:tr>';
    const xml = '<w:body xmlns:w="' + W + '" xmlns:ws="' + P + '" xmlns:wsa="' + A + '">' +
      '<w:tbl ws:inlineOuterTop="160"><w:tr><w:tc><w:tbl><w:tblPr><w:tblLayout w:type="fixed"/></w:tblPr>' +
      row.repeat(2) + '</w:tbl></w:tc></w:tr></w:tbl></w:body>';
    const parse = (s: string) => new DOMParser().parseFromString(s, 'application/xml');
    const insets = (d: Document) => all(d, 'tcMar').flatMap((m: Element) =>
      ['top', 'left', 'bottom'].map(k => Number(val(child(m, k), 'w'))));
    const doc = parse(xml);
    projectHwpGridInsets(doc);
    projectHwpGridInsets(doc);
    const serialized = new XMLSerializer().serializeToString(doc);
    const copy = parse(serialized);
    restoreHwpGridInsets(copy);
    const edit = parse(serialized);
    child(all(edit, 'tcMar')[1], 'bottom')!.setAttributeNS(W, 'w:w', '65');
    restoreHwpGridInsets(edit);
    const skipped = [
      xml.replace('ws:inlineOuterTop="160"', ''), xml.replaceAll('wsa:fixed="1"', ''),
      xml.replace('w:sz="3"', 'w:sz="6"'), xml.replace('w:type="fixed"', 'w:type="autofit"'),
      xml.replace('w:w="45"', 'w:w="40"'), xml.replace('w:lineRule="exact"', 'w:lineRule="auto"'),
      xml.replace('w:cantSplit/', 'w:cantSplit w:val="off"/'), xml.replace('w:hRule="atLeast"', 'w:hRule="exact"'),
    ].map(s => {
      const d = parse(s), before = new XMLSerializer().serializeToString(d);
      projectHwpGridInsets(d);
      return new XMLSerializer().serializeToString(d) === before;
    });
    return { exported: insets(doc), reopened: insets(copy), edited: insets(edit), skipped };
  });
  expect(result.exported).toEqual([49, 25, 50, 49, 25, 50]);
  expect(result.reopened).toEqual([45, 25, 45, 45, 25, 45]);
  expect(result.edited).toEqual([49, 25, 50, 49, 25, 65]);
  expect(result.skipped).toEqual(Array(8).fill(true));
});

test('a public lease preserves the same cell margins, border widths and text after two Word saves', async ({ page }) => {
  await page.goto('/');
  const grids = await page.evaluate(async () => {
    const { HwpReaderSession } = await import('/src/hwp/reader.ts');
    const { importEditableHwp } = await import('/src/hwp/editing.ts');
    const { exportDocx, importFile } = await import('/src/document-io.ts');
    const { parseDocumentHtml } = await import('/src/extensions.ts');
    const { all, child, val } = await import('/src/docx-format.ts');
    const { paragraphTableNamespace } = await import('/src/table-anchor-data.ts');
    const { default: JSZip } = await import('/node_modules/.vite/deps/jszip.js');
    const response = await fetch('/tests/fixtures/hwp/standard-lease.hwp');
    if (!response.ok) throw new Error('Missing public lease');
    const file = new File([await response.blob()], 'standard-lease.hwp'), session = new HwpReaderSession();
    let doc;
    try { await session.open(file); doc = await importEditableHwp(await session.editable(), file.name); }
    finally { session.close(); }
    const rounds = [];
    for (let i = 0; i < 2; i++) {
      const blob = await exportDocx(doc), zip = await JSZip.loadAsync(await blob.arrayBuffer());
      const main = new DOMParser().parseFromString(await zip.file('word/document.xml')!.async('string'), 'application/xml');
      const tables = all(main, 'tbl').filter((table: Element) => table.hasAttributeNS(paragraphTableNamespace, 'innerPadding'));
      rounds.push(tables.map((table: Element) => ({
        original: table.getAttributeNS(paragraphTableNamespace, 'innerPadding'),
        margins: all(table, 'tcMar').map((edge: Element) => ['top', 'bottom'].map(side => val(child(edge, side), 'w'))),
        top: val(child(all(table, 'tcBorders')[0], 'top'), 'sz'),
        text: table.textContent,
      })));
      if (!i) {
        const loaded = await importFile(new File([blob], 'reopened.docx'));
        doc = { ...loaded.document, content: parseDocumentHtml(loaded.html!) };
      }
    }
    return rounds;
  });
  expect(grids[0].map(t => t.margins.length)).toEqual([40, 8, 12]);
  for (const table of grids[0]) {
    expect(table.original).toBe('57');
    expect(table.margins[0]).toEqual(['61', '61']);
    expect(table.top).toBe('3');
  }
  expect(grids[1]).toEqual(grids[0]);
});
