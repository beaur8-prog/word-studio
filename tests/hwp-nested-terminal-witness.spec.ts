import { expect, test } from '@playwright/test';
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';
import fs from 'node:fs/promises';
import path from 'node:path';
import { createRequire } from 'node:module';
import { pathToFileURL } from 'node:url';

const req = createRequire(import.meta.url);

async function fixture(format: 'hwp' | 'hwpx', matches: boolean) {
  const root = path.dirname(req.resolve('@rhwp/core'));
  const { default: init, HwpDocument } = await import(pathToFileURL(path.join(root, 'rhwp.js')).href);
  await init({ module_or_path: await fs.readFile(path.join(root, 'rhwp_bg.wasm')) });
  const doc = HwpDocument.createEmpty();
  try {
    doc.createBlankDocument();
    doc.pasteHtml(0, 0, 0,
      '<table><tr><td style="width:460px;height:68px;padding:2px;border:none">' +
      '<table><tr><td style="width:140px;height:60px;padding:0"><p>Nested left</p></td>' +
      '<td style="width:160px;height:60px;padding:0"><p>Nested right</p></td></tr></table>' +
      '</td><td style="width:60px;height:68px;padding:0"><p>Outer right</p></td></tr></table>');
    const files = unzipSync(doc.exportHwpx()), section = 'Contents/section0.xml';
    const xml = strFromU8(files[section]);
    const innerStart = xml.indexOf('<hp:tbl ', xml.indexOf('<hp:tbl ') + 1);
    const innerEnd = xml.indexOf('</hp:tbl>', innerStart);
    expect(innerStart).toBeGreaterThan(0);
    expect(innerEnd).toBeGreaterThan(innerStart);
    const inner = xml.slice(innerStart, innerEnd).replace(/<hp:outMargin\b[^>]*\/>/,
      '<hp:outMargin left="0" right="0" top="150" bottom="150"/>');
    // The inner grid is 60px high plus two 2px outer margins. Its original
    // host line can fill this box exactly, or contain a stale smaller height.
    const units = matches ? 4800 : 4200;
    const tail = xml.slice(innerEnd).replace(/vertsize="\d+"/, `vertsize="${units}"`)
      .replace(/textheight="\d+"/, `textheight="${units}"`);
    files[section] = strToU8(xml.slice(0, innerStart) + inner + tail);
    const hwpx = zipSync(files), source = new HwpDocument(hwpx);
    try {
      const bytes = format === 'hwpx' ? hwpx : source.exportHwp();
      const native = new HwpDocument(bytes);
      try {
        const control = JSON.parse(native.getControls()).find(c => c.list === 0 && c.ctrlId === 'tbl');
        const owner = [{ controlIndex: control.controlIndex, cellIndex: 0, cellParaIndex: 0 }];
        const parent = JSON.stringify(owner);
        const nested = JSON.stringify([...owner, { controlIndex: 0, cellIndex: 0, cellParaIndex: 0 }]);
        const metrics = JSON.parse(native.getParagraphLineMetrics(0, 0, parent));
        const inside = JSON.parse(native.getTableCellBboxesByPath(0, 0, nested));
        const host = JSON.parse(native.getTableCellBboxesByPath(0, 0, parent)).find(c => c.cellIdx === 0);
        expect(metrics.stored).toBe(true);
        expect(metrics.lines).toHaveLength(1);
        expect(metrics.lines[0].spacing).toBeGreaterThan(0);
        expect(inside).toHaveLength(2);
        const top = Math.min(...inside.map(c => c.y)), end = Math.max(...inside.map(c => c.y + c.h));
        const fits = Math.abs(top - host.y - 4) < .16 && Math.abs(host.y + host.h - end - 4) < .16 &&
          Math.abs(metrics.lines[0].height - (end - top) - 4) < .16;
        return { bytes: [...bytes], fits, expectedGap: metrics.tables[0].outerBottom + (fits ? 0 : metrics.lines[0].spacing) };
      } finally { native.free(); }
    } finally { source.free(); }
  } finally { doc.free(); }
}

for (const format of ['hwp', 'hwpx'] as const) for (const matches of [true, false]) {
  test(`${format} preserves nested table spacing from the host cell and stored line (matches=${matches})`, async ({ page }, info) => {
    const { bytes, fits, expectedGap } = await fixture(format, matches);
    expect(fits).toBe(matches);
    await page.goto('/');
    const result = await page.evaluate(async ({ bytes, format }) => {
      const { HwpReaderSession } = await import('/src/hwp/reader.ts');
      const { importEditableHwp } = await import('/src/hwp/editing.ts');
      const { exportDocx, importFile } = await import('/src/document-io.ts');
      const { parseDocumentHtml, editorExtensions } = await import('/src/extensions.ts');
      const { generateHTML } = await import('/node_modules/.vite/deps/@tiptap_react.js');
      const { createPrintLayout } = await import('/src/print-layout.ts');
      const source = new HwpReaderSession(), name = 'Nested.' + format;
      const gaps: number[] = [], exports: number[][] = [];
      try {
        await source.open(new File([Uint8Array.from(bytes)], name));
        let doc = importEditableHwp(await source.editable(), name);
        for (let stage = 0; stage < 3; stage++) {
          const layout = await createPrintLayout(generateHTML(doc.content, editorExtensions), doc.page);
          try {
            const table = layout.element.querySelector<HTMLTableElement>('.print-content td table')!;
            if (table.rows[0].cells.length !== 2 || !table.textContent?.includes('Nested right'))
              throw new Error('Nested table lost its original cells');
            gaps.push(parseFloat(getComputedStyle(table).marginBottom));
          } finally { layout.dispose(); }
          if (stage < 2) {
            const blob = await exportDocx(doc);
            exports.push([...new Uint8Array(await blob.arrayBuffer())]);
            const saved = await importFile(new File([blob], 'Nested.docx'));
            doc = { ...saved.document, content: parseDocumentHtml(saved.html!) };
          }
        }
        return { gaps, exports };
      } finally { source.close(); }
    }, { bytes, format });
    for (const gap of result.gaps) expect(Math.abs(gap - expectedGap)).toBeLessThan(.08);
    for (const [index, bytes] of result.exports.entries())
      await fs.writeFile(info.outputPath(`textbox-save-nested-witness-${index + 1}.docx`), Uint8Array.from(bytes));
  });
}
