import { expect, test } from '@playwright/test';
import { readFile } from 'node:fs/promises';
import { deflateSync, strToU8 } from 'fflate';
import { packFlowGrid, parseFlowGrid, type FlowGrid } from '../src/hwp-flow-grid';

const example: FlowGrid = [
  46000,
  66500,
  ['811c9dc59e3779b9', [], [[0, 0, 1000, 1000, 830, 450, 0, 0, 393216]]],
  [[2, 1, 45000, 1480, 120, 120, 120, 120, 140, 140, 140, 140, 0, -15]],
  [
    [0, 0, 1, 1, 45000, 1480, 140, 140, 140, 140, 0],
    [1, 0, 1, 1, 45000, 1480, 140, 140, 140, 140, 1],
  ],
  [[['0123456789abcdef', [], [[0, 0, 1000, 1000, 850, 100, 0, 44000, 393216]]], 0, 0]],
  [
    [0, 0, 0, 1],
    [1, 0, 0, 1],
  ],
];
const packed = packFlowGrid(example)!;

test('bounded grid measurements contain numeric geometry and text keys only', () => {
  expect(parseFlowGrid(packed)).toEqual(example);
  const untrusted = (input: any) => {
    const bytes = strToU8(JSON.stringify(input));
    return '1.' + bytes.length + '.' + Buffer.from(deflateSync(bytes)).toString('base64');
  };
  for (const bad of [
    '<hp:t>body</hp:t>',
    '1.10485760.eA==',
    packed.replace(/^1\.\d+\./, '1.10.'),
    packed.slice(0, 10),
    untrusted([
      ...example.slice(0, 6),
      [
        [0, 0, 0, 90],
        [0, 0, 1, 2],
      ],
    ]),
    untrusted([...example.slice(0, 5), [[['<hp:t>content</hp:t>', [], []], 0, 0]], example[6]]),
    untrusted([1e9, ...example.slice(1)]),
  ])
    expect(parseFlowGrid(bad)).toBeUndefined();
});

test('DOCX carries a whole grid proof, a text or formatting edit retires it, and undo restores it', async ({
  page,
}) => {
  await page.goto('/');
  const actions = await page.evaluate(async (raw) => {
    const { Editor } = await import('/node_modules/.vite/deps/@tiptap_react.js');
    const { editorExtensions, parseDocumentHtml } = await import('/src/extensions.ts');
    const { exportDocx, importFile } = await import('/src/document-io.ts');
    const doc = {
      format: 'word-studio',
      version: 1,
      title: '편집',
      comments: [],
      updatedAt: new Date().toISOString(),
      page: { size: 'A4', orientation: 'portrait', margin: 20, header: '', footer: '', pageNumbers: false },
      content: parseDocumentHtml(
        '<table data-hwp-flow-grid="' +
          raw +
          '"><tr><th><p>column</p></th></tr><tr><td><p>content</p></td></tr></table>',
      ),
    };
    const opened = await importFile(new File([await exportDocx(doc)], 'whole.docx'));
    const editor = new Editor({
      extensions: editorExtensions,
      content: opened.html ? parseDocumentHtml(opened.html) : opened.document.content,
    });
    try {
      const state = () => editor.state.doc.firstChild?.attrs.hwpFlowGrid === raw;
      const out = [state()];
      let pos = 0;
      editor.state.doc.descendants((n, i) => {
        if (n.isText && n.text === 'content') pos = i;
      });
      if (!pos) throw Error('missing cell');
      editor.commands.insertContentAt(pos + 1, 'X');
      out.push(state());
      editor.commands.undo();
      out.push(state());
      editor
        .chain()
        .setTextSelection({ from: pos, to: pos + 3 })
        .toggleBold()
        .run();
      out.push(state());
      editor.commands.undo();
      out.push(state());
      return out;
    } finally {
      editor.destroy();
    }
  }, packed);
  expect(actions).toEqual([true, false, true, false, true]);
});

test('native grid recovery checks every cell and never reuses line starts for edited text', async ({ page }) => {
  await page.goto('/');
  const template = await readFile('tests/fixtures/hwp/landscape-pagination.hwp');
  const result = await page.evaluate(async (data) => {
    const { default: init, HwpDocument } = await import('/node_modules/@rhwp/core/rhwp.js');
    await init({ module_or_path: new URL('/node_modules/@rhwp/core/rhwp_bg.wasm', location.origin) });
    const { readFlowGrids, restoreFlowGrids } = await import('/src/hwp/native-flow-grid.ts');
    const { parseFlowGrid } = await import('/src/hwp-flow-grid.ts');
    const { default: JSZip } = await import('/node_modules/.vite/deps/jszip.js');
    const native = new HwpDocument(Uint8Array.from(atob(data), (c) => c.charCodeAt(0)));
    const zip = await JSZip.loadAsync(native.exportHwpx());
    native.free();
    const key = 'Contents/section0.xml';
    const xml = await zip.file(key).async('string');
    const grid = xml.match(/<hp:tbl\b[\s\S]*?<\/hp:tbl>/)?.[0];
    if (!grid) throw Error('grid absent');
    const body = xml
      .replace(grid, '')
      .replace(
        '</hs:sec>',
        '<hp:p id="11" paraPrIDRef="0" styleIDRef="0" pageBreak="1" columnBreak="0" merged="0"><hp:run charPrIDRef="0">' +
          grid +
          '</hp:run><hp:linesegarray><hp:lineseg textpos="0" vertpos="0" vertsize="1000" textheight="1000" baseline="850" spacing="400" horzpos="0" horzsize="0" flags="393216"/></hp:linesegarray></hp:p></hs:sec>',
      );
    const get = async (text: string) => {
      zip.file(key, text);
      return new HwpDocument(await zip.generateAsync({ type: 'uint8array' }));
    };
    const source = await get(body);
    const record = readFlowGrids(source)(0, 1, 0),
      lines = parseFlowGrid(record);
    source.free();
    if (!lines) throw Error('no measurements');
    const tag = '<table data-export-flow-grid="true" data-hwp-flow-grid="' + record + '"></table>';
    const changed = body.replaceAll('ROW-01-COLUMN-1', 'EDITED-ROW-01');
    if (changed === body) throw Error('edit failed');
    const cases = [];
    for (const xml of [body, changed]) {
      const input = await get(xml);
      const output = restoreFlowGrids(HwpDocument, input, tag, 'hwpx');
      cases.push(output !== input);
      if (input !== output) output.free();
      input.free();
    }
    return { cases, paragraphs: lines[5].length, cells: lines[4].length, pages: lines[6][0][3] + 1 };
  }, template.toString('base64'));
  expect(result).toEqual({ cases: [true, false], paragraphs: 50, cells: 50, pages: 4 });
});
