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
  const frame = [0, -1, 1, 0, 0, 0, 0, 0, 0, [0], '1234567890abcdef', 120, 120, 1];
  expect(
    parseFlowGrid(
      untrusted([
        ...example.slice(0, 6),
        [
          [0, 0, 0, 0],
          [1, 0, 0, 0],
        ],
        [...frame, [[7200, 3600]]],
      ]),
    )?.[7]?.[14],
  ).toEqual([[7200, 3600]]);
  const continued = (mode: number) =>
    untrusted([...example.slice(0, 3), [[...example[3][0], 0, 0, 0, 0, 0, mode]], ...example.slice(4)]);
  expect(parseFlowGrid(continued(5))?.[3][0][19]).toBe(5);
  for (const bad of [
    continued(-1),
    continued(6),
    untrusted([...example, [...frame, [[0, 3600]]]]),
    untrusted([...example, [...frame, [[7200, 1e8]]]]),
    untrusted([...example, [...frame, Array.from({ length: 33 }, () => [100, 200])]]),
    untrusted([...example, [...frame.slice(0, -1), 88]]),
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
    untrusted([...example.slice(0, 3), [[...example[3][0], 0, 400000, 0, 0, 0]], ...example.slice(4)]),
    untrusted([...example.slice(0, 3), [[...example[3][0], 0, 0, 0, -1, 0]], ...example.slice(4)]),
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
    // A continued table's repeat flag also applies when no particular
    // cell is marked as a header. Keep the original split mode as well.
    const missing = body.replace('repeatHeader="1"', 'repeatHeader="0"');
    if (missing === body) throw Error('missing repeat flag');
    for (const xml of [body, changed, missing]) {
      const input = await get(xml);
      const output = restoreFlowGrids(HwpDocument, input, tag, 'hwpx');
      const props = JSON.parse(output.getTableProperties(0, 1, 0));
      cases.push([output !== input, props.pageBreak, props.repeatHeader]);
      if (input !== output) output.free();
      input.free();
    }
    return {
      cases,
      host: lines[3][0].slice(14, 19),
      mode: lines[3][0][19],
      paragraphs: lines[5].length,
      cells: lines[4].length,
      pages: lines[6][0][3] + 1,
    };
  }, template.toString('base64'));
  expect(result).toEqual({
    cases: [[true, 2, true], [false, 2, true], [true, 2, true]],
    host: [0, 0, 0, 0, 0], mode: 5, paragraphs: 50, cells: 50, pages: 4,
  });
});

test('side-by-side tall tables share the original line in either format, with a live separator and cell edit veto', async ({
  page,
}) => {
  await page.goto('/');
  const template = await readFile('tests/fixtures/hwp/landscape-pagination.hwp');
  const cases = await page.evaluate(async (data) => {
    const { default: init, HwpDocument } = await import('/node_modules/@rhwp/core/rhwp.js');
    await init({ module_or_path: new URL('/node_modules/@rhwp/core/rhwp_bg.wasm', location.origin) });
    const { readFlowGrids, restoreFlowGrids } = await import('/src/hwp/native-flow-grid.ts');
    const { default: JSZip } = await import('/node_modules/.vite/deps/jszip.js');
    const base = new HwpDocument(Uint8Array.from(atob(data), (c) => c.charCodeAt(0)));
    const zip = await JSZip.loadAsync(base.exportHwpx());
    base.free();
    const key = 'Contents/section0.xml';
    const xml = await zip.file(key).async('string');
    const grid = xml.match(/<hp:tbl\b[\s\S]*?<\/hp:tbl>/)?.[0];
    if (!grid) throw Error('missing table');
    const left =
      grid
        .slice(0, grid.indexOf('</hp:tr>'))
        .replace('rowCnt="25"', 'rowCnt="1"')
        .replace('width="70000"', 'width="32000"')
        .replace('height="156000"', 'height="36000"')
        .replaceAll('width="35000"', 'width="16000"')
        .replaceAll('height="3000"', 'height="36000"')
        .replaceAll('horzsize="34718"', 'horzsize="15718"')
        .replace('treatAsChar="0"', 'treatAsChar="1"')
        .replace('horzRelTo="COLUMN"', 'horzRelTo="PARA"') + '</hp:tr></hp:tbl>';
    const right = left.replace(/<hp:tbl id="\d+"/, '<hp:tbl id="21764123"').replaceAll('COLUMN-', 'RIGHT-');
    const run = (body: string, lines = '') =>
      '<hp:p id="1" paraPrIDRef="0" styleIDRef="0" pageBreak="0" columnBreak="0" merged="0"><hp:run charPrIDRef="0">' +
      body +
      '</hp:run>' +
      lines +
      '</hp:p>';
    const blank = '<hp:t>   </hp:t>';
    const lines =
      '<hp:linesegarray><hp:lineseg textpos="0" vertpos="1600" vertsize="36000" textheight="36000" baseline="30600" spacing="600" horzpos="0" horzsize="72186" flags="393216"/></hp:linesegarray>';
    const get = async (body: string) => {
      zip.file(key, xml.replace(grid, '').replace('</hs:sec>', body + '</hs:sec>'));
      return new HwpDocument(await zip.generateAsync({ type: 'uint8array' }));
    };
    // An explicit empty footer clears inheritance at a section boundary.
    // Only an empty story may be ignored in the line measurement.
    const footer =
      '<hp:ctrl><hp:footer id="42" applyPageType="EVEN"><hp:subList id="" textDirection="HORIZONTAL" lineWrap="BREAK" vertAlign="BOTTOM" linkListIDRef="0" linkListNextIDRef="0" textWidth="0" textHeight="3035" hasTextRef="0" hasNumRef="0"><hp:p id="72" paraPrIDRef="0" styleIDRef="0" pageBreak="0" columnBreak="0" merged="0"></hp:p></hp:subList></hp:footer></hp:ctrl>';
    const inline = left + blank + right;
    const empty = await get(run(footer + inline, lines));
    const emptyRun = await get(
      run(footer.replace('</hp:p>', '<hp:run charPrIDRef="0"><hp:t></hp:t></hp:run></hp:p>') + inline, lines),
    );
    const present = await get(
      run(footer.replace('</hp:p>', '<hp:run charPrIDRef="0"><hp:t>NOTE</hp:t></hp:run></hp:p>') + inline, lines),
    );
    const control = (doc: typeof empty) =>
      JSON.parse(doc.getPageControlLayout(0)).controls.find((x: any) => x.type === 'table' && !x.headerFooter)
        ?.controlIdx;
    if (!readFlowGrids(empty)(0, 1, control(empty), 0) || readFlowGrids(present)(0, 1, control(present), 0))
      throw Error('footer presence changed the body grid classification');
    if (!readFlowGrids(emptyRun)(0, 1, control(emptyRun), 0))
      throw Error('a binary writer placeholder was mistaken for an authored footer');
    emptyRun.free();
    empty.free();
    present.free();
    // A short pair occupies the same single line even when it is
    // nowhere near a full sheet. The ordinary column mode still opts out.
    const short = (value:string) => value.replaceAll('36000"', '12000"').replaceAll('30600"', '10200"');
    const row = await get(short(run(left + blank + right,lines)));
    const readPair = readFlowGrids(row);
    if (readPair(0,1,0,0) || !readPair(0,1,0,0,true) || !readPair(0,1,1,1,true))
      throw Error('missing single-column pair measurements');
    const shortProofs = [readPair(0,1,0,0,true),readPair(0,1,1,1,true)];
    const shortHtml = shortProofs.map(p=>'<table data-hwp-flow-grid="'+p+'"></table>').join('');
    row.free();
    const blocks = await get(short(run(left) + run(blank) + run(right)));
    for(const fmt of ['hwp','hwpx'] as const){
      const joined = restoreFlowGrids(HwpDocument,blocks,shortHtml,fmt);
      if(joined===blocks) throw Error('short tables remained stacked');
      const again = new HwpDocument(fmt==='hwp'?joined.exportHwp():joined.exportHwpx());
      const [first,second]=[0,1].map(i=>JSON.parse(again.getTableCellBboxes(0,1,i))[0]);
      if(!first || !second || Math.abs(first.y-second.y)>1 || first.x>=second.x ||
          first.pageIndex!==second.pageIndex || again.getTextRange(0,1,0,0xffffffff)!=='   ')
        throw Error('short table positions or editable separator changed');
      again.free();
      joined.free();
    }
    blocks.free();
    const source = await get(run(left + blank + right, lines));
    const read = readFlowGrids(source);
    const proofs = [read(0, 1, 0, 0), read(0, 1, 1, 1)];
    const expected = JSON.parse(source.getTableCellBboxes(0, 1, 1))[0];
    source.free();
    if (!proofs.every(Boolean)) throw Error('missing inline measurements');
    const html = proofs.map((p) => '<table data-hwp-flow-grid="' + p + '"></table>').join('');
    const split = (run(left) + run(blank) + run(right)).replaceAll('treatAsChar="1"', 'treatAsChar="0"');
    const out = [];
    for (const changed of [split, split.replace(blank, '<hp:t>  </hp:t>'), split.replace('RIGHT-2', 'REVISED')]) {
      const input = await get(changed);
      for (const fmt of ['hwpx', 'hwp'] as const) {
        const doc = restoreFlowGrids(HwpDocument, input, html, fmt);
        if (doc === input) {
          out.push('skipped');
          continue;
        }
        const check = new HwpDocument(fmt === 'hwpx' ? doc.exportHwpx() : doc.exportHwp());
        doc.free();
        const box = JSON.parse(check.getTableCellBboxes(0, 1, 1))[0];
        out.push([
          check.getParagraphCount(0),
          box.pageIndex === expected.pageIndex,
          Math.abs(box.x - expected.x) < 2,
          check.getTextRange(0, 1, 0, 0xffffffff),
        ]);
        check.free();
      }
      input.free();
    }
    return out;
  }, template.toString('base64'));
  expect(cases).toEqual([
    [2, true, true, '   '],
    [2, true, true, '   '],
    'skipped',
    'skipped',
    'skipped',
    'skipped',
  ]);
});

test('a retained Word extension never overrides external text, padding, indent, split or spacing edits', async ({
  page,
}) => {
  await page.goto('/');
  const result = await page.evaluate(async (raw) => {
    const { exportDocx, importFile } = await import('/src/document-io.ts');
    const { parseDocumentHtml } = await import('/src/extensions.ts');
    const { default: JSZip } = await import('/node_modules/.vite/deps/jszip.js');
    const { defaultPage } = await import('/src/types.ts');
    const { paragraphTableNamespace: ws } = await import('/src/table-anchor-data.ts');
    const source = await exportDocx({
      format: 'word-studio',
      version: 1,
      title: 'editable',
      comments: [],
      updatedAt: new Date().toISOString(),
      page: defaultPage,
      content: parseDocumentHtml(
        '<table data-hwp-flow-grid="' +
          raw +
          '"><tr><th><p>Head</p></th></tr>' +
          '<tr><td style="padding-left: 4px"><p>Different</p></td></tr></table>',
      ),
    });
    const zip = await JSZip.loadAsync(await source.arrayBuffer());
    const key = 'word/document.xml';
    const xml = await zip.file(key).async('string');
    const table = new DOMParser().parseFromString(xml, 'application/xml').getElementsByTagNameNS('*', 'tbl')[0];
    if (!table.getAttributeNS(ws, 'tableProjection')) throw Error('missing table projection');
    const cases = [
      xml,
      xml.replace('<w:tbl ', '<w:tbl w:rsidR="01020304" '),
      xml.replace('Different', 'DIFFERENT'),
      xml.replace('</w:tcPr>', '<w:tcMar><w:left w:type="dxa" w:w="183"/></w:tcMar></w:tcPr>'),
      xml.replace('</w:tblPr>', '<w:tblInd w:w="123" w:type="dxa"/></w:tblPr>'),
      xml.replace('</w:trPr>', '<w:cantSplit w:val="1"/></w:trPr>'),
      xml.replace('</w:pPr>', '<w:spacing w:after="311"/></w:pPr>'),
    ];
    const out = [];
    if (new Set(cases).size !== cases.length) throw Error('unmodified XML fixture');
    for (const body of cases) {
      zip.file(key, body);
      const doc = await importFile(new File([await zip.generateAsync({ type: 'uint8array' })], 'outside.docx'));
      const model = doc.html ? parseDocumentHtml(doc.html) : doc.document.content;
      if (model.content[0]?.type !== 'table') throw Error('live grid missing');
      out.push(model.content[0].attrs.hwpFlowGrid === raw);
    }
    return out;
  }, packed);
  expect(result).toEqual([true, true, false, false, false, false, false]);
});

test('short inline tables retain right alignment and recover pages only with matching live cells', async ({
  page,
}) => {
  await page.goto('/');
  const template = await readFile('tests/fixtures/hwp/landscape-pagination.hwp');
  const result = await page.evaluate(async (data) => {
    const { default: init, HwpDocument } = await import('/node_modules/@rhwp/core/rhwp.js');
    await init({ module_or_path: new URL('/node_modules/@rhwp/core/rhwp_bg.wasm', location.origin) });
    const { strFromU8, strToU8, zipSync, unzipSync } = await import('/node_modules/.vite/deps/fflate.js');
    const { readFlowGrids } = await import('/src/hwp/native-flow-grid.ts');
    const { readFlowLines, fitSingleGrids } = await import('/src/hwp/native-flow-lines.ts');
    const orig = new HwpDocument(Uint8Array.from(atob(data), (c) => c.charCodeAt(0)));

    const files = unzipSync(orig.exportHwpx()),
      key = 'Contents/section0.xml',
      headKey = 'Contents/header.xml';
    const raw = strFromU8(files[key]),
      header = strFromU8(files[headKey]),
      grid = raw.match(/<hp:tbl\b[^]*?<\/hp:tbl>/)![0];
    function make(height: number, change = false, side = 'JUSTIFY') {
      const t = grid.slice(0, grid.indexOf('</hp:tr>')) + '</hp:tr></hp:tbl>';
      const parts = Array.from(
        { length: 12 },
        (_, i) =>
          '<hp:p id="' +
          (100 + i) +
          '" paraPrIDRef="0" styleIDRef="0" pageBreak="0" columnBreak="0" merged="0"><hp:run charPrIDRef="0">' +
          t
            .replace('rowCnt="25"', 'rowCnt="1"')
            .replace(/id="\d+"/, 'id="' + (999 + i) + '"')
            .replace('width="70000"', 'width="38000"')
            .replaceAll('width="35000"', 'width="19000"')
            .replaceAll('horzsize="34718"', 'horzsize="18718"')
            .replace('height="156000"', 'height="' + height + '"')
            .replaceAll('height="3000"', 'height="' + height + '"')
            .replace('treatAsChar="0"', 'treatAsChar="1"')
            .replace('horzRelTo="COLUMN"', 'horzRelTo="PARA"')
            .replaceAll('COLUMN-', (change === true ? 'XX' : 'R') + i + '-') +
          '</hp:run><hp:linesegarray><hp:lineseg textpos="0" vertpos="' +
          ((i % 6) * (height + 1166) + 1600) +
          '" vertsize="' +
          (height + 566) +
          '" textheight="' +
          (height + 566) +
          '" baseline="' +
          Math.round(height * 0.85) +
          '" spacing="600" horzpos="0" horzsize="72186" flags="393216"/></hp:linesegarray></hp:p>',
      );
      files[key] = strToU8(
        raw
          .replace(grid, '')
          .replace(
            '</hs:sec>',
            parts.join('') +
              '<hp:p id="612" paraPrIDRef="0" styleIDRef="0" pageBreak="0" columnBreak="0" merged="0"><hp:run charPrIDRef="0"><hp:t>Last line</hp:t></hp:run><hp:linesegarray><hp:lineseg textpos="0" vertpos="42000" vertsize="1000" textheight="1000" baseline="850" spacing="600" horzpos="0" horzsize="72186" flags="393216"/></hp:linesegarray></hp:p></hs:sec>',
          ),
      );
      files[headKey] = strToU8(header.replace('horizontal="JUSTIFY"', 'horizontal="' + side + '"'));
      return new HwpDocument(zipSync(files));
    }

    orig.free();
    const src = make(5500, false, 'RIGHT'),
      read = readFlowGrids(src);
    const html = Array.from(
      { length: 12 },
      (_, i) => '<table data-hwp-flow-grid="' + read(0, i + 1, 0, 0, true) + '"></table>',
    ).join('');
    const sample = JSON.parse(readFlowLines(src)(0, 13).split('"')[1].replaceAll('&quot;', '"'));
    const pos = (q: typeof src) => [q.pageCount(), JSON.parse(q.getTableCellBboxes(0, 1, 0))[0].x];
    const expected = pos(src),
      results = [];
    src.free();
    for (const [height, changed] of [
      [10500, false],
      [5500, false],
      [10500, true],
    ] as const) {
      const doc = make(height, changed);
      for (const fmt of ['hwpx', 'hwp'] as const) {
        const result = fitSingleGrids(HwpDocument, doc, html, [sample], fmt, true);
        if (result === doc) results.push(null);
        else {
          const reopened = new HwpDocument(fmt === 'hwp' ? result.exportHwp() : result.exportHwpx());
          results.push([doc.pageCount(), ...pos(reopened)]);
          reopened.free();
          result.free();
        }
      }
      doc.free();
    }
    return { expected, results };
  }, template.toString('base64'));
  expect(result.expected[0]).toBe(2);
  expect(result.expected[1]).toBeGreaterThan(500);
  expect(result.results).toEqual([[4, ...result.expected], [4, ...result.expected], null, null, null, null]);
});

test('only a fitting inline picture gets a line origin after a restored table', async ({ page }) => {
  await page.goto('/');
  const checks = await page.evaluate(async () => {
    const { pictureFollowingGrid } = await import('/src/hwp/native-flow-grid.ts');
    const body =
      '<hp:run charPrIDRef="0"><hp:pic id="5"><hp:pos treatAsChar="1"/></hp:pic></hp:run><hp:linesegarray><hp:lineseg textpos="0" vertpos="0" vertsize="2100" textheight="2100" baseline="1050" spacing="640" horzpos="0" horzsize="10100" flags="393216"/></hp:linesegarray>';
    return [
      pictureFollowingGrid(body, 55000, 57100) === body.replace('vertpos="0"', 'vertpos="55000"'),
      !!pictureFollowingGrid(body, 55000, 57099),
      ...[
        body.replace('treatAsChar="1"', 'treatAsChar="0"'),
        body.replace('vertpos="0"', 'vertpos="20"'),
        body.replace('</hp:run>', '<hp:t>label</hp:t></hp:run>'),
        body.replace('</hp:run>', '<hp:ctrl/></hp:run>'),
      ].map((xml) => !!pictureFollowingGrid(xml, 55000, 60000)),
    ];
  });
  expect(checks).toEqual([true, false, false, false, false, false]);
});

test('a bad default width for a merged parent cannot send its nested grid off the paper', async ({ page }) => {
  await page.goto('/');
  const template = await readFile('tests/fixtures/hwp/landscape-pagination.hwp');
  const result = await page.evaluate(async (data) => {
    const { default: init, HwpDocument } = await import('/node_modules/@rhwp/core/rhwp.js');
    await init({ module_or_path: new URL('/node_modules/@rhwp/core/rhwp_bg.wasm', location.origin) });
    const { strFromU8, strToU8, zipSync, unzipSync } = await import('/node_modules/.vite/deps/fflate.js');
    const { readFlowGrids } = await import('/src/hwp/native-flow-grid.ts');
    const { readFlowLines, fitSingleGrids } = await import('/src/hwp/native-flow-lines.ts');
    const orig = new HwpDocument(Uint8Array.from(atob(data), (c) => c.charCodeAt(0)));

    const files = unzipSync(orig.exportHwpx()),
      key = 'Contents/section0.xml';
    const raw = strFromU8(files[key]),
      grid = raw.match(/<hp:tbl\b[^]*?<\/hp:tbl>/)![0];

    const first = grid.slice(0, grid.indexOf('</hp:tr>')) + '</hp:tr></hp:tbl>';
    const base = first
      .replace('rowCnt="25"', 'rowCnt="1"')
      .replace('treatAsChar="0"', 'treatAsChar="1"')
      .replace('horzRelTo="COLUMN"', 'horzRelTo="PARA"');
    const child = base
      .replace('width="70000"', 'width="38000"')
      .replaceAll('width="35000"', 'width="19000"')
      .replaceAll('horzsize="34718"', 'horzsize="18718"')
      .replace('height="156000"', 'height="3000"');
    function make(width: number, test = false) {
      const root = base.slice(0, base.indexOf('</hp:tc>')) + '</hp:tc></hp:tr></hp:tbl>';
      const block = root
        .replace('id="2141913664"', 'id="7891"')
        .replace('height="156000"', 'height="6000"')
        .replace('height="3000"', 'height="6000"')
        .replace('colSpan="1"', 'colSpan="2"')
        .replace(/width="(?:70000|35000)"/g, 'width="' + width + '"')
        .replace('horzsize="34718"', 'horzsize="59718"')
        .replace('<hp:t>COLUMN-1</hp:t>', test ? child.replace('COLUMN-1', 'Edited') : child);
      const body =
        '<hp:p id="1" paraPrIDRef="0" styleIDRef="0" pageBreak="0" columnBreak="0" merged="0"><hp:run charPrIDRef="0">' +
        block +
        '</hp:run><hp:linesegarray><hp:lineseg textpos="0" vertpos="1600" vertsize="6566" textheight="6566" baseline="5500" spacing="600" horzpos="0" horzsize="72186" flags="393216"/></hp:linesegarray></hp:p>';
      files[key] = strToU8(
        raw
          .replace(grid, '')
          .replace(
            '</hs:sec>',
            body +
              '<hp:p id="612" paraPrIDRef="0" styleIDRef="0" pageBreak="1" columnBreak="0" merged="0"><hp:run charPrIDRef="0"><hp:t>Last line</hp:t></hp:run><hp:linesegarray><hp:lineseg textpos="0" vertpos="0" vertsize="1000" textheight="1000" baseline="850" spacing="600" horzpos="0" horzsize="72186" flags="393216"/></hp:linesegarray></hp:p></hs:sec>',
          ),
      );
      return new HwpDocument(zipSync(files));
    }
    const src = make(60000),
      record = readFlowGrids(src)(0, 1, 0, 0, true);
    const html =
      '<table data-hwp-native-grid="[60000,[400,400],[[0,2,60000]]]" data-hwp-flow-grid="' +
      record +
      '"><tr><td colspan="2"></td></tr></table>';
    const sample = JSON.parse(readFlowLines(src)(0, 2).split('"')[1].replaceAll('&quot;', '"'));

    const results = [];
    for (const [width, b] of [
      [88000, false],
      [70000, false],
      [88000, true],
    ] as const) {
      const doc = make(width, b);
      for (const fmt of ['hwpx', 'hwp'] as const) {
        const result = fitSingleGrids(HwpDocument, doc, html, [sample], fmt, false);
        if (result === doc) results.push(null);
        else {
          const saved = new HwpDocument(fmt === 'hwp' ? result.exportHwp() : result.exportHwpx());
          results.push([doc.pageCount(), saved.pageCount(), JSON.parse(saved.getTableCellBboxes(0, 1, 0))[0].w]);
          saved.free();
          result.free();
        }
      }
      doc.free();
    }
    src.free();
    orig.free();
    return results;
  }, template.toString('base64'));
  expect(result).toEqual([[2, 2, 800], [2, 2, 800], null, null, null, null]);
});

for (const split of ['NONE', 'TABLE'] as const) test(`paragraph table (${split}) preserves live widths, header repetition and the terminal seal`, async ({
  page,
}) => {
  const template = await readFile('tests/fixtures/hwp/landscape-pagination.hwp');
  await page.goto('/');
  const result = await page.evaluate(async ({ data, split }) => {
    const { default: init, HwpDocument } = await import('/node_modules/@rhwp/core/rhwp.js');
    await init({ module_or_path: new URL('/node_modules/@rhwp/core/rhwp_bg.wasm', location.origin) });
    const { strFromU8, strToU8, zipSync, unzipSync } = await import('/node_modules/.vite/deps/fflate.js');
    const { readFlowGrids, restoreFlowGrids } = await import('/src/hwp/native-flow-grid.ts');
    const { parseFlowGrid } = await import('/src/hwp-flow-grid.ts');
    const orig = new HwpDocument(Uint8Array.from(atob(data), (c) => c.charCodeAt(0)));
    const files = unzipSync(orig.exportHwpx()),
      key = 'Contents/section0.xml',
      xml = strFromU8(files[key]);
    orig.free();
    const full = xml.match(/<hp:tbl\b[^]*?<\/hp:tbl>/)![0];
    const build = (source: boolean, off = 0) => {
      const table = (full.slice(0, full.indexOf('</hp:tr>')) + '</hp:tr></hp:tbl>')
        .replace('rowCnt="25"', 'rowCnt="1"')
        .replace('height="156000"', 'height="3000"')
        .replace('pageBreak="CELL"', source ? 'pageBreak="' + split + '"' : 'pageBreak="TABLE"')
        .replace('repeatHeader="1"', source ? 'repeatHeader="1"' : 'repeatHeader="0"')
        .replace('horzRelTo="COLUMN"', source ? 'horzRelTo="PARA"' : 'horzRelTo="COLUMN"')
        .replace('horzOffset="0"', 'horzOffset="' + off + '"')
        .replace('</hp:t>', (source ? '\u{F012B}' : '(인)') + '</hp:t>');
      const p =
        '<hp:p id="6" paraPrIDRef="0" styleIDRef="0" pageBreak="0" columnBreak="0" merged="0"><hp:run charPrIDRef="0">' +
        table +
        '</hp:run><hp:linesegarray><hp:lineseg textpos="0" vertpos="1600" vertsize="1000" textheight="1000" baseline="850" spacing="600" horzpos="0" horzsize="72186" flags="393216"/></hp:linesegarray></hp:p>';
      files[key] = strToU8(xml.replace(full, '').replace('</hs:sec>', p + '</hs:sec>'));
      return new HwpDocument(zipSync(files));
    };
    const src = build(true);
    const raw = readFlowGrids(src)(0, 1, 0, 0, true);
    const proof = parseFlowGrid(raw);
    src.free();
    const html =
      '<table data-hwp-flow-grid="' + raw + '"><tr><td colwidth="467"></td><td colwidth="467"></td></tr></table>';
    const results = [];
    for (const [markup, off] of [
      [html, 0],
      [html.replace('467', '422'), 0],
      [html, 900],
    ] as const) {
      const doc = build(false, off);
      for (const fmt of ['hwpx', 'hwp'] as const) {
        const next = restoreFlowGrids(HwpDocument, doc, markup, fmt, { scope: 'single' });
        if (next === doc) {
          results.push(null);
          continue;
        }
        const check = new HwpDocument(fmt === 'hwp' ? next.exportHwp() : next.exportHwpx());
        const p = JSON.parse(check.getTableProperties(0, 1, 0));
        const current = strFromU8(unzipSync(check.exportHwpx())[key]);
        results.push([p.treatAsChar, p.horzRelTo, p.pageBreak, p.repeatHeader, current.includes('(인)')]);
        check.free();
        next.free();
      }
      doc.free();
    }
    return { accepted: proof?.[8], results };
  }, { data: template.toString('base64'), split });
  expect(result.accepted).toBe(1);
  const allowed = [false, 'Para', split === 'NONE' ? 0 : 1, true, true];
  expect(result.results).toEqual([allowed, allowed, null, null, null, null]);
});

test('reunite a continued table and its editable title only while the adjacent title and cells still match', async ({page}) => {
  const template = await readFile('tests/fixtures/hwp/landscape-pagination.hwp');
  await page.goto('/');
  const result=await page.evaluate(async data=>{
    const {default:init,HwpDocument}=await import('/node_modules/@rhwp/core/rhwp.js');
    await init({module_or_path:new URL('/node_modules/@rhwp/core/rhwp_bg.wasm',location.origin)});
    const {readFlowGrids,restoreFlowGrids}=await import('/src/hwp/native-flow-grid.ts');
    const {strFromU8,strToU8,unzipSync,zipSync}=await import('/node_modules/.vite/deps/fflate.js');
    const original=new HwpDocument(Uint8Array.from(atob(data),c=>c.charCodeAt(0)));
    const files=unzipSync(original.exportHwpx());
    original.free();
    const key='Contents/section0.xml', xml=strFromU8(files[key]);
    const table=xml.match(/<hp:tbl\b[\s\S]*?<\/hp:tbl>/)?.[0];
    if(!table)throw Error('missing table');
    const frame=table.replace(/<hp:tbl\b[^>]*>/,tag=>tag.replace(/textWrap="[^"]*"/,'textWrap="TOP_AND_BOTTOM"'))
      .replace(/<hp:pos\b[^>]*>/,tag=>tag.replace(/horzRelTo="[^"]*"/,'horzRelTo="COLUMN"')
        .replace(/vertRelTo="[^"]*"/,'vertRelTo="PARA"').replace(/vertOffset="\d+"/,'vertOffset="2200"')
        .replace(/allowOverlap="1"/,'allowOverlap="0"').replace(/treatAsChar="1"/,'treatAsChar="0"')
        .replace(/horzAlign="[^"]*"/,'horzAlign="LEFT"').replace(/vertAlign="[^"]*"/,'vertAlign="TOP"'));
    const title='<hp:t>March totals</hp:t>';
    const p=(s:string,hard=0)=>'<hp:p id="11" paraPrIDRef="0" styleIDRef="0" pageBreak="'+hard+'" columnBreak="0" merged="0"><hp:run charPrIDRef="0">'+s+
      '</hp:run><hp:linesegarray><hp:lineseg textpos="0" vertpos="0" vertsize="1000" textheight="1000" baseline="850" spacing="400" horzpos="0" horzsize="42520" flags="393216"/></hp:linesegarray></hp:p>';
    const get=(text:string)=>new HwpDocument(zipSync({...files,[key]:strToU8(xml.replace(table,'').replace('</hs:sec>',text+'</hs:sec>'))}));
    const src=get(p(frame+title));
    const hint=readFlowGrids(src)(0,1,0,undefined,true);
    src.free();
    if(!hint)throw Error('no titled-table measurement');
    const html='<table data-export-flow-grid="true" data-hwp-flow-grid="'+hint+'"></table>';
    const cases=[
      p(title)+p(frame),p(frame)+p(title),
      p(title.replace('March','April'))+p(frame),p(title)+p(frame,1),
      p(title)+p(frame)+p(title),p(title)+p(frame.replace('ROW-01-COLUMN-1','EDITED-ROW')),
      p(title)+p('<hp:t>Keep this</hp:t>')+p(frame)
    ];
    const outcomes=[];
    for(const format of ['hwpx','hwp'] as const){
      const saved=[];
      for(const input of cases){
        const live=get(input);
        const doc=restoreFlowGrids(HwpDocument,live,html,format);
        const actual=new HwpDocument(format==='hwp'?doc.exportHwp():doc.exportHwpx());
        try{
          saved.push({restored:doc!==live,title:actual.getTextRange(0,1,0,0xffffffff),count:actual.getParagraphCount(0)});
        } finally {
          actual.free();if(doc!==live)doc.free();live.free();
        }
      }
      outcomes.push(saved);
    }
    return outcomes;
  },template.toString('base64'));
  for(const saved of result){
    expect(saved.map(s=>s.restored)).toEqual([true,true,false,false,false,false,false]);
    expect(saved.slice(0,2)).toEqual(Array(2).fill({restored:true,title:'March totals',count:2}));
    expect(saved[2].title).toBe('April totals');
    expect(saved.at(-1)?.count).toBe(4);
  }
});
test('a paragraph starts on the sheet following the last painted row, only with matching page and text proof', async ({ page }) => {
  await page.goto('/');
  const result = await page.evaluate(async grid => {
    const { applyHwpFlow } = await import('/src/hwp/import-flow.ts');
    const { hwpWrapFingerprint } = await import('/src/hwp-text-advances.ts');
    return ['measured', 'edited', 'gap', 'missing', 'explicit', 'displaced'].map(mode => {
      const root = document.createDocumentFragment();
      const table = document.createElement('table');
      table.innerHTML = '<tbody><tr><td><p>A</p></td></tr><tr><td><p>B</p></td></tr></tbody>';
      table.dataset.hwpGuide = '0 80 780 600 0 70 613.33';
      if (mode !== 'missing') table.dataset.hwpFlowGrid = grid;
      const p = document.createElement('p');
      p.textContent = mode === 'edited' ? 'Revised' : 'Heading';
      p.dataset.hwpGuide = (mode === 'gap' ? 3 : 2) + ' 70 16 80 1 70 613.33';
      p.dataset.hwpFlowLine = JSON.stringify([46000,66500,4,0,2,7,Number(mode === 'explicit'),
        [hwpWrapFingerprint('Heading'),[],[[0,mode === 'displaced' ? 200 : 0,1200,1200,1020,720,0,46000,393216]]],
        [0,0,0,0,0,0,160]]);
      root.append(table,p);
      return applyHwpFlow(root, false) || [];
    });
  }, packed);
  expect(result).toEqual([[3], [], [], [], [], []]);
});

test('a repeated header needs the measured cut even when the total page count was correct', async ({ page }) => {
  const template = await readFile('tests/fixtures/hwp/landscape-pagination.hwp');
  await page.goto('/');
  const result = await page.evaluate(async data => {
    const { default: init, HwpDocument } = await import('/node_modules/@rhwp/core/rhwp.js');
    await init({ module_or_path: new URL('/node_modules/@rhwp/core/rhwp_bg.wasm', location.origin) });
    const { strFromU8, strToU8, zipSync, unzipSync } = await import('/node_modules/.vite/deps/fflate.js');
    const { readFlowGrids, restoreFlowGrids } = await import('/src/hwp/native-flow-grid.ts');
    const { alignRepeatedRows } = await import('/src/hwp/native-continued-rows.ts');
    const original = new HwpDocument(Uint8Array.from(atob(data), c => c.charCodeAt(0)));
    const files = unzipSync(original.exportHwpx()), key = 'Contents/section0.xml', xml = strFromU8(files[key]);
    original.free();
    const table = xml.match(/<hp:tbl\b[^]*?<\/hp:tbl>/)![0];
    const repeated = table.replace('pageBreak="CELL"', 'pageBreak="TABLE"').replace('vertOffset="0"', 'vertOffset="56"')
      .replace(/<hp:outMargin[^>]*>/, (v: string) => v.replace('top="0" bottom="0"', 'top="300" bottom="300"'))
      .replaceAll(/height="(?:6000|6750)"/g, 'height="6270"');
    files[key] = strToU8(xml.replace(table, '').replace('</hs:sec>',
      '<hp:p id="11" paraPrIDRef="0" styleIDRef="0" pageBreak="1" columnBreak="0" merged="0">' +
      '<hp:run charPrIDRef="0">' + repeated + '</hp:run><hp:linesegarray><hp:lineseg textpos="0" vertpos="0" ' +
      'vertsize="1000" textheight="1000" baseline="850" spacing="400" horzpos="0" horzsize="0" flags="393216"/></hp:linesegarray></hp:p></hs:sec>'));
    const input = new HwpDocument(zipSync(files));
    // Model equal table XML in the two layout profiles of the native reader.
    delete files['META-INF/rhwp-hwp5-origin'];
    const source = new HwpDocument(zipSync(files));
    const counts = (doc: typeof input) => {
      const boxes = JSON.parse(doc.getTableCellBboxes(0, 1, 0));
      return Array.from({ length: doc.pageCount() }, (_, i) =>
        boxes.filter((box: {pageIndex: number}) => box.pageIndex === i).length);
    };
    const record = readFlowGrids(source)(0, 1, 0);
    const tag = '<table data-export-flow-grid="true" data-hwp-flow-grid="' + record + '"></table>';
    const confirmed: any[] = [];
    const measured = restoreFlowGrids(HwpDocument, input, tag, 'hwpx', { confirmed });
    const wrong = alignRepeatedRows(HwpDocument, measured, confirmed.map(m => ({ ...m, id: m.id + 1 })));
    const aligned = alignRepeatedRows(HwpDocument, measured, confirmed);
    const saved = new HwpDocument(aligned.exportHwpx());
    const answer = {
      expected: counts(source), first: counts(input), actual: counts(saved), measured: confirmed.length,
      wrongId: wrong === measured, stable: alignRepeatedRows(HwpDocument, saved, confirmed) === saved,
      text: saved.getTextInCell(0,1,0,2,0,0,0xffffffff) === source.getTextInCell(0,1,0,2,0,0,0xffffffff),
    };
    for (const d of new Set([source, input, measured, wrong, aligned, saved])) d.free();
    return answer;
  }, template.toString('base64'));
  expect(result).toEqual({
    expected: [0, 16, 16, 16, 8], first: [0, 14, 16, 16, 10], actual: [0, 16, 16, 16, 8],
    measured: 1, wrongId: true, stable: true, text: true,
  });
});
