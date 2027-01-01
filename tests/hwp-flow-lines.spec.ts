import { test, expect } from '@playwright/test';
import { parseFlowLine, type FlowLine } from '../src/hwp-flow-line';
import { hwpWrapFingerprint } from '../src/hwp-text-advances';

const sample: FlowLine = [
  42520,
  65762,
  2,
  0,
  1,
  9,
  0,
  [
    hwpWrapFingerprint('AlphaBeta'),
    [],
    [
      [0, 1600, 1000, 1000, 850, 600, 0, 42520, 393216],
      [5, 3200, 1000, 1000, 850, 600, 0, 42520, 393216],
    ],
  ],
  [-2000, 0, 0, 0, 0, 0, 160],
];
const raw = JSON.stringify(sample);
test('body line measurements are bounded and never carry source markup or body text', () => {
  expect(parseFlowLine(raw)).toEqual(sample);
  expect(raw).not.toContain('Alpha');
  for (const bad of [
    raw.replace('42520', '900000'),
    raw.replace('1600', '999999'),
    raw.replace('[5,3200', '[11,3200'),
    raw.replace('[-2000', '[-70000'),
    raw.replace('160]]', '70000]]'),
    raw.replace(sample[7][0], '<hp:t>'),
    raw.slice(0, -2),
  ]) {
    expect(parseFlowLine(bad)).toBeUndefined();
  }
});

test('standard Word indentation changes and editor changes invalidate source line measurements', async ({
  page,
}) => {
  await page.goto('/');
  const result = await page.evaluate(async (proof) => {
    const { Editor } = await import('/node_modules/.vite/deps/@tiptap_react.js');
    const { editorExtensions, parseDocumentHtml } = await import('/src/extensions.ts');
    const { exportDocx, importFile } = await import('/src/document-io.ts');
    const { default: JSZip } = await import('/node_modules/.vite/deps/jszip.js');
    const doc = {
      format: 'word-studio',
      version: 1,
      title: '문단',
      comments: [],
      updatedAt: new Date().toISOString(),
      page: { size: 'A4', orientation: 'portrait', margin: 20, header: '', footer: '', pageNumbers: false },
      content: parseDocumentHtml(
        '<p style="margin-left:30px;text-indent:-10px" data-hwp-flow-line=\'' + proof + "'>AlphaBeta</p>",
      ),
    };
    const read = async (blob: Blob) => {
      const opened = await importFile(new File([blob], 'test.docx'));
      return opened.html ? parseDocumentHtml(opened.html) : opened.document.content;
    };
    const first = await exportDocx(doc);
    const second = await exportDocx({ ...doc, content: await read(first) });
    const editor = new Editor({ extensions: editorExtensions, content: await read(second) });
    const state = () => editor.state.doc.firstChild?.attrs.hwpFlowLine === proof;
    const restored = [state()];
    try {
      editor.commands.insertContentAt(2, 'X');
      restored.push(state());
      editor.commands.undo();
      restored.push(state());
      editor.chain().setTextSelection({ from: 1, to: 4 }).toggleItalic().run();
      restored.push(state());
      editor.commands.undo();
      restored.push(state());
    } finally {
      editor.destroy();
    }
    const zip = await JSZip.loadAsync(second);
    const key = 'word/document.xml';
    const xml = await zip.file(key).async('string');
    const altered = xml.replace(/(<w:ind\b[^>]*\bw:(?:left|start)=")\d+"/, (_, prefix) => prefix + '1200"');
    if (xml === altered) throw Error('missing standard Word indent');
    zip.file(key, altered);
    const changed = await read(await zip.generateAsync({ type: 'blob' }));
    return { restored, changed: changed.content[0].attrs.hwpFlowLine ?? null };
  }, raw);
  expect(result).toEqual({ restored: [true, false, true, false, true], changed: null });
});

test('a print-only split rejoins only if the active text and real break match in both native formats', async ({
  page,
}) => {
  await page.goto('/');
  const result = await page.evaluate(async () => {
    const { default: init, HwpDocument } = await import('/node_modules/@rhwp/core/rhwp.js');
    await init({ module_or_path: new URL('/node_modules/@rhwp/core/rhwp_bg.wasm', location.origin) });
    const { default: JSZip } = await import('/node_modules/.vite/deps/jszip.js');
    const { readFlowLines, restoreFlowLines } = await import('/src/hwp/native-flow-lines.ts');
    const { captureFlowLines } = await import('/src/hwp-flow-line.ts');
    const blank = HwpDocument.createEmpty();
    blank.createBlankDocument();
    const zip = await JSZip.loadAsync(blank.exportHwpx());
    blank.free();
    const key = 'Contents/section0.xml',
      xml = await zip.file(key).async('string');
    const p = (text: string, hard = 0) =>
      '<hp:p id="1" paraPrIDRef="0" styleIDRef="0" pageBreak="' +
      hard +
      '" columnBreak="0" merged="0"><hp:run charPrIDRef="0"><hp:t>' +
      text +
      '</hp:t></hp:run><hp:linesegarray><hp:lineseg textpos="0" vertpos="' +
      (hard ? 0 : 1600) +
      '" vertsize="1000" textheight="1000" baseline="850" spacing="600" horzpos="0" horzsize="42520" flags="393216"/></hp:linesegarray></hp:p>';
    const get = async (body: string) => {
      zip.file(key, xml.replace('</hs:sec>', body + '</hs:sec>'));
      return new HwpDocument(await zip.generateAsync({ type: 'uint8array' }));
    };
    const source = await get(p('AlphaBeta') + p('End', 1));
    const read = readFlowLines(source);
    const dom = document.createElement('div');
    dom.innerHTML =
      '<p' + read(0, 1) + '>AlphaBeta</p><div data-page-break="true"></div><p' + read(0, 2) + '>End</p>';
    const proof = captureFlowLines(dom);
    source.free();
    const results = [];
    for (const suffix of ['Beta', 'Bita']) {
      const doc = await get(p('Alpha') + p(suffix, 1) + p('End', 1));
      for (const fmt of ['hwpx', 'hwp'] as const) {
        const next = restoreFlowLines(HwpDocument, doc, proof, fmt);
        const final = new HwpDocument(fmt === 'hwpx' ? next.exportHwpx() : next.exportHwp());
        results.push([
          doc.pageCount(),
          final.pageCount(),
          final.getTextRange(0, 1, 0, 0xffffffff),
          final.getTextRange(0, final.getParagraphCount(0) - 1, 0, 0xffffffff),
        ]);
        final.free();
        if (next !== doc) next.free();
      }
      doc.free();
    }
    const manual = await get(p('Alpha<hp:lineBreak/>Beta') + p('End', 1));
    const sample = readFlowLines(manual)(0, 1);
    manual.free();
    const check = (body: string) => {
      dom.innerHTML = '<p' + sample + '>' + body + '</p>';
      return captureFlowLines(dom)?.length ?? 0;
    };
    return {
      count: proof?.length,
      results,
      breaks: [check('<b>Alpha</b><br>Beta'), check('AlphaBeta'), check('Alph<br>aBeta')],
    };
  });
  expect(result.breaks).toEqual([1, 0, 0]);
  expect(result.count).toBe(2);
  expect(result.results).toEqual([
    [3, 2, 'AlphaBeta', 'End'],
    [3, 2, 'AlphaBeta', 'End'],
    [3, 3, 'Alpha', 'End'],
    [3, 3, 'Alpha', 'End'],
  ]);
});

test('header controls occupy native text positions but never create a page break in a continuous section', async ({
  page,
}) => {
  await page.goto('/');
  const result = await page.evaluate(async () => {
    const { default: init, HwpDocument } = await import('/node_modules/@rhwp/core/rhwp.js');
    await init({ module_or_path: new URL('/node_modules/@rhwp/core/rhwp_bg.wasm', location.origin) });
    const { strFromU8, strToU8, zipSync, unzipSync } = await import('/node_modules/.vite/deps/fflate.js');
    const { readFlowLines, restoreFlowLines } = await import('/src/hwp/native-flow-lines.ts');
    const { captureFlowLines } = await import('/src/hwp-flow-line.ts');
    const blank = HwpDocument.createEmpty();
    blank.createBlankDocument();
    blank.createHeaderFooter(0, false, 0);
    blank.insertTextInHeaderFooter(0, false, 0, 0, 0, 'footer text');
    const key = 'Contents/section0.xml',
      parts = unzipSync(blank.exportHwpx());
    blank.free();
    const xml = strFromU8(parts[key]);
    const line = xml.match(/<hp:lineseg\b[^>]*\/>/)![0];
    const footer = xml.match(/<hp:ctrl><hp:footer\b[^]*?<\/hp:footer><\/hp:ctrl>/)![0];
    const para = (literal: string, hard = 0, control = '') =>
      '<hp:p id="1" paraPrIDRef="0" styleIDRef="0" pageBreak="' +
      hard +
      '" columnBreak="0" merged="0"><hp:run charPrIDRef="0"><hp:t>' +
      literal +
      '</hp:t>' +
      control +
      '</hp:run><hp:linesegarray>' +
      line +
      '</hp:linesegarray></hp:p>';
    const make = (extra: boolean) => {
      const top = xml.replace(
        /<hp:linesegarray>[^]*?<\/hp:linesegarray><\/hp:p><\/hs:sec>$/,
        '<hp:run charPrIDRef="0"><hp:t>AlphaBeta</hp:t></hp:run><hp:linesegarray>' +
          line +
          line.replace('textpos="0"', 'textpos="29"').replace('vertpos="0"', 'vertpos="1600"') +
          '</hp:linesegarray></hp:p>',
      );
      const body = extra ? para('Middle') + para('Item', 1) : para('MiddleItem', 0, footer);
      parts[key] = strToU8(top + body + para('End', 1) + '</hs:sec>');
      return new HwpDocument(zipSync(parts));
    };
    const src = make(false);
    const read = readFlowLines(src);
    const inputs = ['AlphaBeta', 'MiddleItem', 'End'].map((text, i) => '<p' + read(0, i) + '>' + text + '</p>');
    src.free();
    const el = document.createElement('main');
    const capture = (type: string) => {
      el.innerHTML = inputs[0] + '<div></div>' + inputs[1] + inputs[2];
      el.querySelector('div')!.dataset.sectionPage = JSON.stringify({ breakType: type });
      return captureFlowLines(el);
    };
    const proof = capture('continuous');
    const page = capture('nextPage');
    const draft = make(true);
    const outputs = [];
    for (const format of ['hwp', 'hwpx'] as const) {
      const next = restoreFlowLines(HwpDocument, draft, proof, format);
      const check = new HwpDocument(format === 'hwp' ? next.exportHwp() : next.exportHwpx());
      const body = strFromU8(unzipSync(check.exportHwpx())[key]);
      outputs.push([
        check.pageCount(),
        check.getTextRange(0, 1, 0, 0xffff),
        body.includes('footer text'),
        body.includes('textpos="29"'),
      ]);
      check.free();
      if (next !== draft) next.free();
    }
    draft.free();
    return { body: proof?.map((q) => [q[5], q[6], q[7][2].map((l) => l[0])]), hard: page?.[1][6], outputs };
  });
  expect(result.body).toEqual([
    [9, 0, [0, 5]],
    [10, 0, [0]],
    [3, 1, [0]],
  ]);
  expect(result.hard).toBe(1);
  expect(result.outputs).toEqual([
    [2, 'MiddleItem', true, true],
    [2, 'MiddleItem', true, true],
  ]);
});
