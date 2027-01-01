import { expect, test } from '@playwright/test';
import { parseColumnLines } from '../src/hwp-column-lines';

const line = [0, 0, 1200, 1000, 920, 200, 0, 24000, 393216];
const proof = JSON.stringify([2, 24000, [['0123456789abcdef', [], [line]]]]);

test('only bounded numerical column metrics can enter the native writer', () => {
  expect(parseColumnLines(proof)).toEqual(JSON.parse(proof));
  const invalid = [
    ['123', [], [line]],
    ['0123456789abcdef', [], [line, line]],
    ['0123456789abcdef', [1.5], [line]],
    ['0123456789abcdef', [], [[0, 0, 1000, 1000, 1200, 0, 0, 1000, 0]]],
    ['0123456789abcdef', [0], [[0, 0, 1000, 1000, 700, -1000, 0, 24000, 0]]],
  ];
  for (const p of invalid) expect(parseColumnLines(JSON.stringify([2, 24000, [p]]))).toBeUndefined();
  expect(parseColumnLines(proof.replace('0123456789abcdef', '<hp:t>raw</hp:t>'))).toBeUndefined();
  expect(parseColumnLines(proof.replace('24000', '900000'))).toBeUndefined();
  expect(parseColumnLines(proof.replace('[2,', '[1,'))).toBeUndefined();
  expect(parseColumnLines(proof.repeat(1500))).toBeUndefined();
});

test('typing and formatting retire only the edited column metrics, with undo', async ({ page }) => {
  await page.goto('/');
  const result = await page.evaluate(async (proof) => {
    const { Editor } = await import('/node_modules/.vite/deps/@tiptap_react.js');
    const { editorExtensions, parseDocumentHtml } = await import('/src/extensions.ts');
    const marker = 'data-hwp-column-lines="' + proof.replaceAll('"', '&quot;') + '"';
    const editor = new Editor({
      extensions: editorExtensions,
      content: parseDocumentHtml('<p ' + marker + '>one</p><p ' + marker + '>two</p>'),
    });
    const snapshot = () => [0, 1].map((i) => editor.state.doc.child(i).attrs.hwpColumnLines === proof);
    const states = [snapshot()];
    try {
      editor.commands.insertContentAt(2, 'X');
      states.push(snapshot());
      editor.commands.undo();
      states.push(snapshot());
      editor.chain().setTextSelection({ from: 6, to: 9 }).toggleBold().run();
      states.push(snapshot());
      return states;
    } finally {
      editor.destroy();
    }
  }, proof);
  expect(result).toEqual([
    [true, true],
    [false, true],
    [true, true],
    [true, false],
  ]);
});

for (const format of ['hwpx', 'hwp'] as const)
  test(
    'a multi-column exam keeps all eight sheets, tables, tabs and visible text over two ' + format + ' cycles',
    async ({ page }) => {
      test.setTimeout(420_000);
      await page.goto('/');
      await page.evaluate(() => {
        const input = document.createElement('input');
        input.type = 'file';
        input.id = 'local-column-test';
        document.body.append(input);
      });
      const file = page.locator('#local-column-test');
      await file.setInputFiles('tests/fixtures/hwp/public/07-english-exam.hwp');
      const result = await file.evaluate(async (input: HTMLInputElement, format) => {
        const { readLocalDocument, measuredPages } = await import('/src/local-conversion.ts');
        const { exportDocx } = await import('/src/document-io.ts');
        const { exportEditableHwp } = await import('/src/hwp/editing.ts');
        const { editorExtensions } = await import('/src/extensions.ts');
        const { generateHTML } = await import('/node_modules/.vite/deps/@tiptap_react.js');
        const signal = new AbortController().signal;
        const read = (blob: Blob, ext: string) => readLocalDocument(new File([blob], 'columns.' + ext), signal);
        let native = await readLocalDocument(input.files![0], signal);
        const summary = (doc) => {
          const root = document.createElement('div');
          root.innerHTML = generateHTML(doc.content, editorExtensions);
          root.querySelectorAll('.page-break,.section-break').forEach((n) => n.remove());
          return {
            text: root.textContent ?? '',
            tables: root.querySelectorAll('table').length,
            cells: root.querySelectorAll('td,th').length,
            images: root.querySelectorAll('img').length,
            metrics: root.querySelectorAll('[data-hwp-column-lines]').length,
          };
        };
        const base = summary(native.document),
          results = [];
        for (let index = 0; index < 3; index++) {
          const original = summary(native.document);
          const word = (await read(await exportDocx(native.document), 'docx')).document;
          const { text, metrics, ...geometry } = summary(word);
          results.push({
            pages: [native.originalPages, await measuredPages(word, signal)],
            intact: text === base.text && original.text === base.text,
            metrics,
            ...geometry,
          });
          if (index < 2) native = await read((await exportEditableHwp(word, format)).blob, format);
        }
        return results;
      }, format);
      for (const stage of result) {
        expect(stage.pages).toEqual([8, 8]);
        expect(stage.intact).toBe(true);
        expect(stage.tables).toBe(19);
        expect(stage.cells).toBe(288);
        expect(stage.images).toBe(16);
        expect(stage.metrics).toBeGreaterThan(300);
      }
    },
  );
