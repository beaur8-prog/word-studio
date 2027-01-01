import { expect, test } from '@playwright/test';
import { nativeReferenceCode, referenceId } from '../src/hwp/native-references';
import { parseReference } from '../src/reference-data';

test('a field serial alone never authorizes a reference to a missing, ambiguous, renamed or external target', () => {
  const ref = parseReference('REF SectionA \\h')!;
  const tracked = {
    fieldId: String(referenceId(ref, 6)),
    fieldType: 'HYPERLINK',
    fieldName: 'WordStudio_REF',
    fieldArgument: '\\?SectionA;0;0;0;',
  };
  const targets = new Map([['SectionA', 1]]);
  expect(nativeReferenceCode(tracked, targets)).toBe(ref.code);
  expect(nativeReferenceCode({ ...tracked, fieldName: undefined }, targets)).toBe(ref.code);
  expect(nativeReferenceCode({ ...tracked, fieldName: 'edited' }, targets)).toBeUndefined();
  expect(nativeReferenceCode({ ...tracked, fieldId: '100000006' }, targets)).toBeUndefined();
  expect(
    nativeReferenceCode({ ...tracked, fieldArgument: 'https\\://example.invalid;1;0;0;' }, targets),
  ).toBeUndefined();
  expect(nativeReferenceCode({ ...tracked, fieldArgument: '\\?Other;0;0;0;' }, targets)).toBeUndefined();
  expect(nativeReferenceCode(tracked, new Map([['SectionA', 2]]))).toBeUndefined();
  expect(nativeReferenceCode(tracked, new Map())).toBeUndefined();
});

test('ordinary links and cross references with identical labels in paragraphs and tables keep their individual roles', async ({
  page,
}) => {
  await page.goto('/');
  const id = 'WSH_' + '1234567890abcdef'.repeat(2);
  const same =
    '<a href="#' +
    id +
    '">시험 제목</a> / <span data-word-reference="REF ' +
    id +
    ' \\h">시험 제목</span> / ' +
    '<span data-word-reference="PAGEREF ' +
    id +
    '">1</span> / <a href="https://example.invalid/head?q=1&amp;z=2">웹 링크</a>';
  const fixture =
    '<h1><span data-docx-bookmark="' +
    id +
    '"></span>시험 제목</h1><p>본문 ' +
    same +
    '</p>' +
    '<table><tr><td colwidth="520"><p>셀 ' +
    same +
    ' 끝</p></td></tr></table>';
  const results = await page.evaluate(async (html) => {
    const { parseDocumentHtml, editorExtensions } = await import('/src/extensions.ts');
    const { generateHTML } = await import('/node_modules/.vite/deps/@tiptap_react.js');
    const { exportDocx, importFile } = await import('/src/document-io.ts');
    const { exportEditableHwp, importEditableHwp } = await import('/src/hwp/editing.ts');
    const { HwpReaderSession } = await import('/src/hwp/reader.ts');
    const { defaultPage } = await import('/src/types.ts');
    const word = async (doc: any) => {
      const opened = await importFile(new File([await exportDocx(doc)], 'references.docx'));
      return { ...opened.document, content: parseDocumentHtml(opened.html!) };
    };
    const start = await word({
      format: 'word-studio',
      version: 1,
      title: '링크',
      page: defaultPage,
      comments: [],
      updatedAt: new Date().toISOString(),
      content: parseDocumentHtml(html),
    });
    const output = [];
    for (const format of ['hwpx', 'hwp'] as const) {
      let doc = start;
      for (let i = 0; i < 2; i++) {
        const result = await exportEditableHwp(doc, format);
        const reader = new HwpReaderSession();
        try {
          await reader.open(new File([result.blob], 'links.' + format));
          const imported = importEditableHwp(await reader.editable(), 'links.' + format);
          doc = await word(imported);
          for (const stage of [imported, doc]) {
            const root = document.createElement('div');
            root.innerHTML = generateHTML(stage.content, editorExtensions);
            output.push(
              [...root.querySelectorAll('a,[data-word-reference]')].map((node) => [
                !!node.closest('td'),
                node.getAttribute('href') ?? node.getAttribute('data-word-reference'),
                node.textContent,
              ]),
            );
          }
        } finally {
          reader.close();
        }
      }
    }
    return output;
  }, fixture);
  expect(results).toHaveLength(8);
  const expected = [false, true].flatMap((cell) => [
    [cell, '#' + id, '시험 제목'],
    [cell, 'REF ' + id + ' \\h', '시험 제목'],
    [cell, 'PAGEREF ' + id, '1'],
    [cell, 'https://example.invalid/head?q=1&z=2', '웹 링크'],
  ]);
  for (const fields of results) expect(fields).toEqual(expected);
});
