import { expect, test } from '@playwright/test';
import { hwpWrapFingerprint, normalizeHwpWrapText } from '../src/hwp-text-advances';
import { witnessHwpCellTopLeading } from '../src/hwp-cell-top-leading';

const literal = 'First line. Second line. Third line.';
const starts = [0, 12, 25];
const ends = [...starts.slice(1), literal.length].map(end => normalizeHwpWrapText(literal.slice(0, end)).length);
const reference = { ends, fingerprint: hwpWrapFingerprint(literal), cellWidth: { outer: 160, text: 144 } };
const box = { y: 150, w: 160, h: 73, pageIndex: 1 };
const ink = starts.map((_, i) => ({ y: 160 + 21 * i, h: 14, page: 1 }));
const metrics = { stored: true, controlCount: 0, lines: starts.map((start, i) => ({
  textStart: start, height: 14, spacing: 7, verticalPosition: 21 * i, width: 144,
})) };

test('source row edges, physical lines and stored wrap boundaries must agree', () => {
  const witness = (bounds = box, painted = ink, stored = metrics) =>
    witnessHwpCellTopLeading(reference, literal, bounds, painted, stored, 10, 7, 50, 21);
  expect(witness()).toEqual({ top: 10, bottom: 7, row: 50 });
  expect(witness({ ...box, h: 74 })).toBeUndefined();
  expect(witness(box, ink.map((l, i) => ({ ...l, y: l.y + (i === 1 ? 1 : 0) })))).toBeUndefined();
  expect(witness(box, ink, { ...metrics, lines: metrics.lines.map((l, i) => ({ ...l, textStart: l.textStart + (i === 1 ? 1 : 0) })) })).toBeUndefined();
});

test('Word gets the first-line inset, while editing and two saves preserve the author margin', async ({page}) => {
  const cellTopLeading = witnessHwpCellTopLeading(reference, literal, box, ink, metrics, 10, 7, 50, 21);
  await page.goto('/');
  const result = await page.getByRole('textbox', { name: '문서 편집 영역', exact: true }).evaluate(async (root, fixture) => {
    const { importFile, exportDocx } = await import('/src/document-io.ts');
    const { parseDocumentHtml } = await import('/src/extensions.ts');
    const { default: JSZip } = await import('/node_modules/.vite/deps/jszip.js');
    const html = '<table style="width:160px"><tbody><tr style="height:50px"><td colwidth="160" ' +
      'style="vertical-align:top;padding:10px 8px 7px;border:0"><p data-hwp-cell-line="1 Percent 14 21 14 21" ' +
      "data-hwp-source-wrap='" + JSON.stringify(fixture.wrap) + "' style='font-size:14px;line-height:21px;margin:0'>" +
      fixture.text + '</p></td></tr></tbody></table>';
    const view = (root as HTMLElement & { editor: import('@tiptap/core').Editor }).editor;
    view.chain().setMeta('addToHistory', false).setContent(parseDocumentHtml(html)).run();
    const section = { size: 'A4', orientation: 'portrait', margin: 18, header: '', footer: '', pageNumbers: false,
      columns: { count: 2, space: 10 } };
    async function save(content = view.getJSON(), page = section) {
      const blob = await exportDocx({ format: 'word-studio', version: 1, id: 'cell', title: 'Table',
        updatedAt: new Date().toISOString(), page, comments: [], content });
      const zip = await JSZip.loadAsync(await blob.arrayBuffer()), xml = await zip.file('word/document.xml').async('string');
      const cell = new DOMParser().parseFromString(xml, 'application/xml').getElementsByTagName('w:tc')[0];
      const top = cell.getElementsByTagName('w:tcMar')[0].getElementsByTagName('w:top')[0].getAttribute('w:w');
      return { blob, zip, xml, top, shadow: cell.getAttribute('wsh:authoredTop') };
    }
    async function reopen(blob: Blob) {
      const doc = await importFile(new File([blob], 'cell.docx'));
      return parseDocumentHtml(doc.html!);
    }
    const first = await save(), opened = await reopen(first.blob), second = await save(opened);
    const twice = await reopen(second.blob);
    let position = 0;
    view.state.doc.descendants((node, pos) => { if (node.isText && node.text === fixture.text) position = pos + 1; });
    if (!position) throw new Error('Editable cell text missing');
    view.commands.setTextSelection(position); view.commands.insertContent('!');
    const edited = await save(); view.commands.undo();
    const undone = await save(); view.commands.redo();
    const redone = await save();
    async function externalMargin(twips: number) {
      const external = first.xml.replace(/(<w:tcMar><w:top\b[^>]*?\bw:w=")\d+"/, (_old, start) => start + twips + '"');
      if (external === first.xml) throw new Error('Could not edit standard top margin');
      first.zip.file('word/document.xml', external);
      return reopen(await first.zip.generateAsync({ type: 'blob' }));
    }
    const changed = await externalMargin(90), externalSave = await save(changed);
    const reset = await externalMargin(150), resetSave = await save(reset);
    function find(node, type) { return node.type === type ? node : node.content?.map(child => find(child, type)).find(Boolean); }
    const resized = structuredClone(opened);
    find(resized, 'tableRow').attrs.rowHeight = 80;
    const resizedSave = await save(resized);
    const oneColumn = await save(parseDocumentHtml(html), { ...section, columns: { count: 1, space: 0 } });
    return { saved: [first, second, edited, undone, redone, externalSave, resetSave, resizedSave, oneColumn].map(s => [s.top, s.shadow]),
      margins: [opened, twice, changed].map(doc => parseFloat(find(doc, 'tableCell').attrs.paddingTop)) };
  }, { text: literal, wrap: { ...reference, cellTopLeading } });
  expect(result.margins).toEqual([10, 10, 6]);
  expect(result.saved).toEqual([['45','10 45'],['45','10 45'],['150',null],['45','10 45'],['150',null],['90',null],['150',null],['150',null],['150',null]]);
});
