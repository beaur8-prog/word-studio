import { expect, test } from '@playwright/test';
import JSZip from 'jszip';

test('a tabbed end line uses its glyph height only at the matching two-column break', async ({ page }) => {
  await page.goto('/');
  const result = await page.getByRole('textbox', { name: '문서 편집 영역', exact: true }).evaluate(async root => {
    const { sourceTabbedColumnTail } = await import('/src/hwp-tabbed-column-tail.ts');
    const { encodeHwpBodyLine } = await import('/src/hwp-body-line.ts');
    const { exportDocx, importFile } = await import('/src/document-io.ts');
    const { parseDocumentHtml } = await import('/src/extensions.ts');
    const cursor = { pageIndex: 0, x: 50, y: 580, height: 16 };
    const next = { pageIndex: 0, x: 350, y: 100 };
    const paper = { columns: [{ x: 40, width: 290 }, { x: 350, width: 290 }],
      marginTop: 50, marginHeader: 0, footerArea: { y: 600 } };
    const line = { textStart: 0, height: 16, textHeight: 16, spacing: 8, baseline: 13, verticalPosition: 530, width: 280 };
    const source = { getPageInfo: () => JSON.stringify(paper),
      getCursorRect: (_section, para) => JSON.stringify(para === 3 ? cursor : next),
      getParagraphLineMetrics: () => JSON.stringify({ stored: true, controlCount: 0, lines: [line] }),
      getTextRange: () => 'One\tTwo' };
    const stops = [{ position: 80, type: 'left' }];
    const measure = () => sourceTabbedColumnTail(source, 0, 3, 16, 24, 10, 8, stops);
    const proof = measure();
    paper.footerArea.y = 610;
    const fullPitch = measure();
    paper.footerArea.y = 600;
    next.x = 50;
    const sameColumn = measure();
    const policy = encodeHwpBodyLine({ percent: 150, font: 16, base: 24, maxFont: 16, terminalColumn: proof });
    const attrs = { hwpBodyLine: policy, indent: 18, firstLineIndent: '-8px', tabStops: JSON.stringify(stops),
      paragraphSize: '12pt', lineSpacing: '24px', textAlign: 'justify', spaceBefore: '0px', spaceAfter: '0px' };
    const setup = { size: 'Custom', width: 160.75, height: 240, margin: 1, orientation: 'portrait',
      header: '', footer: '', pageNumbers: false, columns: { count: 2, space: 20 } };
    const view = (root as HTMLElement & { editor: import('@tiptap/core').Editor }).editor;
    view.chain().setMeta('addToHistory', false).setContent({ type: 'doc', content: [
      { type: 'paragraph', attrs, content: [{ type:'text', text:'One' }, { type:'documentTab' }, { type:'text', text:'Two' }] },
      { type: 'columnBreak' }, { type: 'paragraph', content:[{ type:'text', text:'Following' }] },
    ] }).run();
    const saves = [];
    async function save(content = view.getJSON(), page = setup) {
      const blob = await exportDocx({ format:'word-studio', version:1, title:'Column end', id:'fixture',
        updatedAt:new Date().toISOString(), page, comments:[], content });
      saves.push([...new Uint8Array(await blob.arrayBuffer())]);
      return blob;
    }
    const first = await save();
    const reopened = await importFile(new File([first], 'column.docx'));
    await save(parseDocumentHtml(reopened.html));
    view.commands.setTextSelection(2);
    view.commands.insertContent('X');
    await save();
    view.commands.undo();
    await save();
    view.commands.redo();
    await save();
    view.commands.undo();
    const altered = view.getJSON();
    altered.content[0].attrs.tabStops = JSON.stringify([{ position: 96, type: 'left' }]);
    await save(altered);
    await save(view.getJSON(), { ...setup, width: 150 });
    await save(view.getJSON(), { ...setup, columns: { count: 1, space: 0 } });
    const withoutBreak = view.getJSON();
    withoutBreak.content.splice(1, 1);
    await save(withoutBreak);
    return { saves, fullPitch: !!fullPitch, sameColumn: !!sameColumn };
  });
  expect([result.fullPitch, result.sameColumn]).toEqual([false, false]);
  const heights = [];
  for (const bytes of result.saves) {
    const zip = await JSZip.loadAsync(new Uint8Array(bytes));
    const xml = await zip.file('word/document.xml')!.async('string');
    heights.push(Number(xml.match(/<w:spacing[^>]*w:line="(\d+)"/)?.[1]));
  }
  expect(heights).toEqual([240, 240, 360, 240, 360, 360, 360, 360, 360]);
});
