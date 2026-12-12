import { expect, test } from '@playwright/test';
import JSZip from 'jszip';

test('a final source line fits by its glyph height before a hard page break', async ({ page }) => {
  await page.goto('/');
  const result = await page.evaluate(async () => {
    const { sourceCenteredTerminalLine } = await import('/src/hwp/paragraph-layout.ts');
    const line = { baseline: 18, height: 24, textHeight: 24, spacing: 12, textStart: 0, verticalPosition: 470, width: 600 };
    const stored = { stored: true, controlCount: 0, lines: [line] };
    let nextPage = 1;
    const body = { columns: [{ width: 600 }], marginTop: 36, marginHeader: 14, footerArea: { y: 550 } };
    const doc = {
      getPageInfo: () => JSON.stringify(body),
      getParagraphLineMetrics: () => JSON.stringify(stored),
      getCursorRect: () => JSON.stringify({ pageIndex: nextPage }),
      getTextRange: () => '편집 가능한 제목',
    };
    const measure = () => sourceCenteredTerminalLine(doc, 0, 2, 0, 520, 24, 36) ?? null;
    const fit = measure();
    body.footerArea.y = 557;
    const fullPitchFits = measure();
    body.footerArea.y = 543;
    const tooSmall = measure();
    body.footerArea.y = 550;
    nextPage = 0;
    const samePage = measure();
    nextPage = 1;
    stored.stored = false;
    const calculated = measure();
    stored.stored = true;
    line.textHeight = NaN;
    return { fit, fullPitchFits, tooSmall, samePage, calculated, missingMetric: measure() };
  });
  expect(result.fit).toEqual({ width: 600, fingerprint: expect.stringMatching(/^[0-9a-f]{16}$/) });
  expect([result.fullPitchFits, result.tooSmall, result.samePage, result.calculated, result.missingMetric]).toEqual(Array(5).fill(null));
});

test('the final line in an editable DOCX follows edits, undo, page width, and the next break', async ({ page }) => {
  await page.goto('/');
  const editable = page.getByRole('textbox', { name: '문서 편집 영역', exact: true });
  const results = await editable.evaluate(async root => {
    const { encodeHwpBodyLine } = await import('/src/hwp-body-line.ts');
    const { hwpWrapFingerprint } = await import('/src/hwp-text-advances.ts');
    const { exportDocx, importFile } = await import('/src/document-io.ts');
    const { parseDocumentHtml } = await import('/src/extensions.ts');
    const view = (root as HTMLElement & { editor: import('@tiptap/core').Editor }).editor;
    const source = 'Editable title';
    const line = encodeHwpBodyLine({ percent: 150, font: 24, base: 36,
      terminalPage: { width: 600, fingerprint: hwpWrapFingerprint(source) } });
    const pageSetup = { size: 'Custom', width: 160.75, height: 200, margin: 1, orientation: 'portrait',
      header: '', footer: '', pageNumbers: false };
    const attrs = { hwpBodyLine: line, paragraphSize: '18pt', lineSpacing: '36px',
      spaceBefore: '0px', spaceAfter: '0px', textAlign: 'center' };
    const content = { type: 'doc', content: [
      { type: 'paragraph', attrs, content: [{ type: 'text', text: source }] },
      { type: 'pageBreak' }, { type: 'paragraph', content: [{ type: 'text', text: 'Following page' }] },
    ] };
    view.chain().setMeta('addToHistory', false).setContent(content).run();
    const output: { name: string; bytes: number[] }[] = [];
    async function save(name: string, content = view.getJSON(), page = pageSetup) {
      const doc = { format: 'word-studio', version: 1, id: 'fixture', updatedAt: new Date().toISOString(),
        title: 'Editable terminal', content, page, comments: [] };
      const blob = await exportDocx(doc);
      output.push({ name, bytes: [...new Uint8Array(await blob.arrayBuffer())] });
      return blob;
    }
    const first = await save('original');
    const opened = await importFile(new File([first], 'terminal.docx'));
    await save('reopened', parseDocumentHtml(opened.html));
    view.commands.setTextSelection(2);
    view.commands.insertContent('X');
    await save('edited');
    view.commands.undo();
    await save('undo');
    view.commands.redo();
    await save('redo');
    view.commands.undo();
    await save('different width', view.getJSON(), { ...pageSetup, width: 200 });
    const noBreak = view.getJSON();
    noBreak.content = noBreak.content!.filter(n => n.type !== 'pageBreak');
    await save('no break', noBreak);
    const resized = view.getJSON();
    resized.content![0].content![0].marks = [{ type: 'textStyle', attrs: { fontSize: '24pt' } }];
    await save('resized text', resized);
    return output;
  });
  const spacing: Record<string, number> = {};
  for (const { name, bytes } of results) {
    const zip = await JSZip.loadAsync(new Uint8Array(bytes));
    const xml = await zip.file('word/document.xml')!.async('string');
    const match = xml.match(/<w:spacing\b[^>]*\bw:line="(\d+)"/);
    expect(match, name).toBeTruthy();
    spacing[name] = Number(match![1]);
  }
  expect(spacing).toEqual({ original: 360, reopened: 360, edited: 540, undo: 360, redo: 540,
    'different width': 540, 'no break': 540, 'resized text': 540 });
});
