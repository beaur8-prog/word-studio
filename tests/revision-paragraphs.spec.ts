import { expect, test } from '@playwright/test';

for (const mode of ['replace', 'join', 'split', 'paste', 'combine'] as const) {
  test('reviewed paragraph boundaries survive editing and two Word saves · ' + mode, async ({ page }) => {
    await page.goto('/');
    const body = page.getByRole('textbox', { name: '문서 편집 영역', exact: true });
    const report = await body.evaluate(async (root, mode) => {
      const { exportDocx, importFile, validateDocument } = await import('/src/document-io.ts');
      const { parseDocumentHtml, editorExtensions } = await import('/src/extensions.ts');
      const { setTracking } = await import('/src/ReviewChanges.tsx');
      const { changeRanges, resolveChanges } = await import('/src/revisions.ts');
      const { Editor } = await import('/node_modules/.vite/deps/@tiptap_react.js');
      const editor = (root as HTMLElement & { editor: import('@tiptap/core').Editor }).editor;
      const p = (text: string, indent = 0) => ({
        type: 'paragraph',
        attrs: { indent },
        content: [{ type: 'text', text }],
      });
      editor.commands.setContent({ type: 'doc', content: [p('one'), p('two', 36), p('three')] });
      setTracking(editor, true);
      switch (mode) {
        case 'replace':
          editor.commands.insertContentAt({ from: 3, to: 13 }, 'x');
          break;
        case 'join':
          editor.commands.deleteRange({ from: 4, to: 6 });
          break;
        case 'split':
        case 'combine':
          editor.commands.setTextSelection(2);
          editor.commands.splitBlock();
          if (mode === 'combine') editor.commands.deleteRange({ from: 2, to: 4 });
          break;
        case 'paste':
          editor.commands.setTextSelection(2);
          editor.view.pasteText('foo\nbar\nbaz');
          break;
      }
      let content = editor.getJSON();
      const result = [];
      const diagnostics: any[] = [];
      const JSZip = (await import('/node_modules/.vite/deps/jszip.js')).default;
      for (let i = 0; i < 3; i++) {
        const doc = validateDocument({
          format: 'word-studio',
          version: 1,
          title: 'review',
          updatedAt: new Date().toISOString(),
          content,
          comments: [],
          wordTrackRevisions: true,
          page: { size: 'A4', orientation: 'portrait', margin: 20, header: '', footer: '', pageNumbers: false },
        });
        const sides = [];
        for (const accept of [true, false]) {
          const temporary = new Editor({ extensions: editorExtensions, content });
          try {
            const ranges = changeRanges(temporary.state.doc);
            const changes = ranges.map((x: any) => [x.kind, x.text]);
            resolveChanges(temporary, accept);
            sides.push({
              changes,
              remaining: changeRanges(temporary.state.doc).length,
              blocks: temporary
                .getJSON()
                .content.map((n: any) => n.content?.map((s: any) => s.text || '').join('') || ''),
              indent: temporary.getJSON().content[1]?.attrs?.indent || 0,
            });
          } finally {
            temporary.destroy();
          }
        }
        result.push(sides);
        if (i < 2) {
          const blob = await exportDocx(doc);
          const imported = await importFile(new File([blob], 'changes.docx'));
          const xml = await (await JSZip.loadAsync(blob)).file('word/document.xml').async('string');
          const query = new DOMParser().parseFromString(xml, 'application/xml');
          diagnostics.push(
            Array.from(query.querySelectorAll('body > p > pPr > rPr > del, body > p > pPr > rPr > ins')).map(
              (mark) => [mark.localName, mark.getAttribute('w:author')],
            ),
          );
          content = parseDocumentHtml(imported.html!);
        }
      }
      return { result, diagnostics };
    }, mode);
    const marks = mode === 'combine' ? 0 : mode === 'paste' || mode === 'replace' ? 2 : 1;
    for (const actual of report.diagnostics)
      expect(actual).toEqual(
        Array(marks).fill([mode === 'join' || mode === 'replace' ? 'del' : 'ins', 'Word Studio']),
      );
    const initial = ['one', 'two', 'three'];
    const finalText = {
      replace: ['onxree'],
      join: ['onetwo', 'three'],
      split: ['o', 'ne', 'two', 'three'],
      paste: ['ofoo', 'bar', 'bazne', 'two', 'three'],
      combine: initial,
    };
    for (const [accepted, rejected] of report.result) {
      expect(accepted.remaining).toBe(0);
      expect(rejected.remaining).toBe(0);
      expect(accepted.blocks).toEqual(finalText[mode]);
      expect(rejected.blocks).toEqual(initial);
      expect(rejected.indent).toBeCloseTo(36, 1);
      if (mode === 'combine') expect(accepted.changes).toHaveLength(0);
      else expect(accepted.changes.some((x: string[]) => x[1] === '문단 나눔')).toBe(true);
    }
  });
}

for (const mode of ['insert-controls', 'remove-controls', 'select-all', 'replace-all', 'tracking-off'] as const) {
  test('projections keep line breaks and tabs in review · ' + mode, async ({ page }) => {
    await page.goto('/');
    const body = page.getByRole('textbox', { name: '문서 편집 영역', exact: true });
    const report = await body.evaluate(async (root, mode) => {
      const { exportDocx, importFile, validateDocument } = await import('/src/document-io.ts');
      const { parseDocumentHtml, editorExtensions } = await import('/src/extensions.ts');
      const { setTracking } = await import('/src/ReviewChanges.tsx');
      const { changeRanges, resolveChanges } = await import('/src/revisions.ts');
      const { Editor } = await import('/node_modules/.vite/deps/@tiptap_react.js');
      const editor = (root as HTMLElement & { editor: import('@tiptap/core').Editor }).editor;
      const text = (text: string) => ({ type: 'text', text });
      const ctrl = [{ type: 'documentTab' }, { type: 'hardBreak' }];
      const multi = mode.endsWith('all');
      editor.commands.setContent({
        type: 'doc',
        content: [
          { type: 'paragraph', content: [text('aa'), ...(mode === 'remove-controls' ? ctrl : []), text('bb')] },
          ...(multi ? [{ type: 'paragraph', attrs: { indent: 48 }, content: [text('cc')] }] : []),
        ],
      });
      setTracking(editor, true);
      if (mode === 'insert-controls') editor.commands.insertContentAt(3, ctrl);
      else if (mode === 'remove-controls') editor.commands.deleteRange({ from: 3, to: 5 });
      else if (mode === 'tracking-off') {
        editor.commands.deleteRange({ from: 2, to: 4 });
        setTracking(editor, false);
        editor.commands.insertContentAt({ from: 1, to: 4 }, 'x');
      } else {
        editor.commands.selectAll();
        if (mode === 'select-all') editor.commands.deleteSelection();
        else editor.commands.insertContent('x');
      }
      let content = editor.getJSON();
      const result = [];
      for (let i = 0; i < 3; i++) {
        const doc = validateDocument({
          format: 'word-studio',
          version: 1,
          title: 'review',
          updatedAt: new Date().toISOString(),
          content,
          comments: [],
          wordTrackRevisions: mode === 'tracking-off' ? undefined : true,
          page: { size: 'A4', orientation: 'portrait', margin: 20, header: '', footer: '', pageNumbers: false },
        });
        const sides = [];
        for (const accept of [true, false]) {
          const temporary = new Editor({ extensions: editorExtensions, content });
          try {
            resolveChanges(temporary, accept);
            sides.push({
              pending: changeRanges(temporary.state.doc).length,
              blocks: temporary
                .getJSON()
                .content.map(
                  (n: any) =>
                    n.content
                      ?.map(
                        (s: any) =>
                          s.text || (s.type === 'documentTab' ? '\t' : s.type === 'hardBreak' ? '\n' : '!'),
                      )
                      .join('') || '',
                ),
            });
          } finally {
            temporary.destroy();
          }
        }
        result.push(sides);
        if (i < 2) {
          const blob = await exportDocx(doc);
          const imported = await importFile(new File([blob], 'roundtrip.docx'));
          content = parseDocumentHtml(imported.html!);
        }
      }
      return result;
    }, mode);
    for (const [accepted, rejected] of report) {
      expect(accepted.pending + rejected.pending).toBe(0);
      expect(accepted.blocks).toEqual([
        mode === 'insert-controls'
          ? 'aa\t\nbb'
          : mode === 'remove-controls'
            ? 'aabb'
            : mode === 'select-all'
              ? ''
              : 'x',
      ]);
      if (mode === 'tracking-off') expect(rejected.blocks.join('')).toMatch(/^(abx|xab)$/);
      else
        expect(rejected.blocks).toEqual(
          mode.endsWith('all') ? ['aabb', 'cc'] : [mode === 'remove-controls' ? 'aa\t\nbb' : 'aabb'],
        );
    }
  });
}
