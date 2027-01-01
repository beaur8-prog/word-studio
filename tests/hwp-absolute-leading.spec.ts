import { expect, test } from '@playwright/test';
import { strFromU8, unzipSync } from 'fflate';

const fixture =
  '<h3 style="line-height:23.65pt" data-word-line-rule="exact">작은 머리말</h3>' +
  '<p style="margin-bottom:0px;line-height:18.15pt;" data-word-line-rule="atLeast">문단 <a href="https://example.invalid/abc?a=b&amp;c=1">한글</a> 끝</p>' +
  '<p style="line-height:15.85pt;" data-word-line-rule="atLeast">작은 줄 <b>굵은 글자</b></p>' +
  '<p style="line-height:18pt;" data-word-line-rule="exact">고정 간격</p>' +
  '<p data-word-line-rule="atLeast" style="line-height:12.75pt; font-size:18pt">글꼴이 큰 줄</p>' +
  '<p data-word-line-rule="atLeast" style="line-height:22pt"></p>' +
  '<table><tr><td colwidth="220"><p style="line-height:18.15pt" data-word-line-rule="atLeast">셀 안</p></td><td colwidth="240"><p data-word-line-rule="atLeast" style="line-height:25pt;"><a href="#target">찾아보기</a></p></td></tr><tr><td colwidth="220"><p data-word-line-rule="exact" style="line-height:18.05pt">고정 😀 높이</p></td><td colwidth="240"><p data-word-line-rule="exact" style="line-height:14.35pt"></p></td></tr></table>';

for (const format of ['hwpx', 'hwp'] as const) {
  test(`Word minimum and fixed spacing remain distinct in ${format}, including empty cells, edits and larger runs`, async ({
    page,
  }) => {
    await page.goto('/');
    const files = await page.evaluate(
      async ({ format, html }) => {
        const { parseDocumentHtml } = await import('/src/extensions.ts');
        const { exportDocx, importFile } = await import('/src/document-io.ts');
        const { exportEditableHwp, importEditableHwp } = await import('/src/hwp/editing.ts');
        const { HwpReaderSession } = await import('/src/hwp/reader.ts');
        const initial = {
          format: 'word-studio',
          version: 1,
          title: '줄 간격',
          comments: [],
          updatedAt: new Date().toISOString(),
          page: { size: 'A4', orientation: 'portrait', margin: 20, header: '', footer: '', pageNumbers: false },
          content: parseDocumentHtml(html),
        };
        const saved: number[][] = [];
        const word = async (input: any) => {
          const blob = await exportDocx(input);
          saved.push(Array.from(new Uint8Array(await blob.arrayBuffer())));
          const opened = await importFile(new File([blob], 'spacing.docx'));
          return opened.html ? { ...opened.document, content: parseDocumentHtml(opened.html) } : opened.document;
        };
        let doc = await word(initial);
        for (let i = 0; i < 3; i++) {
          if (i === 2) {
            const para = doc.content.content[1];
            para.attrs.wordLineRule = 'exact';
            para.attrs.lineSpacing = '21.35pt';
            para.content[0].text = '다시 편집한 문단 ';
          }
          const output = await exportEditableHwp(doc, format);
          const reader = new HwpReaderSession();
          try {
            await reader.open(new File([output.blob], 'output.' + format));
            doc = await word(importEditableHwp(await reader.editable(), 'output.' + format));
          } finally {
            reader.close();
          }
        }
        return saved;
      },
      { format, html: fixture },
    );
    // Inspect ordinary WordprocessingML rather than our own reader's cache.
    const expected = [
      'exact 473',
      'atLeast 363',
      'atLeast 317',
      'exact 360',
      'atLeast 255',
      'atLeast 440',
      'atLeast 363',
      'atLeast 500',
      'exact 361',
      'exact 287',
      'exact 20', // The required WordStudioTableEnd paragraph follows the last table.
    ];
    expect(files).toHaveLength(4);
    for (const [i, bytes] of files.entries()) {
      const parts = unzipSync(Uint8Array.from(bytes));
      const xml = strFromU8(parts['word/document.xml']);
      expect(xml).not.toContain('WORDSTUDIO-');
      expect(xml).toContain('글꼴이 큰 줄');
      expect(xml).toContain('😀');
      expect(strFromU8(parts['word/_rels/document.xml.rels'])).toContain('https://example.invalid/abc?a=b&amp;c=1');
      expect(xml).toContain('w:anchor="target"');
      const actual = [...xml.matchAll(/<w:spacing\b[^>]*\bw:line="\d+"[^>]*>/g)].map(
        ([tag]) => /w:lineRule="(\w+)"/.exec(tag)?.[1] + ' ' + /w:line="(\d+)"/.exec(tag)?.[1],
      );
      if (i === 3) {
        expect(xml).toContain('다시 편집한 문단');
        expected[1] = 'exact 427';
      }
      expect(actual, 'DOCX #' + i).toEqual(expected);
    }
  });
}

test('a fallback font on a short single-line title never adds letter spacing to the next save', async ({
  page,
}) => {
  await page.goto('/');
  const reports = await page.evaluate(async () => {
    const { fitMeasuredHwpLines } = await import('/src/hwp/editing.ts');
    const output = [];
    const probe = document.createElement('div');
    probe.className = 'document-furniture';
    probe.style.cssText = 'position:fixed;left:-90000px;visibility:hidden';
    document.body.append(probe);
    try {
      for (const rule of ['atLeast', 'exact', '']) {
        const p = document.createElement('p');
        if (rule) p.dataset.wordLineRule = rule;
        p.style.cssText = 'margin:0;width:max-content;white-space:pre;text-align:left';
        p.innerHTML = '<span style="font-size:11pt;letter-spacing:0.2px">Section-1</span>';
        probe.replaceChildren(p);
        const span = p.firstElementChild as HTMLElement;
        for (let i = 0; i < 2; i++) {
          p.dataset.hwpFitLine = '630 1 ' + (p.getBoundingClientRect().width + 4.5);
          fitMeasuredHwpLines(probe);
        }
        output.push(parseFloat(span.style.letterSpacing));
      }
    } finally {
      probe.remove();
    }
    return output;
  });
  expect(reports.slice(0, 2)).toEqual([0.2, 0.2]);
  // A source with ordinary Hancom leading still has its own fit policy.
  expect(reports[2]).toBeGreaterThan(0.3);
});
