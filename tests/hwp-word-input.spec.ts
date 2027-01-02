import { expect, test, type Page } from '@playwright/test';
import {
  Document,
  HorizontalPositionAlign,
  HorizontalPositionRelativeFrom,
  VerticalPositionRelativeFrom,
  TextWrappingType,
  TextWrappingSide,
  Table,
  TableCell,
  TableLayoutType,
  TableRow,
  WidthType,
  ExternalHyperlink,
  ImageRun,
  LineRuleType,
  LevelFormat,
  LevelSuffix,
  Packer,
  Paragraph,
  TextRun,
} from 'docx';

// A WordprocessingML input built independently of both the Studio writer
// and its HWP source extensions. All the text is synthetic.
test('a DOCX without Hancom hints keeps its print lines across both editable formats', async ({ page }) => {
  await page.goto('/');
  const rows = await page.evaluate(async () => {
    const { default: JSZip } = await import('/node_modules/.vite/deps/jszip.js');
    const { measureDocument } = await import('/scripts/layout-regression-probe.js');
    const zip = new JSZip();
    const office = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
    zip.file(
      '[Content_Types].xml',
      '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
        '<Default Extension="xml" ContentType="application/xml"/>' +
        '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>',
    );
    zip.file(
      '_rels/.rels',
      '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
        '<Relationship Id="rId1" Type="' +
        office +
        '/officeDocument" Target="word/document.xml"/></Relationships>',
    );
    const body = Array.from({ length: 16 }, (_, i) => {
      const text =
        'Section ' +
        (i + 1) +
        ' covers the data and the conclusions. ' +
        'Compare the details in these paragraphs when the document is edited on a different system. ' +
        'Check the line endings, indentation, and paragraph spacing before publishing the results.';
      return (
        '<w:p><w:pPr><w:spacing w:before="100" w:after="160" w:line="300" w:lineRule="auto"/>' +
        '<w:ind w:firstLine="240"/></w:pPr><w:r><w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial"/>' +
        '<w:sz w:val="22"/></w:rPr><w:t>' +
        text +
        '</w:t></w:r></w:p>'
      );
    }).join('');
    zip.file(
      'word/document.xml',
      '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>' +
        body +
        '<w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/></w:sectPr></w:body></w:document>',
    );
    const file = new File([await zip.generateAsync({ type: 'uint8array' })], 'text.docx');
    const report = await measureDocument(file, { formats: ['hwpx', 'hwp'], tolerance: 1, maxPages: 0, coverage: 90 });
    return {
      failures: report.failures,
      source: report.sourcePages,
      rows: report.records.map(({ stage, comparison: c }: any) => [
        stage,
        c.pageDelta,
        c.paragraphs.matched,
        c.paragraphs.samePages,
        c.paragraphs.sameWrap,
      ]),
    };
  });
  expect(rows.failures).toBeUndefined();
  expect(rows.source).toBeGreaterThan(1);
  expect(rows.rows).toHaveLength(8);
  for (const [stage, delta, matched, pages, lines] of rows.rows) {
    expect([delta, matched, pages, lines], stage).toEqual([0, 16, 16, 16]);
  }
});

test('native line offsets count tabs, list labels and fields without borrowing text from other stories', async ({
  page,
}) => {
  await page.goto('/');
  const result = await page.evaluate(async () => {
    const { matchPrint, printedLines, printedText } = await import('/src/hwp/native-print-paragraphs.ts');
    const body =
      '<hp:run><hp:ctrl><hp:header><hp:p><hp:run><hp:t>header text</hp:t></hp:run></hp:p></hp:header></hp:ctrl>' +
      '<hp:t>1.<hp:tab width="270"/>Alpha </hp:t><hp:ctrl><hp:fieldBegin type="HYPERLINK"/></hp:ctrl>' +
      '<hp:t>Beta</hp:t><hp:ctrl><hp:fieldEnd/></hp:ctrl><hp:t> Gamma</hp:t></hp:run>';
    const { text, offsets } = printedText(body)!;
    const sample = { font: 1000, pitch: 1500, top: 500, width: 18000, page: 0, lines: ['Alpha', 'Beta', 'Gamma'] };
    const match = matchPrint([sample, { ...sample, list: { marker: 0, left: 1500, before: 0, after: 0 } }]);
    const first = match(text)!;
    const starts = (value: string) => Array.from(value.matchAll(/textpos="(\d+)"/g), (m) => +m[1]);
    return {
      text,
      offsets,
      first: first.prefix,
      missed: match(text) === undefined,
      starts: starts(printedLines(text, first, [0, 0, 0], offsets)!),
      blocked: ['footNote', 'pic', 'tbl', 'equation'].every(
        (k) => !printedText('<hp:ctrl><hp:' + k + '/></hp:ctrl>' + body),
      ),
      narrow: printedLines(text, first, [0, 0, 17990], offsets) === undefined,
    };
  });
  expect(result).toEqual({
    text: '1.\tAlpha Beta Gamma',
    offsets: [0, 9, 13],
    first: '1.',
    missed: true,
    starts: [0, 24, 45],
    blocked: true,
    narrow: true,
  });
});

async function wordCycles(page: Page, bytes: Buffer, editList = false) {
  await page.goto('/');
  return page.evaluate(
    async ({ input, editList }) => {
      const { parseDocumentHtml, editorExtensions } = await import('/src/extensions.ts');
      const { generateHTML } = await import('/node_modules/.vite/deps/@tiptap_react.js');
      const { exportDocx, importFile } = await import('/src/document-io.ts');
      const { exportEditableHwp, importEditableHwp } = await import('/src/hwp/editing.ts');
      const { HwpReaderSession } = await import('/src/hwp/reader.ts');
      const open = async (file: Blob) => {
        const source = await importFile(new File([file], 'author.docx'));
        return source.html ? { ...source.document, content: parseDocumentHtml(source.html) } : source.document;
      };
      const initial = await open(new Blob([Uint8Array.from(atob(input), (ch) => ch.charCodeAt(0))]));
      const html = (doc: any) => {
        const root = document.createElement('div');
        root.innerHTML = generateHTML(doc.content, editorExtensions);
        return root;
      };
      const inspect = (doc: any) => {
        const root = html(doc);
        return {
          items: Array.from(root.querySelectorAll('li'), (li) => [
            li.dataset.listFormat,
            li.dataset.listLabel,
            li.textContent?.slice(0, 8),
          ]),
          links: Array.from(root.querySelectorAll('a'), (a) => [a.textContent, a.getAttribute('href')]),
          breaks: root.querySelectorAll('li br').length,
          plain: root.querySelector(':scope > p:last-child')?.textContent,
        };
      };
      const reports = [];
      for (const format of ['hwpx', 'hwp']) {
        let doc = initial;
        for (let pass = 0; pass < 2; pass++) {
          if (pass && editList) {
            const root = html(doc);
            const text = root.querySelector('ol li p span');
            if (text?.firstChild?.nodeType === 3) text.firstChild.nodeValue = 'Revised ' + text.firstChild.nodeValue;
            doc = { ...doc, content: parseDocumentHtml(root.innerHTML) };
          }
          const output = await exportEditableHwp(doc, format);
          const reader = new HwpReaderSession();
          try {
            const info = await reader.open(new File([output.blob], 'saved.' + format));
            const native = importEditableHwp(await reader.editable(), 'saved.' + format);
            doc = await open(await exportDocx(native));
            reports.push({ format, pass, pages: info.count, native: inspect(native), word: inspect(doc) });
          } finally {
            reader.close();
          }
        }
      }
      return { initial: inspect(initial), reports };
    },
    { input: bytes.toString('base64'), editList },
  );
}

test('a Word list stays editable with numbered links, a forced line and a literal dot after two conversions', async ({
  page,
}) => {
  const numbered = (reference: string, children: (TextRun | ExternalHyperlink)[]) =>
    new Paragraph({
      numbering: { reference, level: 0 },
      children,
    });
  const bytes = await Packer.toBuffer(
    new Document({
      creator: 'Independent QA author',
      styles: {
        default: { document: { run: { font: 'Arial', size: 22 }, paragraph: { spacing: { line: 300, after: 0 } } } },
      },
      numbering: {
        config: ['steps', 'notes'].map((reference, i) => ({
          reference,
          levels: [
            {
              level: 0,
              format: i ? LevelFormat.BULLET : LevelFormat.DECIMAL,
              suffix: LevelSuffix.TAB,
              text: i ? '\uf0b7' : '%1.',
              style: { run: i ? { font: 'Symbol' } : {}, paragraph: { indent: { left: 1080, hanging: 720 } } },
            },
          ],
        })),
      },
      sections: [
        {
          children: [
            new Paragraph({ text: 'A list of tasks' }),
            numbered('steps', [
              new TextRun('Step one is followed by a line containing '),
              new ExternalHyperlink({
                link: 'https://www.example.org/test',
                children: [new TextRun('www.example.org/test')],
              }),
              new TextRun({ break: 1, text: 'Continue on another line.' }),
            ]),
            numbered('steps', [
              new TextRun(
                'Step two with an ordinary label and enough text. ' + 'More detail for measuring the line. '.repeat(5),
              ),
            ]),
            numbered('notes', [new TextRun('Notes on the first section')]),
            numbered('notes', [new TextRun('Notes on the second section')]),
            new Paragraph({ text: '• Literal text only' }),
          ],
        },
      ],
    }),
  );
  const { initial, reports } = await wordCycles(page, bytes, true);
  expect(initial.items).toHaveLength(4);
  expect(initial.links).toHaveLength(1);
  expect(initial.breaks).toBe(1);
  expect(reports).toHaveLength(4);
  for (const { format, pass, pages, native, word } of reports) {
    expect(pages).toBe(1);
    for (const stage of [native, word]) {
      expect(stage.links, format).toEqual(initial.links);
      expect(stage.plain, format).toBe('• Literal text only');
      expect(stage.breaks, format + ' #' + (pass + 1) + ' ' + JSON.stringify(stage)).toBe(1);
      expect(
        stage.items.map((row) => row[0]),
        format + ' ' + pass,
      ).toEqual(['decimal', 'decimal', 'bullet', 'bullet']);
      expect(stage.items.slice(0, 2).map((row) => row[1])).toEqual(['1.', '2.']);
      expect(stage.items[0][2]).toBe(pass ? 'Revised ' : 'Step one');
    }
  }
});

async function fromWord(page: Page, children: (Paragraph | Table)[]) {
  const file = new Document({
    styles: {
      default: { document: { run: { font: 'Arial', size: 24 }, paragraph: { spacing: { line: 286, after: 240 } } } },
    },
    sections: [
      {
        children,
        properties: {
          page: { size: { width: 12240, height: 15840 }, margin: { top: 1440, bottom: 1440, left: 1800, right: 1800 } },
        },
      },
    ],
  });
  await page.goto('/');
  return page.evaluate(
    async (input) => {
      const { measureDocument } = await import('/scripts/layout-regression-probe.js');
      const source = new File([Uint8Array.from(atob(input), (ch) => ch.charCodeAt(0))], 'word.docx');
      const report = await measureDocument(source, {
        formats: ['hwpx', 'hwp'],
        tolerance: 1,
        maxPages: 0,
        coverage: 90,
      });
      return report.records.map(({ stage, comparison: c }: any) => ({
        stage,
        delta: c.pageDelta,
        matched: c.paragraphs.matched,
        lines: c.paragraphs.sameWrap,
        cellCount: c.tables.matchedCells,
        images: c.pictures.checks.map((p: any) => [p.outputWrap, p.shiftMm, p.sizeMm]),
      }));
    },
    (await Packer.toBuffer(file)).toString('base64'),
  );
}

test('a leading inline picture raises only the first line and the empty line above it survives both saves', async ({
  page,
}) => {
  const png = Buffer.from(
    'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO+aLRsAAAAASUVORK5CYII=',
    'base64',
  );
  const illustrated = (name: string, width: number, height: number) =>
    new Paragraph({
      children: [
        new ImageRun({ type: 'png', data: png, transformation: { width, height } }),
        new TextRun(
          name + ' is the first example. ' + 'Read the caption and write a note about the illustration. '.repeat(6),
        ),
      ],
    });
  const rows = await fromWord(page, [
    new Paragraph('Illustrations'),
    new Paragraph(''),
    illustrated('A', 128, 192),
    illustrated('B', 96, 144),
  ]);
  expect(rows).toHaveLength(8);
  for (const { stage, delta, matched, lines, images } of rows) {
    expect([delta, matched, lines], stage).toEqual([0, 3, 3]);
    expect(images, stage).toHaveLength(2);
    for (const [wrap, shift, size] of images) {
      expect([wrap, size], stage).toEqual(['inline', 0]);
      expect(shift, stage).toBeLessThan(1);
    }
  }
});

test('a Word minimum line pitch keeps the printed breaks above the floor', async ({ page }) => {
  const rows = await fromWord(
    page,
    Array.from(
      { length: 3 },
      (_, n) =>
        new Paragraph({
          spacing: { line: 220, lineRule: LineRuleType.AT_LEAST },
          children: [
            new TextRun({
              size: 22,
              text:
                'Item ' + n + '. ' + 'A minimum line pitch still leaves room for different letter shapes. '.repeat(7),
            }),
          ],
        }),
    ),
  );
  expect(rows).toHaveLength(8);
  for (const { stage, delta, matched, lines } of rows) expect([delta, matched, lines], stage).toEqual([0, 3, 3]);
});

test('only an intact terminal multi-line list item may use the painted bottom of its text', async ({ page }) => {
  await page.goto('/');
  const values = await page.evaluate(async () => {
    const { paragraphFitBottom } = await import('/src/paragraph-fit.ts');
    const { hwpWrapFingerprint } = await import('/src/hwp-text-advances.ts');
    const list = document.createElement('ol');
    list.style.cssText = 'width:200px;position:absolute;left:0;top:0;margin:0;padding:0';
    list.innerHTML =
      '<li data-list-label="1."><p data-word-line-rule="exact" style="margin:0;font:16px/26px Arial">A first line with some words and another line.</p></li>';
    document.body.append(list);
    try {
      const p = list.querySelector('p')!;
      const text = p.textContent!;
      const compact = [
        hwpWrapFingerprint(text),
        [],
        [
          [0, 2400, 1200, 1200, 900, 750, 0, 15000, 0],
          [22, 4350, 1200, 1200, 900, 750, 0, 15000, 0],
        ],
      ];
      const proof = [15000, 6300, 1, 0, 0, text.length, 0, compact, [0, 0, 0, 0, 0, 0, 162]];
      const slack = (allow = true) => list.getBoundingClientRect().bottom - paragraphFitBottom(list, allow);
      const noSource = slack();
      p.dataset.hwpFlowLine = JSON.stringify(proof);
      const intact = slack(),
        preserved = slack(false);
      p.textContent = text.replace('first', 'other');
      const edited = slack();
      p.textContent = text;
      list.style.paddingBottom = '6px';
      const padded = slack();
      list.style.paddingBottom = '';
      p.dataset.hwpFlowLine = JSON.stringify({ ...proof });
      return { intact, excluded: [preserved, noSource, edited, padded, slack()] };
    } finally {
      list.remove();
    }
  });
  expect(values.intact).toBeGreaterThan(0);
  expect(values.excluded).toEqual([0, 0, 0, 0, 0]);
});

test('normal heading metrics exclude underline clearance and reject a newly wrapped line', async ({ page }) => {
  await page.goto('/');
  const values = await page.evaluate(async () => {
    const { collectPrintedParagraphs } = await import('/src/hwp/print-paragraphs.ts');
    const sheet = document.createElement('div');
    sheet.style.cssText = 'position:absolute;left:0;top:0;width:480px';
    sheet.innerHTML =
      '<h2 data-word-line-rule="auto" data-word-line="normal" data-word-paragraph-bottom-border="true" style="margin:0;padding:0 0 4px;font:22px/normal Arial">Section heading<br>And its subtitle</h2>';
    document.body.append(sheet);
    try {
      const output: any[] = [];
      const pitch = Math.round(((sheet.firstElementChild!.getBoundingClientRect().height - 4) * 75) / 2);
      collectPrintedParagraphs(sheet, 0, output);
      sheet.style.width = '110px';
      collectPrintedParagraphs(sheet, 1, output);
      return { pitch, output };
    } finally {
      sheet.remove();
    }
  });
  expect(values.output).toHaveLength(1);
  expect(values.output[0]).toMatchObject({
    page: 0,
    normalLine: { borderGap: 300 },
    pitch: values.pitch,
    lines: ['Sectionheading', 'Anditssubtitle'],
  });
});

test('Word square pictures leave the whole paragraph on the intended side on both native saves', async ({ page }) => {
  const png = Buffer.from(
    'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO+aLRsAAAAASUVORK5CYII=',
    'base64',
  );
  for (const left of [true, false]) {
    const picture = new ImageRun({
      type: 'png',
      data: png,
      transformation: { width: 196, height: 144 },
      floating: {
        horizontalPosition: {
          relative: HorizontalPositionRelativeFrom.COLUMN,
          align: left ? HorizontalPositionAlign.LEFT : HorizontalPositionAlign.RIGHT,
        },
        verticalPosition: { relative: VerticalPositionRelativeFrom.PARAGRAPH, offset: 6 * 9525 },
        wrap: { type: TextWrappingType.SQUARE, side: left ? TextWrappingSide.RIGHT : TextWrappingSide.BOTH_SIDES },
        margins: { top: 0, left: 10 * 9525, right: 10 * 9525, bottom: 0 },
      },
    });
    const intro = new Paragraph({ text: 'An illustrated passage', spacing: { after: 0 } });
    const caption = new Paragraph({
      spacing: { before: 120, after: 0 },
      children: [
        picture,
        new TextRun(
          'This paragraph should stay alongside the image at its original width. ' +
            'Any additional lines in this passage should leave the horizontal gap between the letters and the illustration clear.',
        ),
      ],
    });
    const rows = await fromWord(page, [intro, caption]);
    expect(rows).toHaveLength(8);
    for (const { stage, delta, matched, lines, images } of rows) {
      expect([delta, matched, lines], stage).toEqual([0, 2, 2]);
      expect(images, stage).toHaveLength(1);
      expect(images[0].slice(0, 1), stage).toEqual(['square']);
      expect(images[0][1], stage).toBeLessThan(3);
      expect(images[0][2], stage).toBeLessThan(0.1);
    }
  }
});

test('an inline image can determine row height without changing the printed caption lines', async ({ page }) => {
  const png = Buffer.from(
    'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO+aLRsAAAAASUVORK5CYII=',
    'base64',
  );
  const makeCell = (child: ImageRun | TextRun, width: number) =>
    new TableCell({
      width: { size: width, type: WidthType.DXA },
      children: [new Paragraph({ spacing: { before: 120, after: 0 }, children: [child] })],
    });
  const row = new TableRow({
    children: [
      makeCell(new ImageRun({ type: 'png', data: png, transformation: { width: 220, height: 155 } }), 3720),
      makeCell(
        new TextRun(
          'The illustration fills the left side. Keep these lines within the adjacent cell, including its paragraph spacing and the last word of the caption.',
        ),
        4920,
      ),
    ],
  });
  const table = new Table({
    rows: [row],
    layout: TableLayoutType.FIXED,
    columnWidths: [3720, 4920],
    width: { size: 8640, type: WidthType.DXA },
  });
  const rows = await fromWord(page, [
    new Paragraph('A row with an illustration'),
    table,
    new Paragraph('After the table'),
  ]);
  expect(rows).toHaveLength(8);
  for (const { stage, delta, matched, lines, images, cellCount } of rows) {
    expect([delta, matched, lines, cellCount], stage).toEqual([0, 3, 3, 2]);
    expect(images, stage).toHaveLength(1);
    expect(images[0][2], stage).toBeLessThan(0.1);
  }
});
