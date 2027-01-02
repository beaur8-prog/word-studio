import { expect, test, type Page } from '@playwright/test';

async function cycles(page: Page, html: string, repeats = 2) {
  await page.goto('/');
  return page.evaluate(async ({ html, repeats }) => {
    const { parseDocumentHtml, editorExtensions } = await import('/src/extensions.ts');
    const { generateHTML } = await import('/node_modules/.vite/deps/@tiptap_react.js');
    const { exportDocx, importFile } = await import('/src/document-io.ts');
    const { exportEditableHwp, importEditableHwp } = await import('/src/hwp/editing.ts');
    const { HwpReaderSession } = await import('/src/hwp/reader.ts');
    const doc = { format:'word-studio', version:1, title:'왕복 검사', comments:[], updatedAt:new Date().toISOString(),
      page: {size:'A4', orientation:'portrait', margin:20, header:'', footer:'', pageNumbers:false}, content:parseDocumentHtml(html) };
    const word = async (input: any) => {
      const saved = await exportDocx(input);
      const opened = await importFile(new File([saved], 'test.docx'));
      return opened.html ? { ...opened.document, content: parseDocumentHtml(opened.html) } : opened.document;
    };
    const start = await word(doc);
    const reports = [];
    for (const format of ['hwpx', 'hwp']) {
      let source = start;
      for (let i = 0; i < repeats; i++) {
        const saved = await exportEditableHwp(source, format);
        const reader = new HwpReaderSession();
        try {
          const info = await reader.open(new File([saved.blob], 'test.' + format));
          const sheets = [];
          const tails: number[] = [];
          let tableGap: number | undefined;
          for (let p = 0; p < info.count; p++) {
            const { svg } = await reader.page(p, 'print');
            if (p === info.count - 1 && info.count > 1 && html.includes('<table')) {
              const { runs, tables } = await reader.layoutPage(p);
              const table = tables.at(-1);
              const next = runs.find(run => !run.cellPath && run.text && Number(run.y) > Number(table?.y));
              if (next && table) tableGap = Number(next.y) - Number(table.y) - Number(table.h);
              const cells = tables[0].cells as {row:number;y:number;h:number}[];
              const bottom = cells.find(c => c.row === 3)?.y;
              // Cell boxes alone can overstate usable space. Check actual
              // ink against the start of the next row on the last sheet.
              const lines = runs.filter(r => /WORD[0-9]/.test(String(r.text)));
              if (lines.length && bottom !== undefined) tails.push(bottom - Math.max(...lines.map(r => Number(r.y) + Number(r.h))));
            }
            const xml = new DOMParser().parseFromString(svg, 'image/svg+xml');
            sheets.push([...xml.querySelectorAll('text')].map(t => t.textContent).join('').replace(/\s+/g, ''));
          }
          const imported = importEditableHwp(await reader.editable(), 'copy.' + format);
          source = await word(imported);
          const root = document.createElement('div');
          root.innerHTML = generateHTML(source.content, editorExtensions);
          const table = root.querySelector('table');
          const header = table?.rows[0]?.cells[0];
          const paragraph = root.querySelector<HTMLElement>(':scope > p');
          const heading = root.querySelector<HTMLElement>(':scope > h2');
          reports.push({
            format, cycle:i + 1, sheets, tails, tableGap, pages:info.count, inputPages:saved.wordPages, text:root.textContent,
            images:[...root.querySelectorAll('img')].map(img => {
              const placement = JSON.parse(img.dataset.imageFloating || '{}');
              return [img.alt, placement.wrap?.type ?? 'inline', placement.wrap?.side || '', img.width, img.height];
            }),
            headerEmphasis: [...root.querySelectorAll('th strong')].map(em => em.textContent),
            links:[...root.querySelectorAll('a')].map(a => [a.getAttribute('href'), a.textContent]),
            heading:[heading?.dataset.wordParagraphStyle, heading?.style.lineHeight, heading?.style.marginBottom],
            indents:[paragraph?.style.marginLeft, paragraph?.style.textIndent, paragraph?.style.marginTop, paragraph?.style.marginBottom],
            tables:root.querySelectorAll('table').length, rows:table?.rows.length,
            tableMargins:[table?.style.marginLeft, table?.style.marginBottom],
            diagonals:[header?.dataset.cellTl2br, table?.rows[0].cells[1]?.dataset.cellTr2bl],
            padding:header?.style.padding, color:header?.style.borderTopColor, header:header?.tagName,
            tableTags: table ? [...table.rows].map(row => [...row.cells].map(cell => cell.tagName)) : [],
            rowBreaks: table ? [...table.rows].map(row => row.dataset.rowSplit) : [],
            split:table?.rows[1]?.dataset.rowSplit, secondHeader:root.querySelector('table table tr > *')?.tagName,
          });
        } finally { reader.close(); }
      }
    }
    return reports;
  }, { html, repeats });
}

test('DOCX styles, insets, mixed text links and cell geometry survive two cycles in both editable formats', async ({ page }) => {
  const records = await cycles(page, '<h2>제목</h2><p style="margin-left:36px;text-indent:-12px;margin-top:5px;margin-bottom:6px">' +
    '시작 <a href="https://test.example/a?b=c&amp;d=1"><strong>링크</strong>입니다</a> 중간 <a href="mailto:user@demo.example">메일</a> 끝</p>' +
    '<table style="margin-left:14px;margin-bottom:18px"><tr><th colwidth="240" data-cell-tl2br="6 ff0000" style="border:1pt solid #008000;padding:2px 6px 4px 5px"><p>분류</p></th>' +
    '<th colwidth="190" data-cell-tr2bl="6 0000ff"><p>구분</p></th></tr><tr data-row-split="allow"><td colwidth="240"><p>전</p>' +
    '<table><tr><th colwidth="96"><p>중첩 첫째</p></th><th colwidth="104"><p>중첩 둘째</p></th></tr><tr><td colspan="2" colwidth="96,104"><p>병합</p></td></tr></table>' +
    '<p>후</p></td><td colwidth="190"><p>셀 <a href="https://site.example/">주소</a> 뒤</p></td></tr></table><p>끝</p>');
  expect(records).toHaveLength(4);
  for (const r of records) {
    expect(r.indents).toEqual(['36px', '-12px', '5px', '6px']);
    expect(r.heading[0]).toBe('Heading2');
    expect(r.heading[2]).toBe('12px');
    expect(r.heading).toEqual(records[0].heading);
    expect(r.links).toEqual([['https://test.example/a?b=c&d=1', '링크입니다'], ['mailto:user@demo.example', '메일'], ['https://site.example/', '주소']]);
    expect(r.text).toContain('전중첩 첫째중첩 둘째병합후');
    expect(r.text).not.toContain('WORDSTUDIO-');
    expect(r).toMatchObject({pages:1, inputPages:1, tables:2, rows:2, tableMargins:['14px','18px'],
      diagonals:['6 ff0000','6 0000ff'], padding:'2px 6px 4px 5px', color:'rgb(0, 128, 0)', header:'TH', split:'allow', secondHeader:'TH'});
  }
});

test('one long grid remains one table with real repeating titles on all three pages', async ({ page }) => {
  const rows = Array.from({length:54}, (_,i) => '<tr data-row-split="allow" style="height:45px"><td colwidth="170"><p>ROW' +
    (i+1) + '</p></td><td colwidth="260"><p>본문 내용 ' + (i+1) + '</p></td></tr>').join('');
  const records = await cycles(page, '<p style="margin-left:22px;text-indent:13px">처음</p>' +
    '<table style="margin-left:12px;margin-bottom:12px"><tr><th colwidth="170"><p>열 이름</p></th><th colwidth="260"><p>상세 항목</p></th></tr>' +
    rows + '</table><p>마지막</p>');
  for (const r of records) {
    expect(r.indents.slice(0,2)).toEqual(['22px','13px']);
    expect(r).toMatchObject({pages:3,inputPages:3,tables:1,rows:55,header:'TH',split:'allow'});
    expect(r.tableGap).toBeCloseTo(11.5, 0);
    expect(r.tableMargins).toEqual(['12px','12px']);
    expect(r.text?.match(/열 이름/g)).toHaveLength(1);
    expect(r.sheets.every(s => s.includes('열이름'))).toBe(true);
    expect(r.sheets.join('').match(/ROW\d+/g)).toEqual(Array.from({length:54}, (_,i) => 'ROW'+(i+1)));
  }
});

for (const separateParagraphs of [true, false]) {
  test('two repeated labels above one tall cell split by ' + (separateParagraphs ? 'paragraph' : 'line'), async ({ page }) => {
    test.setTimeout(90_000);
    const words = Array.from({ length: separateParagraphs ? 113 : 215 }, (_, i) => 'WORD' + (1000 + i));
    const content = separateParagraphs
      ? words.map(word => '<p>' + word + ' split</p>').join('')
      : '<p>' + words.map(word => word + ' line').join(' ') + '</p>';
    const records = await cycles(page, '<p>start</p><table style="margin-left:12px;margin-bottom:12px">' +
      ['TOP', 'SECOND'].map(title => '<tr><th colwidth="170"><p>' + title + ' A</p></th>' +
        '<th colwidth="260"><p>' + title + ' B</p></th></tr>').join('') +
      '<tr data-row-split="allow"><td colwidth="170"><p>Long</p></td><td colwidth="260">' + content +
      '</td></tr><tr><td colwidth="170"><p>LAST1</p></td><td colwidth="260"><p>LAST2</p></td></tr></table><p>after</p>');
    for (const r of records) {
      expect(r.tables).toBe(1);
      expect(r.tableTags).toEqual([['TH','TH'],['TH','TH'],['TD','TD'],['TD','TD']]);
      expect(r.rowBreaks[2]).toBe('allow');
      expect(r.pages).toBeGreaterThan(2);
      expect(r.pages).toBe(r.inputPages);
      expect(r.sheets.every(s => s.includes('TOPATOPBSECONDASECONDB'))).toBe(true);
      expect(r.sheets.at(-1)).toContain('LAST1LAST2after');
      expect(r.tableGap).toBeCloseTo(11.5, 0);
      expect(r.tableMargins).toEqual(['12px','12px']);
      expect(r.tails).toHaveLength(1);
      expect(r.tails[0]).toBeGreaterThanOrEqual(7.7);
      expect(r.tails[0]).toBeLessThan(8.3);
      expect(r.sheets.join('').match(/WORD\d+/g)).toEqual(words);
      expect(r.text?.match(/SECOND/g)).toHaveLength(2);
      expect(r.text?.match(/WORD\d+/g)).toEqual(words);
      expect(r.sheets).toEqual(records[0].sheets);
    }
  });
}

test('link controls refuse mismatched ranges, credentials and active content', async ({page}) => {
  await page.goto('/');
  expect(await page.evaluate(async () => {
    const { hancomLinkTarget, hancomLinkStart } = await import('/src/hwp/hyperlinks.ts');
    return [hancomLinkTarget('https://good.example/', 'https://other.example/;1;0;0;'),
      hancomLinkTarget('www.good.example', 'https://www.good.example.evil/;1;0;0;'),
      hancomLinkTarget('www.good.example/path', 'https://www.good.example/path?p;1;0;0;'),
      hancomLinkTarget('https://www.good.example', 'http://www.good.example;1;0;0;'),
      hancomLinkTarget('www.good.example/path', 'https://www.good.example/path;1;0;0;') !== 'https://www.good.example/path',
      hancomLinkTarget('label', 'javascript:alert(1);1;0;0;'), hancomLinkStart('https://user:pass@example.com', 1),
      hancomLinkStart('file:///a', 2), hancomLinkStart('https://example.com\nbad', 3)].some(Boolean);
  })).toBe(false);
});

test('inline, square and top-bottom pictures preserve flow, side and alt after two native saves', async ({ page }) => {
  const picture = (alt: string, type?: number) => {
    const pos = { horizontalPosition: { relative:'column', offset:866775 }, verticalPosition: { relative:'paragraph', offset:114300 },
      allowOverlap:false, wrap:{type, side:'right'}, margins:{left:76200,right:76200,top:0,bottom:0} };
    return '<img data-inline-image="true" src="data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR4nGP4z8DwHwAFAAH/iZk9HQAAAABJRU5ErkJggg==" alt="' + alt +
      '" width="67" height="41"' + (type ? ' data-image-floating="' + JSON.stringify(pos).replaceAll('"', '&quot;') + '"' : '') + '>';
  };
  const reports = await cycles(page,'<p>before' + picture('inline') + 'after</p><p>left' + picture('right',1) +
    'text flow here</p><p>추가 본문</p><div data-page-break="true"></div><p>above' + picture('above',3) + 'below</p><p>마지막</p>');
  for (const r of reports) {
    expect(r.pages).toBe(2);
    expect(r.images.map(i => i.slice(0,2))).toEqual([['inline','inline'],['right',1],['above',3]]);
    expect(r.images[1][2]).toBe('right');
    expect(r.images.map(i => i.slice(3))).toEqual([[67,41],[67,41],[67,41]]);
  }
});

test('an inserted block picture can change its Word wrapping without duplicating the asset', async ({ page }) => {
  await page.goto('/');
  const area = page.getByLabel('문서 편집 영역', { exact: true });
  await area.fill('앞의 문단');
  await page.keyboard.press('End');
  await page.locator('[data-ribbon-tab="삽입"]').click();
  const pixels = await page.evaluate(() => {
    const canvas = document.createElement('canvas');
    canvas.width = canvas.height = 80;
    canvas.getContext('2d')!.fillRect(4, 4, 72, 72);
    return canvas.toDataURL().split(',')[1];
  });
  await page.locator('input[accept^="image/png"]').setInputFiles({
    name:'테스트.png', mimeType:'image/png', buffer:Buffer.from(pixels, 'base64'),
  });
  const picture = area.locator('img[alt="테스트.png"]');
  await expect(picture).toHaveCount(1);
  await picture.click();
  const set = async (label:string) => {
    await page.getByRole('button', {name:'텍스트 배치', exact:true}).click();
    await page.getByText(label,{exact:true}).click();
    await expect(picture).toHaveCount(1);
    await expect(picture).toHaveAttribute('data-inline-image','true');
    return JSON.parse(await picture.getAttribute('data-image-floating') || '{}').wrap;
  };
  expect(await set('어울림 (오른쪽만)')).toMatchObject({type:1,side:'right'});
  expect(await set('자리 차지 (위아래)')).toMatchObject({type:3});
  expect(await set('글자처럼 취급')).toBeUndefined();
  await expect(area).toContainText('앞의 문단');
});

test('a repeated row keeps mixed normal and bold text separate from a new header cell default', async ({ page }) => {
  const records = await cycles(page,
    '<table><tr><th colwidth="190"><p data-word-line-rule="exact" style="line-height:15pt">일반 <strong>굵은 제목</strong> 일반</p></th>' +
    '<th colwidth="200"><p data-word-auto-space-de="false">두번째</p></th><th colwidth="170"><p>새 제목</p></th></tr>' +
    '<tr><td colwidth="190"><p>본문</p></td><td colwidth="200"><p>본문</p></td><td colwidth="170"><p>본문</p></td></tr></table>');
  for (const record of records) {
    expect(record).toMatchObject({ header: 'TH', headerEmphasis: ['굵은 제목', '새 제목'] });
    expect(record.text).toContain('일반 굵은 제목 일반두번째새 제목');
  }
});
