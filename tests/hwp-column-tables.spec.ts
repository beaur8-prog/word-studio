import { test, expect } from '@playwright/test';

test('a label in a column needs a matching table, text origin, line width and grid', async ({ page }) => {
  await page.goto('/');
  const result = await page.evaluate(async () => {
    const { hwpColumnLabel } = await import('/src/hwp/table-position.ts');
    return ['source', 'inline', 'indented', 'moved', 'wider', 'crossing', 'edited', 'taller', 'overlap', 'unstored'].map(mode => {
      const table = { textWrap: 'Square', vertRelTo: 'Para', horzRelTo: 'Para', vertAlign: 'Top', horzAlign: 'Left',
        treatAsChar: mode === 'inline', allowOverlap: mode === 'overlap', restrictInPage: true,
        tableWidth: 24 * 75, tableHeight: 190 * 75, vertOffset: 5 * 75, horzOffset: 0,
        outerLeft: 0, outerRight: 12 * 75, outerTop: 0, outerBottom: 0 };
      const host = { page: 2, y: 405, left: 12, right: 12, indent: mode === 'indented' ? 12 : 14 };
      const position = { page: 2, x: 546, y: mode === 'moved' ? 414 : 410, w: 24, h: 190 };
      const doc = {
        getPageInfo: () => JSON.stringify({ columns: [{ x: 60, width: 420 }, { x: 520, width: 420 }], footerArea: { y: 1080 } }),
        getParagraphLineMetrics: () => JSON.stringify({ stored: mode !== 'unstored', controlCount: 1,
          lines: Array.from({ length: 8 }, (_, i) => ({ textStart: 24 * i, verticalPosition: 24 * i, height: 16,
            width: mode === 'wider' && i === 4 ? 362 : 360 })) }),
        getTableCellBboxes: () => JSON.stringify([
          { pageIndex: 2, rowSpan: 1, x: 546, y: 410, w: 24, h: 90 },
          { pageIndex: mode === 'crossing' ? 3 : 2, rowSpan: 1, x: mode === 'edited' ? 550 : 546,
            y: 500, w: 24, h: mode === 'taller' ? 105 : 100 },
        ]),
      };
      return hwpColumnLabel(doc as any, 0, 2, 0, table, position, host) ?? null;
    });
  });
  expect(result[0]).toEqual({ anchor: { horizontal: 'column', reference: 'paragraph', x: 26, y: 5,
    right: 0, bottom: 0, wrap: 'right' }, rows: [90, 100] });
  expect(result.slice(1)).toEqual(Array(9).fill(null));
});

test('a centred bottom table must be alone within the original footer on a multi-column sheet', async ({ page }) => {
  await page.goto('/');
  const result = await page.evaluate(async () => {
    const { hwpBottomColumnTableAnchor } = await import('/src/hwp/table-position.ts');
    return ['footer', 'body', 'otherText', 'otherTable', 'shift', 'oneColumn', 'caption', 'margin'].map(mode => {
      const table = { textWrap: 'TopAndBottom', vertRelTo: 'Paper', horzRelTo: 'Paper', vertAlign: 'Bottom',
        horzAlign: 'Center', horzOffset: 0, restrictInPage: true, pageBreak: 0, hasCaption: mode === 'caption',
        tableWidth: 64 * 75, tableHeight: 22 * 75, outerLeft: 75, outerRight: 75, vertOffset: 79 * 75, outerBottom: 75 };
      const position = { page: 1, x: mode === 'shift' ? 470 : 468, y: 1098, w: 64, h: 22 };
      const doc = {
        getPageInfo: () => JSON.stringify({ columns: mode === 'oneColumn' ? [{}] : [{}, {}],
          footerArea: { y: mode === 'body' ? 1101 : 1080 }, width: 1000, height: 1200,
          bodyLeft: 60, bodyRight: 940, marginBottom: mode === 'margin' ? 84 : 70 }),
        getTableCellBboxes: () => JSON.stringify([{ ...position, cellIdx: 0, pageIndex: 1, rowSpan: 1, colSpan: 1 }]),
        getPageControlLayout: () => JSON.stringify({ controls: mode === 'otherTable' ? [position] : [] }),
        getPageTextLayout: () => JSON.stringify({ runs: [{ ...position, secIdx: 0, parentParaIdx: mode === 'otherText' ? 9 : 8,
          cellIdx: 0, controlIdx: 0, text: '12' }] }),
      };
      return hwpBottomColumnTableAnchor(doc as any, table, 0, 8, 0, position) ?? null;
    });
  });
  expect(result).toEqual([{ x: 468, y: 80, bottom: 0, overlay: 'paper-bottom', avoidText: true }, ...Array(7).fill(null)]);
});

test('column wrapping follows DOCX text anchors through two saves and yields to Word edits', async ({ page }) => {
  await page.goto('/');
  const result = await page.evaluate(async () => {
    const { exportDocx, importFile } = await import('/src/document-io.ts');
    const { parseDocumentHtml } = await import('/src/extensions.ts');
    const { defaultPage } = await import('/src/types.ts');
    const { default: JSZip } = await import('/node_modules/.vite/deps/jszip.js');
    const { tableAnchor, layoutTableAnchors } = await import('/src/table-anchor.ts');
    const data = { x: 26, y: 5, right: 0, bottom: 0, reference: 'paragraph', horizontal: 'column', wrap: 'right' };
    const html = `<div data-column-count="2" data-column-space="24" data-column-balance="false">
      <table data-table-anchor='${JSON.stringify(data)}' style="margin-bottom:0"><colgroup><col style="width:24px"></colgroup>
      <tr style="height:90px"><td colwidth="24" style="padding:0"><p>A</p></td></tr></table>
      <p style="line-height:24px;margin:0">Body beside the table. ${'More text '.repeat(30)}</p></div>`;
    const root = document.createElement('div');
    root.className = 'print-page tiptap';
    root.style.cssText = 'width:720px;height:900px;position:fixed;top:0;visibility:hidden';
    root.innerHTML = html;
    const group = root.firstElementChild as HTMLElement, table = group.querySelector('table')!;
    group.style.cssText = 'column-count:2;column-gap:24px;column-fill:auto;height:780px';
    table.style.width = '24px';
    document.body.append(root);
    const line = document.createRange();
    line.selectNodeContents(group.lastElementChild!);
    const wraps = (width: number) => {
      table.style.width = width + 'px';
      layoutTableAnchors(root);
      const label = table.getBoundingClientRect(), start = line.getClientRects()[0];
      return [table.classList.contains('table-wrap-frame'), start.left >= label.right - .5 && start.top < label.bottom];
    };
    const live = [wraps(24), wraps(240), wraps(24)];
    root.remove();
    const loaded = await importFile(new File([html], 'column.html'));
    const doc = { ...loaded.document, page: { ...defaultPage, columns: { count: 2, space: 24, balance: false } },
      content: parseDocumentHtml(html) };
    const round = async (blob: Blob) => {
      const saved = await importFile(new File([blob], 'columns.docx'));
      const container = document.createElement('div');
      container.innerHTML = saved.html!;
      return { doc: { ...saved.document, content: parseDocumentHtml(saved.html!) },
        value: tableAnchor(container.querySelector('table')?.dataset.tableAnchor) ?? null };
    };
    const blob = await exportDocx(doc);
    const first = await round(blob), second = await round(await exportDocx(first.doc));
    const zip = await JSZip.loadAsync(await blob.arrayBuffer());
    const xml = new DOMParser().parseFromString(await zip.file('word/document.xml')!.async('string'), 'application/xml');
    const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
    const floating = xml.getElementsByTagNameNS(W, 'tblpPr')[0];
    const geometry = ['horzAnchor','vertAnchor','tblpX','tblpY'].map(k => floating.getAttributeNS(W, k));
    const edited = [];
    for (const [name, value] of [['tblpY','165'], ['horzAnchor','margin'], ['tblpX','410'], ['rightFromText','35']]) {
      const old = floating.getAttributeNS(W, name)!;
      floating.setAttributeNS(W, 'w:' + name, value);
      zip.file('word/document.xml', new XMLSerializer().serializeToString(xml));
      edited.push((await round(await zip.generateAsync({ type: 'blob' }))).value);
      floating.setAttributeNS(W, 'w:' + name, old);
    }
    return { live, geometry, first: first.value, second: second.value, edited };
  });
  expect(result.live).toEqual([[true, true], [false, false], [true, true]]);
  expect(result.geometry).toEqual(['text', 'text', '390', '75']);
  expect(result.first).toEqual({ x: 26, y: 5, right: 0, bottom: 0, reference: 'paragraph', horizontal: 'column', wrap: 'right' });
  expect(result.second).toEqual(result.first);
  expect(result.edited).toEqual(Array(4).fill(null));
});

test('a column-relative label needs the entire live text beside the unchanged grid after a native save', async ({page})=>{
  await page.goto('/');
  const records=await page.evaluate(async()=>{
    const {hwpColumnLabel}=await import('/src/hwp/table-position.ts');
    return ['hwpx','hwp','clipped','extra','control','truncated','misplaced','inline'].map(mode=>{
      const table={textWrap:'Square',vertRelTo:'Para',horzRelTo:'Column',vertAlign:'Top',horzAlign:'Left',
        treatAsChar:mode==='inline',restrictInPage:mode==='hwp',allowOverlap:false,tableWidth:24*75,
        tableHeight:80*75,vertOffset:5*75,horzOffset:3*75,outerLeft:0,outerRight:6*75,outerTop:0,outerBottom:0};
      const position={page:0,x:523,y:130,w:24,h:80};
      const host={page:0,y:125,left:12,right:12,indent:15};
      const lines=['Alpha','Beta','Gamma','Delta'].map((text,i)=>({
        secIdx:1,paraIdx:3,text,x:i===1&&mode==='clipped'?540:553,y:125+i*23,h:20
      }));
      const doc={
        getSourceFormat:()=>mode==='hwp'?'hwp':'hwpx',
        getPageInfo:()=>JSON.stringify({columns:[{x:60,width:420},{x:520,width:420}],footerArea:{y:mode==='truncated'?199:1030}}),
        getParagraphLineMetrics:()=>JSON.stringify({stored:false,controlCount:mode==='control'?2:1,lines:[]}),
        getPageTextLayout:()=>JSON.stringify({runs:lines}),
        getTextRange:()=>mode==='extra'?'Alpha Beta Gamma Delta Continued':'Alpha Beta Gamma Delta',
        getTableCellBboxes:()=>JSON.stringify([{pageIndex:0,rowSpan:1,x:523,y:130,w:24,h:mode==='misplaced'?94:80}])
      };
      return hwpColumnLabel(doc as any,1,3,0,table,position,host)??null;
    });
  });
  expect(records.slice(0,2)).toEqual(Array(2).fill({anchor:{x:3,y:5,right:6,bottom:0,horizontal:'column',
    reference:'paragraph',wrap:'right'},rows:[80]}));
  expect(records.slice(2)).toEqual(Array(6).fill(null));
});
