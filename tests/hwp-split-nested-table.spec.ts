import { expect, test } from '@playwright/test';
import JSZip from 'jszip';

test('a source inline table keeps the split minimum only while its complete editable grid matches', async ({ page }) => {
  await page.goto('/');
  const editor = page.getByRole('textbox', { name: '문서 편집 영역', exact: true });
  const result = await editor.evaluate(async root => {
    const { sourceSplitRowMinimum } = await import('/src/hwp/source-table-continuation.ts');
    const { matchingHwpSplitRow, parseHwpSplitRowMinimum } = await import('/src/hwp-split-row-minimum.ts');
    const { exportDocx, importFile } = await import('/src/document-io.ts');
    const { parseDocumentHtml } = await import('/src/extensions.ts');

    const owners = [0, 1].map(col => ({ index: col, row: 1, col, rowSpan: 1, colSpan: 1 }));
    const boxes = [0, 1].flatMap(pageIndex => owners.map(c => ({ cellIdx:c.index, row:1, pageIndex,
      y:pageIndex ? 25 : 220, w:160, h:pageIndex ? 84 : 36 })));
    const geometry = [
      { row:0,col:0,colSpan:1,rowSpan:1,width:3000,height:1500 },
      { row:0,col:1,colSpan:2,rowSpan:1,width:4500,height:1500 },
    ];
    const inner = [['Alpha'],['Beta','Gamma','Delta']];
    const host = [['Outer left'],['Outer right','']];
    const fixture = (inline = true, hostText = '', innerControl = false) => ({
      getCellParagraphCount: (_s,_p,_ctrl,c) => host[c].length,
      getCellParagraphCountByPath: (_s,_p,json) => inner[JSON.parse(json)[1].cellIndex].length,
      getTextInCellByPath: (_s,_p,json) => {
        const [outer,nested] = JSON.parse(json);
        return nested ? inner[nested.cellIndex][nested.cellParaIndex] : host[outer.cellIndex][outer.cellParaIndex] || hostText;
      },
      getParagraphLineMetrics: (_s,_p,json) => {
        const [outer,nested] = JSON.parse(json);
        const isHost = !nested && outer.cellIndex === 1 && outer.cellParaIndex === 1;
        return JSON.stringify(isHost ? { stored:true,controlCount:1,tables:[{ index:0,inline,outerBottom:4 }],
          lines:[{spacing:6}] } : { controlCount:nested && innerControl ? 1 : 0 });
      },
      getTableDimensionsByPath: () => JSON.stringify({ rowCount:1, colCount:3, cellCount:2 }),
      getCellInfoByPath: (_s,_p,json) => JSON.stringify(geometry[JSON.parse(json)[1].cellIndex]),
      getCellPropertiesByPath: (_s,_p,_path,c) => JSON.stringify(geometry[c]),
    });
    const prove = (reader) => sourceSplitRowMinimum(reader,0,1,0,owners,boxes,120);
    const proof = prove(fixture());
    if (!proof.nested) throw Error('Missing native proof for the inline control-only paragraph');
    const legacy = { ...proof };
    delete legacy.nested;
    const multirow=prove({...fixture(),getTableDimensionsByPath:()=>JSON.stringify({rowCount:2,colCount:3,cellCount:4})});
    const failures = [prove(fixture(false)), prove(fixture(true,' ')), prove(fixture(true,'',true))]
      .map(p=>Boolean(p?.nested));

    const nested = '<table style="width:100px;margin-bottom:10px"><tbody>'+
      '<tr style="height:20px"><td colwidth="40"><p>Alpha</p></td>'+
      '<td colspan="2" colwidth="30,30"><p>Beta</p><p>Gamma</p><p>Delta</p></td></tr></tbody></table>';
    const html = '<table style="width:320px"><tbody><tr><th colwidth="160"><p>A</p></th><th colwidth="160"><p>B</p></th></tr>'+
      "<tr data-row-split='allow' style='height:120px' data-hwp-split-row-minimum='"+JSON.stringify(proof)+"'>"+
      '<td colwidth="160"><p>Outer left</p></td><td colwidth="160"><p>Outer right</p>'+nested+'</td></tr></tbody></table>';
    const view = (root as HTMLElement & { editor: import('@tiptap/core').Editor }).editor;
    view.chain().setMeta('addToHistory',false).setContent(parseDocumentHtml(html)).run();
    const matches = content => !!matchingHwpSplitRow(content.content[0].content[1],[2400,2400],120);
    const original = view.getJSON();
    const edits = [
      (t,outer) => { t.content[0].content[0].content[0].content[0].text+='!'; },
      t => { t.content[0].content[0].attrs.colwidth=[41]; },
      t => { t.content[0].attrs.rowHeight+=2; },
      t => { t.content[0].attrs.wordRowRule='exact'; },
      t => { t.content[0].content[1].attrs.colspan=1; },
      t => { t.content[0].content[1].attrs.rowspan=2; },
      t => { t.content.pop(); },
      t => { t.content[0].content.reverse(); },
      t => { t.attrs.tableSpacing='11px'; },
      (t,outer) => { outer.content[1].content.reverse(); },
      (t,outer) => { outer.content[1].content.pop(); },
      (t,outer) => { outer.content[0].content[0].content[0].text+='!'; },
      (t,outer) => { outer.attrs.hwpSplitRowMinimum=JSON.stringify(legacy); },
    ];
    const edited = edits.map(change=>{
      const content=structuredClone(original), row=content.content[0].content[1];
      change(row.content[1].content[1],row);
      return matches(content);
    });
    let position = -1;
    view.state.doc.descendants((n, at) => { if(n.isText && n.text==='Alpha') position=at+2; });
    if (position<0) throw Error('Editable nested cell missing');
    view.commands.setTextSelection(position);
    view.commands.insertContent('!');
    const editMatch=matches(view.getJSON());
    view.commands.undo();
    const undoMatch=matches(view.getJSON());
    view.commands.redo();
    const redoMatch=matches(view.getJSON());
    const wrap = { format:'word-studio',version:1,id:'nested-table',title:'Nested table',updatedAt:'2026-01-01T00:00:00.000Z',
      page:{ size:'A4',orientation:'portrait',margin:12,header:'',footer:'',pageNumbers:false },comments:[] };
    const first=await exportDocx({ ...wrap,content:original });
    const reopened = parseDocumentHtml((await importFile(new File([first],'nested.docx'))).html);
    const second=await exportDocx({ ...wrap,content:reopened });
    return { active:matches(original), again:matches(reopened), edited, editMatch, undoMatch, redoMatch,failures,multirow:!!multirow,
      invalidMetadata:!!parseHwpSplitRowMinimum(JSON.stringify({...proof,nested:{...proof.nested,cell:4}})),
      first:[...new Uint8Array(await first.arrayBuffer())],second:[...new Uint8Array(await second.arrayBuffer())] };
  });
  expect(result.active).toBe(true);
  expect(result.again).toBe(true);
  expect(result.edited).not.toContain(true);
  expect(result.failures).toEqual([false,false,false]);
  expect(result.multirow).toBe(false);
  expect(result.invalidMetadata).toBe(false);
  expect([result.editMatch,result.undoMatch,result.redoMatch]).toEqual([false,true,false]);
  for (const bytes of [result.first,result.second]) {
    const zip = await JSZip.loadAsync(new Uint8Array(bytes));
    const xml = await zip.file('word/document.xml')!.async('string');
    expect(xml.match(/wsr:splitMinimum=/g)).toHaveLength(1);
  }
  const zip = await JSZip.loadAsync(new Uint8Array(result.first));
  const xml = await zip.file('word/document.xml')!.async('string');
  // Recreate a file from the earlier exporter with a valid two-row grid
  // fingerprint. Its unchanged projected height can be reversed. An outside
  // height edit must take precedence even if the old extension is still there.
  const migrations=await editor.evaluate(async (_node, xml) => {
    const { hwpWrapFingerprint }=await import('/src/hwp-text-advances.ts');
    const tree=new DOMParser().parseFromString(xml,'application/xml');
    const w=tree.documentElement.lookupNamespaceURI('w')!;
    const rows=tree.getElementsByTagNameNS(w,'tr');
    const outer=rows[1], nested=outer.getElementsByTagNameNS(w,'tbl')[0];
    const child=nested.getElementsByTagNameNS(w,'tr')[0];
    nested.appendChild(child.cloneNode(true));
    const attr=Array.from(outer.attributes).find(a=>a.localName==='splitMinimum')!;
    const stored=JSON.parse(attr.value);
    const inner=[[1,1,[40],['Alpha']],[1,2,[30,30],['Beta','Gamma','Delta']]];
    stored.proof.nested.hash=hwpWrapFingerprint(JSON.stringify([inner,inner]));
    stored.proof.nested.heights=[20,20];
    attr.value=JSON.stringify(stored);
    const serializer=new XMLSerializer();
    const unchanged=serializer.serializeToString(tree);
    outer.getElementsByTagNameNS(w,'trHeight')[0].setAttributeNS(w,'w:val','2160');
    return [unchanged,serializer.serializeToString(tree)];
  },xml);
  const migratedHeights=[];
  for (const legacyXml of migrations) {
    zip.file('word/document.xml',legacyXml);
    const imported=await editor.evaluate(async (_node,bytes) => {
      const { exportDocx, importFile }=await import('/src/document-io.ts');
      const { parseDocumentHtml }=await import('/src/extensions.ts');
      const opened=await importFile(new File([new Uint8Array(bytes)],'old-multirow.docx'));
      const content=parseDocumentHtml(opened.html), row=content.content[0].content[1];
      const blob=await exportDocx({...opened.document,content});
      return { bytes:[...new Uint8Array(await blob.arrayBuffer())], attrs:row.attrs,
        innerRows:row.content[1].content[1].content.length };
    },[...await zip.generateAsync({type:'uint8array'})]);
    expect(imported.innerRows).toBe(2);
    expect(imported.attrs.hwpSplitRowMinimum).toBeNull();
    const again=await JSZip.loadAsync(new Uint8Array(imported.bytes));
    const migrated=await again.file('word/document.xml')!.async('string');
    expect(migrated).not.toContain('wsr:splitMinimum=');
    const standard=await editor.evaluate((_node,xml) => {
      const tree=new DOMParser().parseFromString(xml,'application/xml');
      const w=tree.documentElement.lookupNamespaceURI('w')!;
      return Number(tree.getElementsByTagNameNS(w,'tr')[1].getElementsByTagNameNS(w,'trHeight')[0].getAttributeNS(w,'val'));
    },migrated);
    migratedHeights.push([imported.attrs.rowHeight,standard]);
  }
  expect(migratedHeights[0][0]).toBeCloseTo(120);
  expect(migratedHeights[0][1]).toBeGreaterThan(1000);
  expect(migratedHeights[1][0]).toBeGreaterThan(140);
  expect(migratedHeights[1][1]).toBe(2160);
  expect(xml).toContain('Alpha');
  zip.file('word/document.xml',xml.replace('Alpha','Externally edited'));
  const external=await editor.evaluate(async(_,bytes)=>{
    const { exportDocx, importFile }=await import('/src/document-io.ts');
    const { parseDocumentHtml }=await import('/src/extensions.ts');
    const reloaded=await importFile(new File([new Uint8Array(bytes)],'external.docx'));
    const blob=await exportDocx({...reloaded.document,content:parseDocumentHtml(reloaded.html)});
    return [...new Uint8Array(await blob.arrayBuffer())];
  },[...await zip.generateAsync({type:'uint8array'})]);
  const resaved=await JSZip.loadAsync(new Uint8Array(external));
  const afterExternal=await resaved.file('word/document.xml')!.async('string');
  expect(afterExternal).toContain('Externally edited');
  expect(afterExternal).not.toContain('wsr:splitMinimum=');
});
