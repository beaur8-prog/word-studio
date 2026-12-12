import { expect, test } from '@playwright/test';

test('a measured column end uses its glyph height only while the one-line story and break are intact', async ({ page }) => {
  await page.goto('/');
  const result = await page.getByRole('textbox', { name: '문서 편집 영역', exact: true }).evaluate(async element => {
    const { encodeHwpBodyLine } = await import('/src/hwp-body-line.ts');
    const { hwpWrapFingerprint, normalizeHwpWrapText } = await import('/src/hwp-text-advances.ts');
    const { parseDocumentHtml } = await import('/src/extensions.ts');
    const { exportDocx, importFile } = await import('/src/document-io.ts');
    const { default: JSZip } = await import('/node_modules/.vite/deps/jszip.js');
    const before = 'Preceding line ', head = 'A\u00a0', tail = 'Complete final choice';
    const fingerprint = hwpWrapFingerprint(head + tail);
    const columnFit = { baseline: 13, remainder: 18, width: 280, fingerprint, preceding: hwpWrapFingerprint(before), hang: true };
    const line = { percent: 150, font: 16, base: 24, maxFont: 16, align: 'column-end', columnFit };
    const runs = [{ font: 'Arial', length: head.length, width: 20, spacing: 0, size: 24 },
      { font: 'Georgia', length: tail.length, width: 180, spacing: 0, size: 24 }];
    const wrap = { fingerprint, ends: [normalizeHwpWrapText(head + tail).length],
      authoredColumnRuns: { width: 280, indent: -8, scale: 95, runs } };
    const source = { type:'doc', content:[{ type:'columnGroup', attrs:{count:2,space:20,balance:false}, content:[
      {type:'paragraph',content:[{type:'text',text:before}]},
      {type:'paragraph', attrs:{hwpBodyLine:encodeHwpBodyLine(line), hwpSourceWrap:JSON.stringify(wrap), indent:18,
        firstLineIndent:'-8px', textAlign:'justify', paragraphSize:'12pt', lineSpacing:'24px', spaceBefore:'0px',spaceAfter:'0px'},
        content:runs.map((run, i) => ({type:'text',text:i ? tail : head,marks:[{type:'textStyle',attrs:{
          fontFamily:run.font,fontSize:'12pt',characterScale:95,letterSpacing:'0pt' }}]}))},
      {type:'columnBreak'}, {type:'paragraph',content:[{type:'text',text:'Following paragraph'}]},
    ]}] };
    const settings = { size:'Custom', width:160.75, height:240, margin:1, orientation:'portrait',
      header:'',footer:'',pageNumbers:false,columns:{count:2,space:20} };
    const editor = (element as HTMLElement & { editor:import('@tiptap/core').Editor }).editor;
    editor.chain().setMeta('addToHistory',false).setContent(source).run();
    function readXml(xml) {
      const document = new DOMParser().parseFromString(xml,'application/xml');
      const p = [...document.getElementsByTagName('w:p')].find(p => p.textContent?.includes(tail))!;
      return { document, p, spacing:p.getElementsByTagName('w:spacing')[0] };
    }
    async function save(content = editor.getJSON(), page = settings) {
      const blob = await exportDocx({format:'word-studio',version:1,id:'fixture',title:'Column end',content,page,
        comments:[],updatedAt:new Date().toISOString()});
      const zip = await JSZip.loadAsync(await blob.arrayBuffer());
      const xml = await zip.file('word/document.xml').async('string');
      const { p,spacing } = readXml(xml);
      return { blob,zip,xml, line:Number(spacing.getAttribute('w:line')), after:Number(spacing.getAttribute('w:after')),
        before:Number(spacing.getAttribute('w:before')), projected:JSON.parse(p.getAttribute('wsb:bodyLine') ?? '{}').columnRunEnd === true };
    }
    async function reopen(blob) {
      const opened = await importFile(new File([blob],'column-run.docx'));
      return parseDocumentHtml(opened.html);
    }
    const first = await save(), second = await save(await reopen(first.blob));
    let position = 0;
    editor.state.doc.descendants((n,pos) => { if (n.type.name === 'paragraph' && n.textContent === head + tail) position = pos + 1; });
    editor.commands.setTextSelection(position); editor.commands.insertContent('Edited ');
    const edited = await save(); editor.commands.undo();
    const undone = await save(); editor.commands.redo();
    const redone = await save(); editor.commands.undo();
    const mutations = [
      paragraphs => { paragraphs.splice(2,1); },
      paragraphs => { paragraphs[0].content[0].text += 'elsewhere'; },
      paragraphs => { paragraphs[1].attrs.firstLineIndent = '-12px'; },
      paragraphs => { paragraphs[1].content[1].marks[0].attrs.fontFamily = 'Courier New'; },
      paragraphs => { paragraphs[1].attrs.hwpSourceWrap = null; },
    ];
    const controls = [];
    for (const mutate of mutations) {
      const content = editor.getJSON(); mutate(content.content[0].content); controls.push(await save(content));
    }
    // A font on another platform may wrap an intact, shorter-in-source line.
    const wrapped = editor.getJSON(), target = wrapped.content[0].content[1];
    const longer = tail.repeat(12), extended = head + longer, longerHash = hwpWrapFingerprint(extended);
    target.content[1].text = longer;
    target.attrs.hwpSourceWrap = JSON.stringify({...wrap, fingerprint:longerHash, ends:[normalizeHwpWrapText(extended).length],
      authoredColumnRuns:{...wrap.authoredColumnRuns,runs:[runs[0],{...runs[1],length:longer.length}]}});
    target.attrs.hwpBodyLine = encodeHwpBodyLine({...line,columnFit:{...columnFit,fingerprint:longerHash}});
    controls.push(await save(wrapped), await save(editor.getJSON(), {...settings,width:150}));
    const external = [];
    for (const [prop,value] of [['line','255'],['before','15'],['after','20']]) {
      const {document,spacing} = readXml(first.xml);
      spacing.setAttributeNS('http://schemas.openxmlformats.org/wordprocessingml/2006/main','w:'+prop,value);
      first.zip.file('word/document.xml',new XMLSerializer().serializeToString(document));
      const saved = await save(await reopen(await first.zip.generateAsync({type:'blob'})));
      external.push([saved.line,saved.before,saved.after,saved.projected]);
    }
    return { unchanged:[first,second,edited,undone,redone].map(s => [s.line,s.projected]),
      controls:controls.map(s => [s.line,s.projected]),external };
  });
  expect(result.unchanged).toEqual([[240,true],[240,true],[360,false],[240,true],[360,false]]);
  expect(result.controls).toEqual(Array.from({length:7}, () => [360,false]));
  expect(result.external).toEqual([[255,0,0,false],[240,15,0,false],[240,0,20,false]]);
});
