import { expect, test } from '@playwright/test';

test('editable two-line column paragraphs restore their original spacing after DOCX round trips', async ({ page }) => {
  await page.goto('/');
  const result = await page.getByRole('textbox', {name:'문서 편집 영역',exact:true}).evaluate(async element => {
    const { exportDocx, importFile } = await import('/src/document-io.ts');
    const { importEditableHwp } = await import('/src/hwp/editing.ts');
    const { encodeHwpBodyLine } = await import('/src/hwp-body-line.ts');
    const { hwpWrapFingerprint, normalizeHwpWrapText } = await import('/src/hwp-text-advances.ts');
    const { parseDocumentHtml } = await import('/src/extensions.ts');
    const { default: JSZip } = await import('/node_modules/.vite/deps/jszip.js');
    const head = 'A. ', tail = 'An editable paragraph has two visible lines in this column.';
    const text = head + tail, fingerprint = hwpWrapFingerprint(text);
    const pair = {width:290, hanging:8, endFont:14, endPitch:21, afterTwips:90, fingerprint};
    const policy = encodeHwpBodyLine({percent:150,font:18,base:27,questionPair:pair});
    const wrap = {fingerprint, ends:[31,normalizeHwpWrapText(text).length], columnWidth:290, columnPitches:[27,21]};
    const html = `<p style="font:18px Arial;line-height:27px;--hwp-body-line:${policy};margin:0 0 6px 8px;text-indent:-8px;text-align:justify" data-hwp-source-wrap='${JSON.stringify(wrap)}'><span style="font-family:Arial;font-size:18px">${head}</span><span style="font-family:Arial;font-size:14px">${tail}</span></p>`;
    const setup = { size:'Custom', width:160.75, height:240, margin:1, orientation:'portrait',
      header:'', footer:'', pageNumbers:false, columns:{count:2, space:20} };
    const native = importEditableHwp({html:'<div data-column-count="2" data-column-space="20" data-column-balance="false">'+html+'</div>', page:setup, warnings:[]},'fixture.hwp');
    const editor = (element as HTMLElement & {editor:import('@tiptap/core').Editor}).editor;
    editor.chain().setMeta('addToHistory',false).setContent(native.content).run();
    function target(node) {
      if (node.type==='paragraph' && node.content?.some(r => r.text?.includes(tail.slice(-16)))) return node;
      return node.content?.map(target).find(Boolean);
    }
    async function save(content = editor.getJSON(), settings = setup) {
      const blob = await exportDocx({...native, page:settings, content});
      const zip = await JSZip.loadAsync(await blob.arrayBuffer());
      const xml = await zip.file('word/document.xml').async('string');
      const doc = new DOMParser().parseFromString(xml,'application/xml');
      const p = [...doc.getElementsByTagName('w:p')].find(el => el.textContent?.includes(tail.slice(-16)))!;
      const spacing = p.getElementsByTagName('w:spacing')[0];
      const metadata = JSON.parse(p.getAttribute('wsb:bodyLine') ?? '{}');
      return {blob, zip, xml, props:['line','before','after'].map(key => Number(spacing.getAttribute('w:'+key))), policy:metadata.policy??''};
    }
    async function reopen(blob: Blob) {
      const opened = await importFile(new File([blob],'test.docx'));
      return parseDocumentHtml(opened.html!);
    }
    const first = await save(), opened = await reopen(first.blob), second = await save(opened);
    const restored = target(opened).attrs;
    editor.commands.setTextSelection(3); editor.commands.insertContent('X');
    const edited = await save(); editor.commands.undo();
    const undone = await save(); editor.commands.redo();
    const redone = await save(); editor.commands.undo();
    const otherFont = structuredClone(opened), firstText = target(otherFont).content[0];
    firstText.marks.find(mark => mark.type === 'textStyle').attrs.fontFamily = 'Courier New';
    const fontEdit = await save(otherFont);
    const oneColumn = await save({type:'doc',content:[target(editor.getJSON())]}, {...setup, columns:{count:1,space:0}});
    const extSpacing = [];
    for (const [key, value] of [['line','350'],['after','90'],['before','15']]) {
      const doc = new DOMParser().parseFromString(first.xml,'application/xml');
      const p = [...doc.getElementsByTagName('w:p')].find(el => el.textContent?.includes(tail.slice(-16)))!;
      p.getElementsByTagName('w:spacing')[0].setAttributeNS('http://schemas.openxmlformats.org/wordprocessingml/2006/main','w:'+key,value);
      first.zip.file('word/document.xml',new XMLSerializer().serializeToString(doc));
      const external = await reopen(await first.zip.generateAsync({type:'blob'}));
      const output = await save(external);
      extSpacing.push({props:output.props, restored:!!target(external).attrs.hwpBodyLine});
    }
    return { props:[first,second,edited,undone,redone,fontEdit,oneColumn].map(save=>save.props),
      bound:first.policy === second.policy && first.policy.startsWith('17 ') && /^[0-9a-f]{16}$/.test(first.policy.split(' ').at(-1)),
      restored:{line:parseFloat(restored.lineSpacing),after:parseFloat(restored.spaceAfter)}, extSpacing };
  });
  expect(result.props).toEqual([[315,0,180],[315,0,180],[405,0,90],[315,0,180],[405,0,90],[405,0,90],[405,0,90]]);
  expect(result.bound).toBe(true);
  expect(result.restored).toEqual({line:27,after:6});
  expect(result.extSpacing).toEqual([
    {props:[350,0,180],restored:false},{props:[315,0,90],restored:false},{props:[315,15,180],restored:false},
  ]);
});
