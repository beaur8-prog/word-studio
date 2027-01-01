import { test,expect } from '@playwright/test';

test('TOC, captions, cross references and both notes stay editable through two DOCX saves and field refresh',async({page})=>{
  await page.goto('/');
  const result=await page.evaluate(async()=>{
    const {exportDocx,importFile,validateDocument}=await import('/src/document-io.ts');
    const {parseDocumentHtml,editorExtensions}=await import('/src/extensions.ts');
    const {default:JSZip}=await import('/node_modules/.vite/deps/jszip.js');
    const {Editor,generateHTML}=await import('/node_modules/.vite/deps/@tiptap_react.js');
    const {defaultPage}=await import('/src/types.ts');
    const {createPrintLayout}=await import('/src/print-layout.ts');
    const {addContents,insertCaption,referenceCatalog,insertReference,insertNote,refreshFields}=await import('/src/reference-fields.ts');
    const {documentMetadata}=await import('/src/document-history.ts');
    const paper={...defaultPage,pageNumberStart:11};
    const editor=new Editor({extensions:editorExtensions,content:parseDocumentHtml('<p></p><h1>Alpha</h1><p>First picture</p><p>Last picture</p><h2>Beta</h2><p>Here:</p>')});
    editor.view.dispatch(editor.state.tr.setMeta(documentMetadata,{page:paper,comments:[]}));
    const at=(text:string)=>{
      let end=0;
      editor.state.doc.descendants((n:any,pos:number)=>{if(n.isTextblock && n.textContent===text && !n.attrs.wordToc)end=pos+n.nodeSize-1;});
      if(!end)throw Error('missing '+text);
      editor.commands.setTextSelection(end);
    };
    const find=(label:string)=>referenceCatalog(editor.state.doc).find((item:any)=>item.label===label);
    at('Last picture');insertCaption(editor,'그림','last');
    at('Here:');insertReference(editor,find('그림 1'));
    insertReference(editor,find('Alpha'));
    insertReference(editor,find('Beta'),true);
    insertNote(editor,'footnote','각주 본문');
    insertNote(editor,'endnote','미주 본문');
    at('First picture');insertCaption(editor,'그림','first');
    editor.commands.setTextSelection(1);addContents(editor,paper,2);
    at('Alpha');editor.commands.insertContent(' Plus');
    const initial=editor.getHTML();
    const snapshots=[];
    const w='http://schemas.openxmlformats.org/wordprocessingml/2006/main';
    for(let i=0;i<2;i++){
      const content=editor.getJSON();
      const doc=validateDocument({format:'word-studio',version:1,title:'Fields',updatedAt:new Date().toISOString(),comments:[],page:paper,content});
      const layout=await createPrintLayout(generateHTML(content,editorExtensions),paper);
      const pages=[...layout.element.querySelectorAll('[data-word-reference^="PAGEREF"]')].map(t=>t.textContent);
      layout.dispose();
      const blob=await exportDocx(doc);
      const zip=await JSZip.loadAsync(await blob.arrayBuffer());
      const xml=new DOMParser().parseFromString(await zip.file('word/document.xml').async('string'),'application/xml');
      const tags=(name:string)=>[...xml.getElementsByTagNameNS(w,name)];
      const codes=tags('fldSimple').map(el=>el.getAttributeNS(w,'instr')?.trim().split(' ')[0]);
      const displays=tags('fldSimple').map(el=>el.textContent);
      const toc=tags('instrText').map(el=>el.textContent?.trim());
      const notes=await Promise.all(['footnotes','endnotes'].map(async name=>(await zip.file('word/'+name+'.xml').async('string')).includes('본문')));
      const opened=await importFile(new File([blob],'fields.docx'));
      editor.commands.setContent(opened.html?parseDocumentHtml(opened.html):opened.document.content,{emitUpdate:false});
      const body=document.createElement('div');body.innerHTML=editor.getHTML();
      const labels=(selector:string)=>[...body.querySelectorAll(selector)].map(t=>t.textContent);
      const targets=labels('[data-word-reference^="REF"]');
      snapshots.push({codes,displays,toc,notes,pages,targets,items:labels('[data-word-toc]'),links:body.querySelectorAll('a[href^="#"]').length,
        references:body.querySelectorAll('[data-note-reference]').length,noteBodies:labels('[data-document-note]')});
      refreshFields(editor,paper);
    }
    at('Alpha Plus');editor.commands.insertContent(' again');
    const updated=editor.getHTML();
    editor.destroy();
    return {initial,snapshots,updated};
  });
  expect(result.initial).toContain('그림 2');
  for(const pass of result.snapshots){
    expect(pass.toc).toEqual(['TOC \\o "1-2" \\h \\z \\u']);
    expect(pass.codes).toEqual(['PAGEREF','PAGEREF','SEQ','SEQ','REF','REF','PAGEREF']);
    expect(pass.displays).toEqual(['11','11','1','2','그림 2','Alpha Plus','11']);
    expect(pass.pages).toEqual(['11','11','11']);
    expect(pass.notes).toEqual([true,true]);
    expect(pass.items).toHaveLength(2);
    expect(pass.items[0]).toContain('Alpha Plus');
    expect(pass.references).toBe(2);
    expect(pass.links).toBe(2);
    expect(pass.targets).toEqual(['그림 2','Alpha Plus']);
    expect(pass.noteBodies).toEqual(['각주 본문','미주 본문']);
  }
  expect(result.updated.match(/Alpha Plus again/g)).toHaveLength(3);
});

test('only passive local reference instructions can round trip as Word fields',async({page})=>{
  await page.goto('/');
  expect(await page.evaluate(async()=>{
    const {parseReference,parseTocInstruction}=await import('/src/reference-data.ts');
    return ['DDE AUTO','REF a \\* MERGEFORMAT INCLUDETEXT','PAGEREF ../a','SEQ "한글" \\r 4 \\* roman','PAGEREF _Toc300 \\h',
      'TOC \\o "1-2" \\h','TOC \\f x','REF title\nDDE cmd'].map(code=>!!(parseReference(code)||parseTocInstruction(code)));
  })).toEqual([false,false,false,true,true,true,false,false]);
});

test('insert a caption using the ribbon, then undo it as a single edit',async({page})=>{
  await page.goto('/');
  const body=page.getByLabel('문서 편집 영역',{exact:true});
  await body.fill('Image');
  await page.locator('[data-ribbon-tab="삽입"]').click();
  await page.getByRole('button',{name:'목차·참조',exact:true}).click();
  const dialog=page.locator('.reference-setup');
  await dialog.getByLabel('작업').selectOption('caption');
  await dialog.getByLabel('설명').fill('sample');
  await dialog.getByRole('button',{name:'삽입'}).click();
  await expect(body).toContainText('그림 1 sample');
  await body.press('ControlOrMeta+z');
  await expect(body).toHaveText('Image');
});

test('DOCX → HWPX and HWP preserve visible caption digits, live page controls, heading links and references',async({page})=>{
  await page.goto('/');
  const reports=await page.evaluate(async()=>{
    const {exportDocx,importFile}=await import('/src/document-io.ts');
    const {parseDocumentHtml,editorExtensions}=await import('/src/extensions.ts');
    const {Editor}=await import('/node_modules/.vite/deps/@tiptap_react.js');
    const {defaultPage}=await import('/src/types.ts');
    const {addContents,insertCaption,referenceCatalog,insertReference}=await import('/src/reference-fields.ts');
    const {exportEditableHwp,importEditableHwp}=await import('/src/hwp/editing.ts');
    const {HwpReaderSession}=await import('/src/hwp/reader.ts');
    const editor=new Editor({extensions:editorExtensions,content:parseDocumentHtml('<p></p><h1>시험 제목</h1><p>첫 그림</p><p>대상 </p>')});
    const at=(text:string)=>{
      editor.state.doc.descendants((n:any,pos:number)=>{
        if(n.isTextblock && n.textContent.startsWith(text))editor.commands.setTextSelection(pos+n.nodeSize-1);
      });
    };
    at('첫');insertCaption(editor,'그림','설명');
    at('대상');insertReference(editor,referenceCatalog(editor.state.doc).find((i:any)=>i.kind==='caption'));
    insertReference(editor,referenceCatalog(editor.state.doc)[0],true);
    editor.commands.setTextSelection(1);addContents(editor,defaultPage,2);
    const saveWord=async(doc:any)=>{
      const blob=await exportDocx(doc);
      const opened=await importFile(new File([blob],'reference.docx'));
      return {...opened.document,content:parseDocumentHtml(opened.html)};
    };
    const start=await saveWord({format:'word-studio',version:1,title:'Fields',updatedAt:new Date().toISOString(),comments:[],page:defaultPage,content:editor.getJSON()});
    const results=[];
    for(const format of ['hwpx','hwp']){
      let doc=start;
      for(let i=0;i<2;i++){
        const out=await exportEditableHwp(doc,format);
        const r=new HwpReaderSession();
        try{
          await r.open(new File([out.blob],'out.'+format));
          const {svg}=await r.page(0,'print');
          const visible=[...new DOMParser().parseFromString(svg,'image/svg+xml').querySelectorAll('text')].map(n=>n.textContent).join('').replace(/\s/g,'');
          doc=await saveWord(importEditableHwp(await r.editable(),'copy.'+format));
          editor.commands.setContent(doc.content,{emitUpdate:false});
          const body=document.createElement('div');body.innerHTML=editor.getHTML();
          results.push({format,visible,fields:[...body.querySelectorAll('[data-word-reference]')].map(n=>n.getAttribute('data-word-reference')?.split(' ')[0]),
            toc:body.querySelectorAll('[data-word-toc]').length,bookmarks:body.querySelectorAll('[data-docx-bookmark]').length,
            targets:referenceCatalog(editor.state.doc).map((i:any)=>i.label),text:body.textContent});
        }finally{r.close();}
      }
    }
    editor.destroy();
    return results;
  });
  for (const pass of reports){
    expect(pass.visible).toContain('그림1설명');
    expect(pass.text).not.toContain('변환하지 못한');
    expect(pass).toMatchObject({fields:['PAGEREF','SEQ','REF','PAGEREF'],toc:1,bookmarks:2,targets:['시험 제목','그림 1']});
  }
});
