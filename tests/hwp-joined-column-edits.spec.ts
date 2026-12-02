import {expect, test} from '@playwright/test';
import {readFile} from 'node:fs/promises';
import type {Editor} from '@tiptap/core';
import type {StudioDocument} from '../src/types';

type EditArea = HTMLElement & {
  editor: Editor;
  joinedModel: StudioDocument;
  paragraphModel?: StudioDocument;
  joinedParagraphPos: number;
  joinedFiles: Blob[];
};
const blank = '\u00a0'.repeat(7);
const fixture = '<p><span style="font-family:Georgia;font-size:13.5pt">7. </span>' +
  '<span style="font-family:Times New Roman;font-size:12pt;letter-spacing:-0.35pt">Amber</span>' +
  '<span style="font-family:Times New Roman;font-size:12pt;letter-spacing:-0.35pt;word-spacing:3.1pt" data-hwp-word-space="24 -7 55"> </span>' +
  '<span style="font-family:Times New Roman;font-size:12pt;letter-spacing:-0.35pt">buds</span>' +
  '<u><span style="font-family:Georgia;font-size:11.5pt;letter-spacing:-0.3pt;--word-character-scale:95">' + blank + '</span></u>' +
  '<span style="font-family:Times New Roman;font-size:12pt;letter-spacing:0pt"> open.</span></p>';

test('editable joined passage keeps separate word, ordinary-space and answer properties through typing and Word saves', async ({page}, info) => {
  const nativeInput = info.project.metadata.nativeInput;
  const input = nativeInput ? (await readFile(String(nativeInput))).toString('base64') : null;
  const savedInput=info.project.metadata.normalSave;
  const normalSave=savedInput ? (await readFile(String(savedInput))).toString('base64') : null;
  await page.goto('/');
  const area = page.getByRole('textbox', {name:'문서 편집 영역',exact:true});
  const baseline = await area.evaluate(async (element, {input,fixture}) => {
    const el = element as EditArea;
    const {importEditableHwp} = await import('/src/hwp/editing.ts');
    const {HwpReaderSession} = await import('/src/hwp/reader.ts');
    let model;
    if (input) {
      const reader = new HwpReaderSession();
      try {
        await reader.open(new File([Uint8Array.from(atob(input), ch=>ch.charCodeAt(0))],'passage.hwp'));
        model = importEditableHwp(await reader.editable(),'passage.hwp');
      } finally {reader.close();}
    } else {
      model = importEditableHwp({html:fixture,page:{size:'A4',orientation:'portrait',margin:25.4,header:'',footer:'',pageNumbers:false},warnings:[]},'passage.hwp');
    }
    el.joinedModel = model;
    if(input){
      // Keep the entire real document in the editor for keyboard/history checks.
      // Each assertion serializes the edited paragraph against a minimal page model.
      el.paragraphModel=importEditableHwp({html:'<p></p>',page:{size:'A4',orientation:'portrait',margin:25.4,header:'',footer:'',pageNumbers:false},warnings:[]},'excerpt.hwp');
    }
    el.joinedFiles = [];
    el.editor.chain().setMeta('addToHistory',false).setContent(model.content).run();
    const matches: number[] = [];
    el.editor.state.doc.descendants((node, pos) => {
      if (node.type.name !== 'paragraph') return;
      let ordinary = false, answer = false;
      node.forEach(child => {
        const style = child.marks.find(m => m.type.name==='textStyle')?.attrs;
        if (child.text === ' ' && style?.hwpWordSpace) ordinary=true;
        if (/^\u00a0{2,}$/.test(child.text || '') && child.marks.some(m => m.type.name==='underline')) answer=true;
      });
      if(ordinary && answer) matches.push(pos);
    });
    if(matches.length!==1) throw Error('Expected one paragraph containing both editable runs: '+matches.length);
    el.joinedParagraphPos=matches[0];
    return el.editor.state.doc.nodeAt(matches[0])!.textContent;
  }, {input,fixture});
  // Work on the matching paragraph by text range so an editor run may split or coalesce freely.
  const snapshot = () => area.evaluate(async element => {
    const data=new TextEncoder().encode(JSON.stringify((element as EditArea).editor.getJSON()));
    return [...new Uint8Array(await crypto.subtle.digest('SHA-256',data))].map(n=>n.toString(16).padStart(2,'0')).join('');
  });
  const literal = () => area.evaluate(element => {
    const el=element as EditArea;
    return el.editor.state.doc.nodeAt(el.joinedParagraphPos)!.textContent;
  });
  const save = () => area.evaluate(async element => {
    const el=element as EditArea;
    const {exportDocx}=await import('/src/document-io.ts');
    const paragraph=el.editor.state.doc.nodeAt(el.joinedParagraphPos);
    const content=el.paragraphModel ? {type:'doc',content:[paragraph!.toJSON()]} : el.editor.getJSON();
    el.joinedFiles.push(await exportDocx({...(el.paragraphModel ?? el.joinedModel),content}));
    return el.joinedFiles.length-1;
  });
  const inspect = (index:number, text:string, change?:{word:number,ordinary:number,answer:number}|{removeSpaceMarker:number}) =>
    area.evaluate(async (element, {index,text,change}) => {
      const el=element as EditArea;
      const {default:JSZip}=await import('/node_modules/.vite/deps/jszip.js');
      const zip=await JSZip.loadAsync(await el.joinedFiles[index].arrayBuffer());
      const part='word/document.xml', ns='http://schemas.openxmlformats.org/wordprocessingml/2006/main';
      const root=new DOMParser().parseFromString(await zip.file(part).async('string'),'application/xml');
      const paragraphs=Array.from(root.getElementsByTagNameNS(ns,'p')).filter(p =>
        Array.from(p.getElementsByTagNameNS(ns,'t'),t=>t.textContent).join('')===text);
      if(paragraphs.length!==1)throw Error('Expected one saved passage');
      let at=0;
      const values = Array.from(paragraphs[0].children).filter(r=>r.localName==='r').map(r=>{
        const literal=Array.from(r.getElementsByTagNameNS(ns,'t'),t=>t.textContent).join('');
        const prop=(name:string)=>r.getElementsByTagNameNS(ns,name)[0];
        const attr=(name:string)=>prop(name)?.getAttributeNS(ns,'val');
        const start=at;
        at+=literal.length;
        const result={text:literal,start,end:at,hasSpaceOrigin:r.hasAttributeNS('urn:wordstudio:hwp-word-space:1','advance'),spacing:attr('spacing'),size:attr('sz'),scale:attr('w'),underline:attr('u'),font:prop('rFonts')?.getAttributeNS(ns,'ascii')};
        if(change && 'removeSpaceMarker' in change && start<=change.removeSpaceMarker && change.removeSpaceMarker<at){
          // Simulate ordinary Word by removing this one run's application metadata.
          let removed=0;
          for(const elem of [r,...r.querySelectorAll('*')]){
            for(const attr of [...elem.attributes]){
              if(attr.namespaceURI?.startsWith('urn:wordstudio:')){
                elem.removeAttributeNS(attr.namespaceURI,attr.localName);
                removed++;
              }
            }
          }
          if(!removed)throw Error('Saved ordinary space did not carry its checked HWP origin');
        } else if(change && 'ordinary' in change){
          const target=Object.entries(change).find(([,offset])=>start<=offset && offset<at)?.[0];
          if(target){
            prop('spacing').setAttributeNS(ns,'w:val',target==='word'?'3':target==='ordinary'?'19':'7');
            if(target==='word')prop('sz').setAttributeNS(ns,'w:val','26');
            if(target==='answer')prop('w').setAttributeNS(ns,'w:val','83');
          }
        }
        return result;
      });
      let editedIndex=index;
      if(change){
        zip.file(part,new XMLSerializer().serializeToString(root));
        el.joinedFiles.push(await zip.generateAsync({type:'blob'}));
        editedIndex=el.joinedFiles.length-1;
      }
      return {values,editedIndex};
    },{index,text,change});
  const reopen = (index:number) => area.evaluate(async (element,{index,baseline})=>{
    const el=element as EditArea;
    const {importFile}=await import('/src/document-io.ts');
    const {parseDocumentHtml}=await import('/src/extensions.ts');
    const opened=await importFile(new File([el.joinedFiles[index]],'edited.docx'));
    el.joinedModel=opened.document;
    el.editor.chain().setMeta('addToHistory',false).setContent(parseDocumentHtml(opened.html)).run();
    let matches=0;
    el.editor.state.doc.descendants((node,pos)=>{
      if(node.type.name==='paragraph' && node.textContent===baseline){el.joinedParagraphPos=pos;matches++;}
    });
    if(matches!==1)throw Error('Could not identify the reopened passage');
  },{index,baseline});
  const initial=await save();
  const reopenedInput=normalSave ? await area.evaluate((element,bytes)=>{
    const el=element as EditArea;
    el.joinedFiles.push(new Blob([Uint8Array.from(atob(bytes), ch=>ch.charCodeAt(0))]));
    return el.joinedFiles.length-1;
  },normalSave) : initial;
  const {values}=await inspect(initial,baseline);
  const ordinaryIndex=values.findIndex(r=>r.text===' ' && Number(r.spacing)>0);
  const ordinary=values[ordinaryIndex], previous=values[ordinaryIndex-1];
  const word=values.find(r=>/[A-Za-z]{4}/.test(r.text) && r.size==='24' && Number(r.spacing)<0)!;
  const answer=values.find(r=>/^\u00a0{2,}$/.test(r.text) && r.underline==='single' && r.scale==='95')!;
  expect(ordinary).toBeTruthy();
  expect(ordinary.hasSpaceOrigin).toBe(true);
  expect(word).toBeTruthy();
  expect(answer).toBeTruthy();
  expect(ordinary.size).toBe(previous.size);
  expect(Number(ordinary.spacing)).toBeGreaterThan(Number(previous.spacing));
  const wordOffset=word.start+word.text.search(/[A-Za-z]{4}/)+2;
  const answerOffset=answer.start+1;
  type Run = typeof ordinary;
  const typeAndUndo = async (from:number,to:number,inserted:string,expected:Run) => {
    const original=await snapshot();
    await area.focus();
    await area.evaluate((element,{from,to})=>{
      const el=element as EditArea, pos=el.joinedParagraphPos+1;
      el.editor.commands.setTextSelection({from:pos+from,to:pos+to});
      el.editor.view.focus();
    },{from,to});
    await page.keyboard.type(inserted);
    const expectedText=baseline.slice(0,from)+inserted+baseline.slice(to);
    await expect.poll(literal).toBe(expectedText);
    const afterTyping=await snapshot();
    const written=(await inspect(await save(),expectedText)).values;
    for(let i=from;i<from+inserted.length;i++){
      const x=written.find(r=>r.start<=i && i<r.end);
      expect(x).toMatchObject({spacing:expected.spacing,size:expected.size,scale:expected.scale,underline:expected.underline,font:expected.font});
    }
    if(from===to && from===ordinary.end){
      expect(written.find(r=>r.start<=ordinary.start && ordinary.start<r.end)?.spacing).toBe(ordinary.spacing);
    }
    await area.evaluate(el=>(el as EditArea).editor.commands.undo());
    expect(await snapshot()).toBe(original);
    await area.evaluate(el=>(el as EditArea).editor.commands.redo());
    expect(await snapshot()).toBe(afterTyping);
    await area.evaluate(el=>(el as EditArea).editor.commands.undo());
    expect(await snapshot()).toBe(original);
  };
  await test.step('type in a Latin word',()=>typeAndUndo(wordOffset,wordOffset,'X r',word));
  await test.step('type in the underlined answer',()=>typeAndUndo(answerOffset,answerOffset,'Z',answer));
  for(const stage of ['hwp','reopened']){
    await test.step(stage+' ordinary space boundaries',async()=>{
      if(stage==='reopened')await reopen(reopenedInput);
      await typeAndUndo(ordinary.end,ordinary.end,'Z',previous);
      await typeAndUndo(ordinary.start,ordinary.end,'Z',previous);
    });
  }
  const control=await inspect(initial,baseline,{removeSpaceMarker:ordinary.start});
  await reopen(control.editedIndex);
  await test.step('ordinary Word tracking with the source marker removed',()=>typeAndUndo(ordinary.end,ordinary.end,'Z',ordinary));
  const external=await inspect(initial,baseline,{word:wordOffset,ordinary:ordinary.start,answer:answerOffset});
  let index=external.editedIndex;
  for(let i=0;i<2;i++){
    await test.step('reopen and save external edits '+(i+1),async()=>{
      await reopen(index);
      index=await save();
    });
    const actual=(await inspect(index,baseline)).values;
    const get=(at:number)=>actual.find(r=>r.start<=at && at<r.end);
    expect(get(wordOffset)).toMatchObject({size:'26',spacing:'3',font:word.font});
    expect(get(ordinary.start)).toMatchObject({text:' ',spacing:'19',size:ordinary.size});
    expect(get(answerOffset)).toMatchObject({size:answer.size,scale:'83',spacing:'7',underline:'single',font:answer.font});
  }

  if(!input){
    await reopen(initial);
    await area.evaluate((element,offset)=>{
      const el=element as EditArea, pos=el.joinedParagraphPos+1+offset;
      el.editor.chain().setTextSelection({from:pos,to:pos+1}).setMark('textStyle',{characterScale:80}).run();
    },ordinary.start);
    const scaled=await save();
    const width=(await inspect(scaled,baseline)).values.find(r=>r.start===ordinary.start)!;
    expect(width).toMatchObject({text:' ',scale:'80',spacing:previous.spacing,hasSpaceOrigin:false});
    await reopen(scaled);
    const reopened=(await inspect(await save(),baseline)).values.find(r=>r.start===ordinary.start)!;
    expect(reopened).toMatchObject({text:' ',scale:'80',spacing:previous.spacing,hasSpaceOrigin:false});
  }
});
