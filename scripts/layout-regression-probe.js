// Browser side of layout-regression.mjs, loaded only by the local audit.
// Measure the original viewer's painted runs, never its converted HTML.
import { editableProfile, compareEditable, editedProperties } from './layout-structure.mjs';
import { generateHTML } from '@tiptap/react';
import { HwpReaderSession } from '../src/hwp/reader.ts';
import { exportEditableHwp } from '../src/hwp/editing.ts';
import { editableFromSession, readLocalDocument } from '../src/local-conversion.ts';
import { editorExtensions, parseDocumentHtml } from '../src/extensions.ts';
import { exportDocx } from '../src/document-io.ts';
import { createPrintLayout } from '../src/print-layout.ts';
import { imageFloating } from '../src/image-floating.ts';
import { wordLayoutOptions } from '../src/word-trailing-spaces.ts';
import { defaultPage } from '../src/types.ts';
import { paragraphLineOffsets, paragraphTextWalker } from '../src/paragraph-fragments.ts';
import { compareLayouts, failedChecks, normalize, firstVisible, visibleRunX } from './layout-comparison.mjs';

function paragraphs(groups) {
  const entries=[];
  for(const group of groups.values()){
    const rows=[...group.segments.values()];
    if(!rows.length)continue;
    // A repeated header has one logical cell but multiple painted copies.
    // Its extra occurrences are counted by the cell-boundary comparison.
    const repeats=group.inCell && rows.length>1 && rows.every(row=>row.initial &&
      row.lines.map(l=>l.text).join('')===rows[0].lines.map(l=>l.text).join(''));
    const lines=(repeats?rows.slice(0,1):rows).flatMap(row=>row.lines);
    const text=lines.map(l=>l.text).join('');
    if(text)entries.push({key:group.key,inCell:group.inCell,lines,text});
  }
  return entries;
}
function entry(map,key,inCell,page,initial) {
  if(!map.has(key))map.set(key,{key,inCell,segments:new Map()});
  const groups=map.get(key).segments;
  if(!groups.has(page))groups.set(page,{initial,lines:[]});
  return groups.get(page).lines;
}
// An inner table's stableIndex is relative to its parent. Two different
// outer grids can have the same inner paragraph and control number. Use
// the enclosing grid and cell as part of the key even across page breaks.
function pageTableKeys(grids,page) {
  const keys=new Map();
  const ordered=grids.filter(t=>t.stableIndex?.length).sort((a,b)=>a.stableIndex.length-b.stableIndex.length);
  for(const grid of ordered){
    const id=grid.stableIndex.join(':');
    if(grid.stableIndex.length<=3){keys.set(grid,id);continue;}
    const x=grid.x+grid.w/2,y=grid.y+grid.h/2;
    let area=Infinity, owner;
    for(const parent of ordered){
      if(parent.stableIndex.length>=grid.stableIndex.length)break;
      if(parent.secIdx!==grid.secIdx)continue;
      for(const c of parent.cells||[]){
        if(x<c.x-.5||x>c.x+c.w+.5||y<c.y-.5||y>c.y+c.h+.5||c.w*c.h>=area)continue;
        owner=keys.get(parent)+'/r'+c.row+'c'+c.col;
        area=c.w*c.h;
      }
    }
    keys.set(grid,(owner??'unresolved-page-'+page)+'/'+id);
  }
  return keys;
}

function hancomOwner(item) {
  return item.secIdx+':'+item.paraIdx+(item.cellPath||[]).map(c=>'/t'+c.controlIndex+'/c'+c.cellIndex+'/p'+c.cellParaIndex).join('');
}
function pictureFlow(img) {
  const g=imageFloating(img.dataset.imageFloating);
  if(!g)return 'inline';
  if(g.wrap.type===0)return g.behindDocument?'behindText':'inFrontOfText';
  return ({1:'square',2:'tight',3:'topAndBottom',4:'through'})[g.wrap.type]??'unknown';
}
function addPicture(pictures,item) {
  if(![item.x,item.y,item.w,item.h].every(Number.isFinite)||item.w<=0||item.h<=0)return;
  pictures.push({...item,key:'I'+pictures.length});
}

async function hancom(file,signal) {
  const reader=new HwpReaderSession();
  try{
    const info=await reader.open(file);
    if(info.conversionBlock)throw Error(info.conversionBlock);
    const tables=new Map(),groups=new Map(),pictures=[],sheets=[];
    for(let i=0;i<info.count;i++){
      const {runs,tables:grids,pictures:painted,margins}=await reader.layoutPage(i);
      sheets.push({...info.pages[i],margins});
      const page=i+1;
      for(const pic of painted){
        const {x,y,w,h}=pic;
        addPicture(pictures,{page,x,y,w,h,owner:hancomOwner(pic),wrap:pic.wrap||'inline',inCell:!!pic.cellPath?.length});
      }
      for(const run of runs){
        const text=normalize(run.text);
        if(!text)continue;
        const path=run.cellPath||[];
        const key=hancomOwner(run);
        const lines=entry(groups,key,path.length>0,page,!run.charStart);
        const mid=run.y+run.h/2, last=lines.at(-1);
        if(last && Math.abs(last.mid-mid)<Math.max(2,Math.min(last.h,run.h)*.45))last.text+=text;
        else lines.push({x:visibleRunX(run),y:run.y,h:run.h,mid,page,text,imageBaseline:run.imageBaseline});
      }
      const keys=pageTableKeys(grids,page);
      for(const t of grids){
        const key=keys.get(t);
        if(!key)continue;
        if(!tables.has(key))tables.set(key,{key:'T'+key,fragments:[]});
        tables.get(key).fragments.push({page,x:t.x,y:t.y,w:t.w,h:t.h,cells:t.cells||[]});
      }
    }
    const signature={sheets,pictures,tables:[...tables.values()],paragraphs:paragraphs(groups)};
    const parsed=await editableFromSession(reader,file.name,signal);
    return {signature,doc:parsed.document,warnings:parsed.warnings.length};
  } finally{reader.close();}
}

function labelCells(table) {
  const taken=[];
  for(const row of table.rows){
    let col=0;
    for(const cell of row.cells){
      while(taken[col]>row.rowIndex)col++;
      cell.dataset.qaCell=row.rowIndex+':'+col;
      for(let j=0;j<cell.colSpan;j++)taken[col+j]=row.rowIndex+cell.rowSpan;
      col+=cell.colSpan;
    }
  }
}
function rect(el,origin) {
  const box=el.getBoundingClientRect();
  return {x:box.left-origin.left,y:box.top-origin.top,w:box.width,h:box.height};
}
function lineFragments(p,origin,page) {
  const walker=paragraphTextWalker(p),range=document.createRange();
  const starts=[0,...paragraphLineOffsets(p)],lines=[];
  let offset=0,line=0;
  for(let node=walker.nextNode();node;node=walker.nextNode()){
    if(node instanceof HTMLBRElement){offset++;continue;}
    const raw=node.data;
    for(let i=0;i<raw.length;){
      while(line+1<starts.length && offset+i>=starts[line+1])line++;
      const end=Math.min(raw.length,(starts[line+1]??Infinity)-offset);
      const text=normalize(raw.slice(i,end));
      if(text){
        if(!lines[line]){
          range.setStart(node,i+firstVisible(raw.slice(i,end)));range.setEnd(node,end);
          const box=Array.from(range.getClientRects()).find(r=>r.height>=1 && r.width>.05);
          lines[line]={page,x:box?box.left-origin.left:null,y:box?box.top-origin.top:null,text:''};
        }
        lines[line].text+=text;
      }
      i=end;
    }
    offset+=raw.length;
  }
  const visible=lines.filter(Boolean);
  if (visible.length===1 && !p.closest('td,th')) {
    const images=p.querySelectorAll('img[data-inline-image]:not([data-image-floating])');
    if (images.length===1) {
      const style=getComputedStyle(images[0]);
      const vertical=style.verticalAlign;
      const shift=vertical==='baseline' ? 0 : vertical.endsWith('px') ? parseFloat(vertical) : NaN;
      const box=images[0].getBoundingClientRect();
      if (Number.isFinite(shift) && box.height>parseFloat(style.fontSize)*1.5 &&
          visible[0].y!=null && visible[0].y>=box.top-origin.top-1 && visible[0].y<=box.bottom-origin.top+1)
        visible[0].imageBaseline=box.bottom-origin.top+shift+(parseFloat(style.marginBottom)||0);
    }
  }
  return visible;
}
async function studio(doc) {
  const root=document.createElement('div');
  root.innerHTML=generateHTML(doc.content,editorExtensions);
  let id=0;
  for(const p of root.querySelectorAll('p,h1,h2,h3,h4,h5,h6')){
    if(!p.closest('[data-document-note]'))p.dataset.qaParagraph='p'+id++;
  }
  let index=0;
  for(const t of root.querySelectorAll('table')){
    if(t.closest('[data-document-note]'))continue;
    t.dataset.qaTable='T'+index++;
    labelCells(t);
  }
  const layout=await createPrintLayout(root.innerHTML,doc.page,undefined,undefined,
    {...wordLayoutOptions(doc),nativeDesktop:true});
  try{
    const sheets=[],tables=new Map(),groups=new Map(),pictures=[];
    for(const paper of layout.element.querySelectorAll('.print-page')){
      const origin=paper.getBoundingClientRect();
      const body=paper.querySelector('.print-content').getBoundingClientRect();
      const margins=[body.left-origin.left,body.top-origin.top,origin.right-body.right,origin.bottom-body.bottom];
      const page=sheets.push({width:origin.width,height:origin.height,margins});
      for(const p of paper.querySelectorAll('.print-content [data-qa-paragraph]')){
        const lines=entry(groups,p.dataset.qaParagraph,!!p.closest('th,td'),page,true);
        lines.push(...lineFragments(p,origin,page));
      }
      for(const image of paper.querySelectorAll('.print-content img')){
        addPicture(pictures,{page,...rect(image,origin),wrap:pictureFlow(image),inCell:!!image.closest('td,th'),
          owner:image.closest('[data-qa-paragraph]')?.dataset.qaParagraph});
      }
      for(const t of paper.querySelectorAll('.print-content table[data-qa-table]')){
        const key=t.dataset.qaTable;
        if(!tables.has(key))tables.set(key,{key,fragments:[]});
        const cells=[];
        for(const tr of t.rows)for(const cell of tr.cells){
          if(!cell.dataset.qaCell)continue;
          const [row,col]=cell.dataset.qaCell.split(':').map(Number);
          cells.push({...rect(cell,origin),row,col,rowSpan:cell.rowSpan,colSpan:cell.colSpan});
        }
        tables.get(key).fragments.push({page,...rect(t,origin),cells});
      }
    }
    if(!sheets.length || layout.pages!==sheets.length)throw Error('인쇄 쪽 측정에 실패했습니다.');
    return {sheets,pictures,tables:[...tables.values()],paragraphs:paragraphs(groups)};
  }finally{layout.dispose();}
}

async function hash(blob){
  const buffer=await blob.arrayBuffer();
  const digest=await crypto.subtle.digest('SHA-256',buffer);
  return Array.from(new Uint8Array(digest),n=>n.toString(16).padStart(2,'0')).join('');
}

export async function measureDocument(file,options,{native=exportEditableHwp,word=exportDocx}={}) {
  const signal=new AbortController().signal;
  const records=[];
  let start=performance.now();
  const isHancom=/\.hwpx?$/i.test(file.name);
  const input=isHancom?await hancom(file,signal):await readLocalDocument(file,signal);
  const initial=input.doc??input.document;
  const source=input.signature??await studio(initial);
  const sourceModel=editableProfile(initial);
  const elapsed=()=>{const now=performance.now(),time=Math.round(now-start);start=now;return time;};
  const inputMs=elapsed();
  function record(stage,signature,digest,warnings,first,model){
    const comparison=compareLayouts(source,signature);
    const issues=failedChecks(comparison,options);
    // Keep model-level drift separate from printed geometry. Both are
    // measured from the exact reopened file, without another conversion.
    if(model){
      signature.model=editableProfile(model);
      comparison.editable=compareEditable(sourceModel,signature.model);
    }
    const driftFromSaveOne=first && compareLayouts(first,signature);
    if(first?.model && signature.model){
      driftFromSaveOne.editable=compareEditable(first.model,signature.model);
      if(options.strictDrift)for(const key of editedProperties(driftFromSaveOne.editable))issues.push('drift-'+key);
    }
    records.push({stage,sha256:digest,elapsedMs:elapsed(),warnings,comparison,
      issues,...(first?{driftFromSaveOne}:{})});
  }
  const failures=[];
  const failed=(stage,error)=>{
    const message=options.anonymous?'측정 실패':String(error?.message??error).split('\n')[0].slice(0,400);
    failures.push({stage,message,elapsedMs:elapsed()});
  };
  if(isHancom){
    try{record('editable',await studio(initial),undefined,input.warnings);}
    catch(error){failed('editable',error);}
  }
  // All return trips fork from the same *measured* first DOCX. A failure
  // in one writer must not erase good stages or silently change that input.
  const formats=isHancom ? ['docx', ...(options.roundTrip ? options.formats : [])] : options.formats;
  const measuredPages = new WeakMap();
  if(!isHancom)measuredPages.set(initial,source.sheets.length);
  let firstWord;
  for(const format of formats){
    const wordOnly=format==='docx';
    if(isHancom && !wordOnly && !firstWord)break;
    let doc=wordOnly||!isHancom?initial:firstWord;
    let firstNative, firstDocx;
    for(let pass=1;pass<=2;pass++){
      let stage=format+'-'+pass;
      try{
        if(!wordOnly){
          const exported=await native(doc,format,undefined,undefined,{document:doc,pages:measuredPages.get(doc)});
          const reopened=await hancom(new File([exported.blob],'output.'+format),signal);
          record(stage,reopened.signature,await hash(exported.blob),exported.warnings.length+reopened.warnings,firstNative,reopened.doc);
          firstNative??=reopened.signature;
          doc=reopened.doc;
        }
        stage=(wordOnly?'':format+'-')+'docx-'+pass;
        const blob=await word(doc);
        const opened=await readLocalDocument(new File([blob],'output.docx'),signal);
        doc=opened.document;
        const signature=await studio(doc);
        measuredPages.set(doc,signature.sheets.length);
        record(stage,signature,await hash(blob),opened.warnings.length,firstDocx,doc);
        firstDocx??=signature;
        if(wordOnly)firstWord??=doc;
      }catch(error){
        failed(stage,error);
        break;
      }
    }
  }
  return {sha256:await hash(file),engine:isHancom?'HWP viewer':'Studio print',sourcePages:source.sheets.length,inputMs,records,
    ...(failures.length?{failures}:{})};
}

// A public, synthetic end-to-end check that needs no downloaded documents.
export async function demoInput() {
  const html='<h1>로컬 회귀 검사</h1><p>원본과 변환본을 비교합니다.</p>'+
    '<table><tr><th><p>행 번호</p></th><th><p>측정 대상</p></th></tr>'+
    Array.from({length:48},(_,i)=>'<tr><td><p>#'+(i+1)+'</p></td><td><p>편집 가능한 문단 '+(i+1)+'</p></td></tr>').join('')+
    '</table><p>끝 문단</p>';
  const doc={format:'word-studio',version:1,title:'Regression',page:defaultPage,comments:[],content:parseDocumentHtml(html),
    updatedAt:'2026-01-01T00:00:00.000Z'};
  const blob=await exportDocx(doc);
  return new File([blob],'demo.docx');
}
