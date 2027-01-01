import { Node, type Editor } from '@tiptap/core';
import type { Node as PMNode } from '@tiptap/pm/model';
import { Fragment, Slice } from '@tiptap/pm/model';
import { Plugin, PluginKey, TextSelection, type Transaction } from '@tiptap/pm/state';
import { isHistoryTransaction } from '@tiptap/pm/history';
import { dispatchHistoryEvent, documentMetadata } from './document-history';
import { parseReference, referenceAttribute, sequenceNumber, tocAttribute, tocInfo } from './reference-data';
import { defaultPage, printedPageNumber, pageMargins, paperDimensions, type PageSettings } from './types';
import { documentScale } from './document-scale';

type Item = { pos:number; label:string; anchor:string; level:number; kind:'heading'|'caption'|'bookmark' };
const anchorName = (prefix:string) => prefix+'_'+crypto.randomUUID().replaceAll('-','');
const headingLevel = (n:PMNode) => {
  if (n.attrs.wordToc) return 0;
  if (n.type.name==='heading') return Number(n.attrs.level);
  if (n.type.name!=='paragraph') return 0;
  if (n.attrs.wordOutlineLevel!=null) return n.attrs.wordOutlineLevel<9?Number(n.attrs.wordOutlineLevel)+1:0;
  return Number(/^Heading([1-9])$/i.exec(n.attrs.wordParagraphStyle || '')?.[1]||0);
};
function inlineLabel(node:PMNode) {
  let text='';
  node.forEach(n=>{
    if (n.isText)text+=n.text;
    else if(n.type.name==='referenceField')text+=n.attrs.display;
    else if(n.type.name==='documentTab'||n.type.name==='hardBreak')text+=' ';
  });
  return text.trim();
}

export function referenceCatalog(doc:PMNode):Item[] {
  const items:Item[]=[];
  doc.descendants((node,pos)=>{
    if(node.type.name==='documentNote' || node.attrs.wordToc)return false;
    if (!node.isTextblock) return;
    const level=headingLevel(node), label=inlineLabel(node);
    const bookmarks:string[]=[];
    let prefix='',caption='';
    node.forEach(n=>{
      if(n.type.name==='documentBookmark')bookmarks.push(n.attrs.name);
      if(n.type.name==='referenceField' && parseReference(n.attrs.code)?.kind==='SEQ' && !caption) caption=prefix+n.attrs.display;
      if(n.isText)prefix+=n.text;
    });
    if(level && label)items.push({pos,label,level,anchor:bookmarks.find(id=>/^WSH_/.test(id)) || '',kind:'heading'});
    for(const anchor of bookmarks) if(!(level && /^WSH_/.test(anchor))){
      const generated=/^WSC_/.test(anchor) && caption;
      items.push({pos,level:0,anchor,label:generated || label || anchor,kind:generated?'caption':'bookmark'});
    }
    return false;
  });
  return items;
}

function updateNumbers(tr:Transaction) {
  const counters=new Map<string,number>(), reset=new Map<string,number>();
  const levels=Array<number>(10).fill(0);
  const notes=new Map<string, string>();
  const nextNote:Record<string,number>={footnote:0,endnote:0};
  let changed=0;
  tr.doc.descendants((n,pos)=>{
    const level=headingLevel(n);
    if(level) for(let l=level;l<=9;l++)levels[l]++;
    if(n.type.name==='noteReference') {
      if(!notes.has(n.attrs.id)) notes.set(n.attrs.id,String(++nextNote[n.attrs.kind]));
    }
    if(n.type.name!=='referenceField')return;
    const field=parseReference(n.attrs.code);
    if(field?.kind!=='SEQ')return;
    const key=field.target.toLowerCase();
    const restart=/\\r (\d+)/i.exec(field.switches), scope=/\\s ([1-9])/i.exec(field.switches);
    const section=scope && levels[+scope[1]];
    if (section!==null && reset.get(key)!==section){counters.set(key,0);reset.set(key,section);}
    const value=restart ? +restart[1] : (counters.get(key)||0)+(/\\c\b/i.test(field.switches)?0:1);
    counters.set(key,value);
    const display=sequenceNumber(value,field.switches);
    if (display!==n.attrs.display) {tr.setNodeMarkup(pos,undefined,{...n.attrs,display});changed++;}
  });
  const targets=new Map(referenceCatalog(tr.doc).filter(item=>item.anchor).map(item=>[item.anchor,item]));
  tr.doc.descendants((node,pos)=>{
    if (node.type.name==='referenceField') {
      const field=parseReference(node.attrs.code);
      if (field?.kind!=='REF')return;
      const target=targets.get(field.target);
      // An external Word bookmark can end halfway through a paragraph.
      // Never guess its range or replace its cached text with a whole line.
      if (target && target.kind!=='bookmark' && node.attrs.display!==target.label) {
        tr.setNodeMarkup(pos,undefined,{ ...node.attrs,display:target.label });changed++;
      }
    }
    if(['noteReference','documentNote'].includes(node.type.name) && /^wsNote-/.test(node.attrs.id)){
      const label=notes.get(node.attrs.id);
      if (label && node.attrs.label!==label){tr.setNodeMarkup(pos,undefined,{...node.attrs,label});changed++;}
    }
  });
  return changed;
}
function bodySlot(tr:Transaction, after=false) {
  const { $from }=tr.selection;
  let depth=1;
  while(depth<=$from.depth && ['sectionContent','columnGroup'].includes($from.node(depth).type.name))depth++;
  if(depth<=$from.depth && $from.node(depth).type.name==='documentNote')throw Error('각주·미주 밖에서 추가하세요.');
  if(depth>$from.depth) return {from:$from.pos,to:$from.pos};
  const block=$from.node(depth);
  const pos=$from.before(depth);
  if(block.type.name==='paragraph' && !block.content.size && !block.attrs.wordToc)return {from:pos,to:pos+block.nodeSize};
  const at=pos+(after?block.nodeSize:0);
  return {from:at,to:at};
}
function ensureTargets(tr:Transaction,items:Item[]) {
  const toAdd=items.filter(t=>!t.anchor && t.kind==='heading');
  const start=tr.mapping.maps.length;
  for(const item of toAdd) {
    item.anchor=anchorName('WSH');
    tr.insert(tr.mapping.slice(start).map(item.pos+1),tr.doc.type.schema.nodes.documentBookmark.create({ name:item.anchor }));
  }
}
function contents(tr:Transaction, page:PageSettings, insertDepth?:number) {
  const groups:{from:number;to:number;value:string;page:PageSettings;nodes:PMNode[]}[]=[];
  let paper=page;
  tr.doc.descendants((n,pos)=>{
    if(n.type.name==='sectionBreak'||n.type.name==='sectionContent') {
      try {paper=JSON.parse(n.attrs.page);}catch{ /* Keep the last known section. */ }
    }
    if(!tocInfo(n.attrs.wordToc))return;
    const last=groups.at(-1);
    if(last && last.value===n.attrs.wordToc && last.to===pos){last.to+=n.nodeSize;last.nodes.push(n);}
    else groups.push({from:pos,to:pos+n.nodeSize,value:n.attrs.wordToc,page:paper,nodes:[n]});
  });
  if(insertDepth){
    const at=bodySlot(tr);
    if(groups.some(g=>at.from>g.from && at.from<g.to)) throw Error('기존 목차 밖에서 추가하세요.');
    const code='TOC \\o "1-'+insertDepth+'" \\h \\z \\u';
    groups.push({...at,value:JSON.stringify({id:anchorName('TOC'),code}),page,nodes:[]});
  }
  if(!groups.length)return 0;
  const items=referenceCatalog(tr.doc).filter(t=>t.kind==='heading');
  if (insertDepth && !items.some(t=>t.level<=insertDepth))throw Error('목차에 넣을 제목 스타일을 먼저 적용하세요.');
  const base=tr.mapping.maps.length, schema=tr.doc.type.schema;
  ensureTargets(tr,items);
  let updated=0;
  for (const group of groups.reverse()) {
    const info=tocInfo(group.value)!;
    const settings=group.page,margins=pageMargins(settings);
    const width=(paperDimensions(settings)[0]-margins.left-margins.right)*96/25.4;
    const columns=settings.columns?.count||1;
    const right=Math.max(80,(width-(settings.columns?.space||0)*(columns-1))/columns-3);
    const next:PMNode[]=[];
    const fields=new Map<string,string>();
    for(const n of group.nodes)n.forEach(child=>{
      if(child.type.name==='referenceField')fields.set(child.attrs.code,child.attrs.display);
    });
    for(const item of items){
      if(item.level<info.low || item.level>info.high)continue;
      const code='PAGEREF '+item.anchor+(info.links?' \\h':'');
      const link=info.links?[schema.marks.link.create({href:'#'+item.anchor})]:[];
      const nodes=[schema.text(item.label,link),schema.nodes.documentTab.create(),
        schema.nodes.referenceField.create({code,display:fields.get(code)||'1'})];
      const attrs={...group.nodes[next.length]?.attrs, wordToc:group.value,wordOutlineLevel:null,
        wordParagraphStyle:'TOC'+item.level,wordParagraphStyleName:'TOC '+item.level,wordParagraphStyleKind:'paragraph',
        indent:16*(item.level-1),lineSpacing:'1.25',spaceBefore:'0px',spaceAfter:'4px',
        tabStops:JSON.stringify([{position:right,type:'right',leader:'dot'}])};
      next.push(schema.nodes.paragraph.createChecked(attrs,nodes));
    }
    if(!next.length)next.push(schema.nodes.paragraph.create({wordToc:group.value},schema.text('목차에 표시할 제목이 없습니다.')));
    if(next.length===group.nodes.length && next.every((n,i)=>n.eq(group.nodes[i])))continue;
    const map=tr.mapping.slice(base);
    tr.replaceWith(map.map(group.from,-1),map.map(group.to,1),Fragment.fromArray(next));
    updated++;
  }
  return updated;
}

function edit(editor:Editor) {
  return editor.state.tr.setMeta('studioStructure',true);
}
function finish(editor:Editor,tr:Transaction) {
  updateNumbers(tr);
  contents(tr,documentMetadata.getState(editor.state)?.page ?? defaultPage);
  dispatchHistoryEvent(editor,tr.scrollIntoView());
}
export function addContents(editor:Editor,page:PageSettings,depth=3) {
  if (!Number.isInteger(depth) || depth<1 || depth>9)throw Error('목차 수준을 선택하세요.');
  const tr=edit(editor);
  updateNumbers(tr);
  contents(tr,page,depth);
  dispatchHistoryEvent(editor,tr);
}
export function refreshFields(editor:Editor,page:PageSettings) {
  const tr=edit(editor);
  const count=updateNumbers(tr)+contents(tr,page);
  if(tr.docChanged)dispatchHistoryEvent(editor,tr);
  editor.view.dom.closest('.document-stack')?.dispatchEvent(new Event('pagecount'));
  return count;
}
export function insertCaption(editor:Editor,label:string,description:string) {
  if(!['그림','표','수식'].includes(label))throw Error('캡션 종류가 올바르지 않습니다.');
  const tr=edit(editor), schema=tr.doc.type.schema;
  const {from,to}=bodySlot(tr,true);
  const nodes=[schema.nodes.documentBookmark.create({name:anchorName('WSC')}),schema.text(label+' '),
    schema.nodes.referenceField.create({code:'SEQ '+label+' \\* ARABIC',display:'1'})];
  if(description.trim())nodes.push(schema.text(' '+description.trim()));
  const paragraph=schema.nodes.paragraph.createChecked({
    wordParagraphStyle:'Caption',wordParagraphStyleName:'Caption',wordParagraphStyleKind:'paragraph',wordKeepLines:true,
  },nodes);
  tr.replaceWith(from,to,paragraph);
  tr.setSelection(TextSelection.near(tr.doc.resolve(from+paragraph.nodeSize-1),-1));
  finish(editor,tr);
}
function requireCaret(tr:Transaction) {
  const {$from,empty}=tr.selection;
  if (!empty || !$from.parent.inlineContent || $from.parent.attrs.wordToc || $from.node(1)?.type.name==='documentNote')
    throw Error('선택을 해제하고 본문을 넣을 위치에 커서를 놓으세요.');
}
export function insertReference(editor:Editor,item:Item,number=false) {
  const tr=edit(editor);
  requireCaret(tr);
  const current=referenceCatalog(tr.doc).find(i=>i.pos===item.pos && i.anchor===item.anchor && i.kind===item.kind);
  if(!current)throw Error('참조할 대상을 찾지 못했습니다.');
  if(current.pos===tr.selection.$from.before() && !number)throw Error('제목이나 캡션은 다른 문단에서 참조하세요.');
  ensureTargets(tr,[current]);
  const code=(number?'PAGEREF ':'REF ')+current.anchor+' \\h';
  if (!parseReference(code))throw Error('참조할 책갈피 이름을 확인하세요.');
  tr.replaceSelectionWith(tr.doc.type.schema.nodes.referenceField.create({code,display:number?'1':current.label}),false);
  finish(editor,tr);
}
export function insertNote(editor:Editor,kind:'footnote'|'endnote',text:string) {
  if (!text.trim())throw Error('주석 내용을 입력하세요.');
  const tr=edit(editor), schema=tr.doc.type.schema;
  requireCaret(tr);
  const attrs={kind,label:'1',id:'wsNote-'+crypto.randomUUID()};
  tr.replaceSelectionWith(schema.nodes.noteReference.create(attrs),false);
  const blocks=text.trim().split(/\r?\n/).map(t=>schema.nodes.paragraph.create(null,t?schema.text(t):null));
  tr.insert(tr.doc.content.size,schema.nodes.documentNote.createChecked(attrs,blocks));
  finish(editor,tr);
}

function includesField(doc:PMNode) {
  let found=false;
  doc.descendants(n=>{
    if(n.attrs.wordToc || n.type.name==='referenceField' || n.type.name==='documentField' || (n.type.name==='noteReference' && /^wsNote-/.test(n.attrs.id)))found=true;
    return !found;
  });
  return found;
}
// Resolve all body fields in one read pass. Use physical sheets for
// NUMPAGES, but restart PAGE and bookmark references at the same boundary
// as the header, including markers that share the outer document width.
function updatePageLinks(root: HTMLElement, page: PageSettings) {
  const stack = root.closest<HTMLElement>('.document-stack');
  if (!stack) return;
  const refs = root.querySelectorAll<HTMLElement>('[data-word-reference^="PAGEREF " i]');
  const fields = root.querySelectorAll<HTMLElement>('.document-page-field[data-page-number]');
  if (!refs.length && !fields.length) return;
  const changes: { settings: PageSettings; index: number }[] = [];
  const sections = new Map<HTMLElement, { start: number; origin: number; stride: number; scale: number }>();
  const measure = (owner: HTMLElement, body: HTMLElement, start: number) => {
    const geometry = { start, origin:body.getBoundingClientRect().top,
      stride:(Number(owner.dataset.pageHeight) || 1122.52) + 24, scale:documentScale(body) };
    sections.set(body, geometry);
    return geometry;
  };
  const base = measure(stack, root, 0);
  let before = 0;
  for (const section of root.querySelectorAll<HTMLElement>('.document-section-content')) {
    const body = section.querySelector<HTMLElement>(':scope > .section-editable');
    if (body) measure(section, body, before);
    try { changes.push({ index:before, settings:JSON.parse(section.dataset.sectionContent!) }); }
    catch { /* A newly mounted section will publish its metadata on the next layout. */ }
    before += Number(section.dataset.pages) || 1;
  }
  const index = (element: HTMLElement, marker?: PageSettings) => {
    const body = element.closest<HTMLElement>('.section-editable') ?? root;
    const { origin, start, stride, scale } = sections.get(body) ?? base;
    const rect = element.getBoundingClientRect();
    const edge = marker && marker.breakType !== 'continuous' ? rect.bottom : rect.top;
    const inset = marker ? Number(body.parentElement?.closest<HTMLElement>('[data-margin]')?.dataset.margin) || 0 : 0;
    return start + Math.max(0, Math.floor(((edge - origin) / scale - inset + .5) / stride));
  };
  for (const marker of root.querySelectorAll<HTMLElement>('.section-break[data-section-page]')) {
    try {
      const settings = JSON.parse(marker.dataset.sectionPage!) as PageSettings;
      changes.push({ settings, index:index(marker, settings) });
    } catch { /* Incomplete edit. */ }
  }
  changes.sort((a,b) => a.index - b.index);
  const printed = (el: HTMLElement) => String(printedPageNumber(index(el), page.pageNumberStart, changes));
  const total = String(Number(stack.dataset.pages) || 1);
  const pending = new Map<HTMLElement, string>();
  for (const field of fields)
    if (!field.closest('.section-papers')) pending.set(field, field.dataset.pageNumber === 'NUMPAGES' ? total : printed(field));
  if (refs.length) {
    const locations = new Map<string, string>();
    for (const anchor of root.querySelectorAll<HTMLElement>('[data-docx-bookmark]'))
      locations.set(anchor.dataset.docxBookmark!, printed(anchor));
    for (const ref of refs) {
      const value = locations.get(parseReference(ref.getAttribute(referenceAttribute))?.target || '');
      if (value) pending.set(ref, value);
    }
  }
  for (const [field, value] of pending) if (field.textContent !== value) field.textContent = value;
}

const active=new PluginKey<boolean>('referencesActive');
export const ReferenceField = Node.create({
  name:'referenceField',group:'inline',inline:true,atom:true,
  addAttributes:()=>({code:{default:'',rendered:false},display:{default:'',rendered:false}}),
  addGlobalAttributes:()=>[{types:['paragraph'],attributes:{wordToc:{default:null,keepOnSplit:false,
    parseHTML:el=>tocInfo(el.getAttribute(tocAttribute))?el.getAttribute(tocAttribute):null,
    renderHTML:a=>tocInfo(a.wordToc)?{[tocAttribute]:a.wordToc}:{},
  }}}],
  parseHTML:()=>[{tag:'span['+referenceAttribute+']',getAttrs:(el:HTMLElement)=>{
    const info=parseReference(el.getAttribute(referenceAttribute));
    return info?{code:info.code,display:(el.textContent||'').slice(0,8000)}:false;
  }}],
  renderHTML:({node})=>['span',{[referenceAttribute]:node.attrs.code},node.attrs.display],
  renderText:({node})=>node.attrs.display,
  addNodeView:()=>({node})=>{
    const dom=document.createElement('span');
    dom.setAttribute(referenceAttribute,node.attrs.code);
    dom.textContent=node.attrs.display;
    dom.contentEditable='false';
    return {dom,ignoreMutation:()=>true};
  },
  addKeyboardShortcuts() {
    return { F9:()=>{
      if(!this.editor.isEditable)return false;
      refreshFields(this.editor,documentMetadata.getState(this.editor.state)?.page ?? defaultPage);
      return true;
    }};
  },
  addProseMirrorPlugins:()=>[new Plugin<boolean>({
    key:active,
    state:{
      init:(_,state)=>includesField(state.doc),
      apply:(tr,previous)=>previous || tr.steps.some(step=>'slice' in step && step.slice instanceof Slice &&
        includesField(tr.doc.type.create(null,step.slice.content))),
    },
    appendTransaction(transactions,_,state){
      if(!active.getState(state) || transactions.some(t=>isHistoryTransaction(t) || t.getMeta('studioStructure')) ||
        !transactions.some(t=>t.docChanged && !t.getMeta('appendedTransaction') && t.getMeta('addToHistory')!==false && !t.getMeta('preventUpdate')))return;
      const tr=state.tr.setMeta('studioStructure',true);
      updateNumbers(tr);
      contents(tr,documentMetadata.getState(state)?.page ?? defaultPage);
      return tr.docChanged?tr:undefined;
    },
    props:{handleClick(view,_,e) {
      const field=parseReference((e.target as HTMLElement)?.closest('[data-word-reference]')?.getAttribute(referenceAttribute));
      if (!field || !/\\h\b/i.test(field.switches)) return false;
      const anchor=Array.from(view.dom.querySelectorAll<HTMLElement>('[data-docx-bookmark]')).find(el=>el.dataset.docxBookmark===field.target);
      if (!anchor)return false;
      anchor.scrollIntoView({block:'center'});e.preventDefault();return true;
    }},
    view(view) {
      let frame=0;
      const schedule=()=>{
        if(!active.getState(view.state) || frame)return;
        frame=requestAnimationFrame(()=>{
          frame=0;if(view.dom.isConnected)updatePageLinks(view.dom,documentMetadata.getState(view.state)?.page ?? defaultPage);
        });
      };
      const owner = view.dom.ownerDocument;
      const measured = (event: Event) => { if (event.target instanceof Element && event.target.contains(view.dom)) schedule(); };
      owner.addEventListener('pagecount', measured);
      schedule();
      return {
        update(v, old) {
          if (v.state.doc !== old.doc || documentMetadata.getState(v.state)?.page !== documentMetadata.getState(old)?.page) schedule();
        },
        destroy() { cancelAnimationFrame(frame); owner.removeEventListener('pagecount', measured); },
      };
    },
  })],
});
