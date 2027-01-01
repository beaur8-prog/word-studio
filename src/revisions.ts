import { Mark, Node, type Editor } from '@tiptap/core';
import { Fragment, type Node as PMNode } from '@tiptap/pm/model';
import { Plugin, TextSelection, type Transaction, type EditorState } from '@tiptap/pm/state';
import { isHistoryTransaction } from '@tiptap/pm/history';
import { Mapping, ReplaceStep } from '@tiptap/pm/transform';
import { documentMetadata, dispatchHistoryEvent } from './document-history';
import { deletedTextAttribute, deletionAttribute, insertionAttribute, deletionPieces, readRevision, type RevisionInfo } from './revision-data';

export const DeletedText = Node.create({
  name:'deletedText', group:'inline', inline:true, atom:true, selectable:false, draggable:false,
  addAttributes:()=>({
    info:{default:null,rendered:false}, value:{default:'',rendered:false},
  }),
  parseHTML:()=>[{tag:'span['+deletionAttribute+']',getAttrs:el=>{
    const info = el.getAttribute(deletionAttribute);
    let value:unknown;
    try { value=JSON.parse(el.getAttribute(deletedTextAttribute) || 'null'); } catch { return false; }
    return readRevision(info) && typeof value === "string" && value && value.length<=8000 ? {info,value} : false;
  }}],
  // The final view has no text node for deleted glyphs, including when
  // copied to a printer, a plain text search or another file format.
  renderHTML:({node})=>['span',{ [deletionAttribute]:node.attrs.info, [deletedTextAttribute]:JSON.stringify(node.attrs.value),
    hidden:'', 'aria-hidden':'true', contenteditable:'false' }],
  renderText:()=>'',
});

export const Insertion = Mark.create({
  name:'insertion', inclusive:false, priority:102,
  addAttributes:()=>({info:{default:null,rendered:false}}),
  parseHTML:()=>[{ tag:'span['+insertionAttribute+']', consuming:false, getAttrs:(el:HTMLElement)=>{
    const info=el.getAttribute(insertionAttribute);
    return readRevision(info)?{info}:false;
  }}],
  renderHTML:({mark})=>['span',{[insertionAttribute]:mark.attrs.info},0],
  addProseMirrorPlugins() {
    return [new Plugin({
      appendTransaction:trackText,
      props:{
        handleKeyDown(view,event) {
          const state=view.state, { $from,empty }=state.selection;
          if (!empty || event.isComposing || event.altKey || event.metaKey || event.ctrlKey || event.shiftKey ||
              !['Backspace','Delete'].includes(event.key)) return false;
          // Step past invisible deletion anchors. Backspace after a delete
          // must delete the preceding letter, not accept the pending change.
          const direction = event.key === 'Backspace' ? -1 : 1;
          let pos=$from;
          while ((direction<0 ? pos.nodeBefore : pos.nodeAfter)?.type.name==='deletedText')
            pos=state.doc.resolve(pos.pos+direction);
          if (pos.pos!==$from.pos) {
            view.dispatch(state.tr.setSelection(TextSelection.create(state.doc,pos.pos)));
            // Let the standard input method handle graphemes at the new caret.
            return direction < 0 ? !pos.parentOffset : pos.parentOffset===pos.parent.content.size;
          }
          return false;
        },
      },
    })];
  },
});

const author = 'Word Studio';
function revisionAt(node:PMNode|null, deleted:boolean) {
  const value = deleted && node?.type.name==='deletedText' ? node.attrs.info :
    !deleted ? node?.marks.find(m=>m.type.name==='insertion')?.attrs.info : undefined;
  const info = readRevision(value);
  return info && info.author===author && Date.now()-Date.parse(info.date) < 90000 && Date.parse(info.date)<=Date.now() ? value as string : undefined;
}
const newRevision = () => JSON.stringify({id:crypto.randomUUID(),author,date:new Date().toISOString()});

function trackText(transactions:readonly Transaction[], _old:EditorState, state:EditorState) {
  if (!documentMetadata.getState(state)?.wordTrackRevisions || transactions.some(t=>isHistoryTransaction(t))) return null;
  const annotations:{from:number;to:number; removed:Fragment}[]=[];
  // Map each user replace step through the rest of a composite transaction.
  // Paragraph wrapping, metadata edits, undo/redo and review commands never
  // generate a second layer of changes.
  const maps = new Mapping();
  for(const tx of transactions) maps.appendMapping(tx.mapping);
  let index=maps.maps.length;
  for (let i=transactions.length-1;i>=0;i--) {
    const tr=transactions[i];
    const skip = tr.getMeta('studioStructure') || tr.getMeta('addToHistory')===false || tr.getMeta('appendedTransaction');
    for (let j=tr.steps.length-1;j>=0;j--) {
      const step=tr.steps[j];
      index--;
      if (!skip && step instanceof ReplaceStep) {
        const tail=maps.slice(index+1);
        const from=tail.map(step.from,-1), to=tail.map(step.from+step.slice.size,1);
        const source=tr.docs[j];
        const old = source.slice(step.from,step.to).content;
        // Mark-only replacements and automatic block restructuring can
        // also arrive as ReplaceSteps. Do not report text when it did not change.
        if (old.textBetween(0,old.size,'\n')!==step.slice.content.textBetween(0,step.slice.content.size,'\n') ||
            old.firstChild?.type.name==='deletedText') annotations.push({from,to,removed:old});
      }
    }
  }
  if (!annotations.length) return null;
  const tr = state.tr, insertion = state.schema.marks.insertion;
  for (const {from,to,removed} of annotations.sort((a,b)=>b.from-a.from)) {
    if (from > tr.doc.content.size || from < 0 || to < from) continue;
    const at=tr.doc.resolve(from);
    const addInfo=revisionAt(at.nodeBefore,false) || newRevision();
    const change=insertion.create({info:addInfo});
    if (to>from && to<=tr.doc.content.size) {
      tr.doc.nodesBetween(from,to,(node,pos,parent)=>{
        if (node.isText && parent?.type.allowsMarkType(insertion) && !insertion.isInSet(node.marks)) {
          tr.addMark(Math.max(from,pos),Math.min(to,pos+node.nodeSize),change);
        }
      });
    }
    if (!removed.size || !at.parent.inlineContent || !at.parent.type.allowsMarkType(insertion)) continue;
    // Chromium sometimes includes the adjacent hidden anchor in a native
    // backspace replacement. Reuse its revision instead of splitting a word.
    const info=revisionAt(at.nodeAfter,true) || revisionAt(at.nodeBefore,true) ||
      revisionAt(removed.firstChild,true) || revisionAt(removed.lastChild,true) || newRevision();
    const deleted:PMNode[]=[];
    removed.descendants(node=>{
      if (node.type.name==='deletedText') deleted.push(node);
      if (node.isText && !insertion.isInSet(node.marks)) {
        for (const value of deletionPieces(node.text!))
          deleted.push(state.schema.nodes.deletedText.create({info,value},null,at.parent.type.allowedMarks(node.marks)));
      }
    });
    if (!deleted.length) continue;
    tr.insert(from,deleted);
    if (from===to && state.selection.empty && state.selection.from===from)
      tr.setSelection(TextSelection.create(tr.doc,from));
  }
  return tr.docChanged ? tr.setMeta('studioStructure',true) : null;
}

export type ChangeRange = RevisionInfo & {from:number; to:number; text:string; kind:'insert'|'delete'};
export function changeRanges(doc:PMNode) {
  const ranges:ChangeRange[]=[];
  doc.descendants((node,pos)=>{
    const deleted=node.type.name==='deletedText';
    if (!node.isText && !deleted) return;
    const rev=readRevision(deleted ? node.attrs.info : node.marks.find(m=>m.type.name==='insertion')?.attrs.info);
    if (!rev) return;
    const kind=deleted?'delete':'insert', text=deleted ? node.attrs.value : node.text!;
    const last=ranges.at(-1);
    if (last && last.id===rev.id && last.kind===kind && last.to===pos && last.author===rev.author && last.date===rev.date) {
      last.to+=node.nodeSize; last.text+=text;
    } else ranges.push({...rev,from:pos,to:pos+node.nodeSize,text,kind});
  });
  return ranges;
}

export function resolveChanges(editor:Editor, accept:boolean, only?:ChangeRange) {
  if (!editor.isEditable) return 0;
  const {state}=editor, tr=state.tr.setMeta('studioStructure',true);
  const changes=changeRanges(state.doc).filter(r=>!only || (r.id===only.id && r.from===only.from && r.to===only.to && r.text===only.text));
  for (const change of changes.reverse()) {
    const {from,to,kind}=change;
    if (kind==='insert') {
      if (accept) tr.removeMark(from,to,state.schema.marks.insertion);
      else tr.delete(from,to);
    } else if (accept) tr.delete(from,to);
    else {
      const nodes:PMNode[]=[];
      state.doc.nodesBetween(from,to,node=>{
        if (node.type.name==='deletedText') nodes.push(state.schema.text(node.attrs.value,node.marks));
      });
      tr.replaceWith(from,to,Fragment.fromArray(nodes));
    }
  }
  if (tr.docChanged) dispatchHistoryEvent(editor,tr);
  return changes.length;
}
