// Revision metadata is a bounded scalar in the portable editor schema.
export const insertionAttribute = 'data-word-insertion';
export const deletionAttribute = 'data-word-deletion';
export const deletedTextAttribute = 'data-word-deleted-text';
export type RevisionInfo = {id:string; author:string; date:string};

export function readRevision(value:unknown): RevisionInfo | undefined {
  if (typeof value !== 'string' || value.length > 1800) return;
  try {
    const {id, author, date} = JSON.parse(value);
    if (typeof id === 'string' && /^[a-zA-Z0-9_-]{1,96}$/.test(id) && typeof author === 'string' &&
        author.length <= 256 && !/[\x00-\x1f\x7f]/.test(author) &&
        typeof date === 'string' && (!date || (date.length <= 48 && Number.isFinite(Date.parse(date))))) return {id,author,date};
  } catch { /* Ignore foreign markup, never evaluate it. */ }
}

export function deletionPieces(text:string) {
  const result:string[]=[];
  for(let i=0;i<text.length;) {
    let end=Math.min(text.length,i+8000);
    if (end < text.length && /[\ud800-\udbff]/.test(text[end-1])) end--;
    result.push(text.slice(i,end)); i=end;
  }
  return result;
}

/** Unwrap only editable inline Word revisions. A paragraph-mark revision is
 * not a text run. Leave it to the original-file guard, never invent text. */
export function inlineWordRevisions(body:Document, w:string) {
  const changes=new WeakMap<Element,{encoded:string; deleted:boolean}>();
  let supported=0, unsupported=0;
  for(const rev of Array.from(body.getElementsByTagNameNS(w,'*')).filter(n=>n.localName==='ins'||n.localName==='del')) {
    const deleted=rev.localName==='del', name=deleted?'delText':'t';
    const runs=Array.from(rev.children);
    const parent=rev.parentElement;
    if (!parent || parent.namespaceURI !== w || !['p','hyperlink','smartTag','sdtContent'].includes(parent.localName) ||
        !runs.length || !runs.every(n=>n.namespaceURI===w && n.localName==='r' &&
          Array.from(n.children).every(c=>c.namespaceURI===w && (c.localName==='rPr' || c.localName===name)) &&
          n.getElementsByTagNameNS(w,name).length)) {
      unsupported++;
      continue;
    }
    const sourceDate=rev.getAttributeNS(w,'date') || '';
    const author=(rev.getAttributeNS(w,'author')||'').replace(/[\x00-\x1f\x7f]/g,'').slice(0,256);
    const encoded=JSON.stringify({id:'docx-'+supported++,author,
      date:Number.isFinite(Date.parse(sourceDate)) ? new Date(sourceDate).toISOString() : ''});
    for (const run of runs) {
      if (deleted) for (const t of Array.from(run.getElementsByTagNameNS(w,'delText'))) {
        const plain=body.createElementNS(w,'w:t');
        plain.setAttributeNS('http://www.w3.org/XML/1998/namespace','xml:space','preserve');
        plain.textContent=t.textContent;
        t.replaceWith(plain);
      }
      changes.set(run,{encoded,deleted});
    }
    rev.replaceWith(...runs);
  }
  return {changes,supported,unsupported};
}
