import { parseReference, tocInfo } from '../reference-data';

// Keep a real named table-of-contents destination and ordinary hyperlinks in
// HWP. No private payload or executable instruction is carried by the name.
export function markContents(root:HTMLElement) {
  let last='';
  for(const row of root.querySelectorAll<HTMLElement>('p[data-word-toc]')){
    const info=tocInfo(row.dataset.wordToc);
    if(!info || last===info.id)continue;
    last=info.id;
    const start=document.createElement('span');
    start.dataset.docxBookmark='WSTOC_'+info.low+info.high+(info.links?'H':'N')+'_'+crypto.randomUUID().replaceAll('-','').slice(0,18);
    row.prepend(start);
  }
}

function markDigits(p:HTMLElement,begin:number,number:string,code:string) {
  // Character styles can split the label, the spacing and the digits into
  // separate text nodes. Keep all runs outside the number exactly in place.
  const walker=document.createTreeWalker(p,NodeFilter.SHOW_TEXT);
  while(walker.nextNode()){
    const text=walker.currentNode as Text;
    if(begin>=text.length){begin-=text.length;continue;}
    if(!text.data.startsWith(number,begin) || text.parentElement?.closest('a,[data-word-reference]'))return false;
    const field=document.createElement('span');
    field.dataset.wordReference=code;field.textContent=number;
    const digits=begin?text.splitText(begin):text;
    if(digits.length>number.length)digits.splitText(number.length);
    digits.replaceWith(field);
    return true;
  }
  return false;
}

// The native viewer omits standalone PICTURE/TABLE counters outside a
// drawing's caption. Keep visible digits. Promote them to a live sequence
// only at an unambiguous, authored caption destination on the way back.
export function restoreHancomReferences(root:HTMLElement) {
  const targets=new Map<string,string>(), seen=new Set<string>();
  for(const anchor of root.querySelectorAll<HTMLElement>('[data-docx-bookmark]')){
    const name=anchor.dataset.docxBookmark || '';
    if(!/^WS[HC]_[a-f0-9]{32}$/.test(name))continue;
    if(seen.has(name)){targets.delete(name);continue;}
    seen.add(name);
    const p=anchor.closest<HTMLElement>('p,h1,h2,h3,h4,h5,h6');
    if(!p)continue;
    const label=p.textContent||'';
    if(name.startsWith('WSH_')){
      if(p.tagName.startsWith('H') || p.dataset.wordOutlineLevel!=null)targets.set(name,label.trim());
      continue;
    }
    const match=/^((?:그림|표|수식)[ \u00a0]+)([1-9]\d{0,6})(?!\d)/.exec(label);
    if(!match || !markDigits(p,match[1].length,match[2],'SEQ '+match[1].trim()+' \\* ARABIC'))continue;
    targets.set(name,match[0]);
  }
  let toc:string|undefined;
  const rows=root.querySelectorAll<HTMLElement>('p,h1,h2,h3,h4,h5,h6');
  for(const row of rows){
    const anchor=row.querySelector<HTMLElement>('[data-docx-bookmark^="WSTOC_"]');
    if(anchor){
      const start=/^WSTOC_([1-9])([1-9])([HN])_([a-f0-9]{18})$/.exec(anchor.dataset.docxBookmark||'');
      if(start && start[2]>=start[1]){
        const code='TOC \\o "'+start[1]+'-'+start[2]+'"'+(start[3]==='H'?' \\h':'')+' \\z \\u';
        toc=JSON.stringify({id:'toc_'+start[4],code});
      }
    }
    if(!toc)continue;
    const ref=row.querySelector<HTMLElement>('[data-word-reference^="PAGEREF "]');
    const target=parseReference(ref?.dataset.wordReference)?.target;
    if(!target || !targets.has(target) || !row.querySelector('[data-docx-tab]') ||
      !/^TOC ?[1-9]$/i.test(row.dataset.wordParagraphStyleName||'')){toc=undefined;continue;}
    row.dataset.wordToc=toc;
    anchor?.remove();
  }
  for (const link of root.querySelectorAll<HTMLAnchorElement>('a[href^="#WS"]')){
    const name=link.getAttribute('href')!.slice(1);
    if(!targets.has(name) || link.closest('[data-word-toc]') || targets.get(name)!==link.textContent ||
      link.querySelector('img,br,[data-word-reference],[data-docx-bookmark]'))continue;
    const span=document.createElement('span');
    span.dataset.wordReference='REF '+name+' \\h';
    span.textContent=link.textContent;
    span.style.cssText=link.querySelector<HTMLElement>('span[style]')?.style.cssText||'';
    link.replaceWith(span);
  }
}
