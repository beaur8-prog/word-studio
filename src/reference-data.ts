// Only passive, in-document fields are accepted. No dynamic instructions,
// include-text, external files, links to network resources or field nesting.
export const referenceAttribute = 'data-word-reference';
export const tocAttribute = 'data-word-toc';
export type ReferenceCode = {kind:'SEQ'|'REF'|'PAGEREF'; target:string; switches:string; code:string};
const targetPattern = /^[\p{L}_][\p{L}\p{N}_.-]{0,99}$/u;
export function parseReference(input:unknown):ReferenceCode|undefined {
  if(typeof input!=='string' || input.length>400) return;
  const match=/^\s*(SEQ|REF|PAGEREF)\s+(?:"([^"]+)"|([^\s\\"]+))(.*)$/i.exec(input);
  if(!match) return;
  const target=match[2]||match[3], kind=match[1].toUpperCase() as ReferenceCode['kind'];
  if(!targetPattern.test(target))return;
  const switches=match[4].trim().replace(/\s+/g,' ');
  if(switches && !(kind==='SEQ' ?
    /^(?:\\(?:[cn]|[rs] \d{1,7}|\* (?:arabic|roman|alphabetic|mergeformat|charformat))(?: |$))+$/i :
    /^(?:\\(?:h|\* (?:mergeformat|charformat))(?: |$))+$/i).test(switches))return;
  return {kind,target,switches,code:kind+' '+target+(switches?' '+switches:'')};
}

export function parseTocInstruction(code:unknown) {
  if(typeof code!=='string' || code.length>256) return;
  const normalized=code.trim().replace(/\s+/g,' ');
  if (!/^TOC(?: \\(?:o "[1-9]-[1-9]"|[hzu]|\* MERGEFORMAT))*$/i.test(normalized)) return;
  const range=/\\o "([1-9])-([1-9])"/i.exec(normalized);
  const low=range ? +range[1]:1, high=range ? +range[2]:3;
  if(high>=low) return {code:normalized,low,high,links:/\\h\b/i.test(normalized)};
}
export function tocInfo(input:unknown) {
  if (typeof input!=='string'||input.length>640) return;
  try{
    const {id,code}=JSON.parse(input);
    const info=parseTocInstruction(code);
    if (typeof id==='string' && /^[a-z0-9_-]{1,72}$/i.test(id) && info)return {id,...info};
  }catch{ /* Unknown paragraph metadata. */ }
}

export function sequenceNumber(n:number,options:string) {
  const fmt=/\\\* (roman|alphabetic)\b/i.exec(options)?.[1];
  if(!fmt || !Number.isInteger(n) || n<1 || n>3999)return String(n);
  let value='';
  if(fmt.toLowerCase()==='roman'){
    for(const [number,letter] of [[1000,'M'],[900,'CM'],[500,'D'],[400,'CD'],[100,'C'],[90,'XC'],[50,'L'],[40,'XL'],[10,'X'],[9,'IX'],[5,'V'],[4,'IV'],[1,'I']] as const)
      while(n>=number){value+=letter;n-=number;}
  }else value=String.fromCharCode(65+(n-1)%26).repeat(Math.ceil(n/26));
  return fmt===fmt.toLowerCase()?value.toLowerCase():value;
}

/** Detach only outer TOC controls. The cached paragraphs, hyperlinks,
 * tab leaders and nested page references stay in normal document order. */
export function extractWordContents(body:Document,w:string) {
  const entries=new WeakMap<Element,string>();
  let pending:{parent:Element; start:Element; code:string; depth:number; runs:Element[]; separated:boolean; valid:boolean}|undefined;
  let serial=0;
  for(const p of Array.from(body.getElementsByTagNameNS(w,'p'))) {
    if(!p.parentElement) continue;
    if(pending && p.parentElement!==pending.parent) pending=undefined;
    for(const run of Array.from(p.children)) {
      if(run.namespaceURI!==w || run.localName!=='r')continue;
      for(const node of Array.from(run.children)) {
        if(node.namespaceURI!==w||node.localName==='rPr')continue;
        const kind=node.localName==='fldChar'&&node.getAttributeNS(w,'fldCharType');
        if(kind==='begin'){
          if(pending){pending.depth++;continue;}
          pending={parent:p.parentElement,start:p,code:'',depth:1,runs:[run],separated:false,valid:true};
        }else if(!pending) continue;
        else if(kind==='end'){
          if(--pending.depth>0)continue;
          const field=pending;
          pending=undefined;
          const code=parseTocInstruction(field.code)?.code;
          if(!field.valid || !field.separated || !code) continue;
          field.runs.push(run);
          if(field.runs.some(r=>Array.from(r.children).some(n=>!['rPr','fldChar','instrText'].includes(n.localName)))) continue;
          const rows:Element[]=[];
          for(let cursor:Element|null=field.start;cursor && cursor.localName==='p' && rows.length<10000;cursor=cursor.nextElementSibling){
            rows.push(cursor); if(cursor===p)break;
          }
          if(rows.at(-1)!==p)continue;
          const descriptor=JSON.stringify({id:'toc_'+serial++,code});
          for(const paragraph of rows)entries.set(paragraph,descriptor);
          for(const part of field.runs)part.remove();
        }else if(pending.depth===1 && !pending.separated){
          if(kind==='separate') pending.separated=true;
          else if(node.localName==='instrText' && pending.code.length<=256)pending.code+=node.textContent||'';
          else pending.valid=false;
          pending.runs.push(run);
        }
      }
    }
  }
  return entries;
}
