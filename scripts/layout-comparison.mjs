// Inputs include normalized text only while the probe is running. Reports
// use source positions, not excerpts. Repeated labels cannot earn a match.
export const normalize = text => (text || '').normalize('NFKC').replace(/[\s\u0000-\u001f\u00ad\u200b\u2060\ufeff\ufffc]/gu,'');
// Character positions are compared at the first visible character. A
// whitespace-only run may become part of its neighbour during a DOCX save.
// The viewer indexes Unicode scalars. DOM Range indexes UTF-16 code units.
export function firstVisible(text) {
  for (let offset = 0; offset < text.length;) {
    const char = String.fromCodePoint(text.codePointAt(offset));
    if (normalize(char)) return offset;
    offset += char.length;
  }
  return text.length;
}
export function visibleRunX(run) {
  const first = firstVisible(run.text);
  if (first === run.text.length) return null;
  if (first === 0) return run.x;
  const distance = run.charX?.[Array.from(run.text.slice(0,first)).length];
  return Number.isFinite(distance) && Number.isFinite(run.x) ? run.x + distance : null;
}
const mm = n => Math.round(n*25.4/96*1000)/1000;
const stats = values => {
  if(!values.length)return {measured:0,mean:null,p95:null,max:null};
  values.sort((a,b)=>a-b);
  return {measured:values.length,mean:mm(values.reduce((a,b)=>a+b,0)/values.length),
    p95:mm(values[Math.ceil(values.length*.95)-1]),max:mm(values.at(-1))};
};
const same=(a,b)=>a.length===b.length && a.every((x,i)=>x===b[i]);
const delta=(a,b)=>Number.isFinite(a)&&Number.isFinite(b)?Math.abs(a-b):null;
function indexParagraphs(list) {
  const out=new Map();
  for(const entry of list){
    const key=(entry.inCell?'cell:':'body:')+entry.text;
    out.set(key,out.has(key)?null:entry);
  }
  return out;
}
function pageSet(paragraph){return [...new Set(paragraph.lines.map(row=>row.page))];}
function lineEnds(paragraph){
  let total=0;
  return paragraph.lines.map(line=>total+=line.text.length);
}
function compareParagraphs(before,after) {
  const source=indexParagraphs(before),actual=indexParagraphs(after);
  const dx=[],dy=[],offsets=[],checks=[];
  let sourceDuplicates=0,outputDuplicates=0,missing=0,matched=0,pages=0,wraps=0,textPresent=0,changedCell=0;
  const counts=new Map(),allText=new Set(after.map(p=>p.text));
  for(const p of after)counts.set(p.text,(counts.get(p.text)||0)+1);
  for(const p of before){
    if(counts.get(p.text)>0){counts.set(p.text,counts.get(p.text)-1);textPresent++;}
    const key=(p.inCell?'cell:':'body:')+p.text;
    const entry={key:p.key,cell:p.inCell,sourcePages:pageSet(p)};
    checks.push(entry);
    if(!source.get(key)){sourceDuplicates++;entry.status='repeated-source';continue;}
    const other=actual.get(key);
    if(!other){
      if(other===null){outputDuplicates++;entry.status='repeated-output';}
      else if(allText.has(p.text)){changedCell++;entry.status='changed-container';}
      else{missing++;entry.status='unmatched';}
      continue;
    }
    matched++;
    entry.status='matched';
    entry.outputPages=pageSet(other);
    entry.samePages=same(entry.sourcePages,entry.outputPages);
    const a=lineEnds(p),b=lineEnds(other);
    entry.sameWrap=same(a,b);
    if(!entry.sameWrap){
      const index=a.findIndex((end,i)=>end!==b[i]);
      entry.lineCounts=[a.length,b.length];
      entry.firstChangedLine=(index<0?a.length:index)+1;
    }
    if(entry.samePages)pages++;
    if(entry.sameWrap)wraps++;
    const mixed=p.lines.length===1 && other.lines.length===1 &&
      Number.isFinite(p.lines[0].imageBaseline) && Number.isFinite(other.lines[0].imageBaseline);
    if (mixed) entry.verticalMetric='inline-image-baseline';
    const x=delta(p.lines[0].x,other.lines[0].x);
    const y=mixed ? delta(p.lines[0].imageBaseline,other.lines[0].imageBaseline) : delta(p.lines[0].y,other.lines[0].y);
    if(entry.sourcePages[0]===entry.outputPages[0] && x!=null && y!=null){
      dx.push(x);dy.push(y);offsets.push(Math.hypot(x,y));
      entry.shiftMm=mm(Math.hypot(x,y));
      entry.deltaMm=[mm(other.lines[0].x-p.lines[0].x),mm(mixed ? other.lines[0].imageBaseline-p.lines[0].imageBaseline : other.lines[0].y-p.lines[0].y)];
    }
  }
  return {source:before.length,output:after.length,textPresent,matched,sourceDuplicates,outputDuplicates,missing,changedCell,
    samePages:pages,sameWrap:wraps,startShiftMm:stats(offsets),horizontalMm:stats(dx),verticalMm:stats(dy),checks};
}

// Recover a partial comparison when a single table is added, omitted or
// split. Never choose the nearest box in the OTHER document: that would
// bias the layout error downwards. Resolve a paragraph inside its own
// painted grid first, then use unique text to establish a bijection.
function tableOwners(tables) {
  const pages=new Map();
  for(const table of tables)for(const frame of table.fragments){
    if(!pages.has(frame.page))pages.set(frame.page,[]);
    pages.get(frame.page).push({frame,table});
  }
  return function owner(paragraph){
    const line=paragraph.lines[0];
    if(!line || !Number.isFinite(line.x) || !Number.isFinite(line.y))return;
    const x=line.x+.1,y=line.y+(line.h>0?line.h/2:.1);
    const inside=r=>x>=r.x && x<r.x+r.w && y>=r.y && y<r.y+r.h;
    // For nested grids take the innermost cell only. Intersecting
    // floating grids with no containment are not evidence of a match.
    let current;
    for(const {frame,table} of pages.get(line.page)??[]){
      if(!inside(frame))continue;
      const cell=frame.cells.find(inside);
      if(!cell)continue;
      if(current && current.table!==table){
        const encloses=(a,b)=>a.x<=b.x && a.y<=b.y && a.x+a.w>=b.x+b.w && a.y+a.h>=b.y+b.h;
        if(encloses(cell,current.cell)===encloses(current.cell,cell))return;
        if(encloses(cell,current.cell))continue;
      }
      current={table,cell};
    }
    return current;
  };
}

function pairTables(source,actual) {
  if(source.tables.length===actual.tables.length)
    return source.tables.map((t,i)=>[t,actual.tables[i],'order']);
  const findBefore=tableOwners(source.tables),findAfter=tableOwners(actual.tables);
  const unique=indexParagraphs(source.paragraphs),target=indexParagraphs(actual.paragraphs);
  const forward=new Map(),reverse=new Map();
  const witness=(map,from,to)=>{
    if(!map.has(from))map.set(from,to);
    else if(map.get(from)!==to)map.set(from,null);
  };
  for(const [key,p] of unique){
    if(!p?.inCell || !target.get(key))continue;
    const a=findBefore(p),b=findAfter(target.get(key));
    if(!a || !b)continue;
    witness(forward,a.table,b.table);
    witness(reverse,b.table,a.table);
  }
  const matched=[];
  for(const t of source.tables){
    const u=forward.get(t);
    if(u && reverse.get(u)===t)matched.push([t,u,'unique-cell-text']);
  }
  return matched;
}

function compareTables(before,after,pairs) {
  const entries=[],tableErrors=[],cellErrors=[];
  let equalSplit=0,spanMatches=0,cellMatches=0,cellSamePage=0;
  const countCells=rows=>rows.reduce((n,row)=>n+row.fragments.reduce((total,f)=>total+f.cells.length,0),0);
  const comparable=before.length===after.length;
  const edge=(a,b)=>Math.max(Math.abs(a.x-b.x),Math.abs(a.y-b.y),Math.abs(a.x+a.w-b.x-b.w),Math.abs(a.y+a.h-b.y-b.h));
  const cells=fragments=>{
    const list=new Map(),seen=new Map();
    for(const f of fragments)for(const c of f.cells){
      const base=c.row+':'+c.col, order=seen.get(base)||0;
      seen.set(base,order+1);
      list.set(base+':'+order,{...c,page:f.page});
    }
    return list;
  };
  for(const [t,u,pairing] of pairs){
    const sourcePages=t.fragments.map(f=>f.page),outputPages=u.fragments.map(f=>f.page);
    const source=cells(t.fragments),output=cells(u.fragments);
    const info={key:t.key,outputKey:u.key,pairing,sourcePages,outputPages,sameSplit:same(sourcePages,outputPages)&&source.size===output.size,
      cells:[],sourceCells:source.size,outputCells:output.size,edgeMm:[]};
    entries.push(info);
    t.fragments.forEach((fragment,k)=>{
      const to=u.fragments[k];
      if(to?.page!==fragment.page)return;
      const d=edge(fragment,to);
      if(Number.isFinite(d)){tableErrors.push(d);info.edgeMm.push(mm(d));}
    });
    for(const [key,c] of source){
      const target=output.get(key);
      const cell={key,sourcePage:c.page,outputPage:target?.page??null,matched:!!target};
      info.cells.push(cell);
      if(!target){info.sameSplit=false;continue;}
      cellMatches++;
      cell.sameSpan=c.rowSpan===target.rowSpan && c.colSpan===target.colSpan;
      if(cell.sameSpan)spanMatches++;
      if(c.page!==target.page){info.sameSplit=false;continue;}
      cellSamePage++;
      const d=edge(c,target);
      if(Number.isFinite(d)){
        cellErrors.push(d);cell.edgeMm=mm(d);
        cell.deltaMm=[mm(target.x-c.x),mm(target.y-c.y),mm(target.w-c.w),mm(target.h-c.h)];
      }
    }
    if(info.sameSplit)equalSplit++;
  }
  const left=new Set(entries.map(t=>t.key)),right=new Set(entries.map(t=>t.outputKey));
  return {source:before.length,output:after.length,comparable,matchedTables:entries.length,
    unmatchedSource:before.filter(t=>!left.has(t.key)).map(t=>t.key),
    unmatchedOutput:after.filter(t=>!right.has(t.key)).map(t=>t.key),sameSplit:equalSplit,edgeMm:stats(tableErrors),
    sourceCells:countCells(before),outputCells:countCells(after),matchedCells:cellMatches,sameSpan:spanMatches,
    cellSamePage,cellEdgeMm:stats(cellErrors),checks:entries};
}
// Match an unambiguous owner first. The Hancom paint tree can draw a
// background picture before an earlier inline one. A missing picture must
// not cause the remaining image coordinates to be compared one slot off.
function pictureOwners(layout) {
  const paragraphs = new Map(layout.paragraphs.map(p => [p.key, p]));
  const byText = indexParagraphs(layout.paragraphs);
  const owners = new Map();
  for (const picture of layout.pictures ?? []) {
    const p = paragraphs.get(picture.owner);
    if (!p) continue;
    const id = (p.inCell ? 'cell:' : 'body:') + p.text;
    if (byText.get(id) === p) owners.set(id, owners.has(id) ? null : picture);
  }
  return owners;
}

function comparePictures(source, actual) {
  const before = source.pictures ?? [], after = actual.pictures ?? [];
  const pairs = new Map(), used = new Set();
  if (before.length && after.length) {
    const candidates = pictureOwners(actual);
    for (const [id, original] of pictureOwners(source)) {
      const painted = candidates.get(id);
      if (original && painted) {
        pairs.set(original, painted);
        used.add(painted);
      }
    }
  }
  const fallback = before.length === after.length ? after.filter(p => !used.has(p)) : [];
  let index = 0, matched = 0, samePages = 0, sameWrap = 0, sameContainer = 0;
  const shifts = [], sizes = [], checks = [];
  for (const p of before) {
    const entry = { key:p.key, sourcePage:p.page, sourceWrap:p.wrap };
    checks.push(entry);
    const q = pairs.get(p) ?? fallback[index++];
    if (!q) continue;
    matched++;
    entry.match = pairs.has(p) ? 'paragraph' : 'order';
    entry.outputPage = q.page;
    entry.outputWrap = q.wrap;
    entry.sameContainer = p.inCell === q.inCell;
    if (entry.sameContainer) sameContainer++;
    if (p.wrap === q.wrap) sameWrap++;
    const size = Math.max(Math.abs(p.w - q.w), Math.abs(p.h - q.h));
    sizes.push(size);
    entry.sizeMm = mm(size);
    entry.sizeDeltaMm = [mm(q.w-p.w),mm(q.h-p.h)];
    if (p.page === q.page) {
      samePages++;
      const distance = Math.hypot(p.x-q.x, p.y-q.y);
      shifts.push(distance);
      entry.shiftMm = mm(distance);
      entry.deltaMm = [mm(q.x-p.x),mm(q.y-p.y)];
    }
  }
  return {source:before.length, output:after.length, matched, samePages, sameWrap, sameContainer,
    startShiftMm:stats(shifts), sizeMm:stats(sizes), checks};
}

export function compareLayouts(source,actual) {
  const dimensions=[],insets=[],sheets=[];
  for(const [i,s] of source.sheets.entries()){
    const a=actual.sheets[i];if(!a)break;
    const difference=Math.max(Math.abs(s.width-a.width),Math.abs(s.height-a.height));
    dimensions.push(difference);
    const sheet={page:i+1,sizeMm:mm(difference)};
    if([s,a].every(item=>item.margins?.length===4 && item.margins.every(Number.isFinite))){
      const sides=a.margins.map((v,j)=>v-s.margins[j]);
      const max=Math.max(...sides.map(Math.abs));
      insets.push(max);
      sheet.marginMm=mm(max);
      sheet.marginDeltaMm=sides.map(mm);
    }
    sheets.push(sheet);
  }
  return {sourcePages:source.sheets.length,outputPages:actual.sheets.length,
    pageDelta:actual.sheets.length-source.sheets.length,paperSizeMm:stats(dimensions),bodyMarginMm:stats(insets),sheets,
    pictures:comparePictures(source,actual),
    paragraphs:compareParagraphs(source.paragraphs,actual.paragraphs),tables:compareTables(source.tables,actual.tables,pairTables(source,actual))};
}
export function failedChecks(result,options) {
  const failed=[];
  if(Math.abs(result.pageDelta)>options.maxPages)failed.push('page-count');
  if(result.paperSizeMm.max>options.tolerance)failed.push('paper-size');
  if(result.bodyMarginMm?.max>options.tolerance)failed.push('body-margins');
  const p=result.paragraphs,t=result.tables;
  if(p.matched<Math.ceil(p.source*options.coverage/100))failed.push('paragraph-coverage');
  if(p.samePages!==p.matched)failed.push('paragraph-pages');
  if(p.sameWrap!==p.matched)failed.push('line-breaks');
  if(p.textPresent!==p.source || p.source!==p.output)failed.push('paragraph-text');
  if(p.startShiftMm.max>options.tolerance)failed.push('paragraph-offset');
  if(!t.comparable || t.sameSplit!==t.source)failed.push('table-pages');
  if(t.sameSpan!==t.sourceCells || t.outputCells!==t.sourceCells)failed.push('cell-structure');
  if(t.edgeMm.max>options.tolerance || t.cellEdgeMm.max>options.tolerance)failed.push('table-edges');
  const pic=result.pictures;
  if(pic){
    if(pic.matched!==pic.source || pic.matched!==pic.output)failed.push('picture-count');
    if(pic.samePages!==pic.matched)failed.push('picture-pages');
    if(pic.sameWrap!==pic.matched || pic.sameContainer!==pic.matched)failed.push('picture-flow');
    if(pic.startShiftMm.max>options.tolerance || pic.sizeMm.max>options.tolerance)failed.push('picture-geometry');
  }
  return failed;
}

// Compare fixed keys against a previous report rather than allowing a gain on
// a different page to cancel out the loss of a formerly correct paragraph.
export function regressions(base,now,tolerance) {
  const lost=[];
  if(Math.abs(now.pageDelta)>Math.abs(base.pageDelta))lost.push('page-count');
  if(now.paperSizeMm.max>base.paperSizeMm.max+tolerance)lost.push('paper-size');
  for(const [i,old] of (base.sheets??[]).entries()){
    const sheet=now.sheets?.[i];
    if(old.marginMm!=null && sheet && (sheet.marginMm==null || sheet.marginMm>old.marginMm+tolerance))
      lost.push('page-'+old.page+':margin');
  }
  if(now.paragraphs.textPresent<base.paragraphs.textPresent)lost.push('paragraph-text');
  if(now.paragraphs.output-now.paragraphs.textPresent>base.paragraphs.output-base.paragraphs.textPresent)lost.push('extra-paragraphs');
  const index=new Map(now.paragraphs.checks.map(p=>[p.key,p]));
  for(const p of base.paragraphs.checks){
    if(p.status!=='matched')continue;
    const n=index.get(p.key);
    if(n?.status!=='matched')lost.push(p.key+':missing');
    else{
      if(p.samePages && !n.samePages)lost.push(p.key+':page');
      if(p.sameWrap && !n.sameWrap)lost.push(p.key+':wrap');
      if(p.shiftMm!=null && (n.shiftMm==null || n.shiftMm>p.shiftMm+tolerance))lost.push(p.key+':offset');
    }
  }
  const tables=new Map(now.tables.checks.map(t=>[t.key,t]));
  if(Math.abs(now.tables.output-now.tables.source)>Math.abs(base.tables.output-base.tables.source))lost.push('table-count');
  if(Math.abs(now.tables.outputCells-now.tables.sourceCells)>Math.abs(base.tables.outputCells-base.tables.sourceCells))lost.push('cell-count');
  for(const t of base.tables.checks){
    const n=tables.get(t.key);
    if(!n){lost.push(t.key+':table-missing');continue;}
    if(t.sameSplit && !n.sameSplit)lost.push(t.key+':split');
    if(t.edgeMm.some((distance,i)=>n.edgeMm[i]==null || n.edgeMm[i]>distance+tolerance))lost.push(t.key+':edges');
    const cells=new Map(n.cells.map(c=>[c.key,c]));
    for(const c of t.cells)if(c.matched){
      const next=cells.get(c.key);
      if(!next?.matched || (c.sameSpan && !next.sameSpan) || (c.sourcePage===c.outputPage && next.sourcePage!==next.outputPage) ||
        (c.edgeMm!=null && (next.edgeMm==null || next.edgeMm>c.edgeMm+tolerance)))lost.push(t.key+':cell:'+c.key);
    }
  }
  if(base.pictures && now.pictures){
    const images=new Map(now.pictures.checks.map(p=>[p.key,p]));
    if(Math.abs(now.pictures.output-now.pictures.source)>Math.abs(base.pictures.output-base.pictures.source))
      lost.push('picture-count');
    for(const p of base.pictures.checks)if(p.match){
      const n=images.get(p.key);
      if(!n?.match)lost.push(p.key+':missing');
      else{
        if(p.sourcePage===p.outputPage && n.sourcePage!==n.outputPage)lost.push(p.key+':page');
        if(p.sourceWrap===p.outputWrap && n.sourceWrap!==n.outputWrap || p.sameContainer && !n.sameContainer)lost.push(p.key+':flow');
        if(n.sizeMm>p.sizeMm+tolerance || p.shiftMm!=null && n.shiftMm>p.shiftMm+tolerance)lost.push(p.key+':geometry');
      }
    }
  }
  return lost;
}
