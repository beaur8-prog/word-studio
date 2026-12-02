const {test} = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const ts = require('typescript');
function load(file) {
  const source = ts.transpileModule(fs.readFileSync(file,'utf8'), {
    compilerOptions:{module:ts.ModuleKind.CommonJS,target:ts.ScriptTarget.ES2022},
  }).outputText;
  const m={exports:{}};
  new Function('require','module','exports',source)(name=>load(path.resolve(path.dirname(file),name+'.ts')),m,m.exports);
  return m.exports;
}
const hwp=path.resolve(__dirname,'../src/hwp');
const {sourceJoinedColumnMetrics}=load(path.join(hwp,'source-mixed-latin.ts'));
const {restoreScriptFonts}=load(path.join(hwp,'script-fonts.ts'));

function fixture({section=7,paragraph=146,rate=-8,face='Times New Roman'}={}) {
  const fonts=['Georgia',face], chunks=['7. ','A fern ','\u00a0'.repeat(4),' bud',' grows tall.'];
  const text=chunks.join(''), starts=chunks.map((_,i)=>chunks.slice(0,i).join('').length);
  const shapes=chunks.map((chunk,i)=>({start:starts[i],end:starts[i]+chunk.length,
    charShapeId:i,fonts,base:i===0?1400:1000,baseTracking:i===2?rate:0,
    tracking:[null,i===4?0:-2],sizes:[0,12],widths:[90,0]}));
  const blankEm=10*4/3, pitch=blankEm*.9/2*(1+rate/100);
  const xy=[[30,100,13],[43,100,26],[69,100,pitch*4],[69+pitch*4,100,15],[38,120,63]];
  const fontSpace=Array(chunks.length).fill(false);
  const layout=chunks.map((chunk,i)=>{
    const charX=[0];
    for(const c of chunk)charX.push(charX.at(-1)+(c===' '?8:4.5));
    return {secIdx:section,paraIdx:paragraph,charStart:starts[i],text:chunk,charShapeId:i,x:xy[i][0],y:xy[i][1],w:xy[i][2],
      h:i===2?blankEm:16,fontSize:i===2?blankEm:16,ratio:i===2?.9:1,fontFamily:i===0||i===2?fonts[0]:face,
      charX,bold:false,italic:false,underline:i===2,strikethrough:false,letterSpacing:i===4?0:-.32};
  });
  const page={marginTop:75,marginHeader:5,columns:[{x:30,width:100},{x:150,width:100}]};
  const lines={stored:true,controlCount:0,lines:[{width:100,textStart:0,verticalPosition:20},{width:100,textStart:starts[4],verticalPosition:40}]};
  const doc={getPageInfo:()=>JSON.stringify(page),getPageTextLayout:()=>JSON.stringify({runs:layout}),getParagraphLineMetrics:()=>JSON.stringify(lines)};
  const key=i=>({id:250+i,stableSourceKey:`section:${section}/para:${paragraph}/char:${starts[i]}`,utf16Range:{start:0,end:chunks[i].length}});
  const box=i=>({x:xy[i][0],y:xy[i][1],width:xy[i][2],height:blankEm});
  const textOp=i=>({type:'textRun',text:chunks[i],source:key(i),bbox:box(i),rotation:0,isVertical:false,projectionKind:'verbatim'});
  const blank={...textOp(2),paintStyle:{fontFamily:fonts[0],fontSize:blankEm,ratio:.9,bold:false,italic:false,
    underline:'bottom',underlineShape:0,strikethrough:false,superscript:false,subscript:false}};
  const underline={type:'textDecoration',source:key(2),bbox:box(2),decoration:{kind:'underline',underline:'bottom',shape:0,
    rotation:0,isVertical:false,ratio:.9,fontSize:blankEm,positionsComplete:true,positions:[0,1,2,3,4].map(i=>pitch*i)}};
  const ops=[textOp(1),blank,underline,textOp(3)];
  const read=()=>sourceJoinedColumnMetrics(doc)(2,section,paragraph,-8,text,shapes,fontSpace,()=>({ops}));
  return {read,layout,shapes,page,lines,ops,fontSpace,text,chunks,starts};
}

test('matched ordinary spaces, Latin text and a tracked answer keep distinct editable marks',()=>{
  for(const address of [{section:7,paragraph:146},{section:1,paragraph:291}]) {
    const f=fixture(address), result=f.read();
    assert.deepEqual(result.fields.get(f.shapes[2]),{sizePt:10,trackingPt:-.35});
    // The final line witnesses 6pt spaces at 12pt. The printed Word face has
    // 3pt spaces. Add the 3pt difference to the original Latin tracking.
    const at=i=>result.latin.find(r=>r.start<=i&&i<r.end);
    assert.equal(at(f.text.indexOf('fern')-1).spaceTwips,55);
    assert.equal(at(f.text.indexOf('fern')).tracking,-.25);
    assert.equal(at(f.text.indexOf('tall')-1).spaceTwips,60);
    assert.equal(at(f.text.indexOf('tall')).tracking,0);
    const html='<p>'+f.chunks.slice(0,2).join('')+'<u>'+f.chunks[2]+'</u>'+f.chunks.slice(3).join('')+'</p>';
    const resultHtml=restoreScriptFonts(html,f.text,f.shapes,true,undefined,result.fields,result.latin);
    assert.equal(resultHtml.replace(/<[^>]*>/g,''),f.text);
    assert.match(resultHtml,/letter-spacing:-0\.25pt;[^>]*data-hwp-word-space=\"24 -5 55\"> <\/span>/);
    assert.match(resultHtml,/letter-spacing:0pt;[^>]*data-hwp-word-space=\"24 0 60\"> <\/span>/);
    assert.match(resultHtml,/letter-spacing:-0\.35pt;[^>]*>\u00a0{4}<\/span>/);
  }
});

test('missing or contradictory physical witnesses leave the ordinary conversion in effect',()=>{
  assert.equal(fixture({rate:0}).read(),undefined);
  assert.equal(fixture({face:'Another Face'}).read(),undefined);
  for(const alter of [
    f=>{f.shapes[0].base=1000},f=>{f.layout[1].charShapeId++},f=>{f.page.columns.pop()},
    f=>{f.layout[0].parentParaIdx=15},f=>{f.lines.lines[1].width-=5},f=>{f.layout[4].x+=2},
    f=>{f.fontSpace[4]=true},f=>{f.layout[4].bold=true},f=>{f.layout[4].charX[7]+=1},
    f=>{f.layout[4].charX.pop()},f=>{f.shapes[4].tracking[1]=-2;f.layout[4].letterSpacing=-.32},
    f=>{f.ops[3].bbox.x+=2},f=>{f.ops[2].source.id++},f=>{f.ops[2].decoration.positions[2]+=.5},
    f=>{f.ops[2].decoration.positionsComplete=false},f=>{f.ops.splice(0,1)},f=>{f.ops.push(f.ops[2])},
  ]){
    const f=fixture();alter(f);assert.equal(f.read(),undefined,String(alter));
  }
  const f=fixture();f.fontSpace[1]=true;
  const result=f.read();
  assert.equal(result.latin.find(r=>r.start<=f.starts[1]+1 && r.end>f.starts[1]+1).tracking,-.25);
});

test('editable word-space provenance requires its original font, size and current standard tracking',()=>{
  const {activeHwpWordSpace, hwpWordSpace}=load(path.join(hwp,'../hwp-word-space.ts'));
  const encoded='24 -7 55';
  assert.equal(activeHwpWordSpace(encoded,'"Times New Roman"','12pt','-0.35pt')?.expanded,55);
  assert.equal(activeHwpWordSpace(encoded,'Times New Roman','16px','2.75pt',true)?.base,-7);
  for (const value of [null,{},'24 -7 900','24 -7 -7','241 -7 55','24 -121 -60','<span>'])
    assert.equal(hwpWordSpace(value),undefined);
  for (const [face,size,tracking,saved] of [
    ['Arial','12pt','-0.35pt',false],['Times New Roman','13pt','-0.35pt',false],
    ['Times New Roman','12pt','0.95pt',true],['Times New Roman','12pt','0.95pt',false],
    ['Times New Roman','12pt','2.75pt',false],
  ]) assert.equal(activeHwpWordSpace(encoded,face,size,tracking,saved),undefined);
  assert.equal(activeHwpWordSpace(null,'Times New Roman','12pt','2.75pt',true),undefined);
  assert.equal(activeHwpWordSpace(encoded,'Times New Roman','12pt','-0.35pt',false,83),undefined);
});
