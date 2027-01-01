import { parseArgs } from 'node:util';
import { writeFile, mkdir, readdir, lstat } from 'node:fs/promises';
import { createReadStream, existsSync } from 'node:fs';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import { createHash } from 'node:crypto';
import { createServer } from 'vite';
import { chromium } from '@playwright/test';
import { modelLabels, editedProperties } from './layout-structure.mjs';
import { regressions } from './layout-comparison.mjs';
import { baselineKey, indexBaseline, startReport } from './layout-report.mjs';

const root=fileURLToPath(new URL('..',import.meta.url));
const {values:flags,positionals}=parseArgs({allowPositionals:true,options:{
  help:{type:'boolean',short:'h'},out:{type:'string'},formats:{type:'string',default:'hwpx,hwp'},
  demo:{type:'boolean'},'round-trip':{type:'boolean'},baseline:{type:'string'},strict:{type:'boolean'},'strict-drift':{type:'boolean'},anonymous:{type:'boolean'},
  'max-pages':{type:'string',default:'0'},'tolerance-mm':{type:'string',default:'1'},
  'min-coverage':{type:'string',default:'90'},'timeout-ms':{type:'string',default:'600000'},
}});
const help=[
  'npm run audit:layout -- <파일/폴더...> [--out 새결과폴더] [--formats hwpx,hwp]',
  'npm run audit:layout -- --demo [--strict] [--baseline 이전결과/report.json]',
  '  --round-trip 한글 입력도 첫 DOCX를 두 번 한글로 왕복 (--formats로 선택)',
  '  --strict-drift 각 파일 형식의 1차 저장에서 2차 저장으로 편집 속성이 바뀌면 실패',
  '  --max-pages 0 --tolerance-mm 1 --min-coverage 90 --anonymous --timeout-ms 600000',
  'HWP/HWPX 원본 뷰어 ↔ 편집본 및 DOCX 1·2차 저장, DOCX 인쇄 ↔ 한글 왕복을 로컬에서 비교합니다.',
  '오류나 기준 대비 회귀가 있으면 종료 코드 1입니다. --strict는 허용치 초과에도 실패합니다.',
].join('\n');
if(flags.help || (!positionals.length && !flags.demo)){console.log(help);process.exit(flags.help?0:2);}
const formats=[...new Set(flags.formats.toLowerCase().split(','))];
const options={formats,strictDrift:!!flags['strict-drift'],anonymous:!!flags.anonymous,roundTrip:!!flags['round-trip'],tolerance:+flags['tolerance-mm'],maxPages:+flags['max-pages'],coverage:+flags['min-coverage']};
const timeout=+flags['timeout-ms'];
if(!formats.every(x=>x==='hwp'||x==='hwpx') || !Number.isInteger(options.maxPages) || options.maxPages<0 ||
  !Number.isFinite(options.tolerance) || options.tolerance<0 || !(options.coverage>=0 && options.coverage<=100) ||
  !Number.isSafeInteger(timeout) || timeout<1000 || timeout>2147483647)throw Error(help);
const out=path.resolve(flags.out||path.join(root,'analysis','layout-'+new Date().toISOString().replace(/[:.]/g,'-')));
const previous = flags.baseline ? await indexBaseline(flags.baseline) : undefined;
const pending = new Set(previous?.keys);
const files=new Map();
const allowed=file=>!path.basename(file).startsWith('~$') && /\.(?:hwpx?|docx)$/i.test(file);
async function gather(file,base){
  const stat=await lstat(file);
  if(stat.isSymbolicLink() || file===out)return;
  if(stat.isDirectory()){
    for(const child of (await readdir(file)).sort()){
      if(child.startsWith('.') || child==='node_modules')continue;
      await gather(path.join(file,child),base);
    }
  } else if(stat.isFile() && allowed(file))files.set(file,{name:path.relative(base,file),size:stat.size});
}
for(const item of positionals)await gather(path.resolve(item),path.dirname(path.resolve(item)));
if(flags.demo)files.set('',{name:'demo.docx',demo:true});
if(!files.size)throw Error('측정할 문서가 없습니다.');
for(const name of ['report.json','report.md','report.json.partial'])if(existsSync(path.join(out,name)))throw Error('기존 보고서를 보존하려면 새 --out 폴더를 지정하세요.');
await mkdir(out,{recursive:true,mode:0o700});
async function sha256(file) {
  const hash=createHash('sha256');
  for await(const chunk of createReadStream(file))hash.update(chunk);
  return hash.digest('hex');
}
const report={schema:1,coordinates:'first-visible',generatedAt:new Date().toISOString(),platform:process.platform,options,files:[],missingBaseline:[]};
const safe=value=>String(value).replace(/[|\r\n<>\\[\]\x00-\x1f]/g,' ');
const fraction=(n,d)=>d?n+'/'+d:'—';
const metric=n=>n==null?'—':n.toFixed(2);
function markdown(){
  const text=[
    '# 로컬 문서 레이아웃 검사','',
    ...(options.roundTrip ? ['한글 입력은 원본을 처음 저장한 DOCX(docx-1)에서 다시 한글로 내보내는 왕복 2회를 포함합니다. 예를 들어 hwpx-2는 두 번째 HWPX, hwpx-docx-2는 그 파일을 다시 DOCX로 저장한 결과입니다. 각 단계는 처음 입력한 원본과 비교합니다.', ''] : []),
    report.generatedAt+' · '+report.platform+' · Chromium '+report.browser,'',
    '한글 형식의 기준은 내장 HWP 뷰어이고, DOCX의 기준은 Word Studio 인쇄입니다. 외부 Word와 한컴오피스는 측정하지 않았습니다.',
    '동일한 본문 또는 셀 안에서 공백을 제외한 텍스트가 양쪽에 한 번씩 나타나는 문단만 위치와 줄바꿈을 비교했습니다. 반복 문구와 미대응 문단은 일치로 세지 않습니다.',
    '시작점은 같은 쪽에서 공백과 제어 문자를 제외한 첫 글자 영역의 좌상단을 비교합니다. 큰 인라인 그림이 있는 한 줄 문단의 세로 위치는 원본과 결과의 글자 기준선을 모두 확인한 경우 그 기준선으로 비교합니다. 표 개수가 같으면 순서대로, 다르면 양방향으로 한 표만 가리키는 고유 셀 문구로 대응합니다. 셀은 행·열·반복 순번으로 대조합니다. 셀 경계는 네 변 중 최대 오차입니다.',
    '허용치로 쪽수 차이 '+options.maxPages+'쪽, 위치 '+options.tolerance+'mm, 최소 문단 대응률 '+options.coverage+'%를 사용했습니다.',
    '','| 문서 | 단계 | 쪽수 | 대응/원본 | 같은 쪽/대응 | 같은 줄바꿈/대응 | 시작점 p95 (mm) | 같은 분할/표 | 같은 병합/셀 | 셀 경계 p95 (mm) | 회귀 |',
    '| --- | --- | ---: | ---: | ---: | ---: | ---: | ---: | ---: | ---: | ---: |',
  ];
  for(const doc of report.files){
    if(doc.error){text.push('| '+safe(doc.name)+' | 실패 | — | — | — | — | — | — | — | — | — |');continue;}
    for(const fault of doc.failures??[])
      text.push('| '+safe(doc.name)+' | '+safe(fault.stage)+' 실패 | — | — | — | — | — | — | — | — | — |');
    for(const r of doc.records){
      const c=r.comparison,p=c.paragraphs,t=c.tables;
      text.push('| '+[safe(doc.name),r.stage,c.sourcePages+' → '+c.outputPages,fraction(p.matched,p.source),
        fraction(p.samePages,p.matched),fraction(p.sameWrap,p.matched),metric(p.startShiftMm.p95),fraction(t.sameSplit,t.source),
        fraction(t.sameSpan,t.sourceCells),metric(t.cellEdgeMm.p95),r.regressionCount??'—'].join(' | ')+' |');
    }
  }
  const papers=[];
  for(const file of report.files)for(const record of file.records??[]){
    const c=record.comparison;
    papers.push('| '+[safe(file.name),record.stage,c.bodyMarginMm.measured,metric(c.paperSizeMm.max),
      metric(c.bodyMarginMm.p95),metric(c.bodyMarginMm.max)].join(' | ')+' |');
  }
  if(papers.length)text.push('','## 용지와 본문 여백','',
    '같은 순번의 쪽끼리 용지 크기와 본문 영역의 네 여백을 비교합니다. 여백은 쪽마다 최대 절대 차이를 사용합니다. report.json의 marginDeltaMm은 왼쪽·위·오른쪽·아래 순서의 결과 값에서 원본 값을 뺀 값입니다.',
    '','| 문서 | 단계 | 비교한 쪽 | 최대 용지 차이 (mm) | 여백 p95 (mm) | 최대 여백 차이 (mm) |',
    '| --- | --- | ---: | ---: | ---: | ---: |',...papers);
  const pictures=[];
  for(const file of report.files){
    for(const record of file.records??[]){
      const p=record.comparison.pictures;
      if(!p.source&&!p.output)continue;
      pictures.push('| '+[safe(file.name),record.stage,p.source+' → '+p.output,p.matched,
        fraction(p.samePages,p.matched),fraction(p.sameWrap,p.matched),metric(p.startShiftMm.max),metric(p.sizeMm.max)].join(' | ')+' |');
    }
  }
  if(pictures.length)text.push('','## 본문과 표의 그림','',
    '내용이 고유한 문단에 그림이 하나씩 있으면 그 문단으로 연결합니다. 그림 수가 같을 때에만 나머지를 표시 순서로 대조합니다. 위치는 같은 쪽의 좌상단 거리, 크기는 너비와 높이 중 더 큰 차이입니다. 그림 내용의 일치 여부는 판정하지 않습니다.',
    '','| 문서 | 단계 | 그림 수 | 대응 | 같은 쪽 | 같은 배치 방식 | 최대 위치 차이 (mm) | 최대 크기 차이 (mm) |',
    '| --- | --- | ---: | ---: | ---: | ---: | ---: | ---: |',...pictures);
  const properties=[];
  for(const doc of report.files)for(const row of doc.records??[]){
    const current=row.comparison.editable;
    if(!current)continue;
    const change=row.driftFromSaveOne?.editable;
    const items=change&&editedProperties(change);
    const unchanged=(key)=>{
      const metric=current[key];
      return metric?metric.equal+'/'+metric.source+(metric.extra?' (+'+metric.extra+')':''):'—';
    };
    properties.push('| '+[safe(doc.name),row.stage,...['styles','typefaces','indents','spacing','margins','links'].map(unchanged),
       items?items.map(k=>modelLabels[k]+' '+(change[k].changed+change[k].missing+change[k].extra)).join(', ')||'없음':'—'].join(' | ')+' |');
  }
  if(properties.length)text.push('','## 편집 속성 및 반복 저장','',
    '첫 입력을 편집 모델로 연 시점과 각 저장본을 다시 연 시점의 속성을 비교합니다. 한글 원본을 처음 읽을 때 생긴 손실은 이 표에서 측정되지 않습니다.',
    '앞의 여섯 열은 일치/원본 수이고 괄호 안은 새 항목 수입니다. 문단은 본문·셀별 같은 텍스트의 출현 순서, 셀은 중첩 경로와 행·셀 순번으로 연결합니다. 절대 길이는 1/20pt 단위로 반올림합니다. 글자 서식은 글꼴·크기·색·자간·장평과 주요 강조 서식을 비교합니다.',
    '맨 끝 열은 같은 형식의 1차 저장과 2차 저장 사이에서 값이 바뀌었거나 대응하지 않은 항목 수입니다. 문구나 표 구조가 바뀌면 같은 서식도 미대응으로 집계될 수 있습니다. 자세한 구분은 JSON의 editable에 기록됩니다.',
    '','| 문서 | 단계 | 문단 스타일 | 글자 서식 | 들여쓰기 | 문단 간격 | 셀 여백 | 링크 | 1차 대비 변경·누락·추가 |',
    '| --- | --- | ---: | ---: | ---: | ---: | ---: | ---: | --- |',...properties);
  text.push('','## 확인할 항목','');
  for(const doc of report.files){
    if(doc.error)text.push('- '+safe(doc.name)+' · '+safe(doc.error));
    if(doc.missingStages?.length)text.push('- '+safe(doc.name)+' · 이전 보고서의 측정 단계 '+doc.missingStages.length+'개 누락');
    for(const fault of doc.failures??[])
      text.push('- '+safe(doc.name)+' · '+safe(fault.stage)+' · '+safe(fault.message)+' (이 단계에 의존하는 후속 측정 생략)');
    for(const r of doc.records??[]){
      const d=r.driftFromSaveOne,p=r.comparison.paragraphs,t=r.comparison.tables;
      if(r.issues.length || r.regressionCount || d)
        text.push('- '+safe(doc.name)+' · '+r.stage+' · '+(r.issues.join(', ')||'허용 범위 이내')+
          ' · 문단 미대응 '+(p.source-p.matched)+'개 · 대응 표 '+t.matchedTables+'/'+t.source+'개 · 셀 수 '+t.sourceCells+' → '+t.outputCells+
          (d?' · 1차 저장 대비 '+d.sourcePages+' → '+d.outputPages+'쪽, 동일 줄바꿈 '+fraction(d.paragraphs.sameWrap,d.paragraphs.matched):'')+
          (r.regressionCount?' · 이전 보고서 대비 회귀 '+r.regressionCount+'개':''));
    }
  }
  if(report.missingBaseline.length)text.push('- 이전 보고서에서 다시 측정되지 않은 원본 '+report.missingBaseline.length+'개');
  text.push('','원본과 변환 결과의 SHA-256, 문단·셀·그림별 위치 차이와 미대응 항목은 같은 폴더의 report.json에 기록했습니다.','');
  return text.join('\n');
}

const server=await createServer({root,mode:'development',server:{host:'127.0.0.1',port:5274,strictPort:false,watch:null,hmr:false},
  logLevel:'error'});
let browser,writer;
try{
  await server.listen();
  const origin='http://127.0.0.1:'+server.httpServer.address().port;
  try{browser=await chromium.launch({channel:process.env.PLAYWRIGHT_CHANNEL||'chrome'});}
  catch(error){if(process.env.PLAYWRIGHT_CHANNEL)throw error;browser=await chromium.launch();}
  report.browser=browser.version();
  writer = await startReport(path.join(out,'report.json'),report);
  for(const [file,source] of files){
    let context, timer;
    const result={name:flags.anonymous?'doc-'+(report.files.length+1)+path.extname(source.name):source.name};
    report.files.push(result);
    try{
      if(source.size>128*1024*1024)throw Error('입력 문서가 128 MiB를 초과합니다.');
      if(source.demo)result.fixture='demo-v1';
      const initialHash=source.demo?undefined:await sha256(file);
      console.log('['+report.files.length+'/'+files.size+'] '+safe(result.name));
      context=await browser.newContext({serviceWorkers:'block',viewport:{width:1440,height:1000}});
      await context.route('**/*',route=>{
        const url=new URL(route.request().url());
        return url.origin===origin || ['data:','blob:'].includes(url.protocol)?route.continue():route.abort();
      });
      const page=await context.newPage();
      let lostFont=false;
      page.on('response',response=>{
        if(response.request().resourceType()==='font' && response.status()>=400)lostFont=true;
      });
      const execute=async()=>{
        await page.goto(origin+'/');
        await page.evaluate(()=>{
          const input=document.createElement('input');input.type='file';input.id='layout-audit-file';
          input.hidden=true;document.body.append(input);
        });
        if(file)await page.locator('#layout-audit-file').setInputFiles(file);
        return page.evaluate(async opt=>{
          const probe=await import('/scripts/layout-regression-probe.js');
          const file=document.getElementById('layout-audit-file').files[0]??await probe.demoInput();
          return probe.measureDocument(file,opt);
        },options);
      };
      Object.assign(result,await Promise.race([execute(),new Promise((_,reject)=>{
        timer=setTimeout(()=>reject(Error('문서 측정 시간 제한을 초과했습니다.')),timeout);
      })]));
      if(lostFont)throw Error('로컬 글꼴을 읽지 못해 비교할 수 없습니다.');
      if(file && (result.sha256!==initialHash || result.sha256!==await sha256(file)))throw Error('측정 중 원본이 바뀌었습니다.');
      if(result.failures?.length){
        process.exitCode=1;
        for(const {stage,message} of result.failures)console.error('  '+safe(stage)+' · '+safe(message));
      }
      const key=baselineKey(result);
      const old=await previous?.lookup(key);
      if(old){
        pending.delete(key);
        if(old.error || !old.records)throw Error('이전 보고서에 성공한 측정이 없습니다.');
        const stages=new Map(old.records.map(r=>[r.stage,r.comparison]));
        for(const stage of result.records){
          if(stages.has(stage.stage))stage.regressions=regressions(stages.get(stage.stage),stage.comparison,options.tolerance);
          stages.delete(stage.stage);
        }
        if(stages.size){
          process.exitCode=1;
          result.missingStages=[...stages.keys()];
          console.error('  이전 보고서의 측정 단계 '+stages.size+'개가 누락되었습니다.');
        }
      }
      if(result.records.some(r=>r.regressions?.length || (flags.strict && r.issues.length) || (options.strictDrift && r.issues.some(code=>code.startsWith('drift-')))))process.exitCode=1;
      console.log('  '+result.sourcePages+'쪽 → '+result.records.map(r=>r.stage+' '+r.comparison.outputPages).join(' · '));
    }catch(error){
      process.exitCode=1;
      result.error=flags.anonymous?'문서 측정 실패':String(error.message||error).split('\n')[0].slice(0,400);
      console.error('  '+safe(result.error));
    }finally{clearTimeout(timer);if(context)await context.close().catch(()=>{});}
    await writer.record(result);
  }
  report.missingBaseline=[...pending];
  if(report.missingBaseline.length)process.exitCode=1;
  await writer.finish(report.missingBaseline);
  await writeFile(path.join(out,'report.md'),markdown(),{mode:0o600,flag:'wx'});
  console.log('Layout report · '+out);
} finally{await writer?.close();await browser?.close();await server.close();}
