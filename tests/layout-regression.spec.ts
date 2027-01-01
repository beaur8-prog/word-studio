import { readFileSync } from 'node:fs';
import { test, expect } from '@playwright/test';

test('two native round trips retain one wide table and all fixed paragraph pages', async ({ page }) => {
  await page.goto('/');
  const report = await page.evaluate(async () => {
    const { demoInput, measureDocument } = await import('/scripts/layout-regression-probe.js');
    return measureDocument(await demoInput(), {formats:['hwpx','hwp'], tolerance:1, maxPages:0, coverage:90});
  });
  expect(report.sha256).toMatch(/^[a-f0-9]{64}$/);
  expect(report.records).toHaveLength(8);
  for (const row of report.records) {
    expect(row.sha256).toMatch(/^[a-f0-9]{64}$/);
    expect(row.comparison).toMatchObject({pageDelta:0, paragraphs:{matched:101,samePages:101,sameWrap:101},
      tables:{source:1,output:1,sameSplit:1,sourceCells:102,sameSpan:102}});
    expect(row.comparison.tables.cellEdgeMm.p95).toBeLessThan(.8);
    if (row.stage.endsWith('-2')) {
      expect(row.driftFromSaveOne.paragraphs).toMatchObject({matched:101,samePages:101,sameWrap:101});
      expect(row.driftFromSaveOne.tables.sameSplit).toBe(1);
    }
  }
});

test('viewer row cuts with no stored line hints survive DOCX editing and two saves', async ({ page }) => {
  await page.goto('/');
  const report = await page.evaluate(async () => {
    const { measureDocument } = await import('/scripts/layout-regression-probe.js');
    const { parseDocumentHtml } = await import('/src/extensions.ts');
    const { exportEditableHwp } = await import('/src/hwp/editing.ts');
    const rows=Array.from({length:54}, (_,i) => '<tr data-row-split="allow" style="height:45px"><td colwidth="170"><p>ROW' +
      (i+1) + '</p></td><td colwidth="260"><p>본문 내용 ' + (i+1) + '</p></td></tr>').join('');
    const html='<p style="margin-left:22px;text-indent:13px">처음</p>' +
      '<table style="margin-left:12px;margin-bottom:12px"><tr><th colwidth="170"><p>열 이름</p></th><th colwidth="260"><p>상세 항목</p></th></tr>' +
      rows + '</table><p>마지막</p>';
    const doc={format:'word-studio',version:1,title:'page cuts',comments:[],updatedAt:new Date().toISOString(),
      page:{size:'A4',orientation:'portrait',margin:20,header:'',footer:'',pageNumbers:false},content:parseDocumentHtml(html)};
    const saved=await exportEditableHwp(doc,'hwpx');
    return measureDocument(new File([saved.blob],'grid.hwpx'), {roundTrip:true,formats:['hwpx','hwp'],tolerance:1,maxPages:0,coverage:90});
  });
  expect(report.records.map((r:any)=>r.stage)).toEqual(['editable','docx-1','docx-2',
    'hwpx-1','hwpx-docx-1','hwpx-2','hwpx-docx-2','hwp-1','hwp-docx-1','hwp-2','hwp-docx-2']);
  for (const row of report.records) {
    expect(row.comparison).toMatchObject({sourcePages:3,pageDelta:0,paragraphs:{matched:112,samePages:112,sameWrap:112},
      tables:{source:1,output:1,sameSplit:1,sourceCells:114,sameSpan:114}});
    expect(row.comparison.tables.cellEdgeMm.p95,row.stage).toBeLessThan(.8);
    if (row.stage.endsWith('-2')) expect(row.driftFromSaveOne).toMatchObject({
      pageDelta:0,paragraphs:{matched:112,samePages:112,sameWrap:112},tables:{sameSplit:1,sameSpan:114}
    });
  }
});

for (const name of ['06-image.hwp', '07-image.hwpx']) {
  test(name + ' audit compares physical body margins and five picture flows without document contents', async ({page}) => {
    await page.goto('/');
    const report=await page.evaluate(async ({raw,name})=>{
      const {measureDocument}=await import('/scripts/layout-regression-probe.js');
      const bytes=Uint8Array.from(atob(raw), c=>c.charCodeAt(0));
      return measureDocument(new File([bytes],name),{formats:[],tolerance:1,maxPages:0,coverage:90});
    },{raw:readFileSync('tests/fixtures/hwp/public/'+name).toString('base64'),name});
    for(const {comparison:c} of report.records){
      expect(c.pictures).toMatchObject({source:5,output:5,matched:5,samePages:5,sameContainer:5,sameWrap:5});
      expect(c.pictures.startShiftMm.max).toBeLessThan(.1);
      expect(c.pictures.sizeMm.max).toBeLessThan(.1);
      expect(c.pictures.checks.map((p:any)=>p.sourceWrap)).toEqual(['topAndBottom','square','inFrontOfText','behindText','inline']);
      expect(c.bodyMarginMm.measured).toBe(5);
      expect(c.bodyMarginMm.max).toBeLessThan(.1);
      expect(c.sheets.every((s:any)=>s.marginDeltaMm.length===4)).toBe(true);
      expect(JSON.stringify(c)).not.toContain('base64');
    }
  });
}

test('an isolated return writer failure keeps both DOCX measurements and independent HWP results', async ({page})=>{
  await page.goto('/');
  const summary=await page.evaluate(async data=>{
    const { measureDocument } = await import('/scripts/layout-regression-probe.js');
    const { exportEditableHwp } = await import('/src/hwp/editing.ts');
    const file=new File([Uint8Array.from(atob(data),ch=>ch.charCodeAt(0))],'example.hwp');
    const options={formats:['hwpx','hwp'],roundTrip:true,anonymous:true,tolerance:1,maxPages:0,coverage:90};
    let firstDocx;
    const result=await measureDocument(file,options,{native:(doc:any,format:string)=>{
      if(format==='hwpx'){firstDocx=doc;throw Error('private_path');}
      if(firstDocx && firstDocx!==doc)throw Error('wrong input');
      firstDocx=undefined;
      return exportEditableHwp(doc,format);
    }});
    let called=0;
    const blocked=await measureDocument(file,options,{word:()=>{throw Error('initial');}, native:()=>{called++;throw Error('must not start');}});
    return {stages:result.records.map(r=>r.stage),failures:result.failures,blocked:blocked.failures,called};
  },readFileSync('tests/fixtures/hwp/reader.hwp').toString('base64'));
  expect(summary.stages).toEqual(['editable','docx-1','docx-2','hwp-1','hwp-docx-1','hwp-2','hwp-docx-2']);
  expect(summary.failures).toMatchObject([{stage:'hwpx-1',message:'측정 실패'}]);
  expect(summary.blocked).toMatchObject([{stage:'docx-1',message:'측정 실패'}]);
  expect(summary.called).toBe(0);
});
