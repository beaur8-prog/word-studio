import { expect, test } from '@playwright/test';

test('mixed-size two-line geometry requires measured, authored boundaries on both sides of the column', async ({page}) => {
  await page.goto('/');
  const result = await page.evaluate(async () => {
    const { sourceHwpQuestionPair, projectedHwpQuestionSpacing } = await import('/src/hwp-question-pair.ts');
    const text = 'A heading with an editable continuation';
    const columns = [{x:20,width:280}, {x:320,width:280}];
    const paper = {columns, marginTop:40, marginHeader:0, footerArea:{y:600}};
    const head = {pageIndex:0,x:320,y:100,height:18};
    const following = {pageIndex:1,x:20,y:40,height:18};
    const here = {pageIndex:0,x:320,y:140,height:18};
    const lastCaret = {pageIndex:0,x:343,y:167,height:16};
    const previousTail = {pageIndex:0,x:32,y:582,height:16};
    const tail = {pageIndex:0,x:332,y:582,height:16};
    const firstLine = {textStart:0,width:280,baseline:15,textHeight:18,height:18,spacing:9,verticalPosition:100};
    const lastLine = {textStart:12,width:280,baseline:13,textHeight:16,height:16,spacing:8,verticalPosition:127};
    const finalLine = {...lastLine, textStart:0, verticalPosition:542};
    const props = {lineSpacingType:'Percent',lineSpacing:150, fontLineHeight:false, keepWithNext:false,keepLines:false,
      widowOrphan:false,alignment:'justify',marginRight:0,marginLeft:0,indent:-12,spacingBefore:0,spacingAfter:10};
    let stored = true;
    let controlCount = 0;
    const doc = {
      getParagraphLineMetrics: (_section, n) => JSON.stringify(n===4 ? {stored,controlCount,lines:[firstLine,lastLine]} :
        {stored:true,controlCount:0,lines:[finalLine]}),
      getCursorRect: (_section,n,offset) => JSON.stringify(n===2 ? previousTail : n===3 ? head :
        n===4 ? offset ? lastCaret : here : n===7 ? tail : following),
      getParaPropertiesAt: () => JSON.stringify(props), getPageInfo: () => JSON.stringify(paper),
      getTextRange: () => text,
    };
    const meta = {paragraphs:{'0:3':{columnBreak:true,pageBreak:false},'0:8':{columnBreak:false,pageBreak:true}},warnings:[]};
    const read = () => sourceHwpQuestionPair(doc,0,4,meta,text,27);
    const proof = read()!;
    const good = projectedHwpQuestionSpacing(proof,27,0,75,405);
    const externalEdit = projectedHwpQuestionSpacing(proof,27,0,74,405);
    const wrongText = sourceHwpQuestionPair(doc,0,4,meta,text+'!',27);
    const noExit = sourceHwpQuestionPair(doc,0,4,{...meta,paragraphs:{'0:3':meta.paragraphs['0:3']}},text,27);
    const rejection = [];
    stored = false; rejection.push(!!read()); stored = true;
    controlCount = 1; rejection.push(!!read()); controlCount = 0;
    head.y = 40; rejection.push(!!read()); head.y = 100;
    previousTail.y = 566; rejection.push(!!read()); previousTail.y = 582;
    tail.y = 590; rejection.push(!!read()); tail.y = 582;
    lastCaret.pageIndex = 1; rejection.push(!!read()); lastCaret.pageIndex = 0;
    firstLine.spacing = 8; rejection.push(!!read());
    return {proof,good,externalEdit,wrongText,noExit,rejection};
  });
  expect(result.proof).toMatchObject({width:280,hanging:12,endFont:16,endPitch:24,afterTwips:75});
  expect(result.good).toEqual({line:360,after:120});
  expect([result.externalEdit,result.wrongText,result.noExit]).toEqual([undefined,undefined,undefined]);
  expect(result.rejection).toEqual(Array(7).fill(false));
});

test('two-line projection follows live paragraph text, typography and column measure', async ({page}) => {
  await page.goto('/');
  const result = await page.evaluate(async () => {
    const { measureHwpQuestionPair, questionPairTypography } = await import('/src/hwp-question-pair.ts');
    const { hwpWrapFingerprint } = await import('/src/hwp-text-advances.ts');
    const { paragraphLineOffsets } = await import('/src/paragraph-fragments.ts');
    const group = document.createElement('div');
    group.dataset.columnCount = '2';
    group.style.cssText = 'position:absolute;top:0;left:0;width:400px';
    const p = document.createElement('p');
    p.style.cssText = 'font:16px/26px monospace;text-align:justify;text-indent:-12px;margin:0 0 0 12px;padding:0;direction:ltr';
    p.innerHTML = '<span style="font-size:18px">Lead</span> Some editable words and a final word inside the paragraph.';
    group.append(p); document.body.append(group);
    try {
      let width = 200;
      while (width <= 500) {
        p.style.width = width+'px';
        if (paragraphLineOffsets(p).length === 1) break;
        width+=4;
      }
      const text = p.textContent!, span = p.firstElementChild as HTMLElement;
      const proof = {width:width+12,hanging:12,endFont:16,endPitch:24,afterTwips:75,
        fingerprint:hwpWrapFingerprint(text),typography:questionPairTypography(p)};
      const check = () => measureHwpQuestionPair(p,proof);
      const initial = check(), singles = [initial];
      const unbound = measureHwpQuestionPair(p,{...proof,typography:undefined});
      span.style.fontFamily = 'serif'; singles.push(check()); span.style.removeProperty('font-family');
      span.style.fontSize = '20px'; singles.push(check()); span.style.fontSize='18px';
      span.style.letterSpacing = '1px'; singles.push(check()); span.style.removeProperty('letter-spacing');
      span.dataset.test='paint-only'; singles.push(check()); delete span.dataset.test;
      span.textContent='Else'; singles.push(check()); span.textContent='Lead';
      p.style.width = '900px'; singles.push(check());
      const oneLine = measureHwpQuestionPair(p,{...proof,width:912});
      p.style.width = width+'px'; group.dataset.columnCount='1'; singles.push(check());
      group.dataset.columnCount='2'; singles.push(check());
      return {singles, oneLine, unbound};
    } finally { group.remove(); }
  });
  expect(result.singles).toEqual([true,false,false,false,true,false,false,false,true]);
  expect(result.oneLine).toBe(false);
  expect(result.unbound).toBe(false);
});

test('a page-top pair requires the pressed text tails before the page and before its next column', async ({page}) => {
  await page.goto('/');
  const result = await page.evaluate(async () => {
    const { sourceHwpQuestionPair } = await import('/src/hwp-question-pair.ts');
    const text = 'An editable heading with a mixed-size second line.';
    const page = {columns:[{x:20,width:280}, {x:320,width:280}], marginTop:40, marginHeader:0, footerArea:{y:600}};
    const here = {pageIndex:1,x:20,y:41,height:18}, inside = {pageIndex:1,x:20,y:100,height:18};
    const previous = {pageIndex:0,x:332,y:582,height:16}, last = {pageIndex:1,x:32,y:582,height:16};
    const following = {pageIndex:1,x:320,y:41,height:18};
    const head = {textStart:0,width:280,baseline:15,textHeight:18,height:18,spacing:9,verticalPosition:0};
    const tail = {textStart:15,width:280,baseline:13,textHeight:16,height:16,spacing:8,verticalPosition:27};
    const one = {...tail,textStart:0,verticalPosition:542};
    let lastControls = 0;
    const doc = {
      getParagraphLineMetrics: (_s,n) => JSON.stringify(n===4 || n===5 ? {stored:true,controlCount:0,lines:[head,tail]} :
        {stored:true,controlCount:n===8 ? lastControls : 0,lines:[one]}),
      getCursorRect: (_s,n,i) => JSON.stringify(n===3 ? previous : n===8 ? last : n===9 ? following :
        i ? {pageIndex:1,x:43,y:(n===4 ? here : inside).y+27,height:16} : n===4 ? here : inside),
      getPageInfo: () => JSON.stringify(page), getTextRange: () => text,
      getParaPropertiesAt: () => JSON.stringify({lineSpacingType:'Percent',lineSpacing:150,alignment:'justify',
        marginRight:0,marginLeft:0,indent:-12,spacingBefore:0,spacingAfter:8}),
    };
    const check = (para=4, entry='pageBreak', exit='columnBreak') => !!sourceHwpQuestionPair(doc,0,para,{
      paragraphs:{'0:4':{[entry]:true},'0:9':{[exit]:true}}, warnings:[]},text,27);
    const initial = [check(),check(4,'columnBreak')];
    const negatives = [check(5),check(4,'pageBreak','pageBreak'),check(4,'ordinary')];
    previous.x=32; negatives.push(check()); previous.x=332;
    previous.pageIndex=1; negatives.push(check()); previous.pageIndex=0;
    following.pageIndex=2; negatives.push(check()); following.pageIndex=1;
    here.y=100; negatives.push(check()); here.y=41;
    lastControls=2; negatives.push(check()); lastControls=0;
    page.footerArea.y=620; negatives.push(check());
    return {initial,negatives};
  });
  expect(result.initial).toEqual([true,true]);
  expect(result.negatives).toEqual(Array(9).fill(false));
});
