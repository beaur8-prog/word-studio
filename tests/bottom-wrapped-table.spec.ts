import { test, expect } from '@playwright/test';

test('bottom-wrapped table yields to edited text and drawings and returns when cleared', async ({ page }) => {
  await page.goto('/');
  const states = await page.evaluate(async () => {
    const {layoutTableAnchors} = await import('/src/table-anchor.ts');
    const sheet = document.createElement('div');
    sheet.className = 'print-page';
    sheet.style.cssText = 'position:fixed;inset:0 auto auto 0;width:600px;height:800px';
    sheet.dataset.pageHeight = '800';
    const root = document.createElement('div');
    root.className = 'tiptap print-content';
    root.style.cssText = 'position:absolute;inset:30px';
    sheet.append(root);
    document.body.append(sheet);
    try {
      root.innerHTML = '<p>Body</p><table style="width:180px"><tr><td>Editable note</td></tr></table>';
      const table = root.querySelector('table')!;
      table.dataset.tableAnchor = JSON.stringify({x:330,y:2,bottom:0,overlay:'page-bottom',avoidText:true});
      const active = () => {
        layoutTableAnchors(root);
        return table.classList.contains('table-overlay-active');
      };
      const initial = active();
      const note = table.getBoundingClientRect(), paper = root.getBoundingClientRect();
      const blocker = document.createElement('p');
      blocker.textContent = 'Edited body';
      blocker.style.cssText = `position:absolute;left:${note.x-paper.x}px;top:${note.y-paper.y}px;margin:0`;
      root.append(blocker);
      const withText = active();
      const image = document.createElement('img');
      image.width = 20; image.height = 20;
      blocker.replaceChildren(image);
      const withImage = active();
      blocker.remove();
      const cleared = active();
      return {initial,withText,withImage,cleared,remaining:root.querySelectorAll('table').length,text:table.textContent};
    } finally {sheet.remove();}
  });
  expect(states).toEqual({initial:true,withText:false,withImage:false,cleared:true,remaining:1,text:'Editable note'});
});

test('bottom cell prints verified soft lines and leaves edited paragraphs in natural flow', async ({page}) => {
  await page.goto('/');
  const result = await page.evaluate(async () => {
    const {layoutHwpBottomTableLines} = await import('/src/hwp-bottom-table-lines.ts');
    const {layoutTableAnchors} = await import('/src/table-anchor.ts');
    const {hwpWrapFingerprint} = await import('/src/hwp-text-advances.ts');
    const paper = document.createElement('div');
    paper.className = 'print-page';
    paper.style.cssText = 'position:fixed;top:0;left:0;width:600px;height:800px';
    paper.dataset.pageHeight = '800';
    const sheet = document.createElement('div');
    sheet.className = 'tiptap print-content';
    sheet.style.cssText = 'position:absolute;inset:30px';
    paper.append(sheet); document.body.append(paper);
    try {
      sheet.innerHTML = '<table style="width:200px;border-collapse:collapse"><tr><td><p data-exact-line-height="true" style="font-size:12px;line-height:20px">First <em>second</em></p></td></tr></table>';
      const table = sheet.querySelector('table')!;
      table.dataset.tableAnchor = JSON.stringify({x:300,y:1,bottom:0,overlay:'page-bottom',avoidText:true});
      const paragraph = table.querySelector('p')!;
      paragraph.dataset.hwpCellLine = '1 Percent 12 20 15 20';
      const story = paragraph.textContent!;
      const source = paragraph.innerHTML;
      const width = table.rows[0].cells[0].getBoundingClientRect().width;
      const proof = {fingerprint:hwpWrapFingerprint(story),ends:[5,11],cellWidth:{outer:width,text:width-4}};
      function paint() {
        layoutTableAnchors(sheet);
        layoutHwpBottomTableLines(paper);
        return Array.from(paragraph.querySelectorAll<HTMLElement>('[data-hwp-bottom-line]'), band =>
          [band.textContent, band.style.height]);
      }
      paragraph.dataset.hwpSourceWrap = JSON.stringify(proof);
      const original = paint();
      const preserved = paragraph.textContent === story && !!paragraph.querySelector('em') && !paragraph.querySelector('br');
      paragraph.innerHTML = source + 'x';
      const edited = paint();
      paragraph.innerHTML = source;
      paragraph.dataset.hwpSourceWrap = JSON.stringify({...proof,cellWidth:{outer:width/2,text:width/2-4}});
      const resized = paint();
      paragraph.dataset.hwpSourceWrap = JSON.stringify(proof);
      paragraph.querySelector('em')!.style.fontSize = '35px';
      return {original,preserved,edited,resized,enlarged:paint()};
    } finally {paper.remove();}
  });
  expect(result).toEqual({original:[['First ','20px'],['second','15px']],preserved:true,edited:[],resized:[],enlarged:[]});
});
