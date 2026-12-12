import { readFile } from 'node:fs/promises';
import { test, expect } from '@playwright/test';

test('Enter uses the live paragraph after moving out of a table before selectionchange', async ({ page }) => {
  await page.goto('/');
  const editor = page.locator('.document-stack .tiptap');
  const result = await editor.evaluate((el: any) => {
    const ed = el.editor;
    ed.commands.setContent('<table><tbody><tr><td><p>본관 강당</p></td></tr></tbody></table><p>가온학교</p>');
    ed.view.focus();
    const selection = document.getSelection()!;
    ed.commands.setTextSelection(ed.view.posAtDOM(el.querySelector('td p').firstChild, 5));
    // A click followed by Home can precede delivery of selectionchange.
    selection.collapse(el.querySelectorAll('p')[1].firstChild, 0);
    const previous = ed.state.selection.$from.parent.textContent;
    el.dispatchEvent(new KeyboardEvent('keydown', { key: 'Enter', code: 'Enter', keyCode: 13, bubbles: true, cancelable: true }));
    return { previous, blocks: ed.getJSON().content.map((n: any) => n.type), cellParagraphs: el.querySelectorAll('td p').length };
  });
  expect(result.previous).toBe('본관 강당');
  expect(result.blocks).toEqual(['table', 'paragraph', 'paragraph']);
  expect(result.cellParagraphs).toBe(1);
  await page.keyboard.press('ArrowUp');
  await page.keyboard.insertText('문의');
  await expect(editor.locator('td')).toHaveText('본관 강당');
  await expect(editor.locator('p').filter({hasText:'문의'})).toHaveText('문의');
});

test('authored headings, table position and automatic page number survive two DOCX saves', async ({ page }) => {
  await page.goto('/');
  const editor = page.locator('.document-stack .tiptap');
  await editor.evaluate((el: any) => el.editor.commands.setContent(
    '<h1>겨울 작품 전시회 안내</h1><p>학부모님께</p><p>가족과 함께 오세요.</p>' +
    '<h2>관람 일정</h2><table><tr><th><p>날짜</p></th><th><p>장소</p></th></tr>' +
    '<tr><td><p>12월 21일</p></td><td><p>미술실</p></td></tr></table>' +
    '<h3>방문하실 때</h3><p>방문증을 받아 주세요.</p>'));
  const button = (name: string) => page.getByRole('button', {name, exact:true});
  const preview = async () => {
    await button('보기').click();
    await button('인쇄 미리보기').click();
    const sheets = page.locator('.print-page');
    await expect(sheets).toHaveCount(1);
    const result = await sheets.first().evaluate(el => {
      const sheet = el.getBoundingClientRect();
      const mm = 210 / sheet.width;
      const heading = (tag: string) => {
        const h = el.querySelector('.print-content ' + tag)!;
        const text = document.createTreeWalker(h, NodeFilter.SHOW_TEXT).nextNode()!;
        const style = getComputedStyle(text.parentElement!);
        const range = document.createRange();
        range.selectNodeContents(text);
        return { pt: parseFloat(style.fontSize) * .75, bold: Number(style.fontWeight) >= 600,
          color: style.color, y: (range.getBoundingClientRect().top - sheet.top) * mm };
      };
      const footer = el.querySelector('.print-footer')!;
      const text = document.createTreeWalker(footer, NodeFilter.SHOW_TEXT);
      let n = text.nextNode();
      while (n && n.textContent?.trim() !== '1') n = text.nextNode();
      const range = document.createRange();
      range.selectNodeContents(n!);
      return {headings: ['h1','h2','h3'].map(heading),
        bodyColor: heading('p').color,
        headerColor: heading('tr:first-child p').color,
        headerFill: getComputedStyle(el.querySelector('.print-content tr:first-child > :first-child')!).backgroundColor,
        table: (el.querySelector('.print-content table')!.getBoundingClientRect().top - sheet.top) * mm,
        number: (range.getBoundingClientRect().left - sheet.left) * mm};
    });
    await button('편집으로 돌아가기').click();
    return result;
  };
  const original = await preview();
  for (let pass = 0; pass < 2; pass++) {
    const download = page.waitForEvent('download');
    await button('파일').click();
    await page.locator('.backstage-nav').getByRole('button',{name:/Word 문서로 내보내기/}).click();
    const path = (await (await download).path())!;
    await editor.evaluate((el: any) => el.editor.commands.setContent('<p>다시 열기</p>'));
    await page.locator('input[type=file]').first().setInputFiles({
      name:'notice.docx',mimeType:'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
      buffer: await readFile(path),
    });
    await expect(editor).toContainText('관람 일정');
    const current = await preview();
    expect(current.bodyColor).toBe(original.bodyColor);
    expect(current.headerColor).toBe(original.headerColor);
    expect(current.headerFill).toBe(original.headerFill);
    expect(Math.abs(current.table - original.table)).toBeLessThan(1);
    expect(Math.abs(current.number - original.number)).toBeLessThan(1);
    for (const [i,h] of current.headings.entries()) {
      expect(Math.abs(h.y - original.headings[i].y)).toBeLessThan(1);
      expect(h.pt).toBeCloseTo(original.headings[i].pt, 1);
      expect(h.bold).toBeTruthy();
      expect(h.color).toBe(original.headings[i].color);
    }
  }
});
