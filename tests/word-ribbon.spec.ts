import { test, expect, type Page } from '@playwright/test';

const button = (page: Page, name: string) => page.getByRole('button', { name, exact: true });
const editor = (page: Page) => page.locator('.document-stack .tiptap');
const search = (page: Page) => page.getByRole('combobox', { name: '명령 검색' });

async function start(page: Page, platform = 'win32') {
  await page.addInitScript(platform => {
    (window as any).wordDesktop = {
      platform, readRecovery: async () => [], saveRecovery: async () => true,
      onMenu: () => () => {}, setTheme: () => {},
    };
  }, platform);
  await page.goto('/');
  await expect(editor(page)).toBeVisible();
}

test('Windows title, quick access preferences, style choices and caption buttons fit a resized window', async ({ page }) => {
  await page.emulateMedia({ colorScheme: 'light' });
  await start(page);
  await expect(page.locator('html')).toHaveAttribute('data-chrome', 'light');
  const quick = page.getByRole('group', { name: '빠른 실행 도구 모음', exact: true });
  await button(page, '빠른 실행 도구 모음 사용자 지정').click();
  for (const name of ['새 문서', '파일 열기', '인쇄 미리보기']) {
    const check = quick.getByRole('button', { name, exact: true });
    await check.click();
    await expect(check).toHaveAttribute('aria-pressed', 'true');
  }
  await page.keyboard.press('Escape');
  const title = page.getByRole('textbox', { name: '문서 제목' });
  await title.fill('우리 부서의 다음 연도 업무 계획 및 분기별 보고서 최종 수정본'.repeat(3));
  await title.press('Enter');
  await expect(editor(page)).toBeFocused();
  for (const width of [1536, 1366, 1280, 1100, 973, 920, 840, 800]) {
    await page.setViewportSize({ width, height: 720 });
    const size = await page.evaluate(() => {
      const get = (selector: string) => document.querySelector<HTMLElement>(selector)!;
      const rect = (selector: string) => get(selector).getBoundingClientRect();
      const choices = [...document.querySelectorAll<HTMLElement>('.style-choice')].filter(b => b.clientWidth);
      return {
        gap: rect('.command-box').left - rect('.document-title').right,
        caption: innerWidth - rect('.topbar > .icon-button').right,
        scroll: get('.ribbon').scrollWidth - get('.ribbon').clientWidth,
        fits: choices.length > 0 && choices.every(b => b.firstElementChild!.clientWidth <= b.clientWidth),
      };
    });
    expect(size.gap, String(width)).toBeGreaterThanOrEqual(0);
    expect(size.caption, String(width)).toBeGreaterThanOrEqual(149);
    expect(size.scroll, String(width)).toBe(0);
    expect(size.fits, String(width)).toBe(true);
    await button(page, '명령 검색 열기').click({ trial: true });
  }
  await button(page, '스타일 더 보기').click();
  await page.locator('.style-more .popover').getByText('제목 3').click();
  await expect(editor(page).locator('h3')).toHaveCount(1);
  await button(page, '화면 테마 전환').click();
  await expect(page.locator('html')).toHaveAttribute('data-chrome', 'dark');
  await page.reload();
  await expect(quick.getByRole('button', { name: '빠른 인쇄 미리보기' })).toBeVisible();
  await expect(page.locator('html')).toHaveAttribute('data-chrome', 'dark');
  await button(page, '빠른 인쇄 미리보기').click();
  await expect(page.getByRole('toolbar', { name: '인쇄 미리보기' })).toBeVisible();
  await page.keyboard.press('Alt+n');
  await page.keyboard.press('Alt+q');
  await expect(search(page)).toHaveCount(0);
  await page.keyboard.press('Escape');
  await expect(page.getByRole('toolbar', { name: '홈 도구' })).toBeVisible();
});

test('the ribbon collapses, opens temporarily, pins and returns to the selection using only the keyboard', async ({ page }) => {
  await start(page);
  const edit = editor(page);
  const bar = page.locator('.ribbon');
  const press = (key: string) => page.keyboard.press(key);
  await edit.fill('선택한 글자');
  await press('ControlOrMeta+a');
  await press('Alt');
  await expect(page.locator('.office-shell')).toHaveAttribute('data-ribbon-tips', 'true');
  await press('n');
  await expect(button(page, '삽입')).toBeFocused();
  await press('ArrowRight');
  await expect(button(page, '디자인')).toBeFocused();
  await press('Alt+p');
  await press('ArrowDown');
  await expect(button(page, '여백')).toBeFocused();
  await press('ArrowDown');
  await expect(bar.locator('.popover button').first()).toBeFocused();
  await press('Escape');
  await expect(button(page, '여백')).toBeFocused();
  await press('Escape');
  await expect(edit).toBeFocused();
  await press('Control+F1');
  await expect(bar).toHaveCount(0);
  await press('Alt+h');
  await expect(bar).toHaveClass(/temporary-ribbon/);
  await button(page, '굵게 (Ctrl+B)').click();
  await expect(edit.locator('strong')).toHaveText('선택한 글자');
  await expect(bar).toHaveCount(0);
  await press('F10');
  await press('w');
  await button(page, '리본 메뉴 고정').click();
  await expect(bar).not.toHaveClass(/temporary-ribbon/);
  await button(page, '홈').dblclick();
  await expect(bar).toHaveCount(0);
  await button(page, '삽입').click();
  await expect(bar).toBeVisible();
  await edit.click();
  await expect(bar).toHaveCount(0);
  await button(page, '홈').dblclick();
  await expect(bar).toBeVisible();
  await press('Alt+f');
  await expect(page.locator('.backstage')).toBeVisible();
  await press('Escape');
  await expect(edit).toBeFocused();
});

test('command search keeps the selection, ignores IME Enter, and can insert a table from a folded ribbon', async ({ page }) => {
  await start(page);
  const edit = editor(page), input = search(page);
  await edit.fill('검색할 문장');
  await page.keyboard.press('ControlOrMeta+a');
  await page.keyboard.press('Alt+q');
  await expect(input).toBeFocused();
  await input.fill('진하게');
  await input.dispatchEvent('keydown', { key: 'Enter', code: 'Enter', isComposing: true });
  await expect(input).toBeFocused();
  await input.press('Enter');
  await expect(edit.locator('strong')).toHaveText('검색할 문장');
  await page.keyboard.press('Control+Shift+k');
  await input.fill('글자 크기');
  await input.press('Enter');
  const size = page.getByRole('spinbutton', { name: '글꼴 크기' });
  await expect(size).toBeFocused();
  await size.fill('15');
  await size.press('Enter');
  await expect(edit.locator('strong')).toHaveCSS('font-size', '20px');
  await page.keyboard.press('Alt+q');
  await input.fill('없는명령000');
  await input.press('Enter');
  await expect(page.getByText('일치하는 명령이 없습니다.')).toBeVisible();
  await input.press('Escape');
  await expect(edit).toBeFocused();
  await page.keyboard.press('Control+End');
  await page.keyboard.press('Control+F1');
  await page.keyboard.press('Alt+q');
  await input.fill('표');
  await expect(page.locator('.command-results [aria-selected=true]')).toContainText('표 삽입');
  await input.press('Enter');
  await expect(button(page, '1행 1열 표')).toBeFocused();
  await page.keyboard.press('ArrowDown');
  await page.keyboard.press('ArrowRight');
  await expect(button(page, '2행 2열 표')).toBeFocused();
  await page.keyboard.press('Enter');
  await expect(edit.locator('tr')).toHaveCount(2);
  await expect(edit.locator('tr').first().locator('th,td')).toHaveCount(2);
  await expect(page.locator('.ribbon')).toHaveCount(0);
});

// Exercise real pointer selection, including a link inside a formatted range.
async function selectText(page: Page, text: string) {
  const [left, right, y] = await editor(page).evaluate((el, needle) => {
    const walker = document.createTreeWalker(el, NodeFilter.SHOW_TEXT);
    for (let node = walker.nextNode(); node; node = walker.nextNode()) {
      const offset = node.nodeValue!.indexOf(needle);
      if (offset < 0) continue;
      const range = new Range();
      range.setStart(node, offset);
      range.setEnd(node, offset + needle.length);
      const box = range.getBoundingClientRect();
      return [box.left + 1, box.right - 1, box.top + box.height / 2];
    }
    throw Error('Missing text ' + needle);
  }, text);
  await page.mouse.move(left, y);
  await page.mouse.down();
  await page.mouse.move(right, y, { steps: 8 });
  await page.mouse.up();
  await expect.poll(() => page.evaluate(() => getSelection()?.toString())).toBe(text);
}

test('format painter copies text styling once or until Escape and preserves destination metadata and undo', async ({ page }) => {
  await page.goto('/');
  const edit = editor(page), painter = button(page, '서식 복사');
  await page.locator('input[type=file]').first().setInputFiles({
    name: '서식.html', mimeType: 'text/html',
    buffer: Buffer.from('<p><b><span style="color:#c00000;font-size:16pt">원본</span></b> ' +
      '<a href="https://example.org/"><i>대상</i></a> 세번째 네번째 다섯째</p>'),
  });
  await expect(edit.locator('a')).toHaveText('대상');
  await selectText(page, '대상');
  await page.keyboard.press('ControlOrMeta+Alt+m');
  await page.getByRole('textbox', { name: '메모 내용' }).fill('검토 중');
  await button(page, '메모 추가').click();
  await expect(edit.locator('[data-comment-ids]')).toHaveText('대상');
  await selectText(page, '원본');
  await painter.click();
  await selectText(page, '대상');
  await expect(edit.locator('a strong')).toHaveText('대상');
  await expect(edit.locator('a strong')).toHaveCSS('color', 'rgb(192, 0, 0)');
  await expect(edit.locator('a')).toHaveAttribute('href', 'https://example.org/');
  await expect(edit.locator('a em')).toHaveCount(0);
  await expect(edit.locator('[data-comment-ids]')).toHaveText('대상');
  await expect(painter).toHaveAttribute('aria-pressed', 'false');
  await page.keyboard.press('ControlOrMeta+z');
  await expect(edit.locator('a em')).toHaveText('대상');
  await selectText(page, '원본');
  await painter.dblclick();
  await expect(page.locator('.painter-status')).toContainText('반복');
  await selectText(page, '세번째');
  await expect(edit.locator('strong')).toContainText(['원본', '세번째']);
  await selectText(page, '네번째');
  await expect(edit.locator('strong')).toHaveText(['원본', '세번째', '네번째']);
  await page.keyboard.press('Escape');
  await expect(painter).toHaveAttribute('aria-pressed', 'false');
  await selectText(page, '다섯째');
  await expect(edit.locator('strong')).toHaveCount(3);
});

test('palette, highlight and font size remain available across tab changes and keyboard actions', async ({ page }) => {
  await start(page);
  const edit = editor(page);
  await edit.fill('첫째 둘째');
  await selectText(page, '첫째');
  await button(page, '글꼴 색 선택').click();
  await button(page, '글꼴 색 #4472c4').click();
  await button(page, '텍스트 강조 색 선택').click();
  await button(page, '텍스트 강조 색 #ffff00').click();
  await button(page, '글꼴 크기 목록').click();
  await page.locator('.size-picker .menu-item').getByText('18', { exact: true }).click();
  await expect(edit.locator('mark')).toHaveCSS('font-size', '24px');
  await button(page, '보기').click();
  await button(page, '홈').click();
  await selectText(page, '둘째');
  await button(page, '글꼴 색 적용').click();
  await expect(edit.locator('span').filter({ hasText: '둘째' })).toHaveCSS('color', 'rgb(68, 114, 196)');
  await button(page, '글꼴 색 선택').click();
  await page.locator('.color-dropdown').getByText('자동', { exact: true }).click();
  await expect(edit.locator('span').filter({ hasText: '둘째' })).toHaveCount(0);
  await expect(edit.locator('mark')).toHaveText('첫째');
});

test('Word shortcuts and review navigation select the right passages, and reading mode is non-editable', async ({ page }) => {
  await start(page);
  const edit = editor(page);
  await edit.fill('가나다 라마바');
  for (const [key, value] of [['e', 'center'], ['r', 'right'], ['j', 'justify'], ['l', 'left']]) {
    await page.keyboard.press('Control+' + key);
    await expect(edit.locator('p')).toHaveCSS('text-align', value);
  }
  await page.keyboard.press('Control+Alt+m');
  await expect(page.getByRole('textbox', { name: '메모 내용' })).toBeFocused();
  await page.keyboard.press('Escape');
  await expect(edit).toBeFocused();
  await page.keyboard.press('Home');
  await page.keyboard.press('ArrowRight');
  await page.keyboard.press('Control+Enter');
  await expect(edit.locator('[data-page-break]')).toHaveCount(1);
  await page.keyboard.press('ControlOrMeta+z');
  await expect(edit.locator('[data-page-break]')).toHaveCount(0);
  await expect(edit).toHaveText('가나다 라마바');
  for (const text of ['가나다', '라마바']) {
    await selectText(page, text);
    await page.keyboard.press('Control+Alt+m');
    await page.getByRole('textbox', { name: '메모 내용' }).fill('의견 ' + text);
    await button(page, '메모 추가').click();
    await expect(editor(page)).toBeFocused();
  }
  await button(page, '메모 창 닫기').click();
  await button(page, '검토').click();
  for (const [label, selection] of [['이전 메모', '가나다'], ['다음 메모', '라마바']]) {
    await button(page, label).click();
    await expect(page.locator('.comment-card[aria-current=true]')).toContainText('의견 ' + selection);
    await expect.poll(() => page.evaluate(() => getSelection()?.toString())).toBe(selection);
  }
  await button(page, '읽기 모드 전환').click();
  await expect(edit).toHaveAttribute('contenteditable', 'false');
  await expect(page.locator('.comments-pane .new-comment')).toBeDisabled();
  await expect(page.locator('.comment-card').first().getByTitle('메모 삭제')).toBeDisabled();
  await page.keyboard.press('Alt+q');
  await search(page).fill('굵게');
  await expect(page.getByRole('option')).toHaveCount(0);
  await page.keyboard.press('Escape');
  await button(page, '편집으로 돌아가기').click();
  await expect(edit).toHaveAttribute('contenteditable', 'true');
});

test('Mac Option combinations are preserved and F10 still reaches the ribbon', async ({ page }) => {
  await start(page, 'darwin');
  await expect(button(page, '저장 (.docx, ⌘S)')).toBeVisible();
  await expect(button(page, '실행 취소 (⌘Z)')).toBeVisible();
  await expect(button(page, '다시 실행 (⌘⇧Z)')).toBeVisible();
  await expect(button(page, '굵게 (⌘B)')).toHaveAttribute('title', '굵게 (⌘B)');
  await expect(button(page, '복사')).toHaveAttribute('title', '복사 (⌘C)');
  const edit = editor(page);
  await edit.click();
  await page.keyboard.press('Alt+n');
  await page.keyboard.press('Alt+q');
  await expect(search(page)).toHaveCount(0);
  await expect(page.getByRole('toolbar', { name: '홈 도구' })).toBeVisible();
  await page.keyboard.press('Meta+Shift+k');
  await expect(search(page)).toBeFocused();
  await page.keyboard.press('Escape');
  await expect(edit).toBeFocused();
  await page.keyboard.press('F10');
  await page.keyboard.press('p');
  await expect(button(page, '레이아웃')).toBeFocused();
});

test('Linux search opens a color grid and leaves imported font data untouched', async ({ page }) => {
  await start(page, 'linux');
  const edit = editor(page);
  await page.locator('input[type=file]').first().setInputFiles({
    name: '서체.html', mimeType: 'text/html',
    buffer: Buffer.from('<p><span style="font-family:&quot;Malgun Gothic&quot;, sans-serif;">선택 영역</span></p>'),
  });
  await expect(edit).toHaveText('선택 영역');
  await selectText(page, '선택 영역');
  const font = edit.locator('span[style*="font-family"]').first();
  const before = await font.getAttribute('style');
  await expect(page.locator('.font-row option:checked')).toHaveText('맑은 고딕');
  await page.keyboard.press('Alt+q');
  await search(page).fill('형광펜');
  await search(page).press('Enter');
  await expect(button(page, '텍스트 강조 색 #ffff00')).toBeFocused();
  await page.keyboard.press('ArrowDown');
  await expect(button(page, '텍스트 강조 색 #ff0000')).toBeFocused();
  await page.keyboard.press('Escape');
  await expect(button(page, '텍스트 강조 색 선택')).toBeFocused();
  await page.keyboard.press('Escape');
  await expect(edit).toBeFocused();
  expect(await font.getAttribute('style')).toBe(before);
  await page.keyboard.press('Alt+q');
  await search(page).fill('모양 복사');
  await search(page).press('Enter');
  await expect(button(page, '서식 복사')).toHaveAttribute('aria-pressed', 'true');
  await page.keyboard.press('Escape');
  await expect(button(page, '서식 복사')).toHaveAttribute('aria-pressed', 'false');
});

test('Korean IME and right Alt never cause a tab change, and the ruler follows asymmetric horizontal margins', async ({ page }) => {
  await start(page);
  const edit = editor(page);
  await edit.click();
  await page.keyboard.press('AltRight');
  await page.keyboard.press('AltRight+n');
  await expect(page.locator('[data-ribbon-tips]')).toHaveCount(0);
  await edit.dispatchEvent('keydown', { key: 'n', code: 'KeyN', altKey: true, isComposing: true });
  await expect(page.getByRole('toolbar', { name: '홈 도구' })).toBeVisible();
  await button(page, '레이아웃').click();
  for (const [label, mm] of [['위', '15'], ['왼쪽', '21'], ['오른쪽', '32']]) {
    await page.getByRole('spinbutton', { name: label + ' 여백' }).fill(mm);
  }
  const offsets = await page.locator('.ruler').evaluate(el => {
    const center = (selector: string) => {
      const box = el.querySelector(selector)!.getBoundingClientRect();
      return box.left + box.width / 2;
    };
    const { left, right } = el.getBoundingClientRect();
    return [center('.left') - left, right - center('.right')];
  });
  for (const [i, mm] of [21, 32].entries()) expect(offsets[i]).toBeCloseTo(mm * 96 / 25.4, 1);
});
