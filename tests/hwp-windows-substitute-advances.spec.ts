import { expect, test } from '@playwright/test';
import { createRequire } from 'node:module';

const { loadWindowsOutlines } = createRequire(import.meta.url)('../scripts/windows-qa/outline-fonts.cjs');

test('a measured Korean substitute can recover a single HWP line without changing its text or break', async ({ page }) => {
  test.skip(process.platform !== 'win32', 'Requires Windows Korean fonts.');
  await page.goto('/');
  test.skip(!await loadWindowsOutlines(page), 'Needs the Windows Korean supplemental fonts.');
  test.skip(!await page.evaluate(async () =>
    (await import('/src/hwp-text-advance-layout.ts')).missingHwpSourceFace('한양중고딕')), 'A local face takes precedence.');
  // Make the fallback deterministic in Chrome as well as Electron.
  const narrow = await page.evaluate(async () => {
    const face = new FontFace('Test Narrow Korean', 'local("Noto Sans KR")');
    try { await face.load(); } catch { return false; }
    document.fonts.add(face);
    return true;
  });
  test.skip(!narrow, 'Requires the measured local Noto Sans KR fallback.');
  const proof = await page.evaluate(async () => {
    const { layoutHwpSourceAdvances, planHwpSourceAdvanceDecorations, hwpSourceAdvanceRun } =
      await import('/src/hwp-text-advance-layout.ts');
    const { hwpWrapFingerprint, normalizeHwpWrapText } = await import('/src/hwp-text-advances.ts');
    const text = '가나다라마바 사아자차카타 1234';
    const size = 44 / 3, hanging = 24, width = 400, pitch = 20;
    const paper = document.createElement('div');
    paper.className = 'print-page';
    paper.style.cssText = 'position:absolute;top:0;left:0;width:540px;height:800px;padding:40px';
    const body = document.createElement('div');
    body.className = 'print-content';
    body.style.cssText = 'position:static;width:420px;height:640px';
    paper.append(body);
    document.body.append(paper);
    const measure = (p: HTMLElement) => {
      const range = document.createRange();
      range.selectNodeContents(p);
      return [range.getBoundingClientRect().width, p.getBoundingClientRect().height];
    };
    const check = async (mode: string, platform = 'win32') => {
      Object.defineProperty(window, 'wordDesktop', { value: { platform }, configurable: true });
      const p = document.createElement('p');
      p.style.cssText = 'font:11pt/20px 한양중고딕, "Test Narrow Korean";margin:0 0 0 24px;text-indent:-24px;' +
        'white-space:break-spaces;word-break:normal;text-align:left;letter-spacing:-.25px';
      p.dataset.hwpSourceSpaces = p.dataset.exactLineHeight = 'true';
      p.innerHTML = '<span>가나다라마바 사아자차카타 </span><span>1234</span>';
      body.replaceChildren(p);
      const outer = mode === 'tight' ? measure(p)[0] + 2 : width;
      p.style.width = (outer - hanging) + 'px';
      p.dataset.hwpSourceWrap = JSON.stringify({
        fingerprint: hwpWrapFingerprint(text), ends: [normalizeHwpWrapText(text).length],
        authoredNativeLine: { origin: { page: 1, x: 40, y: 40 }, width: outer, hanging, size, pitch, ascent: 12,
          top: 0, typography: 'a'.repeat(16) },
      });
      if (mode === 'edited') p.firstElementChild!.textContent = '타' + text.slice(1, -4);
      if (mode === 'resized') p.style.width = '370px';
      if (mode === 'mixed') p.lastElementChild!.setAttribute('style', 'font-size:13pt');
      if (mode === 'wide') p.style.fontFamily = '한양중고딕, "Malgun Gothic"';
      if (mode === 'indented') p.style.textIndent = '-28px';
      const original = p.innerHTML, before = measure(p);
      const editor = await planHwpSourceAdvanceDecorations(body, new Map(), new Map(), new Set());
      if (p.innerHTML !== original) throw Error('A measurement changed the original text runs');
      await layoutHwpSourceAdvances(body);
      const saved = p.innerHTML;
      const count = p.querySelectorAll('[' + hwpSourceAdvanceRun + ']').length;
      await layoutHwpSourceAdvances(body);
      return { before, after: measure(p), same: saved === original, stable: p.innerHTML === saved, text: p.textContent,
        count, decorations: editor.get(p)?.runs.length ?? 0 };
    };
    try {
      const accepted = await check('original');
      const controls = [];
      for (const type of ['edited', 'resized', 'indented', 'mixed', 'wide', 'tight']) controls.push(await check(type));
      for (const platform of ['darwin', 'linux', 'android']) controls.push(await check('original', platform));
      const available = new FontFace('한양중고딕', 'local("Noto Sans KR")');
      await available.load();
      document.fonts.add(available);
      try { controls.push(await check('original')); } finally { document.fonts.delete(available); }
      return { text, accepted, controls, goal: size * (12 + (2 * 341 + 4 * 610) / 1024) - text.length * .25 };
    } finally {
      Reflect.deleteProperty(window, 'wordDesktop');
      paper.remove();
    }
  });
  const { accepted } = proof;
  expect(accepted.text).toBe(proof.text);
  expect(accepted.stable).toBe(true);
  expect(accepted.count).toBeGreaterThan(0);
  expect(accepted.decorations).toBe(accepted.count);
  expect(accepted.after[0]).toBeGreaterThan(accepted.before[0]);
  expect(accepted.after[0]).toBeCloseTo(proof.goal, 0);
  expect(accepted.after[1]).toBe(accepted.before[1]);
  for (const result of proof.controls) {
    expect(result).toMatchObject({ count: 0, decorations: 0, same: true, stable: true });
    expect(result.after).toEqual(result.before);
  }
});
