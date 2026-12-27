import { expect, test } from '@playwright/test';

test('Windows compensates an installed single-line DotumChe strike equally in print and editor', async ({ page }) => {
  await page.goto('/');
  const proof = await page.evaluate(async () => {
    const { layoutHwpSourceAdvances, planHwpSourceAdvanceDecorations } = await import('/src/hwp-text-advance-layout.ts');
    const { paragraphLineOffsets } = await import('/src/paragraph-fragments.ts');
    const canvas = document.createElement('canvas').getContext('2d')!;
    canvas.font = '10pt 돋움체';
    if (canvas.measureText('가').width !== 14 || canvas.measureText(' ').width !== 7) return;
    canvas.font = 'bold 10pt 돋움체';
    const bold = canvas.measureText('가').width === 15 && canvas.measureText(' ').width === 8;
    const bridge = Object.getOwnPropertyDescriptor(window, 'wordDesktop');
    const root = document.createElement('div');
    document.body.append(root);
    try {
      const cases = ['win32', ...(bold ? ['bold'] : []), 'darwin', 'linux', 'android', 'docx', 'wrapped', 'auto', 'stale', 'natural'];
      const results = [];
      for (const mode of cases) {
        const platform = ['darwin', 'linux', 'android'].includes(mode) ? mode : 'win32';
        Object.defineProperty(window, 'wordDesktop', { configurable: true, value: { platform } });
        const width = mode === 'wrapped' ? 92 : 260;
        const layout = mode === 'auto' ? 'autofit' : 'fixed';
        root.innerHTML = '<div class="print-page" style="position:absolute;top:0;width:320px;height:120px">' +
          '<table style="table-layout:fixed;width:' + width + 'px" data-word-table-layout="' + layout + '"><tbody><tr>' +
          '<td style="border:0;padding:0"><p style="font:10pt/20px 돋움체;letter-spacing:0;margin:0;white-space:pre-wrap"></p>' +
          '</td></tr></tbody></table></div>';
        const p = root.querySelector('p')!;
        if (mode !== 'docx') p.dataset.hwpSourceSpaces = 'true';
        if (mode !== 'natural') p.dataset.exactLineHeight = 'true';
        if (mode === 'stale') p.dataset.hwpSourceWrap = '{}';
        const text = '한글 문단 ABC 1234 가나';
        if (mode === 'bold') p.innerHTML = '<b>' + text + '</b>';
        else p.textContent = text;
        const shape = () => JSON.stringify([p.getBoundingClientRect(), p.closest('td')!.getBoundingClientRect(), paragraphLineOffsets(p)]);
        const widthOfText = () => {
          const r = document.createRange();
          r.selectNodeContents(p);
          return r.getBoundingClientRect().width;
        };
        const saved = p.innerHTML, original = shape(), before = widthOfText();
        const plan = await planHwpSourceAdvanceDecorations(root, new Map(), new Map(), new Set());
        const restored = p.innerHTML === saved;
        await layoutHwpSourceAdvances(root);
        results.push({ mode, editor: !!plan.get(p)?.runs.length, print: !!p.querySelector('[data-hwp-source-advance-run]'),
          stable: restored && p.textContent === text && shape() === original, before, after: widthOfText() });
      }
      return results;
    } finally {
      root.remove();
      if (bridge) Object.defineProperty(window, 'wordDesktop', bridge);
      else Reflect.deleteProperty(window, 'wordDesktop');
    }
  });
  test.skip(!proof, 'Requires the Windows DotumChe bitmap strikes.');
  for (const { mode, before, after, editor, print, stable } of proof!) {
    const changes = mode === 'win32' || mode === 'bold';
    expect({ mode, editor, print, stable }).toEqual({ mode, editor: changes, print: changes, stable: true });
    if (changes) {
      expect(after).toBeLessThan(before);
      // Six full-width Hangul syllables, seven ASCII characters and four spaces.
      expect(Math.abs(after - (6 + 11 / 2) * 40 / 3)).toBeLessThan(.35);
    } else expect(after).toBe(before);
  }
});

test('restore bitmap-rounded Hangul only in a measured and unchanged Windows HWP cell', async ({ page }) => {
  await page.goto('/');
  const state = await page.evaluate(async () => {
    const { layoutHwpSourceCellLines } = await import('/src/hwp-source-cell-lines.ts');
    const { hwpWrapFingerprint } = await import('/src/hwp-text-advances.ts');
    const { paragraphLineOffsets } = await import('/src/paragraph-fragments.ts');
    const host = document.createElement('div');
    host.style.cssText = 'position:absolute;left:10px;top:10px;width:300px';
    document.body.append(host);
    const bridge = Object.getOwnPropertyDescriptor(window, 'wordDesktop');
    const text = '가나다라마바사아자차카타파하가';
    try {
      const ctx = document.createElement('canvas').getContext('2d')!;
      ctx.font = '10pt 돋움체';
      if (ctx.measureText('가').width !== 14 || ctx.measureText(' ').width !== 7 ||
          ctx.measureText('A').width !== 7) return null;
      ctx.font = '700 10pt 돋움체';
      const bold = ctx.measureText('가ㆍ').width === 30 && ctx.measureText(' ').width === 8 ? ['bold', 'indent'] : [];
      return ['win32', ...bold, 'darwin', 'linux', 'android', 'edited', 'resized', 'too-narrow', 'automatic'].map(mode => {
        const platform = ['darwin', 'linux', 'android'].includes(mode) ? mode : 'win32';
        Object.defineProperty(window, 'wordDesktop', { configurable: true, value: { platform } });
        const width = mode === 'too-narrow' ? 128 : mode === 'indent' ? 147 : 136;
        host.innerHTML = '<div class="print-page" style="width:300px;height:120px"><div class="tiptap print-content" style="width:280px;height:100px">' +
          '<table style="width:' + width + 'px;table-layout:fixed;border-collapse:collapse">' +
          '<colgroup><col style="width:' + width + 'px"></colgroup><tbody><tr><td style="padding:0;border:0">' +
          '<p data-hwp-source-spaces="true" style="font:10pt/20px 돋움체;text-align:left;letter-spacing:0;white-space:pre-wrap;word-break:normal;margin:0;min-height:0"></p>' +
          '</td></tr></tbody></table></div></div>';
        const p = host.querySelector('p')!;
        if (mode !== 'automatic') p.dataset.exactLineHeight = 'true';
        p.textContent = mode === 'edited' ? '나' + text.slice(1) : text;
        if (bold.includes(mode)) {
          p.innerHTML = (mode === 'indent' ? '<span style="font-size:8pt">  </span>' : '') +
            '<strong>가ㆍ' + text.slice(2) + '</strong>';
        }
        const recorded = mode === 'resized' ? width + 5 : width;
        p.dataset.hwpSourceWrap = JSON.stringify({
          fingerprint: hwpWrapFingerprint(bold.includes(mode) ? p.textContent! : text),
          ends: [10, 15], cellWidth: { outer: recorded, text: recorded },
        });
        const dimensions = () => [...host.querySelectorAll('table,tr,td,p')].map(n => n.getBoundingClientRect().toJSON());
        const geometry = JSON.stringify(dimensions());
        const before = paragraphLineOffsets(p);
        const content = p.textContent;
        layoutHwpSourceCellLines(host);
        return {
          mode, before, after: paragraphLineOffsets(p), stable: geometry === JSON.stringify(dimensions()),
          intact: p.textContent === content && !p.querySelector('br'),
          adjusted: !!p.querySelector('span[style*="letter-spacing"]'),
        };
      });
    } finally {
      host.remove();
      if (bridge) Object.defineProperty(window, 'wordDesktop', bridge);
      else Reflect.deleteProperty(window, 'wordDesktop');
    }
  });
  test.skip(!state, 'This system does not have the measured 14px/7px DotumChe bitmap strikes.');
  for (const item of state!) {
    const applies = ['win32', 'bold', 'indent'].includes(item.mode);
    const prefix = item.mode === 'indent' ? 2 : 0;
    expect(item, item.mode).toEqual({
      mode: item.mode, before: [prefix + 9], after: [prefix + (applies ? 10 : 9)], stable: true, intact: true, adjusted: applies,
    });
  }
});
