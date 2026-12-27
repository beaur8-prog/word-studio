import { expect, test } from '@playwright/test';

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
