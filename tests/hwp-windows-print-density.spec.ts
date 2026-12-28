import { test, expect } from '@playwright/test';
import { createRequire } from 'node:module';
import { dotumCellMetrics } from '../src/hwp/dotum-cell-metrics';

const { loadWindowsOutlines } = createRequire(import.meta.url)('../scripts/windows-qa/outline-fonts.cjs');

test('only accept verified full- and half-width advances for DotumChe cells', () => {
  const font = (em: number, space: number, extra: Record<string, number> = {}) => {
    const widths: Record<string, number> = { '가': em, '힣': em, ' ': space, A: space, '0': space, ...extra };
    return { measureText: (s: string) => ({ width: widths[s] }) } as CanvasRenderingContext2D;
  };
  const px = 40 / 3;
  expect(dotumCellMetrics(font(14, 7), px)).toEqual({ em: 14, space: 7, outline: false });
  expect(dotumCellMetrics(font(px, px / 2 - .00001), px)?.outline).toBe(true);
  for (const face of [font(13, 7), font(14, 7, { A: 6 }), font(16.5, 8.25), font(px, 6.71),
    font(px, px / 2, { '힣': 14 }), font(px, px / 2, { '0': 7 })]) {
    expect(dotumCellMetrics(face, px)).toBeUndefined();
  }
});

test('print probes leave authored zoom and non-Windows platforms alone', async ({ page }) => {
  await page.goto('/');
  const readings = await page.evaluate(async () => {
    const { setHwpPrintMeasureScale } = await import('/src/hwp/layout-platform.ts');
    const probe = document.body.appendChild(document.createElement('div'));
    Object.defineProperty(window, 'devicePixelRatio', { value: 1.25 });
    return [undefined, 'darwin', 'linux', 'android', 'win32', 'win32'].map((platform, i) => {
      Object.defineProperty(window, 'wordDesktop', { value: platform && { platform }, configurable: true });
      document.body.style.zoom = i === 5 ? '1.1' : '';
      probe.style.zoom = '';
      return [setHwpPrintMeasureScale(probe), probe.style.zoom, document.body.style.zoom];
    });
  });
  expect(readings.slice(0, 4)).toEqual(Array(4).fill([1, '', '']));
  expect(readings[4][0]).toBeCloseTo(.8, 6);
  expect(readings[4].slice(1)).toEqual(['0.8', '']);
  expect(readings[5]).toEqual([1, '', '1.1']);
});

test('opening a bitmap-profile lease with desktop outlines preserves every line on resave', async ({ page }) => {
  test.setTimeout(120000);
  test.skip(process.platform !== 'win32', 'Requires the Windows Korean font collection.');
  await page.goto('/');
  const source = await page.evaluate(async () => {
    const { measure } = await import('/scripts/hwp-layout-probe.js');
    const ctx = document.createElement('canvas').getContext('2d')!;
    ctx.font = '10pt 돋움체';
    if (ctx.measureText('가').width !== 14 || ctx.measureText(' ').width !== 7) return;
    const name = 'standard-lease.hwp';
    const file = new File([await (await fetch('/tests/fixtures/hwp/' + name)).blob()], name);
    const { docx, after } = await measure(file, { keepDocx: true });
    Object.assign(window, { bitmapLease: Uint8Array.from(atob(docx), c => c.charCodeAt(0)) });
    return after;
  });
  test.skip(!source || !await loadWindowsOutlines(page), 'Requires bitmap and desktop outline versions of DotumChe.');
  const restored = await page.evaluate(async () => {
    const { measure } = await import('/scripts/hwp-layout-probe.js');
    const { paragraphLineOffsets } = await import('/src/paragraph-fragments.ts');
    const file = new File([Reflect.get(window, 'bitmapLease')], 'bitmap.docx');
    const { before, after } = await measure(file, { proofPdf: true });
    const p = [...document.querySelectorAll<HTMLElement>('.print-layout.preview .print-content p')]
      .find(p => p.textContent?.includes('주거비 물가지수'))!;
    return { before, after, offsets: paragraphLineOffsets(p), breaks: p.querySelectorAll('br').length };
  });
  expect(source).toHaveLength(6);
  expect(restored.before).toEqual(source);
  expect(restored.after).toEqual(source);
  expect(restored.offsets).toEqual([56, 107, 157]);
  expect(restored.breaks).toBe(1);
});

test('native print at 125% projects HWP body advances only during each print job', async ({ playwright, baseURL, channel }) => {
  test.setTimeout(120000);
  test.skip(process.platform !== 'win32', 'Requires the Windows Korean font collection.');
  const browser = await playwright.chromium.launch({ channel, args: ['--force-device-scale-factor=1.25'] });
  try {
    const page = await browser.newPage({ baseURL, viewport: null });
    await page.goto('/');
    test.skip(!await loadWindowsOutlines(page), 'Requires installed Windows Korean supplemental fonts.');
    test.skip(!await page.evaluate(async () =>
      (await import('/src/hwp-text-advance-layout.ts')).missingHwpSerifBodyFace()), 'Requires the Korean serif fallback.');
    const proof = await page.evaluate(async () => {
      const { measure } = await import('/scripts/hwp-layout-probe.js');
      const name = '01-employment-contract.hwp';
      const file = new File([await (await fetch('/tests/fixtures/hwp/public/' + name)).blob()], name);
      const { after } = await measure(file, { proofPdf: true });
      const root = document.querySelector<HTMLElement>('.print-layout.preview')!;
      const contents = [...root.querySelectorAll('.print-content')];
      const words = () => JSON.stringify(contents.map(el => el.textContent));
      const snapshot = () => contents.map(el => el.innerHTML).join('');
      const text = words(), screen = snapshot();
      const checks: boolean[] = [];
      let printed = '';
      window.addEventListener('beforeprint', () => {
        if (!printed) printed = snapshot();
        checks.push(printed !== screen && snapshot() === printed && words() === text);
      });
      window.addEventListener('afterprint', () => checks.push(snapshot() === screen && words() === text));
      Object.assign(window, { printChecks: checks });
      for (const type of ['beforeprint', 'beforeprint', 'afterprint']) window.dispatchEvent(new Event(type));
      return { pages: after.length, scale: devicePixelRatio, checks };
    });
    expect(proof).toEqual({ pages: 7, scale: 1.25, checks: [true, true, true] });
    await page.pdf({ preferCSSPageSize: true });
    await expect.poll(() => page.evaluate(() => Reflect.get(window, 'printChecks'))).toEqual(Array(5).fill(true));
  } finally {
    await browser.close();
  }
});

test('a 9pt outline cell stays four lines when a hairline prints as a full pixel', async ({ playwright, baseURL, channel }) => {
  test.setTimeout(120000);
  test.skip(process.platform !== 'win32', 'Requires the Windows Korean font collection.');
  const browser = await playwright.chromium.launch({ channel, args: ['--force-device-scale-factor=1.25'] });
  try {
    const page = await browser.newPage({ baseURL, viewport: null });
    await page.goto('/');
    test.skip(!await loadWindowsOutlines(page), 'Requires installed Windows Korean supplemental fonts.');
    const proof = await page.evaluate(async () => {
      const { measure } = await import('/scripts/hwp-layout-probe.js');
      const { paragraphLineOffsets } = await import('/src/paragraph-fragments.ts');
      const name = 'standard-lease.hwp';
      const file = new File([await (await fetch('/tests/fixtures/hwp/' + name)).blob()], name);
      const { after } = await measure(file, { proofPdf: true });
      const root = document.querySelector<HTMLElement>('.print-layout.preview')!;
      const paragraphs = [...root.querySelectorAll<HTMLElement>('.print-content p')];
      const p = paragraphs.find(p => p.textContent?.startsWith('* 임대보증금에 대한 보증'))!;
      const next = paragraphs[paragraphs.indexOf(p) + 1];
      const snapshot = () => {
        const box = p.getBoundingClientRect(), scale = p.currentCSSZoom;
        return {
          lines: box.height / scale / parseFloat(getComputedStyle(p).lineHeight),
          offsets: paragraphLineOffsets(p),
          next: (next.getBoundingClientRect().top - box.top) / scale,
          text: p.textContent,
        };
      };
      const screen = snapshot();
      // Re-measure the same prepared sheet at printer density. One
      // extra line box can shift later rows without changing pagination.
      root.style.zoom = String(1 / devicePixelRatio);
      const print = snapshot();
      return { pages: after.length, size: getComputedStyle(p).fontSize, screen, print };
    });
    expect(proof.pages).toBe(6);
    expect(proof.size).toBe('12px');
    expect(proof.screen.lines).toBeCloseTo(4, 1);
    expect(proof.screen.offsets).toEqual([40, 76, 115]);
    expect(proof.print.text).toBe(proof.screen.text);
    expect(proof.print.lines).toBeCloseTo(4, 1);
    expect(proof.print.offsets).toEqual(proof.screen.offsets);
    expect(Math.abs(proof.print.next - proof.screen.next)).toBeLessThan(1);
  } finally {
    await browser.close();
  }
});
