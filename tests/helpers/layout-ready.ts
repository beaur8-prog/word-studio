import type { Page } from '@playwright/test';

// FontFaceSet.ready can resolve before the editor applies the resulting
// line metrics. Compare the visible layout only after its frame updates.
export async function waitForLayout(page: Page, selector: string) {
  await page.locator(selector).first().evaluate(async element => {
    await document.fonts.ready;
    let last = '', stable = 0;
    for (let frame = 0; frame < 120; frame++) {
      await new Promise(requestAnimationFrame);
      if (!element.isConnected) throw Error('Element changed while measuring its layout');
      const { top, left, height, width } = element.getBoundingClientRect();
      const sample = [top, left, height, width, getComputedStyle(element).lineHeight].join(',');
      stable = sample === last && document.fonts.status==='loaded' ? stable+1 : 0;
      if (stable>=3) return;
      last = sample;
    }
    throw Error('Editor did not settle after font and layout updates');
  });
}
