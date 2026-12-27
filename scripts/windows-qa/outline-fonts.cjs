'use strict';

const { installedOutlineFonts } = require('../../electron/outline-fonts.cjs');

// Mirror the desktop bridge on an isolated local Playwright page. The
// intercepted requests never reach Vite. No font is served on the network,
// written to the report, or copied into a fixture.
async function loadWindowsOutlines(page) {
  const faces = await installedOutlineFonts();
  if (!faces.length) return false;
  const { origin, hostname } = new URL(page.url());
  if (!['localhost', '127.0.0.1', '[::1]'].includes(hostname)) throw Error('Expected a loopback layout page');
  const base = origin + '/__layout_windows_face__/';
  const route = async request => {
    const face = faces[Number(request.request().url().slice(base.length))];
    if (!face) return request.abort();
    await request.fulfill({ contentType: 'application/octet-stream', body: Buffer.from(face.data) });
  };
  await page.route(base + '*', route);
  try {
    return await page.evaluate(async ({ base, names }) => {
      const { initializeOutlineFonts } = await import('/src/outline-fonts.ts');
      const fonts = await Promise.all(names.map(async (families, i) =>
        ({ families, data: await (await fetch(base + i)).arrayBuffer() })));
      Object.defineProperty(window, 'wordDesktop', { configurable: true,
        value: { platform: 'win32', outlineFonts: async () => fonts } });
      await initializeOutlineFonts();
      await document.fonts.ready;
      const context = document.createElement('canvas').getContext('2d');
      context.font = '10pt 돋움체';
      return Math.abs(context.measureText('가').width - 40 / 3) < 1 / 64 &&
        Math.abs(context.measureText(' ').width - 20 / 3) < 1 / 64;
    }, { base, names: faces.map(face => face.families) });
  } finally {
    await page.unroute(base + '*', route);
  }
}

module.exports = { loadWindowsOutlines };
