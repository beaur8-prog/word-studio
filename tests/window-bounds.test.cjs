const { test } = require('node:test');
const assert = require('node:assert/strict');
const { editorBounds, fitEditor } = require('../electron/window-bounds.cjs');

const areas = [
  { x: 0, y: 0, width: 1920, height: 1020 },
  { x: -1280, y: 80, width: 1280, height: 680 },
  { x: 0, y: 0, width: 960, height: 510 },
  { x: 1920, y: -540, width: 540, height: 960 },
  { x: 0, y: 0, width: 480, height: 255 },
];

function fits(bounds, area, frame = 0) {
  assert(bounds.x >= area.x + frame && bounds.x + bounds.width <= area.x + area.width - frame);
  assert(bounds.y >= area.y + frame && bounds.y + bounds.height <= area.y + area.height - frame);
}

test('window opening dimensions stay on the selected display at high scales and negative coordinates', () => {
  for (const area of areas) for (const platform of ['win32', 'darwin', 'linux']) {
    const bounds = editorBounds(area, undefined, platform);
    fits(bounds, area, platform === 'win32' ? 8 : 0);
    assert(bounds.minWidth <= bounds.width && bounds.minHeight <= bounds.height);
  }
});

test('changing displays refits oversized windows once and preserves manually arranged windows', () => {
  let area = areas[1], resized = 0, minimum = [480, 320];
  const screen = { getDisplayMatching: () => ({ workArea: area }) };
  let bounds = { x: 10, y: 10, width: 1540, height: 1000 };
  const win = {
    isDestroyed: () => false, isFullScreen: () => false, isMaximized: () => false, isMinimized: () => false,
    getBounds: () => bounds, setBounds: next => { resized++; bounds = next; },
    getMinimumSize: () => minimum, setMinimumSize: (w, h) => { minimum = [w, h]; },
  };
  fitEditor(win, screen);
  fits(bounds, area);
  fitEditor(win, screen);
  assert.equal(resized, 1);
  area = areas[2];
  bounds = { x: 0, y: 0, width: 480, height: 400 };
  fitEditor(win, screen);
  assert.equal(resized, 1);
  for (const state of ['isDestroyed', 'isFullScreen', 'isMaximized', 'isMinimized']) {
    fitEditor({ ...win, [state]: () => true, getBounds: () => assert.fail('native OS controls these bounds') }, screen);
  }
});
