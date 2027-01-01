'use strict';

// Electron already reports work areas in logical pixels, excluding the dock
// or taskbar. Applying the scale factor again would undersize a HiDPI window.
function editorBounds(area, requested, platform = process.platform) {
  // Windows can add a native resize frame when converting between physical
  // and logical pixels. Leave room on both sides, even at fractional scales.
  const inset = platform === 'win32' ? Math.min(8, Math.floor(Math.min(area.width, area.height) / 4)) : 0;
  const maxWidth = area.width - 2 * inset, maxHeight = area.height - 2 * inset;
  const minWidth = Math.min(480, maxWidth), minHeight = Math.min(320, maxHeight);
  if (requested && requested.x >= area.x && requested.y >= area.y &&
      requested.x + requested.width <= area.x + area.width &&
      requested.y + requested.height <= area.y + area.height)
    return { ...requested, minWidth, minHeight };
  const width = Math.min(maxWidth, Math.max(minWidth, requested?.width ?? 1540));
  const height = Math.min(maxHeight, Math.max(minHeight, requested?.height ?? 1000));
  const x = requested?.x ?? area.x + Math.floor((area.width - width) / 2);
  const y = requested?.y ?? area.y + Math.floor((area.height - height) / 2);
  return {
    x: Math.max(area.x + inset, Math.min(x, area.x + area.width - width - inset)),
    y: Math.max(area.y + inset, Math.min(y, area.y + area.height - height - inset)),
    width, height, minWidth, minHeight,
  };
}

function fitEditor(win, screen) {
  if (win.isDestroyed() || win.isFullScreen() || win.isMaximized() || win.isMinimized()) return;
  const current = win.getBounds();
  const area = screen.getDisplayMatching(current).workArea;
  const { minWidth, minHeight, ...bounds } = editorBounds(area, current);
  const [w, h] = win.getMinimumSize();
  if (minWidth !== w || minHeight !== h) win.setMinimumSize(minWidth, minHeight);
  if (Object.keys(bounds).some(key => current[key] !== bounds[key])) win.setBounds(bounds);
}

module.exports = { editorBounds, fitEditor };
