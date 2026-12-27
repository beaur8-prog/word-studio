import { isAndroidRuntime } from '../android/platform';

// A desktop bridge is authoritative, even with an emulated user agent.
// Never opt an Android tablet into the Windows font fallbacks.
export function useWindowsHwpMetrics() {
  if (typeof window === 'undefined') return false;
  if (window.wordDesktop) return window.wordDesktop.platform === 'win32';
  return !isAndroidRuntime() && /^Win(32|64)$/i.test(navigator.platform);
}

// Only use on an attached, disposable probe. Windows prints at one
// device pixel per CSS pixel regardless of the monitor's display scale.
// The caller divides physical rects by this factor before comparing them
// to source widths or heights. Authored sizes and the live zoom stay put.
export function setHwpPrintMeasureScale(probe: HTMLElement) {
  if (window.wordDesktop?.platform !== 'win32' || !(devicePixelRatio > 1) ||
      !Number.isFinite(devicePixelRatio) || document.body.currentCSSZoom !== 1) return 1;
  const scale = 1 / devicePixelRatio;
  probe.style.zoom = String(scale);
  if (Math.abs(probe.currentCSSZoom - scale) < .000001) return probe.currentCSSZoom;
  probe.style.removeProperty('zoom');
  return 1;
}
