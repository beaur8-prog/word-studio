import { isAndroidRuntime } from '../android/platform';

// A desktop bridge is authoritative, even with an emulated user agent.
// Never opt an Android tablet into the Windows font fallbacks.
export function useWindowsHwpMetrics() {
  if (typeof window === 'undefined') return false;
  if (window.wordDesktop) return window.wordDesktop.platform === 'win32';
  return !isAndroidRuntime() && /^Win(32|64)$/i.test(navigator.platform);
}
