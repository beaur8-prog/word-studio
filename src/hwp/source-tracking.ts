export const hwpSourceTrackingAttribute = 'data-hwp-source-tracking';

/** The clipboard has already rounded the source distance to tenths of a pixel.
 * Keep that CSS for the HWP view, but write the nearest authored twip in DOCX
 * while its original font size and rounded CSS tracking are still active. */
export function authoredTrackingTwips(value: unknown, fontSize: unknown, letterSpacing: unknown) {
  if (typeof value !== 'string' || !/^\d{1,6}:-\d{1,5}(?:\.\d{1,3})?$/.test(value) ||
      typeof fontSize !== 'string' || !/^\d+(?:\.\d+)?pt$/.test(fontSize) ||
      typeof letterSpacing !== 'string' || !/^-(?:\d+\.?\d*|\.\d+)px$/.test(letterSpacing)) return;
  const [size, twips] = value.split(':').map(Number);
  const percent = twips * 500 / size;
  const pixels = parseFloat(letterSpacing);
  const nativePercent = Math.round(percent);
  if (Math.abs(parseFloat(fontSize) * 100 - size) > .000001 || !Number.isFinite(percent) ||
      Math.abs(percent - nativePercent) > .000001 || nativePercent < -50 || nativePercent >= 0 ||
      Math.abs(pixels * 10 - Math.round(pixels * 10)) > .000001 ||
      Math.abs(pixels * 15 - twips) > .750001 || Math.round(pixels * 15) === Math.round(twips)) return;
  return Math.round(twips);
}
