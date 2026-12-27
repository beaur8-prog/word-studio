import { usesCalibriSpaceFallback, wordFallbackLineHeight } from './word-font-fallbacks';

// A CSS 'normal' line measured at the current text size is rounded to
// device pixels. Recover fractional leading only for faces whose measured
// design box AND space advance match the Word samples, on any platform.
// A font alias, substitute or different version keeps its existing policy.
const profiles = new Map<string, readonly number[]>([
  ['calibri', [1950, 550, 463]], ['calibri light', [1950, 550, 463]],
  ['candara', [1950, 550, 444, 422, 433]],
  ['verdana', [2059, 430, 720, 700]],
  ['cambria', [1946, 455, 451, 413, 373]],
  ['arial black', [2254, 634, 683]],
]);
const units = 2048;
const ratios = new Map<string, number | null>();
let probe: CanvasRenderingContext2D | null | undefined;
export function resetWordNativeMetrics() {
  ratios.clear();
  corrections.clear();
  probe = undefined;
}

function designHeight(css: CSSStyleDeclaration, family = css.fontFamily.split(',')[0].replace(/["']/g, '').trim().toLowerCase()) {
  const profile = profiles.get(family);
  if (!profile || (family === 'calibri' && usesCalibriSpaceFallback()) || !['400', '700'].includes(css.fontWeight) ||
      !['normal', 'italic'].includes(css.fontStyle) || css.fontStretch !== '100%') return null;
  const key = `${css.fontStyle} ${css.fontWeight} ${units}px ${JSON.stringify(family)}`;
  let ratio = ratios.get(key);
  if (ratio === undefined) {
    if (probe === undefined) probe = document.createElement('canvas').getContext('2d');
    if (!probe) return null;
    probe.font = key;
    const box = probe.measureText('Ag');
    const [ascent, descent, ...spaces] = profile;
    ratio = box.fontBoundingBoxAscent === ascent && box.fontBoundingBoxDescent === descent &&
      spaces.includes(probe.measureText(' ').width) ? (ascent + descent) / units : null;
    ratios.set(key, ratio);
  }
  const size = parseFloat(css.fontSize);
  return ratio && Number.isFinite(size) && size > 0 ? size * ratio : null;
}

/** The paragraph mark and every run contribute to the single-line box.
 * Do not change HWP, explicit leading, non-Latin or complex inline content. */
export function nativeWordAutoHeight(paragraph: HTMLElement, style: CSSStyleDeclaration, header = false) {
  if (!paragraph.hasAttribute('data-word-paragraph-style') || style.direction !== 'ltr' ||
      style.writingMode !== 'horizontal-tb') return null;
  const strut = designHeight(style);
  if (strut === null || paragraph.closest('[data-hwp-body-line],[data-hwp-cell-line],[data-hwp-source-wrap]') ||
      paragraph.querySelector('sup,sub,svg,canvas,[data-symbol-font],[data-word-overlap],[data-note-reference]') ||
      paragraph.querySelector(header ? 'img:not([data-image-floating])' : 'img:not(.ProseMirror-separator)')) return null;
  let height = strut;
  const walker = document.createTreeWalker(paragraph, NodeFilter.SHOW_TEXT);
  while (walker.nextNode()) {
    const node = walker.currentNode as Text;
    const parent = node.parentElement;
    if (!node.data || !parent || parent.closest('.pagination-gap,.pagination-cell-gap,[data-flow-widget]')) continue;
    if (/[^\t\r\n\u0020-\u024f\u2000-\u206f\u20ac]/.test(node.data)) return null;
    if (parent !== paragraph) {
      const run = designHeight(getComputedStyle(parent));
      if (run === null) return null;
      height = Math.max(height, run);
    }
  }
  return height;
}

// The renderer rounds font sizes to hundredths of a CSS pixel when shaping.
// Compare at the requested size and at design scale, using the mean unkerned
// advance of the active alphabet. Never change the font size stored in DOCX.
const corrections = new Map<string, number>();
export function wordBodyAdvance(p: HTMLElement) {
  if (!p.matches('p[data-word-paragraph-style][data-word-line-rule="auto"]') ||
      p.style.letterSpacing || p.style.wordSpacing || p.querySelector(
        'br:not(.ProseMirror-trailingBreak),[data-document-field],[style*="letter-spacing"],[style*="font-kerning"]')) return null;
  const css = getComputedStyle(p);
  const family = css.fontFamily.split(',')[0].replace(/["']/g, '').trim().toLowerCase();
  const size = parseFloat(css.fontSize);
  const adventor = family === 'century gothic' && wordFallbackLineHeight(css, 'Ag', true) !== null;
  if ((!adventor && !['calibri', 'candara', 'verdana'].includes(family)) || size >= 14 * 4 / 3 ||
      css.fontWeight !== '400' || css.fontStyle !== 'normal' || css.textTransform !== 'none' ||
      !['left', 'start'].includes(css.textAlign) || css.writingMode !== 'horizontal-tb' || css.direction !== 'ltr' ||
      (!adventor && (p.querySelector('[data-docx-tab]') || nativeWordAutoHeight(p, css) === null))) return null;
  if (probe === undefined) probe = document.createElement('canvas').getContext('2d');
  if (!probe) return null;
  const walker = document.createTreeWalker(p, NodeFilter.SHOW_TEXT);
  let hasText = false;
  while (walker.nextNode()) {
    const node = walker.currentNode as Text;
    if (!node.data.trim() || !node.parentElement || node.parentElement.closest('[data-flow-widget]')) continue;
    const run = getComputedStyle(node.parentElement);
    if ((adventor && wordFallbackLineHeight(run, node.data.replace(/[\t\r\n]/g, ' '), true) === null) ||
        run.fontFamily !== css.fontFamily || run.fontSize !== css.fontSize ||
        run.fontWeight !== css.fontWeight || run.fontStyle !== css.fontStyle) return null;
    hasText = true;
  }
  if (!hasText) return null;
  const key = css.fontSize + ' ' + JSON.stringify(family);
  const cached = corrections.get(key);
  if (cached !== undefined) return cached;
  const sample = 'abcdefghijklmnopqrstuvwxyz ';
  probe.fontKerning = 'none';
  probe.font = units + 'px ' + JSON.stringify(family);
  const expected = probe.measureText(sample).width * size / units;
  probe.font = key;
  const delta = (expected - probe.measureText(sample).width) / sample.length;
  if (!Number.isFinite(delta) || Math.abs(delta) > .01) return null;
  if (corrections.size >= 128) corrections.clear();
  corrections.set(key, delta);
  return delta;
}

// The visible U+2022 can also be Calibri on a Gill Sans MT list. The
// fallback's measured ascent is 1903. Use only the missing first-line
// ascent when both faces are known, leaving the remaining pitch intact.
export function calibriBulletRise(p: HTMLElement) {
  const css = getComputedStyle(p), size = parseFloat(css.fontSize);
  if (!p.matches('p[data-word-line-rule="auto"]') || p.style.wordSpacing || p.style.letterSpacing ||
      p.querySelector('br:not(.ProseMirror-trailingBreak),sup,sub,[style*="letter-spacing"]') ||
      css.direction !== 'ltr' || css.writingMode !== 'horizontal-tb' ||
      !['left', 'start'].includes(css.textAlign) || css.fontWeight !== '400' || css.fontStyle !== 'normal' ||
      css.fontFamily.replace(/["']/g, '').toLowerCase() !== 'gill sans mt' ||
      wordFallbackLineHeight(css, p.textContent || '') !== size * 2375 / units ||
      designHeight(css, 'calibri') === null) return null;
  for (const run of p.querySelectorAll('span,strong,em')) {
    const style = getComputedStyle(run);
    if (style.fontFamily !== css.fontFamily || style.fontSize !== css.fontSize ||
        style.fontWeight !== css.fontWeight || style.fontStyle !== css.fontStyle) return null;
  }
  return size * (1950 - 1903) / units;
}

// Symbol has a taller ascent than Calibri/Candara. Only the line with
// the marker needs the difference. A continuation retains the body pitch.
export function nativeWordSymbolRise(p: HTMLElement, advance = wordBodyAdvance(p)) {
  const css = getComputedStyle(p);
  if (!/^(calibri|candara)$/i.test(css.fontFamily.split(',')[0].replace(/["']/g, '').trim()) ||
      advance === null) return null;
  return parseFloat(css.fontSize) * (2059 - 1950) / units;
}
