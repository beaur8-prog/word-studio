import { hwpSourceSpacesAttribute } from '../hwp-text-advances';
import type { HwpFontRun } from './script-fonts';

const fixedFace = /^(?:굴림체|GulimChe)$/i;
export const numericLabel = (text: string) =>
  text.length <= 128 && /[0-9]/.test(text) && /^[0-9,.()/%:+-]+$/.test(text);

// The source editor applies tracking as a percentage of each advance.
// GulimChe figures and punctuation occupy half an em, so the full-em
// value emitted by the clipboard would double their tracking in Word.
export function wordNumberSpacing(
  html: string,
  text: string,
  runs: HwpFontRun[],
  shape: () => { spacings: number[]; relativeSizes: number[]; ratios: number[]; fontSize: number },
) {
  if (
    runs.length !== 1 ||
    !numericLabel(text) ||
    !fixedFace.test(runs[0].fonts[0]) ||
    runs[0].start !== 0 ||
    runs[0].end !== text.length ||
    !runs[0].fonts.every((f) => fixedFace.test(f)) ||
    !/^<p\b[^>]*>\s*<span style="[^"]*">[^<>]+<\/span>\s*<\/p>$/.test(html) ||
    !html.includes('>' + text + '</span>') ||
    html.includes(hwpSourceSpacesAttribute)
  )
    return html;
  const { spacings, relativeSizes, ratios, fontSize } = shape();
  const value = spacings?.[0];
  const uniform = (values: unknown[], n: number) =>
    Array.isArray(values) && values.length === 7 && values.every((x) => x === n);
  if (
    !Number.isSafeInteger(fontSize) ||
    fontSize <= 0 ||
    !Number.isInteger(value) ||
    Math.abs(value) > 50 ||
    !uniform(spacings, value) ||
    !uniform(relativeSizes, 100) ||
    !uniform(ratios, 100)
  )
    return html;
  const spacing = /letter-spacing:\s*(-?[\d.]+)px\b/;
  const actual = Number(spacing.exec(html)?.[1] || 0);
  if (Math.abs(actual - (fontSize * value) / 7500) > 0.051) return html;
  const twips = Math.round((fontSize * value) / 1000);
  return html
    .replace(/^<p\b/, '<p ' + hwpSourceSpacesAttribute + '="true"')
    .replace(spacing, 'letter-spacing:' + twips / 20 + 'pt');
}

/** Undo the unit conversion on the disposable native paste, never the live
 * model. A DOCX authored in Word uses the same absolute tracking units. */
export function nativeNumberSpacing(root: HTMLElement) {
  for (const run of root.querySelectorAll<HTMLElement>(
    'td span[style*="letter-spacing"],th span[style*="letter-spacing"]',
  )) {
    const family = run.style.fontFamily.replace(/^["']|["']$/g, '');
    const match = /^(-?[\d.]+)(pt|px)$/.exec(run.style.letterSpacing);
    if (!match || run.childElementCount || !fixedFace.test(family) || !numericLabel(run.textContent ?? ''))
      continue;
    const size = /^([\d.]+)(pt|px)$/.exec(run.style.fontSize);
    if (!size) continue;
    const fraction =
      (Number(match[1]) * (match[2] === 'px' ? 0.75 : 1)) / (Number(size[1]) * (size[2] === 'px' ? 0.75 : 1));
    if (Math.abs(fraction) <= 0.25) run.style.letterSpacing = Number(match[1]) * 2 + match[2];
  }
}
