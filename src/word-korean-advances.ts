import { useWindowsHwpMetrics } from './hwp/layout-platform';

const wordBody = 'p[data-word-paragraph-style][data-word-line-rule="exact"][data-exact-line-height]';
export const wordSerifAdvance = 'data-word-serif-advance';
const namedSerif = /^(?:휴먼명조|바탕|Batang)$/i;
const firstFace = (value: string) => value.split(',')[0].replace(/["']/g, '').trim();
let context: CanvasRenderingContext2D | null = null;
const extent = 1024;

type Advance = { letter: number; space: number };
function measureSerif(ctx: CanvasRenderingContext2D, family: string, size: number): Advance | undefined {
  // Test the design advances independently from the installed small-size
  // raster strike. A different Korean font or an unrounded face needs no help.
  ctx.font = extent + 'px ' + family;
  const width = (s: string) => ctx.measureText(s).width;
  if (width('가') !== extent || width('한') !== extent || width(' ') !== 341 ||
      width('A') !== 754 || width('i') !== 296 || width('-') !== 640) return;
  ctx.font = size + 'px ' + family;
  const em = width('가'), gap = width(' ');
  if (!Number.isInteger(em) || !Number.isInteger(gap) || width('한') !== em) return;
  const letter = size - em, space = size * 341 / extent - gap;
  if (letter < 0 || letter > .5 || space < 0 || space > 1 || Math.max(letter, space) < 1 / 64) return;
  // Letter spacing is charged to spaces as well.
  return { letter, space: space - letter };
}

type Run = { span: HTMLElement; from: number; to: number; style: string };
/** Only expand a complete, single line of ordinary Word text that already
 * has room for the measured advances. No font size or line height changes. */
export function wordKoreanAdvances(p: HTMLElement): Run[] | undefined {
  if (!p.matches(wordBody) || !useWindowsHwpMetrics() || !/[가-힣]/.test(p.textContent ?? '') ||
      p.closest('td,th,li,blockquote,[data-document-textbox],[data-document-note],[data-column-count]') ||
      p.matches('[data-print-paragraph-fragment],[data-print-soft-end],[data-hwp-source-wrap],[data-hwp-body-line],' +
        '[data-hwp-source-spaces],[data-hwp-cell-line],[data-hwp-korean-serif-strut]') ||
      p.querySelector(':scope > :not(span),span :not(u,[data-word-serif-advance]),[data-docx-tab],.ProseMirror-widget,' +
        '[data-page-number],[data-note-reference],[data-document-field],[data-flow-widget],[style*="--word-character-scale"]')) return;
  const css = getComputedStyle(p);
  if (!Number.isFinite(parseFloat(css.lineHeight)) || css.direction !== 'ltr' || css.writingMode !== 'horizontal-tb' || css.transform !== 'none' ||
      !['left', 'start', 'justify'].includes(css.textAlign) ||
      Math.abs(p.clientHeight - parseFloat(css.lineHeight)) > .6) return;
  context ??= document.createElement('canvas').getContext('2d');
  if (!context) return;
  const runs: Run[] = [];
  let at = 0, width = 0;
  for (const child of p.childNodes) {
    const text = child.textContent ?? '';
    if (!text) continue;
    const span = child instanceof HTMLElement ? child : p;
    const run = getComputedStyle(span);
    if (run.transform !== 'none' || run.textTransform !== 'none' || run.fontStyle !== 'normal' ||
        run.fontWeight !== '400' || run.direction !== 'ltr' || parseFloat(run.wordSpacing) ||
        /[\t\r\n\u0300-\u036f\ud800-\udfff]/.test(text)) return;
    const size = parseFloat(run.fontSize);
    if (!(size > 0)) return;
    const base = parseFloat(run.letterSpacing) || 0;
    context.font = run.fontSize + ' ' + run.fontFamily;
    width += context.measureText(text).width + base * text.length;
    if (span !== p && namedSerif.test(firstFace(run.fontFamily))) {
      const delta = measureSerif(context, run.fontFamily, size);
      if (delta) {
        width += text.length * delta.letter + (text.match(/ /g)?.length ?? 0) * delta.space;
        const style = `letter-spacing:${base + delta.letter}px;word-spacing:${delta.space}px`;
        runs.push({ span, from: at, to: at + text.length, style });
      }
    }
    at += text.length;
  }
  const room = p.clientWidth - parseFloat(css.paddingLeft) - parseFloat(css.paddingRight) - Math.max(0, parseFloat(css.textIndent));
  if (runs.length && width + 1 < room) return runs;
}

export function layoutKoreanWordAdvances(root: HTMLElement) {
  if (!useWindowsHwpMetrics()) return;
  const trials = [];
  for (const p of root.querySelectorAll<HTMLElement>('.print-content > ' + wordBody)) {
    const runs = wordKoreanAdvances(p);
    if (runs && !p.querySelector('[' + wordSerifAdvance + ']'))
      trials.push({ p, runs, before: p.getBoundingClientRect() });
  }
  for (const { runs } of trials) for (const { span, style } of runs) {
    const inner = document.createElement('span');
    inner.setAttribute(wordSerifAdvance, 'true');
    inner.style.cssText = style;
    inner.append(...span.childNodes);
    span.append(inner);
  }
  const rejected = trials.filter(({ p, before }) => {
    const box = p.getBoundingClientRect();
    return box.height !== before.height || box.width !== before.width || box.x !== before.x || box.y !== before.y ||
      p.scrollWidth > p.clientWidth + 1;
  });
  for (const { p } of rejected)
    for (const child of p.querySelectorAll('[' + wordSerifAdvance + ']')) child.replaceWith(...child.childNodes);
}
