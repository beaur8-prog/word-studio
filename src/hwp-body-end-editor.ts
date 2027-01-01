import { parseHwpBodyLine, type HwpTerminalLineFit } from './hwp-body-line';
import { measuredHwpInkLines, measuredHwpLineInk } from './hwp-line-ink';
import { hwpWrapFingerprint, normalizeHwpWrapText, parseHwpSourceWrap } from './hwp-text-advances';

// An automatic move normally places the first baseline at the top margin.
// Keep a separate HWP paragraph space only when both source coordinates
// identify it as the first line on the destination page.
export function editorLineTopGap(p: Node | null | undefined, page: number, top: number, scale: number) {
  if (!(p instanceof HTMLParagraphElement) || !p.dataset.hwpSourceWrap?.includes('"authoredNativeLine"') ||
      p.querySelector('br,img,svg,[data-note-reference],[data-docx-tab]')) return 0;
  const wrap = parseHwpSourceWrap(p.dataset.hwpSourceWrap), line = wrap?.authoredNativeLine;
  if (!line || !wrap || line.origin.page !== page || hwpWrapFingerprint(p.textContent ?? '') !== wrap.fingerprint) return 0;
  const box = p.getBoundingClientRect(), css = getComputedStyle(p);
  const before = parseFloat(css.marginTop);
  return before > 0 && before <= line.size && Math.abs(before - line.top) < .2 &&
    Math.abs(line.origin.y - top - before) < .2 && Math.abs(box.height / scale - line.pitch) < .3 &&
    Math.abs(box.width / scale + line.hanging - line.width) < .2 && Math.abs(parseFloat(css.textIndent) + line.hanging) < .1
    ? before : 0;
}

const unsupported = 'a,br,img,svg,table,mark,u,s,del,sup,sub,[data-flow-widget],[data-note-reference],'
  + '[data-page-number],[data-docx-tab],[data-docx-bookmark],[data-word-overlap],[data-symbol-font]';
const inkOffset = '--hwp-editor-body-end-shift';

function ordinaryLine(paragraph: HTMLParagraphElement) {
  const css = getComputedStyle(paragraph);
  return css.writingMode === 'horizontal-tb' && css.direction === 'ltr' && css.transform === 'none' &&
    css.backgroundColor === 'rgba(0, 0, 0, 0)' && css.textShadow === 'none' &&
    !parseFloat(css.borderTopWidth) && !parseFloat(css.borderBottomWidth) &&
    !paragraph.closest('td,th,li,[data-column-count]:not([data-column-count="1"])') &&
    !paragraph.matches('[data-print-paragraph-fragment],[data-paragraph-border-box],[data-word-paragraph-bottom-border]') &&
    !paragraph.querySelector(unsupported);
}

function relativeRunBoxes(paragraph: HTMLParagraphElement, scale: number, shift = 0, visible = false) {
  const frame = paragraph.getBoundingClientRect(), range = document.createRange();
  const walker = document.createTreeWalker(paragraph, NodeFilter.SHOW_TEXT), boxes: number[][] = [];
  while (walker.nextNode()) {
    const text = walker.currentNode as Text;
    if (!text.data.trim()) continue;
    if (visible) {
      range.setStart(text, text.data.length - text.data.trimStart().length);
      range.setEnd(text, text.data.trimEnd().length);
    } else range.selectNodeContents(text);
    const rects = [...range.getClientRects()].filter(box => box.width > 0 && box.height > 0);
    if (rects.length !== 1) return;
    const [box] = rects;
    boxes.push([(box.left - frame.left) / scale, (box.top - frame.top) / scale - shift, box.width / scale, box.height / scale]);
  }
  return boxes.length ? boxes : undefined;
}

function cloneLine(paragraph: HTMLParagraphElement, host: HTMLElement) {
  const css = getComputedStyle(paragraph);
  const clone = paragraph.cloneNode(true) as HTMLParagraphElement;
  clone.style.removeProperty(inkOffset);
  clone.style.width = css.width;
  clone.style.margin = '0';
  for (const property of ['fontFamily', 'fontSize', 'fontStyle', 'fontWeight', 'letterSpacing', 'wordSpacing',
    'whiteSpace', 'textAlign', 'textIndent', 'lineHeight', 'minHeight', 'direction', 'writingMode'] as const)
    clone.style[property] = css[property];
  clone.lang = paragraph.closest<HTMLElement>('[lang]')?.lang || document.documentElement.lang;
  host.append(clone);
  return clone;
}

/** A hard line break in a two-line hanging paragraph does not require
 * trailing leading after the second line. Test actual painted glyphs, not
 * the paragraph's nominal height. No inline content is removed or scaled. */
export function hangingPairBottom(p: HTMLElement, scale: number, room: number) {
  if (!(p instanceof HTMLParagraphElement) || !p.dataset.hwpSourceWrap?.includes('"terminalInk"') ||
      !(scale > 0 && room > 0) || !p.querySelector('br:not(.ProseMirror-trailingBreak)') ||
      p.closest('td,th,li,[data-document-note],[data-column-count],[data-document-textbox]') ||
      p.matches('[data-print-paragraph-fragment],[data-paragraph-border-box],[data-word-paragraph-bottom-border]') ||
      p.querySelector(':not(span,strong,b,i,em,br),[data-docx-tab],[data-document-field],[data-note-reference],[data-word-overlap]')) return;
  const proof = parseHwpSourceWrap(p.dataset.hwpSourceWrap), pair = proof?.authoredBodyLines;
  if (!pair?.terminalInk || !proof || proof.ends.length !== 2 || pair.pageCut || pair.alignment ||
      !(room >= pair.pitch + pair.size - .2 && room < 2 * pair.pitch)) return;
  const css = getComputedStyle(p);
  if (css.textAlign !== 'justify' || css.direction !== 'ltr' || css.writingMode !== 'horizontal-tb' ||
      css.transform !== 'none' || css.textShadow !== 'none' || css.backgroundColor !== 'rgba(0, 0, 0, 0)' ||
      parseFloat(css.borderTopWidth) || parseFloat(css.borderBottomWidth) || parseFloat(css.marginRight) ||
      Math.abs(parseFloat(css.fontSize) - pair.size) > .08 || Math.abs(parseFloat(css.lineHeight) - pair.pitch) > .12 ||
      Math.abs(parseFloat(css.textIndent) + pair.hanging) > .15 ||
      Math.abs(parseFloat(css.marginLeft) - pair.hanging) > .15 ||
      Math.abs(parseFloat(css.width) + pair.hanging - pair.width) > .2) return;
  const host = document.createElement('div');
  host.className = p.closest('.tiptap') ? 'tiptap' : 'print-content';
  host.style.cssText = 'position:fixed;left:-100000px;top:0;width:max-content;height:auto;visibility:hidden;pointer-events:none';
  document.body.append(host);
  try {
    const copy = cloneLine(p, host);
    const gaps = copy.querySelectorAll('.pagination-gap.ProseMirror-widget,.pagination-cell-gap.ProseMirror-widget');
    for (const gap of gaps) gap.remove();
    if (copy.querySelectorAll('br').length !== 1 || copy.querySelector('[data-flow-widget]')) return;
    const br = copy.querySelector('br')!;
    const range = document.createRange();
    range.selectNodeContents(copy); range.setEndBefore(br);
    const first = range.toString();
    const text = first + '\n' + copy.textContent!.slice(first.length);
    if (hwpWrapFingerprint(text) !== proof.fingerprint ||
        normalizeHwpWrapText(first).length !== proof.ends[0] || normalizeHwpWrapText(text).length !== proof.ends[1]) return;
    const box = copy.getBoundingClientRect();
    if (Math.abs(box.height - 2 * pair.pitch) > .25 ||
        Math.abs(box.width - p.getBoundingClientRect().width / scale) > .1) return;
    const current = relativeRunBoxes(p, scale, 0, true), comparison = relativeRunBoxes(copy, 1, 0, true);
    if (!current || !comparison || current.length !== comparison.length ||
        comparison.some((run, i) => run.some((x, j) => !(gaps.length && j === 1) && Math.abs(x - current[i][j]) > .1))) return;
    const lines = measuredHwpInkLines(copy, 1, pair.size, true);
    if (lines?.length !== 2 || lines[0].top < box.top || lines[1].top < lines[0].bottom ||
        Math.abs(lines[1].baseline - lines[0].baseline - pair.pitch) > .2) return;
    const bottom = lines[1].bottom - box.top;
    if (bottom <= room) return bottom;
  } finally { host.remove(); }
}

function provenInk(paragraph: HTMLParagraphElement, clone: HTMLParagraphElement, scale: number, maxFont: number) {
  const active = relativeRunBoxes(paragraph, scale, parseFloat(paragraph.style.getPropertyValue(inkOffset)) || 0);
  const sample = relativeRunBoxes(clone, 1);
  const box = clone.getBoundingClientRect(), actual = paragraph.getBoundingClientRect();
  if (!active || !sample || active.length !== sample.length || Math.abs(box.height - actual.height / scale) > 1 / 32 ||
      Math.abs(box.width - actual.width / scale) > 1 / 32 ||
      sample.some((run, i) => run.some((edge, j) => Math.abs(edge - active[i][j]) > 1 / 16))) return;
  const ink = measuredHwpLineInk(clone, 1, maxFont);
  return ink && { top: ink.top - box.top, bottom: ink.bottom - box.top, baseline: ink.baseline - box.top };
}

/** A substitute face can descend further below its baseline, even when
 * the native cut is explicit. Require both adjacent source lines to agree
 * on the pitch and the physical text area before absorbing rounding at
 * the foot of the page. The callers check both actual ink boundaries. */
export function sourceBodyInkShift(paragraph: HTMLElement, previous: HTMLElement, source: HwpTerminalLineFit,
  room: number, baseline: number, bottom: number) {
  const delta = source.baseline - baseline;
  if (Math.abs(room - source.remainder) <= .25 && bottom + delta <= room) return delta;
  const a = parseHwpSourceWrap(previous.dataset.hwpSourceWrap), b = parseHwpSourceWrap(paragraph.dataset.hwpSourceWrap);
  const first = a?.authoredNativeLine, last = b?.authoredNativeLine;
  if (!first || !last || a?.fingerprint !== source.preceding || b?.fingerprint !== source.fingerprint ||
      first.origin.page !== last.origin.page || Math.abs(first.origin.x - last.origin.x) > .1 ||
      Math.abs(last.origin.y - first.origin.y - first.pitch) > .15 || Math.abs(last.top - first.top - first.pitch) > .1 ||
      Math.abs(last.ascent - source.baseline) > .1 || Math.abs(last.width - source.width) > .15 ||
      Math.abs(first.width - last.width) > .15 || Math.abs(first.pitch - last.pitch) > .1 ||
      Math.abs(last.size - first.size) > .08 || Math.abs(last.size - source.remainder) > .5 ||
      !(room < source.remainder && source.remainder - room < Math.min(2, last.size / 12) && bottom > room)) return;
  for (const [p, line] of [[previous, first], [paragraph, last]] as const) {
    const css = getComputedStyle(p);
    if (Math.abs(parseFloat(css.textIndent) + line.hanging) > .1 ||
        Math.abs(parseFloat(css.marginLeft) - line.hanging) > .1 || parseFloat(css.marginRight) ||
        Math.abs(parseFloat(css.width) + line.hanging - line.width) > .15 ||
        Math.abs(parseFloat(css.fontSize) - line.size) > .07 || css.textAlign !== 'justify') return;
  }
  // The outline measurement already contains antialiasing allowance.
  const fit = room - bottom - 1 / 16;
  if (Math.abs(fit - delta) <= last.size / 6) return fit;
}

/** The pager provides the natural room after removing old view-only gaps.
 * Probe the same laid-out runs outside ProseMirror before admitting paint
 * on a sheet where the full paragraph box would not fit. */
export function editorSourceBodyEnd(
  paragraph: HTMLParagraphElement,
  previous: HTMLParagraphElement,
  scale: number,
  room: number,
) {
  const policy = parseHwpBodyLine(paragraph.dataset.hwpBodyLine), source = policy?.bodyEndFit;
  if (!policy || !source || paragraph.dataset.hwpBodyLayout !== 'mixed-top' || !(scale > 0) || previous === paragraph ||
      paragraph.parentElement !== previous.parentElement || !(room > 0 && room < policy.base) ||
      Math.abs(room - source.remainder) > 2 || !ordinaryLine(paragraph) || !ordinaryLine(previous) ||
      hwpWrapFingerprint(paragraph.textContent ?? '') !== source.fingerprint ||
      hwpWrapFingerprint(previous.textContent ?? '') !== source.preceding) return;
  let sibling = paragraph.previousElementSibling;
  if (sibling?.matches('.ProseMirror-widget.pagination-gap')) sibling = sibling.previousElementSibling;
  if (sibling !== previous) return;
  const box = paragraph.getBoundingClientRect(), prior = previous.getBoundingClientRect();
  const indent = parseFloat(getComputedStyle(paragraph).textIndent) || 0;
  if (Math.abs(box.width / scale - Math.min(0, indent) - source.width) > .15 ||
      Math.abs(box.height / scale - policy.base) > .1 || !paragraph.querySelector('[data-hwp-body-run]')) return;

  const host = document.createElement('div');
  host.className = 'tiptap';
  host.setAttribute('aria-hidden', 'true');
  host.style.cssText = 'position:fixed;top:0;left:-100000px;visibility:hidden;pointer-events:none;min-height:0;padding:0';
  const pre = cloneLine(previous, host), tail = cloneLine(paragraph, host);
  document.body.append(host);
  try {
    const limit = policy.maxFont ?? policy.font;
    const preceding = provenInk(previous, pre, scale, limit), ink = provenInk(paragraph, tail, scale, limit);
    if (!preceding || !ink) return;
    const shift = sourceBodyInkShift(paragraph, previous, source, room, ink.baseline, ink.bottom);
    if (shift === undefined) return;
    const bottom = ink.bottom + shift, gap = prior.height / scale - preceding.bottom + ink.top + shift;
    if (shift < -.05 && shift >= -4 && bottom <= room && gap >= .5)
      return { bottom, style: `${inkOffset}:${shift}px` };
  } finally { host.remove(); }
}
