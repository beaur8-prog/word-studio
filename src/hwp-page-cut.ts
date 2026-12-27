import { authoredCellParagraphScale, cellCharacterScaleDimensions } from './cell-character-scale';
import { horizontalInkFits } from './hwp-source-cell-lines';
import { hwpWrapFingerprint, normalizeHwpWrapText, parseHwpSourceWrap } from './hwp-text-advances';
import { paragraphLineOffsets, splitText } from './paragraph-fragments';

const viewFurniture = '.pagination-gap,.pagination-cell-gap,[data-flow-widget]';
const objects = 'br,svg,table,sup,sub,[data-note-reference],[data-page-number],[data-docx-tab],' +
  '[data-docx-bookmark],[data-word-overlap],[data-symbol-font]';

export function hwpPageCutSource(p: HTMLParagraphElement) {
  if (p.dataset.printParagraphFragment ||
      p.closest('td,th,li,[data-document-textbox],[data-document-note],[data-column-count]') ||
      p.querySelector(objects + ',img,a,[data-document-field],[contenteditable="true"]')) return;
  const proof = parseHwpSourceWrap(p.dataset.hwpSourceWrap), source = proof?.authoredBodyLines;
  const cut = source?.pageCut, text = p.textContent || '';
  if (!proof || !source || !cut || cut.offset >= text.length || hwpWrapFingerprint(text) !== proof.fingerprint ||
      normalizeHwpWrapText(text.slice(0, cut.offset)).length !== proof.ends[cut.head - 1] ||
      normalizeHwpWrapText(text).length !== proof.ends.at(-1) ||
      new Intl.Segmenter(undefined, { granularity: 'grapheme' }).segment(text).containing(cut.offset)?.index !== cut.offset) return;
  return { proof, source, cut };
}

/** A soft HWP cut is a hint only at the matching physical boundary.
 * Validate both pieces without widgets before changing the editor gutter
 * or the print fragment. The model still contains one editable paragraph. */
export function measuredHwpPageCut(p: HTMLElement, page: number, count: number, scale = 1) {
  if (!(p instanceof HTMLParagraphElement) || !p.dataset.hwpSourceWrap?.includes('"pageCut"')) return;
  const match = hwpPageCutSource(p);
  if (!match) return;
  const { proof, source, cut } = match;
  if (page !== source.origin.page || cut.head >= count ||
      count > proof.ends.length || count < proof.ends.length - 1) return;
  const natural = paragraphLineOffsets(p), edge = natural[cut.head - 1];
  if (edge === undefined || cut.offset <= (natural[cut.head - 2] ?? 0)) return;
  // Word preserves horizontal scale as a run property. Apply it to an
  // entire continued paragraph only if all its runs agree and the local
  // fallback cannot fit the author's last character at normal width.
  const active = p.hasAttribute('data-word-cell-scale-hanging');
  const needsScale = active || edge < cut.offset;
  const percent = needsScale ? authoredCellParagraphScale(p) : null;
  if (needsScale && (!percent || percent >= 100)) return;
  const factor = (percent ?? 100) / 100;
  const css = getComputedStyle(p), box = p.getBoundingClientRect(), width = box.width / scale;
  if (css.textAlign !== 'justify' || css.direction !== 'ltr' || css.writingMode !== 'horizontal-tb' ||
      (active ? p.style.transform !== `scaleX(${factor})` : css.transform !== 'none') ||
      !(Math.abs(parseFloat(css.lineHeight) - source.pitch) < .2) ||
      Math.abs(width + source.hanging - source.width) > .25 ||
      Math.abs(parseFloat(css.textIndent) * (active ? factor : 1) + source.hanging) > .1 ||
      Math.abs(parseFloat(css.marginLeft) - source.hanging) > .1 || parseFloat(css.marginRight) ||
      Math.abs(parseFloat(css.fontSize) - source.size) > .1) return;
  // Check only objects that can actually change the width of these lines.
  const exclusions = 'img[data-image-floating],.table-wrap-frame,[data-textbox-position="floating"]';
  for (const anchor of p.parentElement?.querySelectorAll(exclusions) ?? []) {
    const rect = anchor.getBoundingClientRect();
    if (rect.top < box.bottom && rect.bottom > box.top) return;
  }
  const host = document.createElement('div');
  host.className = 'tiptap';
  host.style.cssText = 'position:fixed;left:-50000px;top:0;visibility:hidden;pointer-events:none;padding:0;min-height:0;width:' +
    (width + source.hanging) + 'px';
  const model = p.cloneNode(true) as HTMLParagraphElement;
  model.querySelectorAll(viewFurniture).forEach(widget => widget.remove());
  const style = percent ? cellCharacterScaleDimensions(percent, source.hanging, false, '--word-cell-scale-indent') : '';
  if (style) {
    model.dataset.wordCellScaleHanging = 'true';
    model.style.cssText += ';' + style;
  }
  const pieces = splitText(model, cut.offset);
  for (const part of pieces) {
    part.style.marginTop = part.style.marginBottom = '0';
    host.append(part);
  }
  document.body.append(host);
  try {
    const bounds = host.getBoundingClientRect(), range = document.createRange();
    if (pieces.every((part, i) => {
      const lines = i ? count - cut.head : cut.head;
      const rect = part.getBoundingClientRect(), offsets = paragraphLineOffsets(part);
      if (Math.abs(rect.height - lines * source.pitch) > .25 || offsets.length + 1 !== lines) return false;
      // Lines before the last retained line must be untouched. A justified
      // line can already have a small bearing outside its negative tracking.
      if (!i && !percent && offsets.some((offset, index) => offset !== natural[index])) return false;
      const band = i || percent ? undefined : { top: rect.bottom - source.pitch, bottom: rect.bottom };
      return horizontalInkFits(part, range, bounds, factor, band);
    })) return { ...cut, style };
  } finally { host.remove(); }
}
