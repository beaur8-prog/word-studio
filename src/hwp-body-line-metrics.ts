import { editorPaperRects } from './editor-visible-pages';
import { editorFlowSpacing, flowHyphen } from './hwp-flow-spacing';
import { dispatchLayoutDecorations } from './editor-layout-decorations';
import { editorLayoutResume, editorLayoutSuspended } from './editor-layout-task';
import { Extension } from '@tiptap/core';
import { Plugin, PluginKey } from '@tiptap/pm/state';
import type { Node as ModelNode } from '@tiptap/pm/model';
import { Decoration, DecorationSet } from '@tiptap/pm/view';
import { activeHwpBodyLine, encodeHwpBodyLine, hwpBodyTextLine, parseHwpBodyLine, type HwpBodyLine } from './hwp-body-line';
import { cssPixels } from './hwp-cell-line';
import { followsWithHwpColumnBreak, measureHwpColumnEnd } from './hwp-column-end';
import { measureSourceColumnEnd, sourceColumnPaintStyle, sourceColumnTail, type SourceColumnPlacement } from './hwp-column-source-layout';
import { documentScale } from './document-scale';
import { paragraphLineOffsets } from './paragraph-fragments';
import { tallCellBreaks } from './hwp-tall-cell-lines';
import { horizontalInkFits, insertSourceBreaks, lineOpportunities, sourceLineBoundaries } from './hwp-source-cell-lines';
import { hwpCircledItem, hwpSingleBodyFace, hwpWrapFingerprint, normalizeHwpWrapText, parseHwpSourceWrap } from './hwp-text-advances';
import { matchesStoredWrap } from './hwp-text-advance-layout';
import { familyName, fontUnavailable } from './hwp/source-fonts';
import { sourceBodyInkShift } from './hwp-body-end-editor';
import { measuredHwpInkLines, measuredHwpLineInk, retainedTextBands } from './hwp-line-ink';
import { imageFloating } from './image-floating';
import { useWindowsHwpMetrics } from './hwp/layout-platform';

// A view-only page spacer carries line-height:0; it is not an authored
// run override and must not disable the paragraph's native line policy.
const viewFurniture = '.pagination-gap,.pagination-cell-gap,[data-flow-widget]';
const objects = 'br,svg,table,sup,sub,[data-note-reference],[data-page-number],[data-docx-tab],[data-docx-bookmark],[data-word-overlap],[data-symbol-font]';
function eligible(p: HTMLElement, line: HwpBodyLine) {
  if (line.align === 'column-end' || line.precisePitch) return false;
  if (line.paperHeading) {
    const images = [...p.querySelectorAll<HTMLImageElement>('img:not(.ProseMirror-separator)')];
    const style = getComputedStyle(p), scale = documentScale(p);
    const width = p.getBoundingClientRect().width / scale - Math.min(0, parseFloat(style.textIndent) || 0);
    if (!p.parentElement?.matches('[data-column-count="2"]') || p.closest('li,td,th,[data-document-textbox]') ||
        p.matches('[data-print-paragraph-fragment],[data-print-soft-end]') ||
        hwpWrapFingerprint(p.textContent ?? '') !== line.paperHeading.fingerprint ||
        Math.abs(width - line.paperHeading.width) > .05 + 1 / 15 + 2 / 64 ||
        !images.length || !images.every(image => {
          const native = imageFloating(image.dataset.imageFloating)?.hwpPaperDrawing;
          return native && Math.abs(Number(image.getAttribute('width')) - native.width) <= .16 &&
            Math.abs(Number(image.getAttribute('height')) - native.height) <= .16;
        })) return false;
  } else if (p.querySelector('img')) return false;
  if (Boolean(p.closest('td,th')) !== Boolean(line.cell)) return false;
  if (line.align && (p.closest('li,[data-column-count]:not([data-column-count="1"])') || p.querySelector('u,s,del,mark'))) return false;
  // Column float widgets and caret separators are paint-only in the editor.
  const authoredObjects = p.querySelectorAll(objects);
  const hasObjects = line.paperHeading
    ? [...authoredObjects].some(node => !node.closest(viewFurniture) && !node.matches('.ProseMirror-trailingBreak'))
    : authoredObjects.length > 0;
  return !!p.textContent?.trim() && !hasObjects &&
    ![...p.querySelectorAll<HTMLElement>('[style]')].some(span => {
      if (span.closest(viewFurniture)) return false;
      const size = cssPixels(span.style.fontSize);
      return !!span.style.lineHeight || (line.align === 'top' && size !== null && Math.abs(size - line.font) >= .06);
    });
}
function applyStoredMixedPitch(paragraph: HTMLElement, line: HwpBodyLine) {
  if (!line.storedSingleLine || paragraph.style.height || paragraph.closest('li,[data-column-count]:not([data-column-count="1"])') ||
      paragraph.hasAttribute('data-print-paragraph-fragment')) return;
  const box = paragraph.getBoundingClientRect(), scale = documentScale(paragraph);
  const height = line.base * scale, lower = box.top + height;
  if (!(box.height > height + 1 / 64) || paragraphLineOffsets(paragraph).length) return;
  const range = document.createRange(); range.selectNodeContents(paragraph);
  const glyphBoxes = [...range.getClientRects()].filter(rect => rect.width > 0 && rect.height > 0);
  if (glyphBoxes.length && glyphBoxes.every(rect => rect.top >= box.top && rect.bottom <= lower)) {
    paragraph.style.height = `${line.base}px`;
    paragraph.dataset.hwpStoredMixedPitch = 'true';
  }
}

/** Apply the source advance without moving the visible glyphs. This
 * keeps browser fallback leading from accumulating before a column break. */
function storedColumnHeight(paragraph: HTMLElement, line: HwpBodyLine) {
  const proof = line.columnSingle;
  if (!proof || paragraph.style.height || !paragraph.parentElement?.matches('[data-column-count="2"]') ||
      paragraph.matches('[data-print-paragraph-fragment],[data-print-soft-end],[data-paragraph-border-box],[data-word-paragraph-bottom-border]') ||
      paragraph.querySelector('a,[id],mark,u,s,del,[data-flow-widget]') ||
      hwpWrapFingerprint(paragraph.textContent ?? '') !== proof.fingerprint) return;
  const css = getComputedStyle(paragraph), scale = documentScale(paragraph), indent = parseFloat(css.textIndent);
  const boxes = paragraph.getClientRects();
  if (!(scale > 0 && indent < 0) || css.direction !== 'ltr' || css.writingMode !== 'horizontal-tb' ||
      css.textAlign !== 'justify' || css.transform !== 'none' || boxes.length !== 1) return;
  const box = boxes[0], difference = box.height / scale - line.base;
  const tolerance = .05 + 1 / 15 + 2 / 64;
  if (Math.abs(box.width / scale - indent - proof.width) > tolerance ||
      difference <= 1 / 64 || difference > line.base - line.font) return;
  // Windows outline fonts can have disjoint box tops on one baseline.
  // A single apparent break is safe only if the ink probe below confirms
  // one baseline for every nonempty run and all ink fits the source line.
  const offsets = paragraphLineOffsets(paragraph);
  if (offsets.length && (offsets.length !== 1 || !useWindowsHwpMetrics())) return;
  const ink = measuredHwpLineInk(paragraph, scale, line.font, true);
  if (!ink || ink.top < box.top || ink.bottom > box.top + line.base * scale ||
      !horizontalInkFits(paragraph, document.createRange(), { left: box.left + indent * scale, right: box.right })) return;
  return line.base;
}

// Ink probes insert a baseline marker. Keep those mutations outside
// ProseMirror, where they could disturb the selection or trigger a reparse.
type ColumnPitch = { width: number; natural: number; height?: number };
function editorColumnHeight(p: HTMLElement, line: HwpBodyLine, node: ModelNode, cache: WeakMap<ModelNode, ColumnPitch>) {
  if (p.dataset.hwpBodyLayout !== 'true' || p.parentElement?.dataset.columnCount !== '2' ||
      p.querySelector('[id],br,img,[data-flow-widget]')) return;
  const active = p.dataset.hwpEditorMixedPitch === 'true';
  if (!active && p.style.height) return;
  const scale = documentScale(p), boxes = p.getClientRects();
  if (boxes.length !== 1 || !scale) return;
  const width = boxes[0].width / scale, actual = boxes[0].height / scale;
  if (!active && actual <= line.base + 1 / 64) return;
  const cached = cache.get(node);
  if (cached && Math.abs(cached.width - width) < 1 / 64 &&
      Math.abs((active ? line.base : cached.natural) - actual) < 1 / 32) return cached.height;
  const host = document.createElement('div');
  host.className = 'tiptap';
  host.dataset.columnCount = '2';
  host.style.cssText = 'position:fixed;left:-100000px;top:0;visibility:hidden;pointer-events:none;min-height:0';
  const copy = p.cloneNode(true) as HTMLElement;
  copy.style.removeProperty('height');
  delete copy.dataset.hwpEditorMixedPitch;
  copy.dataset.hwpColumnSerifPrint = 'true';
  copy.style.width = width + 'px';
  host.append(copy);
  document.body.append(host);
  try {
    const natural = copy.getBoundingClientRect().height;
    if (!active && Math.abs(natural - actual) > .1) return;
    const height = storedColumnHeight(copy, line);
    cache.set(node, { width, natural, height });
    return height;
  } finally { host.remove(); }
}

/** Keep the native two-line strut at the unchanged width when the
 * laid-out lines already clear its lower edge. */
function hasMixedBodyLines(paragraph: HTMLElement, line: HwpBodyLine) {
  const wrap = paragraph.dataset.hwpSourceWrap;
  return !!wrap && (line.align === 'mixed-top' && wrap.includes('"authoredBodyLines"') ||
    !line.align && !line.storedSingleLine && wrap.includes('"mixedBodyPitches"'));
}

function storedBodyHeight(paragraph: HTMLElement, line: HwpBodyLine, active = false) {
  const pair = line.mixedLinePair, uniform = line.storedUniformPair;
  const measured = !pair && !uniform && hasMixedBodyLines(paragraph, line);
  if (!pair && !uniform && !measured || paragraph.dataset.hwpBodyLayout !== (line.align === 'mixed-top' ? 'mixed-top' : 'true') ||
      paragraph.style.height && !active ||
      paragraph.matches('[data-print-paragraph-fragment],[data-paragraph-border-box],[data-word-paragraph-bottom-border]') ||
      paragraph.querySelector('a,[id],mark,u,s,del')) return;
  const source = parseHwpSourceWrap(paragraph.dataset.hwpSourceWrap), text = paragraph.textContent ?? '';
  const bodyWidth = source?.bodyWidth ?? (measured ? source?.authoredBodyLines?.width : undefined);
  if (!source || !bodyWidth || source.fingerprint !== hwpWrapFingerprint(text) ||
      source.ends.at(-1) !== normalizeHwpWrapText(text).length) return;
  // A fallback can add empty leading to a line with different run sizes.
  // Longer paragraphs need an independent witness for each line pitch.
  const count = source.ends.length, grid = source.authoredBodyLines, pitches = source.mixedBodyPitches;
  if (uniform || pair) {
    if (count !== 2) return;
  } else if (pitches) {
    if (line.align || Math.abs(pitches[0] - line.base) > .07) return;
  } else if (!grid || grid.pageCut || grid.terminalInk || count < 3 || count > 10 ||
      Math.abs(grid.size - line.font) > .07 || Math.abs(grid.pitch - line.base) > .07 ||
      Math.abs(grid.width - bodyWidth) > .15) return;
  if (paragraphLineOffsets(paragraph).length + 1 !== count) return;
  const box = paragraph.getBoundingClientRect(), style = getComputedStyle(paragraph), scale = documentScale(paragraph);
  const indent = parseFloat(style.textIndent) || 0, height = pair ? pair[0].pitch + pair[1].pitch :
    pitches ? pitches.reduce((a, b) => a + b, 0) : count * line.base;
  const difference = box.height / scale - height;
  // Different fallback ascenders can contribute extra leading at each
  // junction. Accept this only with matching line count, advances and ink.
  const maxLeadingDifference = measured && grid ? Math.min(2 * (count - 1), line.base / 4) + 1 / 16 :
    uniform || measured ? 2 + 1 / 16 : 1;
  if (measured && (paragraph.closest('li,td,th,[data-column-count],[data-document-note],[data-document-textbox]') ||
      paragraph.querySelector(viewFurniture) || Math.abs(parseFloat(style.marginLeft) + indent) > .1 || parseFloat(style.marginRight))) return;
  if (measured && grid && (Math.abs(indent + grid.hanging) > .1 || Math.abs(parseFloat(style.fontSize) - grid.size) > .07)) return;
  if (style.textAlign !== 'justify' || style.direction !== 'ltr' || style.writingMode !== 'horizontal-tb' ||
      style.transform !== 'none' || indent > 0 || Math.abs(box.width / scale - indent - bodyWidth) > .15 ||
      (active ? Math.abs(difference) > 1 / 64 : difference <= 1 / 64 || difference > maxLeadingDifference)) return;
  const range = document.createRange();
  const walker = document.createTreeWalker(paragraph, NodeFilter.SHOW_TEXT);
  let seen = false;
  const advances = measured ? new Array<number>(count).fill(0) : undefined;
  while (walker.nextNode()) {
    const text = walker.currentNode;
    if (!text.textContent?.trim()) continue;
    range.selectNodeContents(text);
    for (const glyphs of range.getClientRects()) {
      if (!(glyphs.width > 0 && glyphs.height > 0)) continue;
      seen = true;
      if (advances) {
        const center = ((glyphs.top + glyphs.bottom) / 2 - box.top) / scale;
        let index = 0, edge = pitches?.[0] ?? line.base;
        while (index < count && center >= edge) {
          index++;
          edge += pitches?.[index] ?? line.base;
        }
        if (index >= count || !text.parentElement) return;
        const advance = parseFloat(getComputedStyle(text.parentElement).fontSize) * line.percent / 100;
        advances[index] = Math.max(advance, advances[index]);
      }
      // Uniform mixed-top runs can have font boxes above their actual
      // paint. Compacting below does not change their original top position.
      if ((line.align !== 'mixed-top' && glyphs.top < box.top) || glyphs.bottom > box.top + height * scale ||
          glyphs.left < box.left + indent * scale - .0625 || glyphs.right > box.right + .0625) return;
    }
  }
  if (advances && !advances.every((v, i) => Math.abs(v - (pitches?.[i] ?? line.base)) <= .08)) return;
  if (seen) return height;
}

const mixedLineSnapshots = new WeakMap<HTMLElement, Node[]>();
const bodyRunSpans = new WeakSet<HTMLElement>();

function layoutStoredMixedPair(paragraph: HTMLElement, line: HwpBodyLine) {
  const pair = line.mixedLinePair, body = paragraph.parentElement;
  if (!pair || !body?.matches('.print-content') || paragraph.style.height ||
      paragraph.matches('[data-print-paragraph-fragment],[data-paragraph-border-box],[data-word-paragraph-bottom-border]') ||
      paragraph.querySelector('a,[id],mark,u,s,del')) return;
  const source = parseHwpSourceWrap(paragraph.dataset.hwpSourceWrap), text = paragraph.textContent ?? '';
  if (!source?.bodyWidth || source.ends.length !== 2 || source.fingerprint !== hwpWrapFingerprint(text) ||
      source.ends[1] !== normalizeHwpWrapText(text).length || paragraphLineOffsets(paragraph).length !== 1) return;
  const before = paragraph.getBoundingClientRect(), bodyBox = body.getBoundingClientRect(), scale = documentScale(paragraph);
  const style = getComputedStyle(paragraph), indent = parseFloat(style.textIndent) || 0;
  const pitch = pair[0].pitch + pair[1].pitch;
  if (!(scale > 0) || style.textAlign !== 'justify' || style.direction !== 'ltr' || style.writingMode !== 'horizontal-tb' ||
      style.transform !== 'none' || indent > 0 || Math.abs(before.width / scale - indent - source.bodyWidth) > .15 ||
      Math.abs(before.height / scale - pitch) > 1 || before.top + pitch * scale > bodyBox.bottom) return;
  const offsets = sourceLineBoundaries(paragraph, source.ends.slice(0, 1));
  if (!offsets) return;
  const range = document.createRange(), projected = lineOpportunities(paragraph, offsets, range);
  const lines = [...projected.children].filter((element): element is HTMLSpanElement => element instanceof HTMLSpanElement);
  if (lines.length !== 2) return;
  for (const [index, element] of lines.entries()) {
    const { pitch: advance } = pair[index];
    Object.assign(element.style, { display: 'block', height: `${advance}px`, textIndent: index ? '0px' : `${indent}px` });
    element.style.setProperty('line-height', `${advance}px`, 'important');
  }
  const original = [...paragraph.childNodes];
  paragraph.replaceChildren(...lines);
  const marker = document.createElement('span');
  marker.style.cssText = 'display:inline-block;vertical-align:baseline;width:0;height:0;font-size:0;padding:0;border:0;margin:0';
  marker.style.setProperty('line-height', '0px', 'important');
  const safe = lines.every((element, index) => {
    const frame = element.getBoundingClientRect(), runs = [...element.querySelectorAll<HTMLElement>('[data-hwp-body-run]')];
    if (!runs.length || Math.abs(frame.height / scale - pair[index].pitch) > .025) return false;
    element.append(marker);
    const offset = pair[index].baseline - (marker.getBoundingClientRect().bottom - frame.top) / scale;
    marker.remove();
    if (!Number.isFinite(offset) || Math.abs(offset) > 4) return false;
    for (const run of runs) Object.assign(run.style, { position: 'relative', top: `${offset}px` });
    const walker = document.createTreeWalker(element, NodeFilter.SHOW_TEXT);
    let visible = false, fontBoxOutside = false;
    while (walker.nextNode()) {
      const text = walker.currentNode;
      if (!text.textContent?.trim()) continue;
      range.selectNodeContents(text);
      const boxes = [...range.getClientRects()].filter(box => box.width > 0 && box.height > 0);
      if (boxes.length !== 1) return false;
      const [box] = boxes;
      if (!(box.left >= bodyBox.left - .0625 && box.right <= bodyBox.right + .0625)) return false;
      fontBoxOutside ||= box.top < frame.top || box.bottom > frame.bottom;
      visible = true;
    }
    if (!visible || !fontBoxOutside) return visible;
    const ink = measuredHwpLineInk(element, scale, line.font);
    return !!ink && ink.top >= frame.top && ink.bottom <= frame.bottom;
  });
  if (!safe || paragraph.textContent !== text) paragraph.replaceChildren(...original);
  else mixedLineSnapshots.set(paragraph, original);
}

/** Static print/measurement DOM only. The editor uses decorations below, so
 * neither wrapping spans nor measured line boundaries enter the document. */
export function layoutHwpBodyLines(root: HTMLElement, paintSourcePairs = false) {
  for (const p of root.querySelectorAll<HTMLElement>('p[data-hwp-inline-table-spaces="true"],p[data-hwp-inline-table-spaces="after"]')) {
    p.toggleAttribute('data-hwp-inline-table-spaces-layout', /^ +$/.test(p.textContent ?? ''));
  }
  for (const p of root.matches('[data-hwp-body-line]') ? [root] : root.querySelectorAll<HTMLElement>('[data-hwp-body-line]')) {
    const line = parseHwpBodyLine(p.dataset.hwpBodyLine); if (!line || line.empty || line.terminalPage || line.terminalColumn) continue;
    const earlier = mixedLineSnapshots.get(p);
    if (earlier) { p.replaceChildren(...earlier); mixedLineSnapshots.delete(p); }
    if (p.dataset.hwpStoredMixedPitch === 'true') {
      p.style.removeProperty('height');
      delete p.dataset.hwpStoredMixedPitch;
    }
    const retained = new Set<HTMLElement>();
    for (const span of p.querySelectorAll<HTMLElement>('[data-hwp-body-run]')) {
      // A plain wrapper has no geometry of its own outside the body-line
      // styles below. Keep it across fits; moves and edited runs still
      // recheck the paragraph policy and any measured pitch.
      if (bodyRunSpans.has(span) && span.attributes.length === 1 && span.childNodes.length === 1 &&
          span.firstChild instanceof Text && span.firstChild.length) {
        retained.add(span);
        continue;
      }
      delete span.dataset.hwpBodyRun; span.style.removeProperty('line-height');
      if (![...span.attributes].some(a => a.name !== 'style') && !span.style.length) span.replaceWith(...span.childNodes);
    }
    delete p.dataset.hwpBodyLayout; p.style.removeProperty('--hwp-body-ratio'); p.style.removeProperty('--hwp-body-ink-offset');
    p.style.lineHeight = `${line.base}px`;
    if (!eligible(p, line)) {
      for (const span of retained) span.replaceWith(span.firstChild!);
      continue;
    }
    const texts: Text[] = [], walker = document.createTreeWalker(p, NodeFilter.SHOW_TEXT);
    while (walker.nextNode()) {
      const text = walker.currentNode as Text;
      if (text.length && (!text.parentElement || !retained.has(text.parentElement))) texts.push(text);
    }
    for (const text of texts) {
      const span = document.createElement('span'); span.dataset.hwpBodyRun = 'true';
      bodyRunSpans.add(span);
      text.replaceWith(span); span.append(text);
    }
    p.dataset.hwpBodyLayout = line.paperHeading ? 'paper-heading' : line.align ?? 'true';
    if (line.align === 'top') continue;
    p.style.setProperty('--hwp-body-ratio', String(line.percent / 100));
    if (line.align === 'mixed-top') p.style.setProperty('--hwp-body-ink-offset', `${(line.font - line.base) / 2}px`);
    // A paragraph-wide strut based on the large first run otherwise keeps
    // every later, smaller line at the large font's height. All real text
    // retains its font size and supplies its own percentage line box.
    p.style.lineHeight = '0';
    applyStoredMixedPitch(p, line);
    if (paintSourcePairs && (line.columnSingle || line.storedUniformPair || hasMixedBodyLines(p, line))) {
      const height = line.columnSingle ? (p.closest('.print-content') ? storedColumnHeight(p, line) : undefined) : storedBodyHeight(p, line);
      if (height !== undefined) {
        p.style.height = `${height}px`;
        p.dataset.hwpStoredMixedPitch = 'true';
      }
    } else if (paintSourcePairs) layoutStoredMixedPair(p, line);
  }
}

// A left-aligned list can start with the original item or a line too
// early after another short item. A late start or a partial-line shift
// (for example after a table) gives no evidence of room for a new line.
// Use the paper-coordinate tolerance on both axes, in unscaled CSS px.
function circledItemFits(text: string, topDelta: number, pitch: number) {
  return hwpCircledItem(text) && (Math.abs(topDelta) <= .6 || topDelta <= -pitch / 2);
}

/** Recover an original body line only while its text, hanging indent and
 * available paper area still agree. The line breaks exist only in the copy. */
export function restoreHwpAuthoredBodyLines(paragraph: HTMLParagraphElement, placement: 'originalTop' | 'sameSheet' | 'early' | 'printedTail' = 'originalTop') {
  const proof = parseHwpSourceWrap(paragraph.dataset.hwpSourceWrap), authored = proof?.authoredBodyLines;
  const text = paragraph.textContent || '';
  if (!proof || !authored || hwpWrapFingerprint(text) !== proof.fingerprint ||
      paragraph.closest('td,th,[data-column-count],[data-document-note],[data-document-textbox]') ||
      paragraph.querySelector('br,img,svg,a,[data-docx-tab],[data-document-field],[data-note-reference],[data-docx-bookmark]')) return;
  const { origin } = authored;
  const page = paragraph.closest<HTMLElement>('.print-page'), body = paragraph.closest('.print-content');
  if (!page || !body || Number(page.dataset.page) !== origin.page) return;
  const paper = page.getBoundingClientRect(), bounds = body.getBoundingClientRect(), box = paragraph.getBoundingClientRect();
  const style = getComputedStyle(paragraph);
  const hanging = -parseFloat(style.textIndent), lineCount = paragraphLineOffsets(paragraph).length + 1;
  const policy = parseHwpBodyLine(paragraph.dataset.hwpBodyLine);
  const pitch = parseFloat(style.lineHeight) || policy?.base || 0;
  // Mixed HWP runs may leave a zero CSS paragraph strut. The native
  // policy and the current measured lines must agree before using it.
  if (!pitch || Math.abs(box.height - lineCount * pitch) > .25) return;
  const relativeTop = box.top - paper.top - origin.y;
  // Do not push already late text and following tables down by another line.
  if (placement === 'early' && relativeTop > .15) return;
  const terminal = placement === 'printedTail' ? authored.terminalInk : undefined;
  if (placement === 'printedTail' && (!terminal || body.lastElementChild !== paragraph || !paragraph.previousElementSibling ||
      [paragraph, ...paragraph.querySelectorAll<HTMLElement>('span')].some(el =>
        getComputedStyle(el).fontFamily.split(',')[0].trim().replace(/^['"]|['"]$/g, '') !== hwpSingleBodyFace) ||
      Math.abs(terminal.bodyBottom - (bounds.bottom - paper.top)) > .2 ||
      Math.abs(relativeTop) >= pitch - authored.size || box.bottom + pitch <= bounds.bottom ||
      box.bottom + pitch - bounds.bottom > pitch - authored.size + .2)) return;
  // An early paragraph can be missing native vertical advance. Adding an
  // advance to a paragraph already below its source start compounds drift.
  // Account for source tenths, a DOCX twip and both CSS layout edges.
  if (placement === 'originalTop' && (relativeTop > .05 + 1 / 15 + 2 / 64 || relativeTop <= -authored.pitch)) return;
  if (authored.alignment === 'left' && !circledItemFits(text, relativeTop, authored.pitch)) return;
  if (style.textAlign !== (authored.alignment ?? 'justify') || Math.abs(hanging - authored.hanging) > .1 ||
      Math.abs(parseFloat(style.marginLeft) - hanging) > .1 || parseFloat(style.marginRight) ||
      Math.abs(parseFloat(style.fontSize) - authored.size) > .07 || Math.abs(pitch - authored.pitch) > .2 ||
      Math.abs(bounds.width - authored.width) > .6 || Math.abs(box.left - hanging - paper.left - origin.x) > .6 ||
      !terminal && box.bottom + pitch > bounds.bottom + .5 ||
      lineCount + 1 !== proof.ends.length) return;
  const mayRestoreStrut = paragraph.dataset.hwpBodyLayout === 'true' && policy && !policy.align &&
    !policy.storedSingleLine && !policy.mixedLinePair && policy.base > policy.font;
  const ends = proof.ends.slice(0, -1), boundaries = sourceLineBoundaries(paragraph, ends);
  if (!boundaries || normalizeHwpWrapText(text).length !== proof.ends.at(-1)) return;
  const before = paragraph.innerHTML, range = document.createRange();
  if (terminal) {
    const grouped = lineOpportunities(paragraph, boundaries, range);
    for (const marker of grouped.querySelectorAll('wbr')) marker.replaceWith(document.createElement('br'));
    paragraph.replaceChildren(grouped);
  } else insertSourceBreaks(boundaries, range);
  const restore = () => {
    paragraph.innerHTML = before;
    if (policy) layoutHwpBodyLines(paragraph, true);
  };
  if (policy) layoutHwpBodyLines(paragraph, true);
  // The synthetic break disables percentage wrapping. With fixed leading
  // on both the paragraph and its mixed-size runs, their different baselines
  // can still expand the new line. Let the paragraph supply the strut and
  // accept it only when every rendered line keeps its ink inside that pitch.
  const useSourceStrut = mayRestoreStrut && paragraph.getBoundingClientRect().height - box.height - pitch > .2;
  if (useSourceStrut) {
    for (const inline of paragraph.querySelectorAll<HTMLElement>('span,strong,em,b,i,u,s,mark'))
      inline.style.lineHeight = '1em';
  }
  const after = paragraph.getBoundingClientRect(), actual = paragraphLineOffsets(paragraph);
  const ink = useSourceStrut ? measuredHwpInkLines(paragraph, 1, authored.size) : undefined;
  const fitsSourceStrut = !useSourceStrut || ink?.length === proof.ends.length && ink.every((line, index) =>
    line.top >= after.top + index * pitch - 1 / 64 && line.bottom <= after.top + (index + 1) * pitch + 1 / 64);
  // Print offsets include each synthetic BR. Source offsets count only
  // the paragraph's literal text.
  if (!fitsSourceStrut || paragraph.textContent !== text || Math.abs(after.height - box.height - pitch) > .2 ||
      actual.length !== ends.length || actual.some((offset, index) => normalizeHwpWrapText(text.slice(0, offset - index - 1)).length !== ends[index]) ||
      !horizontalInkFits(paragraph, range, bounds)) {
    restore();
    return;
  }
  if (terminal) {
    // The source paints the last em inside the body but leaves the rest of
    // its pitch outside. Align each ink baseline on the completed print copy.
    const lines = [...paragraph.querySelectorAll<HTMLElement>(':scope > span')];
    let previousBottom = paragraph.previousElementSibling!.getBoundingClientRect().bottom;
    if (lines.length !== proof.ends.length || !lines.every((line, index) => {
      const ink = measuredHwpLineInk(line, 1, authored.size, true);
      if (!ink) return false;
      const baseline = paper.top + origin.y + index * authored.pitch + terminal.baseline;
      const shift = baseline - ink.baseline;
      if (Math.abs(shift) > pitch - authored.size) return false;
      line.style.position = 'relative';
      line.style.top = `${shift}px`;
      const moved = measuredHwpLineInk(line, 1, authored.size, true);
      if (!moved || Math.abs(moved.baseline - baseline) > .05 ||
          moved.top < Math.max(bounds.top, previousBottom) || moved.bottom > bounds.bottom) return false;
      previousBottom = moved.bottom;
      return true;
    })) { restore(); return; }
  }
  return restore;
}

const bodyFlowObjects = 'img[data-image-floating],.table-wrap-frame,[data-column-count],[data-document-textbox],' +
  '[data-note-reference],[data-hwp-projected-body-end]';
const unsafeAuthoredBodyFlow = bodyFlowObjects + ',[data-print-soft-end]';

// A footnote on an earlier paragraph has already reserved its space when
// fits() sets the body height. The subsequent paragraph can use that body
// only if the referenced note is present below it on the same sheet.
function priorFootnoteHasReservedSpace(mark: HTMLElement, paragraph: HTMLElement, body: HTMLElement) {
  const owner = mark.closest('p');
  if (!mark.matches('[data-hwp-footnote-mark][data-note-kind="footnote"][data-note-reference]') ||
      !owner || owner.parentElement !== body || !(owner.compareDocumentPosition(paragraph) & Node.DOCUMENT_POSITION_FOLLOWING) ||
      mark.getBoundingClientRect().bottom > paragraph.getBoundingClientRect().top) return false;
  const notes = body.closest('.print-page')?.querySelector(':scope > .print-footnotes');
  if (!notes || notes.getBoundingClientRect().top < body.getBoundingClientRect().bottom) return false;
  return [...notes.querySelectorAll<HTMLElement>(':scope > [data-document-note][data-note-kind="footnote"]')]
    .some(note => note.dataset.documentNote === mark.dataset.noteReference && note.getBoundingClientRect().height > 0);
}

function gothicBody(p: HTMLElement) {
  return familyName(p.style.fontFamily) === 'malgun gothic' &&
    [...p.querySelectorAll<HTMLElement>('span')].every(span =>
      !span.style.fontFamily || familyName(span.style.fontFamily) === 'malgun gothic');
}

// Word may choose the first bullet's font for the paragraph on import.
// Verify the Korean script face in the actual text as well as the mark.
function measuredSerifBody(p: HTMLElement) {
  if (!/^"?(?:휴먼명조|한양신명조)"?(?:,|$)/.test(p.style.fontFamily)) return false;
  if (p.querySelector('[data-hwp-latin-font^=\'["휴먼명조",\']')) return true;
  // A uniform Korean paragraph has no Latin script override to retain.
  // Require its sole run and paragraph to name exactly the same face.
  const run = p.querySelector<HTMLElement>(':scope > span:only-child');
  return p.style.fontFamily === '휴먼명조' && run?.style.fontFamily === p.style.fontFamily &&
    run.textContent === p.textContent && !run.querySelector(':not(br[data-hwp-editor-break],span[data-hwp-body-run])');
}

/** Measure the wrapping of an intact hanging paragraph before placing its
 * siblings. Its width and type still determine its original line ends if
 * an earlier paragraph has changed the vertical position on this sheet. */
export function restoreHwpHangingBodyFlow(paragraph: HTMLParagraphElement, missingSingle = true, missingSerif = false, missingGothic = false) {
  const body = paragraph.parentElement;
  if (!paragraph.dataset.hwpSourceWrap?.includes('"authoredBodyLines"') ||
      paragraph.hasAttribute('data-print-paragraph-fragment') ||
      !body?.matches('.print-content')) return;
  for (const mark of body.querySelectorAll<HTMLElement>(unsafeAuthoredBodyFlow))
    if (!priorFootnoteHasReservedSpace(mark, paragraph, body)) return;
  const primary = (element: HTMLElement) => getComputedStyle(element).fontFamily.split(',')[0].trim().replace(/^['"]|['"]$/g, '');
  const numbered = paragraph.style.textAlign === 'left' && hwpCircledItem(paragraph.textContent ?? '');
  if (!(numbered || missingSingle && primary(paragraph) === hwpSingleBodyFace ||
        missingSerif && measuredSerifBody(paragraph))) {
    if (missingGothic && gothicBody(paragraph))
      return restoreHwpAuthoredBodyLines(paragraph, 'early');
    return;
  }
  return restoreHwpAuthoredBodyLines(paragraph, 'sameSheet');
}

/** Keep an intact source paragraph on its original sheet before a forced
 * break. The preceding paragraph can give back a line only if the missing
 * face's fallback naturally produces all of its recorded line ends. */
export function restoreHwpBodyBeforePageBreak(last: HTMLParagraphElement, fits: () => boolean, permitPrintBreak = true) {
  const body = last.parentElement, page = body?.closest<HTMLElement>('.print-page');
  if (!body?.matches('.print-content') || !page || body.querySelector(unsafeAuthoredBodyFlow)) return false;
  const paper = page.getBoundingClientRect(), bounds = body.getBoundingClientRect();
  const precision = .05 + 1 / 15 + 2 / 64;
  const unsupported = ':not(span),[id],[data-document-field],[data-word-rotation],[data-flow-widget]';
  const read = (paragraph: HTMLParagraphElement) => {
    const proof = parseHwpSourceWrap(paragraph.dataset.hwpSourceWrap);
    const source = proof?.authoredBodyLines, text = paragraph.textContent || '';
    if (!proof || !source || source.origin.page !== Number(page.dataset.page) ||
        hwpWrapFingerprint(text) !== proof.fingerprint ||
        paragraph.matches('[data-print-paragraph-fragment],[data-paragraph-border-box],[data-word-paragraph-bottom-border]') ||
        paragraph.querySelector(unsupported)) return;
    const box = paragraph.getBoundingClientRect(), css = getComputedStyle(paragraph);
    const hanging = -parseFloat(css.textIndent), pitch = parseFloat(css.lineHeight);
    if (css.textAlign !== 'justify' || css.direction !== 'ltr' || css.writingMode !== 'horizontal-tb' ||
        css.transform !== 'none' || Math.abs(hanging - source.hanging) > precision ||
        Math.abs(box.left - hanging - paper.left - source.origin.x) > precision ||
        Math.abs(box.width + hanging - source.width) > precision || Math.abs(pitch - source.pitch) > precision ||
        Math.abs(box.top - paper.top - source.origin.y) >= source.pitch) return;
    return { proof, source, text, box, pitch };
  };
  const ending = read(last);
  if (!ending || !matchesStoredWrap(last, ending.text, ending.proof.ends)) return false;
  const range = document.createRange();
  for (let paragraph = last.previousElementSibling; paragraph instanceof HTMLParagraphElement;
    paragraph = paragraph.previousElementSibling) {
    const witness = read(paragraph);
    if (!witness || witness.text.length > 160 || witness.proof.ends.length !== 2 ||
        normalizeHwpWrapText(witness.text).length !== witness.proof.ends[1] ||
        paragraphLineOffsets(paragraph).length !== 2 ||
        Math.abs(witness.box.height - 3 * witness.pitch) > precision) continue;
    const inline = [paragraph, ...paragraph.querySelectorAll<HTMLElement>('span')];
    const family = (value: string) => value.replace(/^['"]|['"]$/g, '');
    if (inline.some(node => {
      const css = getComputedStyle(node);
      const sourceTop = node !== paragraph && paragraph.dataset.hwpBodyLayout === 'top' && css.verticalAlign === 'top';
      return family(css.fontFamily) !== hwpSingleBodyFace || Math.abs(parseFloat(css.fontSize) - witness.source.size) > .07 ||
        css.fontStyle !== 'normal' || css.fontWeight !== '400' || (css.verticalAlign !== 'baseline' && !sourceTop) ||
        css.textDecorationLine !== 'none' || css.textShadow !== 'none';
    })) continue;
    const declarations = inline.filter(node => node.style.fontFamily);
    const original = declarations.map(node => node.style.fontFamily);
    for (const node of declarations) node.style.fontFamily += ', "Noto Sans KR"';
    const children = [...paragraph.childNodes];
    const firstEnd = witness.proof.ends[0];
    let exact = matchesStoredWrap(paragraph, witness.text, witness.proof.ends);
    // When the fallback already fits two lines, its first line can still
    // end on a different glyph before DOCX rounds the original tracking.
    // Native export reads this DOM as editable content. Only the print
    // preview can use a synthetic explicit boundary.
    if (permitPrintBreak && !exact && paragraphLineOffsets(paragraph).length === 1) {
      const cuts = sourceLineBoundaries(paragraph, [firstEnd]);
      if (cuts) {
        const lines = lineOpportunities(paragraph, cuts, range);
        lines.querySelector('wbr')!.replaceWith(document.createElement('br'));
        paragraph.replaceChildren(lines);
        const offsets = paragraphLineOffsets(paragraph);
        exact = offsets.length === 1 && offsets[0] === cuts[1].offset + 1;
      }
    }
    const box = paragraph.getBoundingClientRect();
    range.selectNodeContents(paragraph);
    const glyphs = [...range.getClientRects()].filter(rect => rect.width > 0 && rect.height > 0);
    const predecessorBottom = paragraph.previousElementSibling?.getBoundingClientRect().bottom ?? bounds.top;
    const safe = box.width === witness.box.width && box.top === witness.box.top &&
        Math.abs(box.height - 2 * witness.pitch) <= precision &&
        exact && paragraph.textContent === witness.text &&
        glyphs.length && glyphs.every(rect => rect.top >= Math.max(bounds.top, predecessorBottom) && rect.bottom <= box.bottom) &&
        horizontalInkFits(paragraph, range, bounds);
    if (safe && fits()) return true;
    if (paragraph.firstChild !== children[0]) paragraph.replaceChildren(...children);
    declarations.forEach((node, index) => { node.style.fontFamily = original[index]; });
    if (safe) fits();
  }
  return false;
}

/** A measured next-page table may fit too early when its preceding body
 * has lost authored lines. Restore those lines only if they fit together
 * and the intact table is the only element driven beyond this sheet. */
export function restoreHwpBodyBeforeKeptTable(body: HTMLElement, table: HTMLTableElement) {
  const blank = table.previousElementSibling;
  if (!(blank instanceof HTMLParagraphElement) || blank.firstElementChild || blank.textContent?.trim() ||
      body.querySelector(unsafeAuthoredBodyFlow)) return false;
  const paragraphs: HTMLParagraphElement[] = [];
  for (let node = blank.previousElementSibling; node instanceof HTMLParagraphElement; node = node.previousElementSibling) {
    if (node.matches('[data-print-paragraph-fragment],[data-paragraph-border-box],[data-word-paragraph-bottom-border]')) break;
    if (node.dataset.hwpSourceWrap?.includes('authoredBodyLines')) paragraphs.unshift(node);
  }
  const restorations: { paragraph: HTMLParagraphElement; undo: () => void }[] = [];
  for (const paragraph of paragraphs) {
    const undo = restoreHwpAuthoredBodyLines(paragraph);
    if (undo) restorations.push({ paragraph, undo });
  }
  if (!restorations.length) return false;
  const bounds = body.getBoundingClientRect(), limit = bounds.bottom + .5;
  const range = document.createRange();
  const keepsBody = table.getBoundingClientRect().bottom > limit && blank.getBoundingClientRect().bottom <= limit &&
    restorations.every(({ paragraph }) => {
      const previous = paragraph.previousElementSibling?.getBoundingClientRect();
      range.selectNodeContents(paragraph);
      const glyphs = [...range.getClientRects()].filter(rect => rect.width > 0 && rect.height > 0);
      return glyphs.length > 0 && glyphs.every(rect =>
        rect.top >= Math.max(bounds.top, previous?.bottom ?? bounds.top) - .5 && rect.bottom <= limit);
    });
  if (!keepsBody) for (const { undo } of restorations.reverse()) undo();
  return keepsBody;
}

/** Use the authored wrap only if the same line boxes and neighboring
 * blocks stay in place. The break opportunities belong to the print copy. */
function restoreHwpBodyLineEnds(paragraph: HTMLParagraphElement, range: Range) {
  const proof = parseHwpSourceWrap(paragraph.dataset.hwpSourceWrap);
  const source = proof?.authoredBodyLines, text = paragraph.textContent ?? '';
  const paper = paragraph.closest<HTMLElement>('.print-page'), body = paragraph.parentElement;
  if (!source || !proof || !body || !paper || source.origin.page !== Number(paper.dataset.page) ||
      hwpWrapFingerprint(text) !== proof.fingerprint ||
      paragraph.matches('[data-paragraph-border-box],[data-word-paragraph-bottom-border],[data-print-soft-end]') ||
      paragraph.querySelector(':not(span,strong,b,em,i,u),[id],[data-flow-widget],[data-document-field],[data-word-overlap]')) return;
  const lineCount = paragraphLineOffsets(paragraph).length + 1;
  if (lineCount !== proof.ends.length || matchesStoredWrap(paragraph, text, proof.ends)) return;
  const style = getComputedStyle(paragraph);
  const box = paragraph.getBoundingClientRect(), bounds = body.getBoundingClientRect(), page = paper.getBoundingClientRect();
  const hanging = -parseFloat(style.textIndent);
  const retrySerif = useWindowsHwpMetrics() && /^"?휴먼명조"?,/.test(paragraph.style.fontFamily);
  if (style.textAlign !== 'justify' || style.direction !== 'ltr' || style.writingMode !== 'horizontal-tb' ||
      style.transform !== 'none' || Math.abs(hanging - source.hanging) > .1 ||
      Math.abs(parseFloat(style.marginLeft) - hanging) > .1 || parseFloat(style.marginRight) ||
      Math.abs(box.width + hanging - source.width) > .15 ||
      Math.abs(box.left - hanging - page.left - source.origin.x) > .15 ||
      Math.abs(parseFloat(style.fontSize) - source.size) > .07 ||
      Math.abs(box.height - lineCount * source.pitch) > .25 &&
        !(retrySerif && box.height > lineCount * source.pitch && box.height <= lineCount * (source.pitch + 1)) ||
      normalizeHwpWrapText(text).length !== proof.ends.at(-1)) return;
  const cuts = sourceLineBoundaries(paragraph, proof.ends.slice(0, -1));
  if (!cuts) return;

  const before = retainedTextBands(paragraph, range, bounds);
  if (!before) return;
  const next = paragraph.nextElementSibling, origin = next?.getBoundingClientRect();
  const old = [...paragraph.childNodes];
  paragraph.replaceChildren(lineOpportunities(paragraph, cuts, range));
  const fits = () => {
    const changed = paragraph.getBoundingClientRect(), following = next?.getBoundingClientRect();
    const paint = retainedTextBands(paragraph, range, bounds);
    return paint && paint.size === before.size && [...paint].every(band => before.has(band)) &&
      box.x === changed.x && box.y === changed.y && box.width === changed.width && box.height === changed.height &&
      (!origin || following && origin.x === following.x && origin.y === following.y &&
        origin.width === following.width && origin.height === following.height) &&
      paragraph.textContent === text && matchesStoredWrap(paragraph, text, proof.ends) &&
      horizontalInkFits(paragraph, range, bounds);
  };
  if (fits()) return;
  // The imported Korean/Latin fallback pair can give an otherwise empty
  // wrapper a taller line box on Windows. Retry with only the original
  // runs contributing height. Every glyph band and neighbour must still fit.
  if (retrySerif) {
    for (const line of paragraph.children)
      if (line instanceof HTMLSpanElement) line.style.display = 'contents';
    if (fits()) return;
  }
  paragraph.replaceChildren(...old);
}

/** Recover source lines on an already placed sheet only when the rest of
 * its ordinary body still fits. These alternate lines may not create a
 * new page or push a later section across its source boundary. */
export function layoutHwpAuthoredBodyLines(root: HTMLElement) {
  const candidates = root.querySelectorAll<HTMLParagraphElement>(
    '.print-content > p[data-hwp-source-wrap*="authoredBodyLines"]',
  );
  if (!candidates.length) return;
  const flow = new WeakMap<HTMLElement, boolean | HTMLParagraphElement>();
  const range = document.createRange();
  for (const paragraph of candidates) {
    const body = paragraph.parentElement!;
    if (paragraph.hasAttribute('data-print-paragraph-fragment')) continue;
    let eligible = flow.get(body);
    if (eligible === undefined) {
      const markers = body.querySelectorAll(unsafeAuthoredBodyFlow);
      const tail = body.lastElementChild;
      eligible = markers.length === 0;
      if (markers.length === 1 && markers[0] === tail && tail instanceof HTMLParagraphElement &&
          tail.matches('[data-print-soft-end="true"][data-print-paragraph-fragment="true"]') &&
          !tail.matches(bodyFlowObjects)) eligible = tail;
      flow.set(body, eligible);
    }
    if (!eligible) continue;
    if (eligible instanceof HTMLParagraphElement) {
      // A later split forbids growing this sheet. Earlier intact paragraphs
      // can retain their original line ends when all line boxes stay in place.
      if (paragraph.getBoundingClientRect().bottom <= eligible.getBoundingClientRect().top)
        restoreHwpBodyLineEnds(paragraph, range);
      continue;
    }
    restoreHwpBodyLineEnds(paragraph, range);
    const limit = body.getBoundingClientRect();
    const restore = restoreHwpAuthoredBodyLines(paragraph);
    if (!restore) {
      if (paragraph === body.lastElementChild && paragraph.dataset.hwpSourceWrap?.includes('"terminalInk"'))
        restoreHwpAuthoredBodyLines(paragraph, 'printedTail');
      continue;
    }
    const previous = paragraph.previousElementSibling?.getBoundingClientRect();
    const siblings = [...body.children];
    const moving = siblings.slice(siblings.indexOf(paragraph));
    range.selectNodeContents(paragraph);
    const ink = [...range.getClientRects()].filter(box => box.width > 0 && box.height > 0);
    if (!ink.length || ink.some(box => box.top < Math.max(limit.top, previous?.bottom ?? limit.top) - .5 ||
          box.bottom > limit.bottom + .5) ||
        moving.some(element => element.getBoundingClientRect().bottom > limit.bottom + .5)) restore();
  }
}

/** A complete source line at a natural page end may use its ink extent.
 * Its full paragraph still occupies flow space for the following content. */
export function sourceBodyEndBottom(paragraph: HTMLElement, body: HTMLElement): number | undefined {
  const policy = parseHwpBodyLine(paragraph.dataset.hwpBodyLine), source = policy?.bodyEndFit;
  const previous = paragraph.previousElementSibling;
  if (!source || !policy || paragraph.parentElement !== body || paragraph.dataset.hwpBodyLayout !== 'mixed-top' ||
      !(previous instanceof HTMLParagraphElement) || paragraphLineOffsets(paragraph).length || paragraphLineOffsets(previous).length ||
      [paragraph, previous].some(node => node.tagName !== 'P' || node.matches('[data-print-paragraph-fragment],[data-paragraph-border-box],[data-word-paragraph-bottom-border]') ||
        node.querySelector(objects + ',a,mark,u,s,del'))) return;
  if (hwpWrapFingerprint(paragraph.textContent ?? '') !== source.fingerprint ||
      hwpWrapFingerprint(previous.textContent ?? '') !== source.preceding) return;
  const box = paragraph.getBoundingClientRect(), prior = previous.getBoundingClientRect(), bounds = body.getBoundingClientRect();
  const style = getComputedStyle(paragraph), before = getComputedStyle(previous), scale = documentScale(paragraph);
  const indent = parseFloat(style.textIndent) || 0, room = (bounds.bottom - box.top) / scale;
  if (!(scale > 0) || !(room > 0 && room < policy.base) ||
      Math.abs(room - source.remainder) > 2 || Math.abs(box.width / scale - Math.min(0, indent) - source.width) > .15 ||
      Math.abs(box.top - prior.bottom) > .08 * scale || Math.abs(box.height / scale - policy.base) > .1 ||
      [style, before].some(css => css.transform !== 'none' || css.backgroundColor !== 'rgba(0, 0, 0, 0)' ||
        css.textShadow !== 'none' || parseFloat(css.borderTopWidth) || parseFloat(css.borderBottomWidth))) return;
  const limit = policy.maxFont ?? policy.font;
  const ink = measuredHwpLineInk(paragraph, scale, limit), precedingInk = measuredHwpLineInk(previous, scale, limit);
  if (!ink || !precedingInk) return;
  const shift = sourceBodyInkShift(paragraph, previous, source, room,
    (ink.baseline - box.top) / scale, (ink.bottom - box.top) / scale);
  if (shift === undefined) return;
  const delta = shift * scale;
  const top = ink.top + delta, bottom = ink.bottom + delta;
  // The outline measurement already includes a sample pixel safety margin.
  // Require both pieces of real ink to stay clear of each other and the body.
  if (!(delta < -.05 * scale && delta >= -4 * scale && top >= bounds.top && bottom <= bounds.bottom &&
        top - precedingInk.bottom >= .5 * scale)) return;
  paragraph.style.transform = `translateY(${delta / scale}px)`;
  paragraph.dataset.hwpProjectedBodyEnd = 'true';
  return bottom;
}

export function sourceForcedBodyEndBottom(paragraph: HTMLElement, body: HTMLElement, projectPaint = true): number | undefined {
  if (paragraph.dataset.hwpPrintBeforeExplicitBreak !== 'true' || paragraph.parentElement !== body) return;
  const proof = parseHwpSourceWrap(paragraph.dataset.hwpSourceWrap), source = proof?.forcedBodyEnd;
  const previous = paragraph.previousElementSibling;
  if (!proof || !source || !(previous instanceof HTMLParagraphElement) ||
      [paragraph, previous].some(node => node.tagName !== 'P' ||
        node.matches('[data-print-paragraph-fragment],[data-paragraph-border-box],[data-word-paragraph-bottom-border]') ||
        node.querySelector(objects + ',a,mark,u,s,del,sup,sub')) ||
      hwpWrapFingerprint(paragraph.textContent ?? '') !== proof.fingerprint ||
      hwpWrapFingerprint(previous.textContent ?? '') !== source.preceding ||
      paragraphLineOffsets(paragraph).length !== 0 || paragraphLineOffsets(previous).length + 1 !== source.precedingLines) return;
  const box = paragraph.getBoundingClientRect(), prior = previous.getBoundingClientRect(), bounds = body.getBoundingClientRect();
  const css = getComputedStyle(paragraph), previousStyle = getComputedStyle(previous);
  const scale = documentScale(paragraph), room = (bounds.bottom - box.top) / scale;
  if (!(scale > 0 && room > 0 && room < source.pitch) || Math.abs(room - source.room) > .6 ||
      Math.abs(box.width / scale + source.hanging - source.width) > .2 ||
      Math.abs(parseFloat(css.textIndent) + source.hanging) > .08 ||
      Math.abs((box.top - prior.bottom) / scale - source.spaceBefore) > .15 ||
      Math.abs(box.height / scale - source.pitch) > .16 ||
      [css, previousStyle].some(style => style.transform !== 'none' || style.backgroundColor !== 'rgba(0, 0, 0, 0)' ||
        style.textShadow !== 'none' || parseFloat(style.borderTopWidth) || parseFloat(style.borderBottomWidth))) return;
  const ink = measuredHwpLineInk(paragraph, scale, source.font, true);
  if (!ink) return;
  const range = document.createRange();
  range.selectNodeContents(previous);
  const previousInk = [...range.getClientRects()].filter(rect => rect.width > 0 && rect.height > 0);
  if (!previousInk.length || !horizontalInkFits(paragraph, range, bounds)) return;
  const delta = box.top + source.baseline * scale - ink.baseline;
  const top = ink.top + delta, bottom = ink.bottom + delta;
  if (!(delta < -.05 * scale && delta > (source.font - source.pitch) * scale &&
        top >= Math.max(bounds.top, ...previousInk.map(rect => rect.bottom)) + .5 * scale && bottom <= bounds.bottom)) return;
  if (projectPaint) {
    paragraph.style.transform = `translateY(${delta / scale}px)`;
    paragraph.dataset.hwpProjectedBodyEnd = 'true';
  }
  return bottom;
}

/** A stored two-line HWP page tail may leave its empty terminal leading
 * outside the content box. Keep the layout and accept only its contained ink. */
export function sourceAuthoredTailInkBottom(paragraph: HTMLElement, body: HTMLElement) {
  const wrap = parseHwpSourceWrap(paragraph.dataset.hwpSourceWrap);
  const proof = wrap?.authoredTailInk, paper = body.closest<HTMLElement>('.print-page');
  if (!proof || !paper || paragraph.parentElement !== body || proof.origin.page !== Number(paper.dataset.page) ||
      paragraph.matches('[data-print-paragraph-fragment],[data-paragraph-border-box],[data-word-paragraph-bottom-border]') ||
      paragraph.querySelector('br,img,svg,mark,s,del,sup,sub,a,[data-note-reference],[data-document-field],[data-docx-tab],[data-word-overlap]') ||
      hwpWrapFingerprint(paragraph.textContent ?? '') !== wrap.fingerprint ||
      paragraphLineOffsets(paragraph).length !== 1) return;
  const page = paper.getBoundingClientRect(), bounds = body.getBoundingClientRect(), box = paragraph.getBoundingClientRect();
  const css = getComputedStyle(paragraph);
  const trailing = box.bottom - bounds.bottom;
  if (css.textAlign !== 'justify' || css.direction !== 'ltr' || css.writingMode !== 'horizontal-tb' ||
      css.transform !== 'none' || css.textShadow !== 'none' || css.backgroundColor !== 'rgba(0, 0, 0, 0)' ||
      Math.abs(parseFloat(css.fontSize) - proof.size) > .08 || Math.abs(parseFloat(css.lineHeight) - proof.pitch) > .12 ||
      Math.abs(parseFloat(css.textIndent) + proof.hanging) > .15 || Math.abs(parseFloat(css.marginRight) - proof.rightMargin) > .15 ||
      Math.abs(box.width + proof.hanging - proof.width) > .2 || Math.abs(box.height - 2 * proof.pitch) > .15 ||
      Math.abs(box.top - page.top - proof.origin.y) >= proof.pitch ||
      !(trailing > 0 && trailing <= proof.pitch - proof.size)) return;

  const range = document.createRange(), walker = document.createTreeWalker(paragraph, NodeFilter.SHOW_TEXT);
  let bottom = -Infinity;
  while (walker.nextNode()) {
    const node = walker.currentNode;
    if (!node.textContent?.trim() || !node.parentElement) continue;
    const style = getComputedStyle(node.parentElement);
    if (style.textShadow !== 'none' || style.backgroundColor !== 'rgba(0, 0, 0, 0)') return;
    range.selectNodeContents(node);
    const reserve = node.parentElement.closest('u,[data-word-underline]') ? 1 : 0;
    for (const rect of range.getClientRects()) {
      if (!(rect.width > .1 && rect.height > 1)) continue;
      if (rect.top < bounds.top || rect.left < bounds.left - .15 || rect.right > bounds.right + .15 ||
          rect.bottom + reserve > bounds.bottom) return;
      bottom = Math.max(bottom, rect.bottom + reserve);
    }
  }
  if (Number.isFinite(bottom)) return bottom;
}

export function clearSourceBodyEndPaint(paragraph: HTMLElement) {
  if (paragraph.dataset.hwpProjectedBodyEnd === 'true') {
    paragraph.style.removeProperty('transform');
    delete paragraph.dataset.hwpProjectedBodyEnd;
  }
}

type ColumnBounds = { room: number; width: number; height: number; hanging: boolean; scale: number };
type CachedColumn = { bounds: ColumnBounds; predecessor: ModelNode; placement: SourceColumnPlacement | null };
const columnLayoutRounding = 4 / 64;

function sameColumnBounds(a: ColumnBounds, b: ColumnBounds, tolerance: number) {
  return a.hanging === b.hanging && a.scale === b.scale &&
    Math.abs(a.room - b.room) <= tolerance && Math.abs(a.width - b.width) <= tolerance &&
    Math.abs(a.height - b.height) <= tolerance;
}
type EditorBodyBreaks = { width: number; cuts?: number[] };

// A hanging body paragraph can occupy one fewer line in the local
// fallback font. Confirm each original line on a copy before inserting
// view-only breaks. The paragraph, not its neighbours, owns the breaks.
function editorBodyBreaks(p: HTMLElement, node: ModelNode, line: HwpBodyLine,
  cache: WeakMap<ModelNode, EditorBodyBreaks>, missing: (font: string) => boolean, sheet: (page: number) => DOMRect | undefined) {
  if (!p.dataset.hwpSourceWrap?.includes('"authoredBodyLines"') || !p.parentElement?.matches('.tiptap,.section-editable') ||
      (line.align !== 'top' && line.align !== 'mixed-top') || line.storedUniformPair || line.bodyEndFit ||
      p.style.textAlign !== 'left' && !p.style.fontFamily.includes(hwpSingleBodyFace) &&
      !(measuredSerifBody(p) && missing('휴먼명조')) && !(gothicBody(p) && missing('malgun gothic'))) return;
  const css = getComputedStyle(p), width = parseFloat(css.width);
  const previous = cache.get(node);
  if (previous && !previous.cuts && Math.abs(previous.width - width) <= 1 / 64) return;
  const proof = parseHwpSourceWrap(p.dataset.hwpSourceWrap), source = proof?.authoredBodyLines;
  if (!proof || !source || source.terminalInk ||
      hwpWrapFingerprint(node.textContent) !== proof.fingerprint ||
      !(Math.abs(width + source.hanging - source.width) < .2) ||
      css.textAlign !== (source.alignment ?? 'justify') || Math.abs(parseFloat(css.fontSize) - source.size) > .07 ||
      Math.abs(parseFloat(css.marginLeft) - source.hanging) > .1 ||
      Math.abs(parseFloat(css.textIndent) + source.hanging) > .1 || parseFloat(css.marginRight) ||
      Math.abs(line.font - source.size) > .07 || Math.abs(line.base - source.pitch) > .2 ||
      proof.ends.length > 10 || p.querySelector('img,a,[data-flow-widget],[data-docx-tab],[data-document-field]')) return;
  const active = p.hasAttribute('data-hwp-editor-breaks');
  if (!active && (!p.dataset.hwpBodyLayout ||
      Math.abs(parseFloat(css.height) - (proof.ends.length - 1) * line.base) > .2)) return;
  const paper = sheet(source.origin.page), scale = documentScale(p), box = p.getBoundingClientRect();
  const bottom = Number(p.closest<HTMLElement>('[data-bottom-margin]')?.dataset.bottomMargin);
  if (!paper || !Number.isFinite(bottom) || box.top < paper.top ||
      !source.alignment && gothicBody(p) && (box.top - paper.top) / scale - source.origin.y > .15 ||
      source.alignment === 'left' && !circledItemFits(node.textContent, (box.top - paper.top) / scale - source.origin.y, source.pitch) ||
      Math.abs((box.left - paper.left) / scale - source.hanging - source.origin.x) > .6 ||
      (paper.bottom - box.top) / scale - bottom < proof.ends.length * line.base - .5) return;
  if (previous?.cuts && Math.abs(previous.width - width) <= 1 / 64) return previous.cuts;
  const result: EditorBodyBreaks = { width };
  cache.set(node, result);
  const host = document.createElement('div');
  host.className = 'tiptap';
  host.style.cssText = 'position:fixed;left:-50000px;top:0;visibility:hidden;pointer-events:none;padding:0;width:' +
    (width + source.hanging) + 'px';
  const copy = p.cloneNode(true) as HTMLParagraphElement;
  for (const mark of copy.querySelectorAll('br[data-hwp-editor-break]')) mark.remove();
  if (copy.textContent !== node.textContent || copy.querySelector('br')) return;
  host.append(copy); document.body.append(host);
  try {
    layoutHwpBodyLines(copy, true);
    if (paragraphLineOffsets(copy).length + 2 !== proof.ends.length) return;
    const boundaries = sourceLineBoundaries(copy, proof.ends.slice(0, -1));
    if (!boundaries || normalizeHwpWrapText(node.textContent).length !== proof.ends.at(-1)) return;
    const range = document.createRange();
    insertSourceBreaks(boundaries, range);
    layoutHwpBodyLines(copy, true);
    const cuts = boundaries.slice(1, -1).map(boundary => boundary.offset);
    const offsets = paragraphLineOffsets(copy);
    if (Math.abs(copy.getBoundingClientRect().height - proof.ends.length * line.base) > .2 ||
        offsets.length !== cuts.length || offsets.some((offset, i) => offset !== cuts[i] + 1 + i) ||
        !horizontalInkFits(copy, range, host.getBoundingClientRect())) return;
    result.cuts = cuts;
    return cuts;
  } finally { host.remove(); }
}

export const hwpBodyLineMetricsKey = new PluginKey('hwpBodyLineMetrics');
export const HwpBodyLineMetrics = Extension.create({
  name: 'hwpBodyLineMetrics',
  addGlobalAttributes: () => [{ types: ['paragraph', 'heading'], attributes: {
    hwpBodyLine: { default: null,
      parseHTML: el => { const line = parseHwpBodyLine(el.dataset.hwpBodyLine || el.style.getPropertyValue('--hwp-body-line')); return line ? encodeHwpBodyLine(line) : null; },
      renderHTML: attrs => { const line = activeHwpBodyLine(attrs); return line ? { 'data-hwp-body-line': encodeHwpBodyLine(line) } : {}; },
    },
  } }, { types: ['paragraph'], attributes: {
    hwpInlineTableSpaces: { default: false,
      parseHTML: el => el.dataset.hwpInlineTableSpaces === 'after' ? 'after' : el.dataset.hwpInlineTableSpaces === 'true',
      renderHTML: attrs => attrs.hwpInlineTableSpaces
        ? { 'data-hwp-inline-table-spaces': attrs.hwpInlineTableSpaces === 'after' ? 'after' : 'true' } : {},
    },
  } }],
  addProseMirrorPlugins: () => [new Plugin({
    key: hwpBodyLineMetricsKey,
    state: { init: () => DecorationSet.empty, apply: (tr, old) => {
      const explicit = tr.getMeta(hwpBodyLineMetricsKey); if (explicit) return explicit;
      const mapped = old.map(tr.mapping, tr.doc);
      if (!tr.docChanged) return mapped;
      // Restore natural room as soon as this paragraph's content or formatting
      // changes, including the first transaction of a composed edit.
      const owned = mapped.find(undefined, undefined, spec => spec.hwpBreakOwner || spec.mixedPitchNode);
      return mapped.remove(owned.filter(decoration => decoration.spec.hwpBreakOwner ?
        tr.doc.resolve(decoration.from).parent !== decoration.spec.hwpBreakOwner :
        tr.doc.nodeAt(decoration.from) !== decoration.spec.mixedPitchNode));
    } },
    props: { decorations: state => hwpBodyLineMetricsKey.getState(state) },
    view(view) {
      let frame = 0, signature = '', lastDocument = view.state.doc;
      let flowSpacing = editorFlowSpacing();
      let bodyBreaks = new WeakMap<ModelNode, EditorBodyBreaks>();
      let sourceColumns = new WeakMap<ModelNode, CachedColumn>();
      let columnPitches = new WeakMap<ModelNode, ColumnPitch>();
      const probes = new Map<string, Promise<boolean>>();
      const missingFaces = new Set<string>();
      const missing = (family: string) => {
        if (!probes.has(family)) {
          const pending = fontUnavailable(family);
          probes.set(family, pending);
          pending.then(unavailable => {
            if (!unavailable || view.isDestroyed || probes.get(family) !== pending) return;
            missingFaces.add(family);
            schedule();
          });
        }
        return missingFaces.has(family);
      };
      const schedule = () => {
        // Pagination and resize can dispatch again before this frame runs.
        if (frame || editorLayoutSuspended()) return;
        frame = requestAnimationFrame(() => {
          frame = 0;
          if (editorLayoutSuspended() || !view.dom.isConnected || view.composing) return;
          const decorations: Decoration[] = [], values: string[] = [];
          const addBreaks = (node: ModelNode, pos: number, cuts: number[]) => {
            for (const offset of cuts) decorations.push(Decoration.widget(pos + 1 + offset, () => {
              const br = document.createElement('br');
              br.dataset.hwpEditorBreak = 'true';
              return br;
            }, { side: -1, key: 'hwp-body-' + offset, hwpBreakOwner: node }));
          };
          let flowBudget = 48000;
          let papers: DOMRect[] | undefined;
          view.state.doc.descendants((node, pos) => {
            if (node.type.name === 'paragraph' && node.attrs.hwpInlineTableSpaces && /^ +$/.test(node.textContent)) {
              decorations.push(Decoration.node(pos, pos + node.nodeSize, { 'data-hwp-inline-table-spaces-layout': 'true' }));
              values.push(`${pos}:table-spaces`);
              return;
            }
            if (node.attrs.hwpFlowLine && node.type.name === 'paragraph' && flowBudget > 0 && node.nodeSize <= 1202) {
              const p = view.nodeDOM(pos);
              if (p instanceof HTMLParagraphElement) {
                flowBudget -= node.nodeSize;
                const fit = flowSpacing(node, p);
                if (fit && (!fit.runs || node.content.content.every(child => child.isText))) {
                  const { mode, runs, hyphens } = fit;
                  for (const offset of hyphens || []) {
                    decorations.push(Decoration.widget(pos + 1 + offset, flowHyphen, {
                      side: -1, key: 'hwp-flow-hyphen-' + offset, hwpBreakOwner: node,
                    }));
                  }
                  for (const run of runs || []) {
                    decorations.push(Decoration.inline(pos + 1 + run.from, pos + 1 + run.to, {
                      nodeName: 'span', 'data-hwp-flow-space-run': '', style: `word-spacing:${run.spacing}px`,
                    }, { hwpBreakOwner: node }));
                  }
                  decorations.push(Decoration.node(pos, pos + node.nodeSize, { 'data-hwp-flow-spacing': mode }, { mixedPitchNode: node }));
                  values.push(pos + ':flow:' + mode + JSON.stringify([runs, hyphens]));
                }
              }
            }
            // Nodes without a body policy can include an entire table or
            // section. Avoid serializing those descendants just to reject it.
            if (!node.attrs.hwpBodyLine) {
              if (!node.attrs.hwpSourceWrap || node.attrs.hwpCellLine || node.type.name !== 'paragraph' ||
                  !node.content.content.every(child => child.isText)) return;
              const p = view.nodeDOM(pos);
              if (!(p instanceof HTMLParagraphElement)) return;
              // Print uses the text frame, excluding the current section's
              // margins. A section can change both orientation and paper size.
              const frame = p.closest<HTMLElement>('[data-page-height]')?.dataset;
              const available = Number(frame?.pageHeight) - Number(frame?.margin ?? 0) - Number(frame?.bottomMargin ?? 0);
              const result = tallCellBreaks(p, available, bodyBreaks.get(node));
              if (result) bodyBreaks.set(node, result);
              if (result?.cuts) {
                addBreaks(node, pos, result.cuts);
                values.push(pos + ':cell-breaks:' + result.cuts.join('-'));
              }
              return;
            }
            const line = hwpBodyTextLine(node.toJSON()); if (!line || line.terminalPage || line.terminalColumn) return;
            const dom = view.nodeDOM(pos);
            if (!(dom instanceof HTMLElement)) return;
            if (line.align === 'column-end') {
              if (!followsWithHwpColumnBreak(dom)) return;
              const previous = dom.previousElementSibling;
              const predecessor = view.state.doc.resolve(pos).nodeBefore;
              const scale = documentScale(dom.parentElement ?? dom);
              const tail = line.columnFit && sourceColumnTail(dom, line);
              if (tail && predecessor?.type.name === 'paragraph' && predecessor.textContent === tail.textContent) {
                decorations.push(Decoration.inline(pos - 2, pos - 1, { nodeName: 'span', 'data-hwp-column-tail': 'true' }));
                values.push(`${pos}:column-tail`);
              }

              const active = dom.dataset.hwpColumnPaint === 'true';
              const ordinary = active ? null : measureHwpColumnEnd(dom, line, scale);
              let placement: SourceColumnPlacement | null = null;
              if (line.columnFit && previous instanceof HTMLElement && predecessor?.type.name === 'paragraph' &&
                  previous.textContent === predecessor.textContent) {
                const stack = dom.closest<HTMLElement>('.document-stack'), owner = dom.closest<HTMLElement>('[data-bottom-margin]');
                const inset = Number(owner?.dataset.bottomMargin), preceding = previous.getBoundingClientRect();
                papers ??= editorPaperRects(stack);
                const paper = papers.find(box => preceding.top >= box.top - .05 && preceding.top < box.bottom);
                if (paper && Number.isFinite(inset) && previous.getClientRects().length === 1) {
                  const bottom = paper.bottom - inset * scale;
                  const bounds: ColumnBounds = { room: (bottom - preceding.bottom) / scale,
                    width: preceding.width / scale, height: preceding.height / scale, scale,
                    hanging: Boolean(tail && previous.querySelector('[data-hwp-column-tail]')) };
                  const cached = sourceColumns.get(node);
                  if (cached?.predecessor === predecessor) {
                    // Paper gaps and columns are laid out in separate passes.
                    // Keep positive geometry through subpixel rounding only
                    // while the prior measured line still fits the live body.
                    const rounding = active && cached.placement ? columnLayoutRounding : .5 / 64;
                    if (sameColumnBounds(cached.bounds, bounds, rounding) &&
                        (!cached.placement || cached.placement.height + .05 <= bounds.room))
                      placement = cached.placement;
                  }
                  // Re-evaluate the undecorated paragraph after a paper or font
                  // change so the temporary transform cannot qualify itself.
                  if (!placement && !active && (cached?.predecessor !== predecessor ||
                      !sameColumnBounds(cached.bounds, bounds, .5 / 64) || cached.placement)) {
                    const measured = measureSourceColumnEnd(dom, line, scale, bottom, ordinary);
                    placement = measured && measured.height + .05 <= bounds.room ? measured : null;
                    sourceColumns.set(node, { bounds, predecessor, placement });
                  }
                }
              }
              const height = placement?.height ?? ordinary;
              if (height !== null) {
                const paint = placement ? sourceColumnPaintStyle(placement) : '';
                decorations.push(Decoration.node(pos, pos + node.nodeSize, { 'data-hwp-column-end': 'true',
                  ...(placement ? { 'data-hwp-column-paint': 'true' } : {}),
                  ...(placement?.scale ? { 'data-hwp-column-scaled': 'true' } : {}),
                  style: `--hwp-column-em:${line.font}px;--hwp-column-height:${height}px${paint ? ';' + paint : ''}` }));
                values.push(`${pos}:column-end:${height}:${paint}`);
              }
              return;
            }
            const cuts = editorBodyBreaks(dom, node, line, bodyBreaks, missing, page => {
              papers ??= editorPaperRects(view.dom.closest('.document-stack'));
              return papers[page - 1];
            });
            if (cuts) {
              decorations.push(Decoration.node(pos, pos + node.nodeSize, {
                'data-hwp-editor-breaks': 'true', style: `line-height:${line.base}px`,
              }, { mixedPitchNode: node }));
              addBreaks(node, pos, cuts);
              values.push(pos + ':body-breaks:' + cuts.join('-'));
              return;
            }
            if (!eligible(dom, line)) return;
            let style = line.align === 'top' ? `line-height:${line.base}px` : `line-height:0;--hwp-body-ratio:${line.percent / 100}`;
            if (line.align === 'mixed-top') style += `;--hwp-body-ink-offset:${(line.font - line.base) / 2}px`;
            const mixedPitch = line.columnSingle
              ? editorColumnHeight(dom, line, node, columnPitches)
              : storedBodyHeight(dom, line, dom.dataset.hwpEditorMixedPitch === 'true');
            if (mixedPitch !== undefined) style += `;height:${mixedPitch}px`;
            decorations.push(Decoration.node(pos, pos + node.nodeSize,
              { 'data-hwp-body-layout': line.paperHeading ? 'paper-heading' : line.align ?? 'true', style,
                ...(mixedPitch !== undefined && { 'data-hwp-editor-mixed-pitch': 'true' }) },
              mixedPitch !== undefined ? { mixedPitchNode: node } : undefined));
            if (line.paperHeading) node.forEach((run, offset) => {
              if (run.isText) decorations.push(Decoration.inline(pos + 1 + offset, pos + 1 + offset + run.nodeSize, { 'data-hwp-body-run': 'true' }));
            });
            else decorations.push(Decoration.inline(pos + 1, pos + node.nodeSize - 1, { 'data-hwp-body-run': 'true' }));
            values.push(`${pos}:${encodeHwpBodyLine(line)}:${node.nodeSize}:${mixedPitch ?? ''}`);
          });
          const next = values.join(',');
          if (signature !== next || lastDocument !== view.state.doc) {
            signature = next; lastDocument = view.state.doc;
            dispatchLayoutDecorations(view, hwpBodyLineMetricsKey, DecorationSet.create(view.state.doc, decorations));
          }
        });
      };
      const fontsChanged = () => {
        flowSpacing = editorFlowSpacing();
        probes.clear(); missingFaces.clear();
        bodyBreaks = new WeakMap(); sourceColumns = new WeakMap(); columnPitches = new WeakMap(); schedule();
      };
      document.fonts.addEventListener('loadingdone', fontsChanged);
      document.addEventListener(editorLayoutResume, schedule);
      schedule();
      return { update: schedule, destroy() {
        cancelAnimationFrame(frame);
        document.fonts.removeEventListener('loadingdone', fontsChanged);
        document.removeEventListener(editorLayoutResume, schedule);
      } };
    },
  })],
});
