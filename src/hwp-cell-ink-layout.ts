import { authoredCellParagraphScale, cellCharacterScaleDimensions, paintedLineCount } from './cell-character-scale';
import { unwrapHwpCellPrefixes } from './hwp-cell-terminal';
import { lineOpportunities, sourceLineBoundaries } from './hwp-source-cell-lines';
import { hwpWrapFingerprint, normalizeHwpWrapText, parseHwpSourceWrap, type HwpSourceWrap } from './hwp-text-advances';
import { matchesStoredWrap } from './hwp-text-advance-layout';
import { useWindowsHwpMetrics } from './hwp/layout-platform';
import { measuredWindowsGrid } from './hwp/windows-flow';
import type { HwpCellInk } from './hwp-cell-ink';

type Word = { spans: HTMLSpanElement[]; width: number; length: number };

function measuredWords(paragraph: HTMLElement, source: HwpCellInk) {
  const tree = document.createTreeWalker(paragraph, NodeFilter.SHOW_TEXT);
  const leaves: Text[] = [];
  while (tree.nextNode()) leaves.push(tree.currentNode as Text);
  const words: Word[] = [];
  let offset = 0, word = 0, style = 0;
  // Import fits a run in 0.1px steps and rounds tracking down to DOCX
  // twips. A single step can therefore remove two twips. Accept that
  // uniform change only if all measured word widths and lines still fit.
  let ordinary = true, adjusted = useWindowsHwpMetrics() && measuredWindowsGrid(paragraph);
  for (const leaf of leaves) {
    const end = offset + leaf.length;
    const css = getComputedStyle(leaf.parentElement!);
    const family = css.fontFamily.split(',')[0].trim().replace(/^["']|["']$/g, '');
    const nodes = document.createDocumentFragment();
    for (let at = offset; at < end;) {
      const group = source.words[word], font = source.styles[style];
      if (!group || !font || group[0] > font[0]) return;
      const tail = Math.min(end, group[0]);
      const literal = leaf.data.slice(at - offset, tail - offset);
      // Word can assign a leading space to the adjacent script. Only the
      // space's advance is painted. Visible letters must retain their face.
      const change = (parseFloat(css.letterSpacing) || 0) * 15 - font[3];
      ordinary &&= Math.abs(change) <= 1.55;
      adjusted &&= Math.abs(change + 2) < .01;
      if ((literal.trim() && family !== source.fonts[font[1]]) ||
          Math.abs(parseFloat(css.fontSize) * 1.5 - font[2]) > .11 ||
          (!ordinary && !adjusted) ||
          css.fontWeight !== '400' || css.fontStyle !== 'normal' || css.textTransform !== 'none') return;
      const span = document.createElement('span');
      span.textContent = literal;
      span.style.whiteSpace = 'pre';
      nodes.append(span);
      const current = words[word] ??= { spans: [], width: group[1] / 10, length: 0 };
      current.spans.push(span);
      current.length += literal.length;
      at = tail;
      if (at === group[0]) word++;
      if (at === font[0]) style++;
    }
    leaf.replaceWith(nodes);
    offset = end;
  }
  if (word === source.words.length && style === source.styles.length) return words;
}

/** Adjust only the disposable word spans. A pre-existing inline boundary can
 * cut a painted word in two, so measure the combined advance of its pieces. */
function fitWords(words: Word[], scale: number, outer: DOMRect) {
  const range = document.createRange();
  const bounds = (span: HTMLElement) => {
    range.selectNodeContents(span);
    return range.getBoundingClientRect();
  };
  const settings = [];
  for (const word of words) {
    const actual = word.spans.reduce((width, span) => width + bounds(span).width, 0);
    const change = (word.width - actual) / (word.length * scale / 100);
    for (const span of word.spans) {
      const css = getComputedStyle(span);
      if (!Number.isFinite(change) || Math.abs(change) > parseFloat(css.fontSize) / 2) return false;
      settings.push({ span, tracking: (parseFloat(css.letterSpacing) || 0) + change });
    }
  }
  for (const { span, tracking } of settings) span.style.letterSpacing = tracking + 'px';
  return words.every(word => {
    let width = 0;
    for (const span of word.spans) {
      const ink = bounds(span);
      if (!ink.height || !ink.width) return false;
      if (span.textContent?.trim() && (ink.left < outer.left - .16 || ink.right > outer.right + .16)) return false;
      width += ink.width;
    }
    return Math.abs(width - word.width) <= .5;
  });
}

function restoreInk(p: HTMLParagraphElement, cell: HTMLTableCellElement, proof: HwpSourceWrap) {
  const source = proof.cellInk!, text = p.textContent || '';
  const outer = cell.getBoundingClientRect(), css = getComputedStyle(cell);
  const inset = (source.outer - source.textWidth) / 2;
  if (text.length !== source.lines.at(-1) || hwpWrapFingerprint(text) !== proof.fingerprint ||
      source.lines.some((at, i) => normalizeHwpWrapText(text.slice(0, at)).length !== proof.ends[i]) ||
      getComputedStyle(p).textAlign !== 'justify' || Math.abs(outer.width - source.outer) > .75 ||
      [css.paddingLeft, css.paddingRight].some(padding => Math.abs(parseFloat(padding) - inset) > .16) ||
      authoredCellParagraphScale(p) !== source.scale || parseFloat(p.style.marginRight) ||
      Math.abs((parseFloat(p.style.marginLeft) || 0) + source.indent) > .16 ||
      p.querySelector(':not(span,b,strong,i,em)')) return;
  const count = paintedLineCount(p);
  if (count < source.lines.length || (count === source.lines.length && (!source.endsOnSplit || matchesStoredWrap(p, text, proof.ends)))) return;

  const trial = p.cloneNode(true) as HTMLParagraphElement;
  unwrapHwpCellPrefixes(trial);
  const breaks = sourceLineBoundaries(trial, proof.ends.slice(0, -1));
  if (!breaks || breaks.slice(1).some((b, i) => b.offset !== source.lines[i])) return;
  trial.replaceChildren(lineOpportunities(trial, breaks, document.createRange()));
  if (!source.endsOnSplit) {
    for (const cut of trial.querySelectorAll(':scope > wbr')) cut.replaceWith(document.createElement('br'));
  }
  trial.style.cssText += ';' + cellCharacterScaleDimensions(source.scale, -source.indent) + ';text-align:start;white-space:pre';
  if (source.endsOnSplit) {
    trial.style.whiteSpace = 'normal';
    trial.dataset.hwpMeasuredCellEnd = 'true';
  }
  p.replaceWith(trial);
  let accepted = false;
  try {
    const words = measuredWords(trial, source);
    accepted = !!words && trial.textContent === text && fitWords(words, source.scale, outer) &&
      paintedLineCount(trial) === source.lines.length && (!source.endsOnSplit || matchesStoredWrap(trial, text, proof.ends));
  } finally {
    if (!accepted) trial.replaceWith(p);
  }
}

/** DirectWrite can round a whole run of fractional Hangul advances up.
 * Try a small tracking correction on the unscaled editor copy only if an
 * intact hanging paragraph in a split grid has acquired an extra line. */
export function windowsSplitInkCandidate(p: HTMLElement, zoom: number) {
  if (!p.dataset.hwpSourceWrap?.includes('"cellInk"') || !useWindowsHwpMetrics() ||
      !p.matches('tr[data-hwp-grid-row][data-row-split="allow"] > td > p[data-word-cell-scale-hanging]') ||
      !measuredWindowsGrid(p)) return false;
  const proof = parseHwpSourceWrap(p.dataset.hwpSourceWrap), ink = proof?.cellInk;
  const cell = p.parentElement as HTMLTableCellElement;
  if (!ink || ink.endsOnSplit || ink.lines.length !== 2 || ink.indent >= 0 || ink.scale >= 100 ||
      cell.rowSpan !== 1 || cell.colSpan !== 1 || cell.closest('table')?.parentElement?.closest('td,th') ||
      !proof || hwpWrapFingerprint(p.textContent ?? '') !== proof.fingerprint ||
      Math.abs(cell.getBoundingClientRect().width / zoom - ink.outer) > .75 ||
      Math.abs(parseFloat(p.style.marginLeft) + ink.indent) > .16 ||
      Math.abs(p.getBoundingClientRect().width / zoom - ink.indent - ink.textWidth) > 1.65) return false;
  const css = getComputedStyle(cell), inset = (ink.outer - ink.textWidth) / 2;
  return [css.paddingLeft, css.paddingRight].every(value => Math.abs(parseFloat(value) - inset) <= .16);
}

export function fitWindowsSplitInk(probe: HTMLElement) {
  const proof = parseHwpSourceWrap(probe.dataset.hwpSourceWrap), ink = proof?.cellInk;
  const text = probe.textContent || '';
  if (!ink || !proof || text.length !== ink.lines.at(-1) || getComputedStyle(probe).textAlign !== 'justify' ||
      ink.lines.some((end,i) => normalizeHwpWrapText(text.slice(0,end)).length !== proof.ends[i]) ||
      probe.childNodes.length !== ink.styles.length || paintedLineCount(probe) <= ink.lines.length) return;
  const spans = [...probe.children] as HTMLElement[], tracking: number[] = [];
  let end = 0;
  for (const [i,span] of spans.entries()) {
    const [limit, face, size, spacing] = ink.styles[i], css = getComputedStyle(span);
    end += span.textContent?.length ?? 0;
    const value = parseFloat(css.letterSpacing) || 0;
    if (span.tagName !== 'SPAN' || span.children.length || end !== limit ||
        css.fontFamily.split(',')[0].trim().replace(/^["']|["']$/g, '') !== ink.fonts[face] ||
        Math.abs(parseFloat(css.fontSize) * 1.5 - size) > .11 || Math.abs(value * 15 - spacing) > 1.55 ||
        css.fontWeight !== '400' || css.fontStyle !== 'normal' || css.textTransform !== 'none' ||
        Number(span.style.getPropertyValue('--word-character-scale')) !== ink.scale) return;
    tracking.push(value);
  }
  // Limit the change to half a CSS pixel, in whole DOCX twips. The stored
  // line ends and the live text box must both agree before decorating.
  const range = document.createRange(), box = probe.getBoundingClientRect();
  range.selectNodeContents(probe);
  for (let twips = 1; twips / 15 <= .5; twips++) {
    const next = tracking.map(value => value - twips / 15);
    spans.forEach((span,i) => { span.style.letterSpacing = next[i] + 'px'; });
    if (matchesStoredWrap(probe, text, proof.ends) && probe.getBoundingClientRect().height < box.height &&
        [...range.getClientRects()].every(r => r.left >= box.left + ink.indent - .16 && r.right <= box.right + .16))
      return next;
  }
}

export function layoutHwpCellInk(table: HTMLTableElement) {
  if (table.parentElement?.closest('td,th')) return;
  for (const p of table.querySelectorAll<HTMLParagraphElement>('td > p[data-hwp-source-wrap*="cellInk"]')) {
    const cell = p.parentElement as HTMLTableCellElement;
    if (cell.closest('table') !== table || cell.rowSpan !== 1) continue;
    const proof = parseHwpSourceWrap(p.dataset.hwpSourceWrap);
    if (proof?.cellInk) restoreInk(p, cell, proof);
  }
}
