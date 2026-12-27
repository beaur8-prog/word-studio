import { measuredHwpInkAtLineOffsets } from './hwp-line-ink';
import { hwpCenteredLabelInkFits, matchesHwpCenteredCellLabels, matchesHwpCenteredMergeHeadLabel, restoreHwpCompactPeerSplit } from './hwp-centered-cell-labels';
import { hwpWordFrameEnd, rowCanContinue, rowSplitPolicy } from './row-split-policy';
import { layoutHwpCellLines } from './hwp-cell-line-metrics';
import { hasUnchangedSourceWrap } from './hwp-text-advance-layout';
import { cssPixels, parseHwpCellLine } from './hwp-cell-line';
import { documentScale } from './document-scale';
import { measuredSplitRowParts, splitRowTailHeight } from './hwp-split-row-minimum';
import { fittedHwpRowReserve } from './hwp-row-reserve';
import { imageFloating } from './image-floating';
import { paragraphLineOffsets, paragraphTextWalker, splitText, textUnitLength } from './paragraph-fragments';

function headerRow(row: HTMLTableRowElement) {
  return row.cells.length > 0 && [...row.cells].every(cell => cell.tagName === 'TH');
}

type TablePaper = { width: number; height: number; top: number; bottom: number };

function previousBodyBlock(element: Element) {
  let previous = element.previousElementSibling;
  while (previous?.classList.contains('ProseMirror-widget')) previous = previous.previousElementSibling;
  return previous;
}

function isLiteralFenceParagraph(block: Element | null) {
  if (!(block instanceof HTMLParagraphElement) ||
      !block.textContent?.replace(/[\s\u200b\u2060\ufeff]/gu, '') ||
      block.matches('[data-word-keep-next="true"],[data-word-keep-lines="true"],' +
        '[data-word-outline-level]:not([data-word-outline-level="9"]),[data-section-page],[data-page-break],[data-column-break],[data-column-count]'))
    return false;
  return [...block.querySelectorAll('*')].every(child => child.matches('img.ProseMirror-separator,br.ProseMirror-trailingBreak') ||
    (child.matches('span,strong,em,b,i,u,s') &&
      !child.matches('[data-document-field],[data-note-reference],[data-page-number],[data-docx-tab],[data-symbol-font],[data-docx-bookmark]')));
}

/** Read authored body order before print moves any source node to a sheet. */
export function protectedTablePlacement(root: HTMLElement): (table: HTMLTableElement, paper: TablePaper) => boolean {
  if (root.querySelector('[data-note-reference],table[data-table-anchor],[data-document-textbox]')) return () => false;
  const images = root.querySelectorAll<HTMLImageElement>('img[data-image-floating]');
  if (!images.length) return () => true;
  if (images.length !== 1) return () => false;

  const image = images[0], owner = image.closest('p'), flow = owner?.parentElement;
  if (!owner || !flow || owner.querySelectorAll('img:not(.ProseMirror-separator)').length !== 1 || owner.closest('[data-column-count],td,th') ||
    !(flow === root || flow.matches('[data-section-content]') && flow.parentElement === root ||
      flow.classList.contains('section-editable') && flow.parentElement?.classList.contains('document-section-content') &&
      flow.parentElement.parentElement === root)) return () => false;

  // Source content before a top-level break keeps it from being absorbed
  // into a section start. The next block owns the only picture.
  const fence = previousBodyBlock(owner);
  if (!fence?.matches('div[data-page-break="true"]:not([data-column-break],[data-section-page])')) return () => false;
  const preceding = previousBodyBlock(fence);
  const block = preceding && isLiteralFenceParagraph(preceding) ? previousBodyBlock(preceding) : preceding;
  const table = block instanceof HTMLTableElement ? block :
    block?.classList.contains('tableWrapper') ? block.querySelector<HTMLTableElement>(':scope > table') : null;
  if (!table?.rows.length) return () => false;

  const floating = imageFloating(image.dataset.imageFloating);
  if (!floating || floating.drawingGroup || floating.behindDocument ||
    floating.wrap?.type !== 1 || floating.wrap.side !== 'bothSides' ||
    (floating.margins && Object.values(floating.margins).some(margin => margin !== 0))) return () => false;
  const { horizontalPosition: x, verticalPosition: y } = floating;
  if (x.relative !== 'page' || y.relative !== 'page' || x.align || y.align ||
    x.offset === undefined || y.offset === undefined) return () => false;
  const width = Number(image.getAttribute('width')), height = Number(image.getAttribute('height'));
  const left = x.offset / 9525, top = y.offset / 9525;
  return (candidate, paper) => candidate === table && width > 0 && height > 0 &&
    left >= 0 && left + width <= paper.width && top >= paper.top && top + height <= paper.height - paper.bottom;
}

export function centeredContinuationParagraph(cell: HTMLTableCellElement) {
  const paragraph = cell.firstElementChild, alignment = getComputedStyle(cell).verticalAlign;
  if (!(paragraph instanceof HTMLParagraphElement) || cell.children.length !== 1) return;
  if (alignment === 'top' || alignment === 'middle' &&
    !paragraph.querySelector('[data-docx-tab],[data-docx-bookmark],[data-word-overlap],[data-symbol-font]')) return paragraph;
}

export function hasCenteredOrdinaryCell(rows: HTMLTableRowElement[]) {
  return rows.some(row => [...row.cells].some(cell =>
    cell.tagName === 'TD' && cell.rowSpan === 1 && getComputedStyle(cell).verticalAlign === 'middle'));
}

export function hasHwpCellLines(rows: HTMLTableRowElement[]) {
  return rows.some(row => row.querySelector('[data-hwp-cell-line]'));
}

export function ordinaryHwpTerminalCells(rows: HTMLTableRowElement[]) {
  return rows.flatMap(row => [...row.cells].filter(cell =>
    cell.tagName === 'TD' && cell.rowSpan === 1 && cell.firstElementChild instanceof HTMLParagraphElement &&
    cell.firstElementChild.dataset.hwpCellTerminal === 'true'));
}

// Only HWP owners with two plain, nonempty paragraphs take this path.
function hwpOwnerParagraphs(cell: HTMLTableCellElement) {
  const paragraphs = [...cell.children];
  if (cell.tagName !== 'TD' || cell.colSpan !== 1 || paragraphs.length !== 2 ||
    getComputedStyle(cell).verticalAlign !== 'middle' ||
    paragraphs[0].hasAttribute('data-hwp-cell-line') ||
    !paragraphs[1].hasAttribute('data-hwp-cell-line')) return null;
  if (!paragraphs.every(paragraph => {
    if (!(paragraph instanceof HTMLParagraphElement) || !paragraph.textContent?.trim() ||
      paragraph.dataset.wordLineRule !== 'exact' || paragraphLineOffsets(paragraph).length !== 0 ||
      paragraph.querySelector('br:not(.ProseMirror-trailingBreak),sup,sub,img:not(.ProseMirror-separator),svg,' +
        '[data-document-field],[data-docx-tab],[data-docx-bookmark],[data-word-overlap],[data-symbol-font]')) return false;
    const style = getComputedStyle(paragraph);
    return parseFloat(style.marginTop) === 0 && parseFloat(style.marginBottom) === 0;
  })) return null;
  return paragraphs as HTMLParagraphElement[];
}

export function multiParagraphHwpOwners(rows: HTMLTableRowElement[]) {
  return rows.flatMap(row => [...row.cells].filter(cell => cell.rowSpan > 1 && hwpOwnerParagraphs(cell)));
}

export function precedingSourceRow(row: HTMLTableRowElement) {
  let previous = row.previousElementSibling;
  while (previous?.classList.contains('ProseMirror-widget')) previous = previous.previousElementSibling;
  return previous instanceof HTMLTableRowElement ? previous : null;
}

// Compare the two painted lines, irrespective of how inline decorations
// divide their text nodes in the editable view or a detached print fragment.
export function measureHwpTerminalParagraph(paragraph: HTMLElement) {
  if (paragraph.dataset.hwpCellTerminal !== 'true' || paragraph.querySelector('br:not(.ProseMirror-trailingBreak)')) return null;
  const advance = Number(paragraph.dataset.hwpCellAdvance), end = Number(paragraph.dataset.hwpCellEnd);
  const starts = paragraphLineOffsets(paragraph);
  if (starts.length !== 1 || !(end > 0 && advance > end + .05)) return null;
  const bounds = paragraph.getBoundingClientRect(), scale = documentScale(paragraph);
  const width = bounds.width / scale, height = bounds.height / scale;
  if (Math.abs(height - advance - end) > .5) return null;

  const walker = document.createTreeWalker(paragraph, NodeFilter.SHOW_TEXT);
  const ink: [DOMRect[], DOMRect[]] = [[], []], range = document.createRange();
  let prefix = '', rest = '';
  while (walker.nextNode()) {
    const node = walker.currentNode as Text;
    if (!node.length) continue;
    const leading = !!node.parentElement?.closest('[data-hwp-cell-prefix]');
    if (leading && rest) return null;
    if (leading) prefix += node.data;
    else rest += node.data;
    range.selectNodeContents(node);
    ink[leading ? 0 : 1].push(...[...range.getClientRects()].filter(rect => rect.width > .1 && rect.height > .1));
  }
  if (!prefix.trim() || !rest.trim() || prefix.length !== starts[0] || ink.some(line => !line.length)) return null;
  const boxes = ink.map(line => [
    (Math.min(...line.map(r => r.left)) - bounds.left) / scale,
    (Math.min(...line.map(r => r.top)) - bounds.top) / scale,
    (Math.max(...line.map(r => r.right)) - bounds.left) / scale,
    (Math.max(...line.map(r => r.bottom)) - bounds.top) / scale,
  ]);
  if (Math.abs(boxes[1][1] - boxes[0][1] - advance) > .5) return null;
  return { prefix, rest, dimensions: [width, height, advance, end, ...boxes.flat()] };
}

export function sameHwpTerminalParagraph(
  before: NonNullable<ReturnType<typeof measureHwpTerminalParagraph>>, after: ReturnType<typeof measureHwpTerminalParagraph>,
) {
  return after !== null && before.prefix === after.prefix && before.rest === after.rest &&
    before.dimensions.every((value, index) => Math.abs(value - after.dimensions[index]) <= .5);
}

function canMoveHwpCellParagraph(paragraph: HTMLElement) {
  if (!(paragraph instanceof HTMLParagraphElement) || paragraph.dataset.wordLineRule !== 'exact' ||
    paragraph.matches('[data-hwp-cell-full-line],[data-hwp-cell-continuation]') ||
    paragraph.querySelector('sup,sub,[data-document-field]')) return false;
  const cell = paragraph.parentElement;
  if (!(cell instanceof HTMLTableCellElement) || cell.colSpan !== 1 ||
    (cell.tagName === 'TH' && cell.rowSpan !== 1) ||
    getComputedStyle(cell).verticalAlign !== 'middle' ||
    (centeredContinuationParagraph(cell) !== paragraph &&
      !(cell.rowSpan > 1 && hwpOwnerParagraphs(cell)?.includes(paragraph)))) return false;

  const line = parseHwpCellLine(paragraph.dataset.hwpCellLine);
  const size = cssPixels(paragraph.dataset.hwpCellAuthoredSize), exact = cssPixels(paragraph.dataset.wordLine);
  const css = getComputedStyle(paragraph);
  const font = cssPixels(css.fontSize), height = cssPixels(css.lineHeight);
  if (!line || (line.rule !== 'Fixed' && line.rule !== 'Percent') || size === null || exact === null || font === null || height === null ||
    Math.abs(line.font - size) > .05 || Math.abs(line.base - exact) > .05 ||
    Math.abs(font - size) > .05 || Math.abs(height - line.end) > .05) return false;

  const text = document.createTreeWalker(paragraph, NodeFilter.SHOW_TEXT);
  while (text.nextNode()) if (text.currentNode.textContent?.length &&
    Math.abs(parseFloat(getComputedStyle(text.currentNode.parentElement!).fontSize) - size) > .05) return false;
  if (!paragraph.textContent?.trim()) return false;
  if (paragraph.dataset.hwpCellTerminal === 'true') {
    return cell.tagName === 'TD' && line.rule === 'Percent' && Math.abs(line.base - line.advance) <= .05 &&
      Math.abs(Number(paragraph.dataset.hwpCellAdvance) - line.advance) <= .05 &&
      Math.abs(Number(paragraph.dataset.hwpCellEnd) - line.end) <= .05 &&
      measureHwpTerminalParagraph(paragraph) !== null;
  }
  if (paragraph.querySelector('[data-hwp-cell-prefix]') || Math.abs(line.end - line.base) > .05) return false;
  // A compact single line keeps its measured end height only while it fits.
  // Wrapped or explicitly broken text can activate a different terminal box.
  // A merged owner must retain its original single line in the shorter cell.
  // Repeated headers and merged owners must reproduce a single line.
  const uniform = cell.tagName === 'TD' && cell.rowSpan === 1 && line.advance === line.end;
  return uniform || (!paragraph.querySelector('br:not(.ProseMirror-trailingBreak)') && paragraphLineOffsets(paragraph).length === 0);
}

export function canSplitProtectedMergedRows(rows: HTMLTableRowElement[]) {
  const table = rows[0]?.closest('table');
  if (!table || table.dataset.wordTableLayout !== 'fixed' || table.dataset.tableAnchor ||
    table.parentElement?.closest('td,th,[data-column-count]:not([data-column-count="1"]),.document-textbox,.document-furniture')) return false;
  const firstBody = rows.findIndex(row => !headerRow(row));
  if (firstBody < 0 || rows.length - firstBody < 2) return false;
  const body = rows.slice(firstBody);
  const centeredOwner = body.some(row => [...row.cells].some(cell =>
    cell.rowSpan > 1 && getComputedStyle(cell).verticalAlign === 'middle'));
  const supportedRows = rows.every((row, index) => (index < firstBody ? [...row.cells].every(cell => cell.rowSpan === 1) :
      row.dataset.rowSplit === 'avoid' && row.dataset.wordRowRule !== 'exact' && Number.parseFloat(row.style.height) > 0 &&
      [...row.cells].every(cell => cell.tagName === 'TD') && [...row.cells].some(cell => cell.rowSpan === 1)) &&
    [...row.cells].every(cell => cell.rowSpan >= 1 && !cell.style.height && !cell.style.minHeight) &&
    !row.querySelector('table,img:not(.ProseMirror-separator),svg,[data-note-reference],[data-page-number],[data-word-keep-next="true"]') &&
    [...row.querySelectorAll<HTMLElement>('[data-hwp-cell-line]')].every(paragraph =>
      centeredOwner && canMoveHwpCellParagraph(paragraph)) &&
    row.getBoundingClientRect().height > 0);
  if (!supportedRows) return false;
  if (!centeredOwner) return true;

  // The editor must reproduce the next physical paper's used border without
  // changing row height or moving other paragraphs. Limit this path to cells
  // whose whole paragraph can be mapped back to the continuous editable row.
  const columns = table.querySelector(':scope > colgroup')?.children.length ?? 0;
  const previous = precedingSourceRow(body[0]);
  // The print plan for a wrapped ordinary cell starts at the table edge.
  // An earlier body row can change the collapsed borders of that plan.
  if (previous && !headerRow(previous) &&
    (ordinaryHwpTerminalCells(body).length || multiParagraphHwpOwners(body).length)) return false;
  return columns > 0 &&
    (!previous || !previous.querySelector(':scope > [data-print-merge-continuation]') &&
      [...previous.cells].reduce((width, cell) => width + cell.colSpan, 0) === columns) &&
    body.every(row => [...row.cells].every(cell => {
      if (cell.rowSpan === 1) return centeredContinuationParagraph(cell);
      const paragraph = cell.firstElementChild, alignment = getComputedStyle(cell).verticalAlign;
      return !!hwpOwnerParagraphs(cell) || paragraph instanceof HTMLParagraphElement && cell.childElementCount === 1 &&
        (alignment === 'top' || alignment === 'middle');
    }));
}

function mergeContentFitsOwnerRow(cell: HTMLTableCellElement, row: HTMLTableRowElement, borderFactor: number) {
  if (cell.dataset.printMergeContinuation && !cell.hasChildNodes()) return true;
  const p = cell.firstElementChild;
  const style = getComputedStyle(cell);
  if (style.verticalAlign !== 'top' || cell.children.length !== 1 || !p?.matches('p') ||
    p.querySelector('[data-docx-tab],[data-docx-bookmark],[data-word-overlap]')) return false;
  const padding = Number.parseFloat(style.paddingBottom) || 0;
  const border = (Number.parseFloat(style.borderBottomWidth) || 0) * borderFactor;
  const margin = Math.max(0, Number.parseFloat(getComputedStyle(p).marginBottom) || 0);
  const range = document.createRange();
  range.selectNodeContents(p);
  const contentBottom = Math.max(p.getBoundingClientRect().bottom, range.getBoundingClientRect().bottom);
  return contentBottom + margin + padding + border <= row.getBoundingClientRect().bottom + .5;
}

function measureCenteredParagraph(paragraph: HTMLParagraphElement) {
  if (!paragraph.textContent?.trim() ||
    paragraph.querySelector('[data-docx-tab],[data-docx-bookmark],[data-word-overlap],[data-symbol-font]')) return null;
  const walker = paragraphTextWalker(paragraph), range = document.createRange(), ink: DOMRect[] = [];
  while (walker.nextNode()) {
    if (!(walker.currentNode instanceof Text)) continue;
    range.selectNodeContents(walker.currentNode);
    ink.push(...[...range.getClientRects()].filter(rect => rect.width > .1 && rect.height > .1));
  }
  if (!ink.length) return null;
  const terminal = paragraph.dataset.hwpCellTerminal === 'true' ? measureHwpTerminalParagraph(paragraph) : null;
  if (paragraph.dataset.hwpCellTerminal === 'true' && !terminal) return null;
  const box = paragraph.getBoundingClientRect();
  const css = getComputedStyle(paragraph);
  const blockTop = box.top - Math.max(0, parseFloat(css.marginTop) || 0);
  const blockBottom = box.bottom + Math.max(0, parseFloat(css.marginBottom) || 0);
  return { box, ink, terminal, blockTop, blockBottom, lines: paragraphLineOffsets(paragraph),
    top: Math.min(blockTop, ...ink.map(rect => rect.top)), bottom: Math.max(blockBottom, ...ink.map(rect => rect.bottom)) };
}

export function measureCenteredCell(cell: HTMLTableCellElement) {
  if (getComputedStyle(cell).verticalAlign !== 'middle') return null;
  const first = cell.firstElementChild;
  const paragraphs = cell.childElementCount === 1 && first instanceof HTMLParagraphElement ?
    [first] : hwpOwnerParagraphs(cell);
  if (!paragraphs) return null;
  const bands = paragraphs.map(measureCenteredParagraph);
  return bands.every(band => band !== null) ? bands : null;
}

export function centeredCellFits(
  cell: HTMLTableCellElement, before: NonNullable<ReturnType<typeof measureCenteredCell>>,
  borderFactor: number, allowInkInVerticalPadding = false,
) {
  const bands = measureCenteredCell(cell);
  if (!bands || bands.length !== before.length) return false;
  const bounds = cell.getBoundingClientRect(), css = getComputedStyle(cell);
  const innerTop = bounds.top + (parseFloat(css.borderTopWidth) || 0) * borderFactor;
  const innerBottom = bounds.bottom - (parseFloat(css.borderBottomWidth) || 0) * borderFactor;
  const top = innerTop + (parseFloat(css.paddingTop) || 0);
  const bottom = innerBottom - (parseFloat(css.paddingBottom) || 0);
  const left = bounds.left + (parseFloat(css.paddingLeft) || 0) + (parseFloat(css.borderLeftWidth) || 0) * borderFactor;
  const right = bounds.right - (parseFloat(css.paddingRight) || 0) - (parseFloat(css.borderRightWidth) || 0) * borderFactor;
  const inkTop = allowInkInVerticalPadding ? innerTop : top;
  const inkBottom = allowInkInVerticalPadding ? innerBottom : bottom;
  return bands.every((after, i) => {
    const source = before[i];
    if (i > 0) {
      const previous = bands[i - 1];
      if (after.blockTop < previous.blockBottom - .5 ||
        Math.min(...after.ink.map(ink => ink.top)) < Math.max(...previous.ink.map(ink => ink.bottom)) - .5 ||
        Math.abs(after.box.top - bands[0].box.top - (source.box.top - before[0].box.top)) > .5) return false;
    }
    // A compressed line's glyph bounds can extend slightly past its line box.
    if (after.blockTop < top - .5 || after.blockBottom > bottom + .5) return false;
    return centeredParagraphFits(after, source, { left, right, top: inkTop, bottom: inkBottom });
  });
}

type MeasuredParagraph = NonNullable<ReturnType<typeof measureCenteredParagraph>>;

function centeredParagraphFits(after: MeasuredParagraph, before: MeasuredParagraph, bounds: {
  left: number; right: number; top: number; bottom: number;
}) {
  if (!after || after.lines.length !== before.lines.length || after.lines.some((line, index) => line !== before.lines[index]) ||
    after.ink.length !== before.ink.length || Math.abs(after.box.width - before.box.width) > .5 ||
    Math.abs(after.box.height - before.box.height) > .5) return false;
  if (before.terminal ? !sameHwpTerminalParagraph(before.terminal, after.terminal) : after.terminal) return false;
  if (after.top < bounds.top - .5 || after.bottom > bounds.bottom + .5) return false;
  return after.ink.every((ink, index) => {
    const source = before.ink[index];
    return ink.left >= bounds.left - .5 && ink.right <= bounds.right + .5 &&
      Math.abs(ink.x - after.box.x - (source.x - before.box.x)) <= .5 &&
      Math.abs(ink.y - after.box.y - (source.y - before.box.y)) <= .5 &&
      Math.abs(ink.width - source.width) <= .5 && Math.abs(ink.height - source.height) <= .5;
  });
}

interface FragmentContext {
  keepCenteredMergeLabels?: boolean | 'first';
  bodyHeight(): number;
  hasDeferredNote(element: HTMLElement): boolean;
  deferredNotes(): ReadonlySet<string>;
  sourceSplitCellOffset?(paragraph: HTMLElement): number | undefined;
  preserveSplitCellWrap?(paragraph: HTMLElement): (() => void) | undefined;
}

function mergedGrid(rows: HTMLTableRowElement[]) {
  const entries: { cell: HTMLTableCellElement; row: number; col: number }[] = [];
  const occupied: number[] = [];
  rows.forEach((row, index) => {
    let col = 0;
    for (const cell of row.cells) {
      while ((occupied[col] || 0) > index) col++;
      entries.push({ cell, row: index, col });
      for (let j = col; j < col + cell.colSpan; j++) occupied[j] = index + cell.rowSpan;
      col += cell.colSpan;
    }
  });
  return entries;
}

export function canSplitInsideMergedRows(rows: HTMLTableRowElement[]) {
  return rows.length > 1 && rows.some(isObservedContinuingRow) &&
    rows.every(row => rowSplitPolicy(row.dataset) !== 'avoid' && row.dataset.wordRowRule !== 'exact' &&
      [...row.cells].every(cell => cell.tagName === 'TD' &&
        (cell.rowSpan === 1 || cell.dataset.cellSplit === 'allow') &&
        [...cell.children].every(block => block.tagName === 'P') &&
        // Rows without an observed inside-row cut are moved whole. Their
        // ordinary cells keep the complete bookmark when the merge continues.
        ((!isObservedContinuingRow(row) && cell.rowSpan === 1) || !cell.querySelector('[data-docx-bookmark]')) &&
        !cell.querySelector('img:not(.ProseMirror-separator),svg,table,[data-note-reference],[data-page-number],' +
          '[data-document-field],[data-word-overlap],[data-docx-tab],[data-symbol-font],' +
          '[data-word-keep-lines="true"],[data-word-keep-next="true"]')));
}

function isObservedContinuingRow(row: HTMLTableRowElement) {
  return row.dataset.rowSplit === 'allow' && row.dataset.hwpRowContinued === 'true';
}

/** At a whole-paragraph cut HWP needs the last line's glyphs inside
 * the cell. Part of its CSS pitch can be after the final glyph box. */
export function unpaintedHwpCellExcess(cell: HTMLTableCellElement, paragraph: HTMLElement, boundary: number, scale = 1) {
  let next = paragraph.nextElementSibling;
  while (next?.classList.contains('ProseMirror-widget')) next = next.nextElementSibling;
  if (!(paragraph instanceof HTMLParagraphElement) || !(next instanceof HTMLParagraphElement) ||
    cell.tagName !== 'TD' || cell.rowSpan !== 1 || cell.colSpan !== 1 ||
    rowSplitPolicy((cell.parentElement as HTMLTableRowElement).dataset) !== 'allow' ||
    cell.closest('table')?.parentElement?.closest('td,th') ||
    !paragraph.hasAttribute('data-exact-line-height') || paragraph.style.marginBottom !== '0px' ||
    paragraph.querySelector('img,svg,br,sup,sub,[data-flow-widget],[data-docx-tab],[data-document-field],[data-note-reference]')) return;
  const box = paragraph.getBoundingClientRect(), excess = box.bottom - boundary;
  if (!(excess > .5) || !hasUnchangedSourceWrap(paragraph)) return;
  const css = getComputedStyle(paragraph), trailing = parseFloat(css.lineHeight) - parseFloat(css.fontSize);
  if (!(excess <= trailing * scale)) return;
  const bounds = cell.getBoundingClientRect(), range = document.createRange();
  range.selectNodeContents(paragraph);
  const ink = [...range.getClientRects()].filter(rect => rect.height > 0 && rect.width > 0);
  if (!ink.length || ink.some(rect => rect.top < bounds.top - .5 ||
      rect.left < bounds.left - .5 || rect.right > bounds.right + .5)) return;
  if (ink.every(rect => rect.bottom <= boundary)) return excess;
  // A font box can extend below the cell while the actual painted letters
  // remain clear of its padding. Measure only the verified print-copy lines.
  if (scale === 1 && paragraph.dataset.hwpMeasuredCellEnd === 'true' && cell.closest('.print-content')) {
    const offsets = paragraphLineOffsets(paragraph);
    const contours = measuredHwpInkAtLineOffsets(paragraph, offsets, parseFloat(css.fontSize), true);
    if (contours?.length === offsets.length + 1 &&
        contours.every(line => line.top >= bounds.top && line.bottom <= boundary)) return excess;
  }
}

/** Shared measured table fragments for print and editable continuation plans. */
export function tableFragmenter(context: FragmentContext) {
  const explicitFirstLabelsOnly = context.keepCenteredMergeLabels === 'first';
  // Split editable form rows at paragraph or nested-table row boundaries. A
  // large single cell must not shrink all its text just to fit one sheet.
  function hasEarlierBodyContent(row: HTMLTableRowElement) {
    const body = row.closest<HTMLElement>('.print-content');
    if (!body) return false;
    let start = body.getBoundingClientRect().top;
    for (let node: HTMLElement | null = row; node && node !== body; node = node.parentElement) {
      const css = getComputedStyle(node);
      if (node.matches('td,th')) {
        const collapsed = getComputedStyle(node.closest('table')!).borderCollapse === 'collapse';
        start += (parseFloat(css.paddingTop) || 0) + (parseFloat(css.borderTopWidth) || 0) / (collapsed ? 2 : 1);
      }
      if (node instanceof HTMLTableElement && node.rows.length) {
        start += (parseFloat(css.marginTop) || 0) + Math.max(0, node.rows[0].getBoundingClientRect().top - node.getBoundingClientRect().top);
        let headerEnd = 0;
        while (headerEnd < node.rows.length && node.rows[headerEnd].cells.length && [...node.rows[headerEnd].cells].every(cell => cell.tagName === 'TH')) headerEnd++;
        // Repeated headers and enclosing cell padding belong at the top of
        // every fragment; they are not preceding body text to move again.
        if (headerEnd && ![...node.rows].slice(0, headerEnd).some(header => header.contains(row)))
          start += node.rows[headerEnd - 1].getBoundingClientRect().bottom - node.rows[0].getBoundingClientRect().top;
      }
    }
    return row.getBoundingClientRect().top > start + .5;
  }
  function splitElement(element: HTMLElement, boundary: number, depth = 0, keepCenteredLabels = true, measuredCollapsedEdge = false): HTMLElement | null {
    if (depth > 30) return null;
    if (element.matches('p,h1,h2,h3,h4,h5,h6') && ((element.textContent?.length ?? 0) > 1 || element.querySelector('br'))) {
      const sourcedOffset = context.sourceSplitCellOffset?.(element);
      const restoreWrap = sourcedOffset === undefined ? context.preserveSplitCellWrap?.(element) : undefined;
      let offsets = sourcedOffset === undefined ? paragraphLineOffsets(element) : [sourcedOffset];
      if (context.hasDeferredNote(element)) {
        const walker = paragraphTextWalker(element); let offset = 0;
        while (walker.nextNode()) {
          const text = walker.currentNode, ref = text.parentElement?.closest<HTMLElement>('[data-note-reference]');
          if (ref && context.deferredNotes().has(ref.dataset.noteReference!)) break;
          offset += textUnitLength(text);
        }
        const limit = Math.max(0, ...offsets.filter(n => n <= offset));
        offsets = offsets.filter(n => n <= limit);
      }
      let low = 0, high = offsets.length - 1, best = 0;
      const marker = document.createComment('split'); element.replaceWith(marker);
      while (low <= high) {
        const mid = (low + high) >> 1, [head] = splitText(element, offsets[mid]); marker.before(head);
        layoutHwpCellLines(head);
        if (head.getBoundingClientRect().bottom <= boundary + .5) { best = offsets[mid]; low = mid + 1; } else high = mid - 1;
        head.remove();
      }
      marker.replaceWith(element);
      if (!best) { restoreWrap?.(); return null; }
      const [head, tail] = splitText(element, best); element.replaceChildren(...head.childNodes); element.style.marginBottom = '0';
      element.dataset.printSoftEnd = 'true'; delete element.dataset.printTrailingBreak;
      if (head.dataset.hwpCellContinuation) element.dataset.hwpCellContinuation = 'true';
      if (head.dataset.hwpCellFullLine) element.dataset.hwpCellFullLine = 'true';
      layoutHwpCellLines(element); return tail;
    }
    if (element.matches('tr')) {
      const canContinue = rowCanContinue(element.dataset, element.getBoundingClientRect().height, context.bodyHeight());
      if (element.dataset.wordRowRule === 'exact' || rowSplitPolicy(element.dataset) === 'avoid' && !canContinue) return null;
      const row = element as HTMLTableRowElement;
      // A nested oversized cantSplit row must also begin on a fresh body.
      // Returning it intact lets the enclosing cell move it into its tail.
      if (rowSplitPolicy(row.dataset) === 'avoid' && canContinue && hasEarlierBodyContent(row)) return null;
      if (row.cells.length) {
        if (row.cells.length > 1 && !canContinue || [...row.cells].some(c => c.rowSpan > 1)) return null;
        const original = row.cloneNode(true) as HTMLTableRowElement, height = row.getBoundingClientRect().height;
        const available = boundary - row.getBoundingClientRect().top;
        if (available <= .5) return null;
        const parts = row.dataset.hwpSplitRowMinimum ? measuredSplitRowParts(row, context.bodyHeight()) : undefined;
        const frame = height > context.bodyHeight() && available >= context.bodyHeight() - 1
          ? hwpWordFrameEnd(row, context.bodyHeight()) : undefined;
        const tail = row.cloneNode(false) as HTMLTableRowElement;
        row.style.removeProperty('height');
        let moved = false, reservedSpace = false;
        const centered: HTMLTableCellElement[] = [];
        // Split every column against the same physical boundary. Even a
        // finished column needs its empty continuation cell to keep the grid.
        for (const cell of [...row.cells]) {
          const next = cell.cloneNode(false) as HTMLTableCellElement; tail.append(next);
          // Reflow a long cell from its top while finding the cut. A stored
          // row minimum and middle/bottom alignment otherwise move each trial
          // paragraph as it gets shorter, changing the available line budget.
          const align = cell.style.verticalAlign;
          const style = getComputedStyle(cell);
          const innerHeight = [...cell.children].reduce((sum, child) => {
            const css = getComputedStyle(child);
            return sum + child.getBoundingClientRect().height + (parseFloat(css.marginTop) || 0) + (parseFloat(css.marginBottom) || 0);
          }, 0);
          const space = available - (parseFloat(style.paddingTop) || 0) - (parseFloat(style.paddingBottom) || 0);
          const leadingLabels = keepCenteredLabels && innerHeight < space - .5 && matchesHwpCenteredCellLabels(cell)
            ? cell.children.length : 0;
          // Keep a verified short label in this head while finding the cut.
          // The committed fragment is still vertically centered.
          if (leadingLabels || innerHeight > space + .5) cell.style.verticalAlign = 'top';
          const rest = splitElement(cell, boundary, depth + 1);
          if (rest) { next.append(...rest.childNodes); moved = true; }
          else if (context.hasDeferredNote(cell) || [...cell.children].some(child => child.getBoundingClientRect().bottom > boundary - (parseFloat(getComputedStyle(cell).paddingBottom) || 0) + .5)) {
            next.append(...cell.childNodes); moved = true;
          }
          const topContinuation = align === 'middle' && nativeTopContinuation(cell, next, row);
          cell.style.verticalAlign = topContinuation ? 'top' : align;
          if (topContinuation) next.style.verticalAlign = 'top';
          if (leadingLabels && cell.children.length === leadingLabels && !next.hasChildNodes()) centered.push(cell);
        }
        // A stored minimum height can reserve space after the text. Divide
        // that reserve too; repeating the full height on the continuation
        // would enlarge the row, while dropping it would shorten the form.
        if (!moved && height > available + .5) {
          row.style.height = `${available}px`; moved = reservedSpace = true;
        }
        // A full-width HWP form can place the next caption behind a
        // group of empty paragraphs crossing the sheet boundary. Dropping
        // a complete head moves all the empty space to the next page.
        const cell = row.cells[0];
        const blankHead = row.dataset.hwpGridRow === 'true' && row.dataset.rowSplit === 'allow' &&
          row.cells.length === 1 && cell.colSpan > 1 && cell.children.length > 1 &&
          original.style.height.endsWith('px') && parseFloat(original.style.height) > 0 &&
          row.getBoundingClientRect().height >= parseFloat(original.style.height) &&
          [...cell.children].every(p => p.matches('p:empty[data-exact-line-height]')) &&
          tail.cells[0]?.firstElementChild?.matches('p:empty[data-exact-line-height]') && !!tail.textContent?.trim();
        const progress = reservedSpace || blankHead || [...row.cells].some(c => c.textContent?.trim() || c.querySelector('img,table'));
        if (!moved || !progress || row.getBoundingClientRect().bottom > boundary + .5 ||
            centered.some(cell => !hwpCenteredLabelInkFits(cell))) {
          row.replaceChildren(...original.childNodes); row.style.cssText = original.style.cssText;
          return centered.length ? splitElement(row, boundary, depth, false) : null;
        }
        // Count the full space left on this sheet, including unused space
        // below the last complete line. The source minimum can contain
        // spacing lost at the break. Let both fragments grow with the text.
        const remaining = parts ? splitRowTailHeight(parts, available)
          : Math.max(0, height - row.getBoundingClientRect().height);
        if (frame && tail.cells[0].childElementCount === 1 && tail.cells[0].firstElementChild === frame.end) {
          tail.style.height = Math.max(frame.height, remaining) + 'px';
          tail.cells[0].style.borderTopColor = 'transparent';
        } else tail.style.height = remaining + 'px';
        return tail;
      }
    }
    if (element.matches('table')) {
      const table = element as HTMLTableElement;
      // An atomic nested form moves as a unit. An explicit cell-break
      // permission must still work when preceding edits leave less space.
      if (table.rows.length === 1 && rowSplitPolicy(table.rows[0].dataset) !== 'allow' &&
        table.getBoundingClientRect().height <= context.bodyHeight() + .5) return null;
      if ([...table.rows].some(row => [...row.cells].some(cell => cell.rowSpan > 1))) return null;
    }
    const children = [...element.children] as HTMLElement[];
    const style = getComputedStyle(element);
    // The measured source edge runs down the centre of a collapsed cell stroke.
    const borderInset = (parseFloat(style.borderBottomWidth) || 0) / (measuredCollapsedEdge ? 2 : 1);
    const innerBoundary = boundary - (parseFloat(style.paddingBottom) || 0) - borderInset;
    const index = children.findIndex(child => !child.matches('colgroup') && (context.hasDeferredNote(child) || child.getBoundingClientRect().bottom + (parseFloat(getComputedStyle(child).marginBottom) || 0) > innerBoundary + .5));
    if (index < 0) return null;
    const child = children[index], tail = element.cloneNode(false) as HTMLElement;
    if (element instanceof HTMLTableCellElement && !context.hasDeferredNote(child)) {
      const excess = unpaintedHwpCellExcess(element, child, innerBoundary);
      if (excess !== undefined) {
        child.style.marginBottom = `-${excess}px`;
        children.slice(index + 1).forEach(next => tail.append(next));
        return tail;
      }
    }
    const childTail = splitElement(child, innerBoundary - (parseFloat(getComputedStyle(child).marginBottom) || 0), depth + 1);
    if (childTail) tail.append(childTail);
    else if (index === 0 || children.slice(0, index).every(c => c.matches('colgroup'))) return null;
    else tail.append(child);
    children.slice(index + 1).forEach(c => tail.append(c));
    if (element.matches('table')) element.querySelectorAll(':scope > colgroup').forEach(c => tail.prepend(c.cloneNode(true)));
    if (element.matches('tr')) { element.style.removeProperty('height'); tail.style.removeProperty('height'); }
    return tail;
  }
  function nativeTopContinuation(cell: HTMLTableCellElement, next: HTMLTableCellElement, row: HTMLTableRowElement) {
    const table = row.closest('table');
    return rowSplitPolicy(row.dataset) === 'allow' && table?.dataset.hwpCenteredBorders === 'continuation' &&
      table.dataset.hwpCenteredBordersActive === 'true' && cell.rowSpan === 1 && cell.colSpan === 1 &&
      !!cell.textContent?.trim() && !!next.textContent?.trim();
  }
  function contentBottom(block: Element, includeMargin = false) {
    const range = document.createRange();
    range.selectNodeContents(block);
    const bottom = Math.max(block.getBoundingClientRect().bottom, range.getBoundingClientRect().bottom);
    return bottom + (includeMargin ? cssPixels(getComputedStyle(block).marginBottom) ?? 0 : 0);
  }

  /** A proven last spanned row can still be taller than a full page after
   * separating it from its merge. Share the detached-row fit with the live
   * view; on rejection, restore the unmodified render row. */
  function splitDetachedRow(group: HTMLTableRowElement[], boundary: number, fitsHere: () => boolean): HTMLTableRowElement[] | null {
    const row = group[0];
    if (row.dataset.printContinuedInsideRow !== 'true' || !isObservedContinuingRow(row) ||
      row.getBoundingClientRect().height <= context.bodyHeight() + .5) return null;
    const copy = row.cloneNode(true) as HTMLTableRowElement;
    row.replaceWith(copy);
    let accepted = false;
    try {
      const tail = splitElement(copy, boundary) as HTMLTableRowElement | null;
      if (!tail || !fitsHere() || copy.cells.length !== row.cells.length || tail.cells.length !== row.cells.length) return null;
      for (const [index, cell] of [...copy.cells].entries()) {
        const cellBottom = Math.min(boundary, cell.getBoundingClientRect().bottom);
        if (row.cells[index].textContent !== cell.textContent + tail.cells[index].textContent ||
          [...cell.children].some(child => contentBottom(child) > cellBottom + .5)) return null;
      }
      group[0] = copy;
      accepted = true;
      return [tail];
    } finally { if (!accepted) copy.replaceWith(row); }
  }

  /** Divide a permitted row and the merges above it on a rendering copy.
   * Both fragments include the cut row; the document still has one logical
   * row and each piece still belongs to its original cell. */
  function splitMergedRow(group: HTMLTableRowElement[], boundary: number, fitsHere: () => boolean, measuredCollapsedEdge = false): HTMLTableRowElement[] | null {
    if (group.length === 1) return splitDetachedRow(group, boundary, fitsHere);
    if (!canSplitInsideMergedRows(group)) return null;
    const table = group[0].closest('table')!;
    const inset = Math.max(0, table.getBoundingClientRect().bottom - group.at(-1)!.getBoundingClientRect().bottom);
    const limit = boundary - inset;
    const cut = group.findIndex(row => {
      const box = row.getBoundingClientRect();
      return box.top + .5 < limit && box.bottom > boundary + .5;
    });
    const row = group[cut];
    if (!row || !isObservedContinuingRow(row)) return null;
    const entries = mergedGrid(group);
    const crossing = entries.filter(entry => entry.row <= cut && entry.row + entry.cell.rowSpan > cut);
    // A short cell alongside a continuing merge stays in its authored row.
    // Reserve an inside-row cut for a cell whose own text needs both pages.
    if (!crossing.some(({ cell }) => cell.rowSpan > 1) ||
      !crossing.some(({ cell }) => cell.rowSpan === 1)) return null;
    const box = row.getBoundingClientRect();
    const minimum = fittedHwpRowReserve(row, limit - box.top) ?? cssPixels(row.style.height) ?? 0;
    const parent = row.parentNode!, anchor = group.at(-1)!.nextSibling;
    const attempt = (keepLabels: boolean) => {
      const copies = group.map(original => original.cloneNode(true) as HTMLTableRowElement);
      group.forEach((original, i) => original.replaceWith(copies[i]));
      const headRows = copies.slice(0, cut + 1), head = headRows.at(-1)!;
      const tail = head.cloneNode(false) as HTMLTableRowElement;
      tail.dataset.printContinuedInsideRow = 'true';
      const tailRows = [tail, ...copies.slice(cut + 1)];
      const halves: { cell: HTMLTableCellElement; next: HTMLTableCellElement; span: number; row: number }[] = [];
      const centered: HTMLTableCellElement[] = [];
      let accepted = false, continued = false;
      try {
        for (const { cell: original, row: owner } of crossing.sort((a, b) => a.col - b.col)) {
          const cell = copies[owner].cells[original.cellIndex];
          const span = cell.rowSpan;
          const next = cell.cloneNode(false) as HTMLTableCellElement;
          const before = cell.textContent, align = cell.style.verticalAlign;
          const css = getComputedStyle(cell);
          const padding = (parseFloat(css.paddingTop) || 0) + (parseFloat(css.paddingBottom) || 0);
          const naturalContent = [...cell.children].reduce((height, child) => {
            const style = getComputedStyle(child);
            return height + child.getBoundingClientRect().height +
              (parseFloat(style.marginTop) || 0) + (parseFloat(style.marginBottom) || 0);
          }, 0);
          const available = limit - cell.getBoundingClientRect().top;
          const labelParagraphs = cell.children.length;
          const leadingLabel = keepLabels && span === 1 && naturalContent + padding < available - .5 &&
            matchesHwpCenteredMergeHeadLabel(cell, explicitFirstLabelsOnly);
          if (leadingLabel || naturalContent + padding > available + .5) cell.style.verticalAlign = 'top';
          const rest = splitElement(cell, limit, 0, true, measuredCollapsedEdge);
          if (rest) next.append(...rest.childNodes);
          else if ([...cell.children].some(child => contentBottom(child, true) > limit - (parseFloat(css.paddingBottom) || 0) + .5))
            next.append(...cell.childNodes);
          if (keepLabels && explicitFirstLabelsOnly && centered.length === 1 && span === 1 && owner === cut)
            restoreHwpCompactPeerSplit(centered[0], original, cell, next);
          const topContinuation = align === 'middle' && nativeTopContinuation(cell, next, head);
          cell.style.verticalAlign = topContinuation ? 'top' : align;
          if (topContinuation) next.style.verticalAlign = 'top';
          if (before !== cell.textContent + next.textContent) return null;
          if (leadingLabel) {
            if (cell.children.length !== labelParagraphs || next.hasChildNodes()) return null;
            centered.push(cell);
          }
          continued ||= span === 1 && !!cell.textContent?.trim() && !!next.textContent?.trim();
          halves.push({ cell, next, span, row: owner });
        }
        if (!continued) return null;
        for (const { cell, next, span, row: owner } of halves) {
          cell.rowSpan = cut - owner + 1;
          next.rowSpan = owner + span - cut;
          next.dataset.printMergeContinuation = 'true';
          cell.style.removeProperty('height');
          next.style.removeProperty('height');
          tail.append(next);
        }
        copies.slice(cut + 1).forEach(row => row.remove());
        const available = limit - box.top;
        if (minimum) head.style.height = `${Math.min(minimum, available)}px`;
        if (!fitsHere()) return null;
        const measuredHead = head.getBoundingClientRect();
        if (measuredHead.bottom > limit + .5 || centered.some(cell => !hwpCenteredLabelInkFits(cell)) ||
          halves.some(({ cell }) => [...cell.children].some(child => contentBottom(child) > limit + .5))) return null;
        if (minimum) tail.style.height = `${Math.max(0, minimum - measuredHead.height)}px`;
        group.splice(0, group.length, ...headRows);
        accepted = true;
        return tailRows;
      } finally {
        if (!accepted) {
          copies.forEach(row => row.remove());
          for (const original of group) parent.insertBefore(original, anchor);
        }
      }
    };
    if (context.keepCenteredMergeLabels && crossing.some(({ cell }) => matchesHwpCenteredMergeHeadLabel(cell, explicitFirstLabelsOnly)))
      return attempt(true) ?? attempt(false);
    return attempt(false);
  }
  function splitMergedGroup(group: HTMLTableRowElement[], boundary: number, protectedFit?: () => boolean): HTMLTableRowElement[] | null {
    if (group.length < 2) return null;
    if (protectedFit) {
      if (group.at(-1)!.getBoundingClientRect().bottom <= boundary + .5) return null;
    } else if (group.some(r => rowSplitPolicy(r.dataset) === 'avoid' || r.dataset.wordRowRule === 'exact')) return null;
    const entries = mergedGrid(group);
    const firstBody = protectedFit ? group.findIndex(row => !headerRow(row)) : 0;
    if (firstBody < 0) return null;
    const borderFactor = protectedFit && getComputedStyle(group[0].closest('table')!).borderCollapse === 'collapse' ? .5 : 1;
    for (let cut = group.length - 1; cut > firstBody; cut--) {
      if (group[cut - 1].getBoundingClientRect().bottom > boundary + .5) continue;
      const crossings = entries.filter(e => e.row < cut && e.row + e.cell.rowSpan > cut);
      if (!crossings.length) continue;
      const tails = group.slice(cut);
      if (protectedFit) {
        // Keep all owner paragraphs intact. Their layout is measured
        // again in the shortened cell because its unsplit center cannot be
        // used to decide whether their ink fits in the retained fragment.
        const centered = new Map<HTMLTableCellElement, NonNullable<ReturnType<typeof measureCenteredCell>>>();
        for (const { cell } of crossings) {
          const bands = measureCenteredCell(cell);
          if (bands) centered.set(cell, bands);
        }
        if (crossings.some(({ cell, row }) => !centered.has(cell) && !mergeContentFitsOwnerRow(cell, group[row], borderFactor))) continue;
        const headRows = group.slice(0, cut);
        const rowHeights = centered.size ? headRows.map(row => row.getBoundingClientRect().height) : [];
        const parent = tails[0].parentNode!;
        const followingRow = tails.at(-1)!.nextSibling;
        const spans = crossings.sort((a, b) => a.col - b.col).map(({ cell, row, col }) => {
          const span = cell.rowSpan;
          const next = cell.cloneNode(false) as HTMLTableCellElement;
          next.dataset.printMergeContinuation = 'true';
          next.rowSpan = row + span - cut;
          cell.rowSpan = cut - row;
          const following = entries.find(entry => entry.row === cut && entry.col > col)?.cell;
          tails[0].insertBefore(next, following || null);
          return { cell, span, next, row };
        });
        tails.forEach(row => row.remove());
        const fitsTop = () => group[cut - 1].getBoundingClientRect().bottom <= boundary + .5 &&
          spans.every(({ cell, row }) => mergeContentFitsOwnerRow(cell, group[row], borderFactor)) && protectedFit();
        const fitsCentered = () => protectedFit() && group[cut - 1].getBoundingClientRect().bottom <= boundary + .5 &&
          headRows.every((row, index) => Math.abs(row.getBoundingClientRect().height - rowHeights[index]) <= .5) &&
          spans.every(({ cell, row }) => {
            const prior = centered.get(cell);
            return prior ? centeredCellFits(cell, prior, borderFactor) : mergeContentFitsOwnerRow(cell, group[row], borderFactor);
          });
        if (centered.size ? fitsCentered() : fitsTop()) {
          group.splice(cut);
          return tails;
        }
        for (const { cell, span, next } of spans) { cell.rowSpan = span; next.remove(); }
        for (const tail of tails) parent.insertBefore(tail, followingRow);
        continue;
      }
      if (crossings.some(e => e.cell.dataset.cellSplit !== 'allow')) continue;
      // The continuation starts at a source row boundary, not at the bottom
      // of the sheet. Filling the unused area below that row stretches the
      // retained rows and makes editor and print disagree about the grid.
      const rowBoundary = group[cut - 1].getBoundingClientRect().bottom;
      for (const { cell, row, col } of crossings) {
        const next = cell.cloneNode(false) as HTMLTableCellElement;
        next.dataset.printMergeContinuation = 'true';
        // Partition rich content using the available row height. Applying a
        // whole-cell middle/bottom offset before partitioning can leave most
        // of the first fragment empty and overflow the last one. Each printed
        // fragment then applies the original vertical alignment independently.
        const align = cell.style.verticalAlign;
        const cellStyle = getComputedStyle(cell), child = cell.firstElementChild as HTMLElement | null;
        const childStyle = child && getComputedStyle(child);
        const rich = cell.dataset.printMergeFlow === 'rich' || cell.children.length > 1 ||
          (child?.getBoundingClientRect().height ?? 0) + (parseFloat(childStyle?.marginTop || '') || 0) + (parseFloat(childStyle?.marginBottom || '') || 0) >
          rowBoundary - cell.getBoundingClientRect().top - (parseFloat(cellStyle.paddingTop) || 0) - (parseFloat(cellStyle.paddingBottom) || 0);
        if (rich) { cell.style.verticalAlign = 'top'; next.dataset.printMergeFlow = 'rich'; }
        const remainder = splitElement(cell, rowBoundary);
        if (remainder) next.append(...remainder.childNodes);
        else if ([...cell.children].some(c => c.getBoundingClientRect().bottom > rowBoundary + .5)) next.append(...cell.childNodes);
        cell.style.verticalAlign = align;
        next.rowSpan = row + cell.rowSpan - cut; cell.rowSpan = cut - row;
        cell.style.removeProperty('height'); next.style.removeProperty('height');
        const following = entries.find(e => e.row === cut && e.col > col)?.cell;
        tails[0].insertBefore(next, following || null);
      }
      tails.forEach(r => r.remove()); group.splice(cut);
      return tails;
    }
    return null;
  }
  return { splitElement, splitMergedGroup, splitMergedRow };
}
