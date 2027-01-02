import { parseFlowLine, terminalGuide } from '../hwp-flow-line';
import { parseFlowGrid } from '../hwp-flow-grid';
import { markCondensedLines } from './condensed-lines';
import { parseHwpBodyLine } from '../hwp-body-line';
import { hwpWrapFingerprint, parseHwpSourceWrap } from '../hwp-text-advances';
import { parseHwpTableContinuation } from '../hwp-table-continuation';
import { parseTabStops } from '../document-tabs';
import { imageFloating } from '../image-floating';
import { alignIllustratedSheet, illustratedSheets, inlineLegend } from './illustrated-tables';
import { useWindowsHwpMetrics } from './layout-platform';
import { fitWindowsLeading } from './windows-flow';
import { fitMeasuredEnd, fitMeasuredGrid, measuredFit, type PendingFits, type HwpFlowBox } from './measured-flow';

/** A placeable WMF may back a drawing and a run of blank writing lines.
 * The clipboard marks it inline even when the lines reserve its full height. */
export function restoreCellBackdrop(image: HTMLImageElement) {
  const anchor = image.closest('p');
  if (!anchor?.parentElement?.matches('td,th') || image.dataset.imageFloating ||
      anchor.textContent?.trim() || anchor.querySelectorAll('img').length !== 1) return;
  const height = Number(image.getAttribute('height'));
  let reserved = 0, drawing = false, lines = 0;
  for (let p: Element | null = anchor; p?.matches('p') && !p.textContent?.trim(); p = p.nextElementSibling) {
    const pitch = (p as HTMLElement).style.lineHeight;
    if (!pitch.endsWith('px') || ++lines > 100) return;
    if (p !== anchor && p.querySelector('img[data-hwp-object]')) drawing = true;
    reserved += parseFloat(pitch);
  }
  if (!drawing || lines < 4 || !(reserved >= height && reserved <= height * 1.2)) return;
  image.dataset.imageFloating = JSON.stringify({
    horizontalPosition: { relative: 'column', offset: 0 }, verticalPosition: { relative: 'paragraph', offset: 0 },
    wrap: { type: 0 }, behindDocument: true, allowOverlap: true, layoutInCell: true,
    margins: { left: 0, right: 0, top: 0, bottom: 0 },
  });
}

// When large inline illustrations wrap onto successive lines the default
// alphabetic baseline adds a descent below each bitmap, even with no text.
export function alignStackedIllustrations(image: HTMLImageElement) {
  const p = image.closest('p');
  if (!p || p.textContent?.trim() || p.closest('td,th') || p.dataset.wordTextAlignment) return;
  const images = [...p.querySelectorAll('img')];
  if (images.length >= 2 && images.every(img => !img.dataset.imageFloating &&
      Number(img.getAttribute('height')) > 100 && Number(img.getAttribute('width')) > 300))
    p.dataset.wordTextAlignment = 'top';
}

// A full-width scan in a one-cell worksheet is often encoded as a page
// float. If Word moves the table, its exclusion area then displaces the
// preceding caption. Keep scans with their own text in reading order.
function containScans(table: HTMLTableElement, height: number, width: number) {
  if (height < 400 || table.rows.length !== 1 || table.rows[0].cells.length !== 1 ||
      table.querySelector('table') || !table.dataset.tableAnchor) return;
  const images = [...table.querySelectorAll('img')];
  if (!images.length || !images.every(img => {
    const p = img.closest('p');
    if (!p || p.textContent?.trim() || p.querySelectorAll('img').length !== 1 ||
        Number(img.getAttribute('width')) < width * .9 || !img.dataset.imageFloating) return false;
    const g = imageFloating(img.dataset.imageFloating);
    return g?.wrap?.type === 3 && g.verticalPosition?.relative === 'page' &&
      g.horizontalPosition?.relative === 'page' && !g.behindDocument && !g.layoutInCell;
  })) return;
  const total = images.reduce((sum, img) => sum + Number(img.getAttribute('height')), 0);
  if (!(total > height * .7 && total < height)) return;
  for (const img of images) {
    delete img.dataset.imageFloating;
    const p = img.closest('p')!;
    p.dataset.wordTextAlignment = 'top';
    p.style.textAlign = 'center';
    img.setAttribute('width', String(Number(img.getAttribute('width')) * .96));
    img.setAttribute('height', String(Number(img.getAttribute('height')) * .96));
  }
  const row = table.rows[0];
  row.style.height = Math.min(parseFloat(row.style.height), height * .96) + 'px';
  row.cells[0].style.height = row.style.height;
}

// A drawing-only line uses the full picture height in HWP. Do not let
// the font descent or a trailing fill space create another line.
function alignArtwork(p: HTMLElement, width: number) {
  const img = p.querySelector('img:not([data-image-floating])');
  if (!img || p.querySelectorAll('img').length !== 1 || p.textContent?.trim() ||
      Number(img.getAttribute('width')) < width * .85) return;
  p.dataset.wordTextAlignment = 'top';
  if (p.textContent?.includes(' ')) {
    const w = Number(img.getAttribute('width')), h = Number(img.getAttribute('height'));
    const available = width - 12;
    if (w > available && w < width * 1.04 && available > 0) {
      img.setAttribute('width', String(available));
      img.setAttribute('height', String(h * available / w));
    }
  }
}

// A page-sized continuation can consist of just one scan whose anchor is
// on the preceding sheet. A page-relative Word picture cannot express that.
// Split only an unambiguous full-width final cell, retaining the grid and
// the nested tables on both sides as editable Word content.
function separateScanSheet(table: HTMLTableElement, cuts: Map<HTMLElement, number>) {
  const [page, width, height, y, titlePage, titleWidth, titleHeight, count, nextWidth, nextHeight, gap] =
    table.dataset.hwpScanSheet!.split(' ').map(Number);
  delete table.dataset.hwpScanSheet;
  const row = table.rows[table.rows.length - 1];
  if (!row || row.cells.length !== 1 || !Number.isInteger(page) || page < 1) return;
  const cell = row.cells[0];
  if (cell.colSpan < 2 || cell.rowSpan !== 1 || parseFloat(row.style.height) < height * 2) return;
  const matches = [...cell.querySelectorAll<HTMLImageElement>(':scope > p img[data-image-floating]')].filter(img => {
    const g = imageFloating(img.dataset.imageFloating);
    return g?.verticalPosition.relative === 'page' && g.wrap?.type === 3 &&
      Math.abs((g.verticalPosition.offset ?? 0) / 9525 - y) < 1 &&
      Math.abs(Number(img.getAttribute('width')) - width) < 1 && Math.abs(Number(img.getAttribute('height')) - height) < 1;
  });
  if (matches.length !== 1) return;
  const image = matches[0], p = image.closest('p')!;
  const caption = p.nextElementSibling;
  const next = caption?.nextElementSibling;
  if (!p.previousElementSibling || p.textContent?.trim() || p.querySelectorAll('img').length !== 1 ||
      !(caption instanceof HTMLTableElement) || caption.rows.length !== 1 || caption.rows[0].cells.length !== 1 ||
      !next?.matches('table')) return;
  const part = () => {
    const fragment = table.cloneNode(false) as HTMLTableElement;
    fragment.removeAttribute('data-table-anchor');
    const tr = row.cloneNode(false) as HTMLTableRowElement;
    const td = cell.cloneNode(false) as HTMLTableCellElement;
    tr.style.removeProperty('height');
    td.style.removeProperty('height');
    fragment.createTBody().append(tr);
    tr.append(td);
    return { fragment, td };
  };
  const sheet = part(), after = part();
  delete image.dataset.imageFloating;
  p.dataset.wordTextAlignment = 'top';
  sheet.td.append(p);
  while (caption.nextSibling) after.td.append(caption.nextSibling);
  const cut = table.ownerDocument.createElement('div');
  cut.dataset.pageBreak = 'true';
  const end = cut.cloneNode(false) as HTMLElement;
  table.after(cut, sheet.fragment, end, after.fragment);
  cuts.set(cut, page + 1);
  cuts.set(end, page + 2);
  if (!(titlePage > 0 && titlePage < page)) return;
  const labels = [...cell.querySelectorAll<HTMLTableElement>(':scope > table')].filter(t =>
    t !== caption && t.rows.length === 1 && t.rows[0].cells.length === 1 && t.textContent?.trim() &&
    Math.abs(parseFloat(t.style.width) - titleWidth) < 1 && Math.abs(parseFloat(t.rows[0].style.height) - titleHeight) < 1);
  if (labels.length !== 1 || !labels[0].previousElementSibling) return;
  const section = part(), start = cut.cloneNode(false) as HTMLElement;
  while (labels[0].nextSibling) section.td.append(labels[0].nextSibling);
  section.td.prepend(labels[0]);
  row.style.removeProperty('height');
  cell.style.removeProperty('height');
  table.after(start, section.fragment);
  cuts.set(start, titlePage + 1);
  // A later page float can otherwise push even the first line of the
  // preceding title down. Verify the next sheet's first grid before splitting.
  const grid = section.td.querySelectorAll<HTMLTableElement>(':scope > table')[count];
  const label = labels[0], space = label.nextElementSibling;
  if (!grid?.rows.length || !(gap > 60 && gap < 500) || !space?.matches('p:empty') ||
      !(Math.abs(parseFloat(grid.style.width) - nextWidth) < 1) || grid.rows.length !== 1 ||
      !(Math.abs(parseFloat(grid.rows[0].style.height) - nextHeight) < 1)) return;
  const continuation = part(), boundary = cut.cloneNode(false) as HTMLElement;
  while (grid.nextSibling) continuation.td.append(grid.nextSibling);
  continuation.td.prepend(grid);
  section.fragment.after(boundary, continuation.fragment);
  cuts.set(boundary, titlePage + 2);
  label.style.marginLeft = label.style.marginRight = 'auto';
  for (const span of label.querySelectorAll('span')) if (!span.style.letterSpacing) span.style.letterSpacing = '-0.03em';
  (space as HTMLElement).style.lineHeight = (gap - 6) + 'px';
}

// A right tab in a contents list can be stored at the paper's full
// text width even though the renderer stopped at the paragraph's inset.
// Use the painted edge only when the single number and its leader agree.
function fitContentsTab(p: HTMLElement, box: HwpFlowBox) {
  if (box.lines !== 1 || !p.dataset.tabStops || p.querySelector('img,br,table,sup,sub,a') ||
      !/^[^\t\n]+\t *\d{1,5} *$/.test(p.textContent ?? '') || parseFloat(p.style.textIndent)) return;
  const left = parseFloat(p.style.marginLeft) || 0, right = parseFloat(p.style.marginRight);
  const stops = parseTabStops(p.dataset.tabStops);
  if (stops[0]?.type !== 'right' || !stops[0].leader || !(right > 2 && right < box.body * .25)) return;
  const target = Math.floor((box.body - right - .5) * 15) / 15;
  if (Math.abs(stops[0].position - box.body) <= 1 && Math.abs(left + box.width + right - box.body) <= 1) {
    stops[0].position = target;
    p.dataset.tabStops = JSON.stringify(stops);
  } else if (Math.abs(stops[0].position - target) > .2 || left + box.width > target + 1) return;
  // A second import already has the inset stop. Its trailing digits can
  // paint short of the edge, but the last line still ends at the footer.
  const remaining = box.bottom - box.y;
  // The last page number can be inside the type area even if the full
  // blank interval before the next entry would extend below the footer.
  if (p.style.lineHeight.endsWith('px') && remaining > box.height + 2 &&
      remaining < parseFloat(p.style.lineHeight) && !p.style.getPropertyValue('--hwp-body-line'))
    p.style.lineHeight = (remaining - 1) + 'px';
}

// A first-page notice is an absolutely positioned drawing. The Word
// text flow gives it zero height. Recover the gap above the heading from
// the source line boxes and below it from the start of the first grid.
function alignFormCover(blocks: HTMLElement[], boxes: (HwpFlowBox | undefined)[]) {
  const i = blocks.findIndex(el => el.tagName === 'TABLE');
  const box = boxes[i], table = blocks[i] as HTMLTableElement;
  const metrics = table?.dataset.hwpCover;
  for (const block of blocks) delete block.dataset.hwpCover;
  if (!metrics || !box || box.page !== 0 || i < 4 || i > 10 || box.width < box.body * .9 ||
      table.dataset.tableAnchor || table.dataset.hwpInlineTableTop || table.style.marginLeft) return;
  const [inset, label, outer, height] = metrics.split(' ').map(Number);
  if (![inset, label, outer, height].every(Number.isFinite) || !(inset >= 0 && inset + box.width <= box.body + 1)) return;
  const prior = blocks.slice(0, i);
  if (prior.some(p => !p.matches('p,div[data-section-page]') || p.querySelector('br,img:not([data-image-floating]),a,table'))) return;
  const banner = [...prior[0].querySelectorAll<HTMLImageElement>('img[data-image-floating]')]
    .find(img => Number(img.getAttribute('width')) > box.body * .9);
  const pos = imageFloating(banner?.dataset.imageFloating);
  if (!banner || pos?.verticalPosition.relative !== 'page' || typeof pos.verticalPosition.offset !== 'number') return;
  const top = pos.verticalPosition.offset / 9525;
  const end = top + Number(banner.getAttribute('height'));
  if (Math.abs(top - box.top) > 3 || end >= box.y || end < top + 20) return;
  const first = prior.findIndex(p => p.textContent?.trim());
  const blanks = prior.slice(0, first).filter(p => p.matches('p:empty:not([id])') && p.style.lineHeight.endsWith('px'));
  if (blanks.length !== 2 || first < 3) return;
  const centered = (p: HTMLElement) => p.matches('p') && p.style.textAlign === 'center' &&
    p.style.lineHeight.endsWith('px') && !!p.textContent?.trim();
  const titles = prior.slice(first).filter(p => p.textContent?.trim());
  if (!titles.every(centered)) return;
  const following = blocks[i + 1], last = boxes[i + 1];
  const pitch = (p: HTMLElement) => parseFloat(p.style.lineHeight);
  const leading = blanks.reduce((n, p) => n + pitch(p), 0);
  let y: number;
  if (titles.length === 1) {
    const blank = boxes[first - 1], tail = blocks[first + 1], after = boxes[first + 1];
    const margin = parseFloat(tail?.style.marginTop) || 0;
    if (blank?.page !== 0 || blank.lines || blocks[first - 1] !== blanks[1] ||
        !tail?.matches('p:empty:not([id])') || !tail.style.lineHeight.endsWith('px') || after?.page !== 0 || after.lines ||
        Math.abs(after.y + pitch(tail) + margin - box.y) > 3 ||
        prior.slice(first + 2).some(el => !el.hasAttribute('data-section-page'))) return;
    y = blank.y + pitch(blanks[1]);
    let start = box.y;
    for (const img of titles[0].querySelectorAll<HTMLImageElement>('img[data-image-floating]')) {
      const g = imageFloating(img.dataset.imageFloating);
      if (g?.wrap?.type !== 1 || g.verticalPosition.relative !== 'page' || typeof g.verticalPosition.offset !== 'number') continue;
      const bottom = g.verticalPosition.offset / 9525 + Number(img.getAttribute('height'));
      if (bottom > start && bottom < start + 8) start = bottom + 1;
    }
    const room = start - y - pitch(titles[0]) - margin;
    if (room < pitch(tail) || room > pitch(titles[0]) || Math.abs(y - end) > 5 || y < box.top + leading) return;
    tail.style.lineHeight = room + 'px';
  } else {
    const caption = prior[i - 1].querySelector<HTMLImageElement>('img[data-image-floating]');
    const priorLine = boxes[i - 2];
    if (label <= 0 || !caption || prior[i - 1].textContent?.trim() || !last || last.page !== 0 ||
        last.lines !== 1 || !centered(following) || following.querySelector('img,br') ||
        priorLine?.page !== 0 || priorLine.lines !== 1 || titles.at(-1) !== prior[i - 2] ||
        Math.abs(priorLine.y + pitch(prior[i - 2]) - last.y) > .3 ||
        last.y + last.height > box.y || box.y > last.y + pitch(following) + 3) return;
    y = last.y - titles.reduce((n, p) => n + pitch(p), 0);
    if (Math.abs(y - (boxes[first]?.y ?? 0)) > .3 || y < end || y - end > 20 || y < box.top + leading) return;
    let limit = 0;
    const line = Array.from(table.rows).slice(0, 6).find(row => (limit += parseFloat(row.style.height)) > label);
    if (!line || line.cells.length !== 1 || line.cells[0].colSpan <= 1 || !/^\s{3,}\S/u.test(line.textContent ?? '')) return;
    const anchor = imageFloating(caption.dataset.imageFloating);
    if (!anchor || anchor.wrap?.type !== 1) return;
    const labelText = line.cells[0].lastElementChild as HTMLElement | null;
    const width = Number(caption.getAttribute('width'));
    const padding = (Number(caption.getAttribute('height')) - height) / 2;
    if (!labelText?.matches('p') || !/^[\r\n]* {3,}\S/.test(labelText.textContent ?? '') ||
        !(width > 0 && width < box.width / 2 && height > 0 && padding >= 0 && padding <= 8)) return;
    labelText.dataset.hwpFitLine = box.width + ' 1 label ' + width;
    caption.dataset.imageFloating = JSON.stringify({ ...anchor, wrap: { type: 0 },
      verticalPosition: { relative: 'page', offset: Math.round((box.y + label - padding) * 9525) } });
    // The floating origin is measured before its outer top margin.
    // Only restore that margin if it fits the original title pitch.
    const gap = Math.max(0, Math.min(outer, pitch(following) - (box.y - last.y)));
    following.style.lineHeight = (box.y - last.y + gap) + 'px';
    table.before(following);
    [blocks[i], blocks[i + 1]] = [following, table];
    [boxes[i], boxes[i + 1]] = [last, box];
  }
  blanks[0].style.lineHeight = (y - box.top - pitch(blanks[1])) + 'px';
  if (inset > .2) table.style.marginLeft = inset + 'px';
}

// These measurements are local to the native reader. Consume them once, before
// HTML import. The resulting paragraphs and tables remain regular Word blocks.
function continuousSection(raw: string) {
  try { return JSON.parse(raw)?.breakType === 'continuous'; } catch { return false; }
}

// Before/after spacing in the native query is rounded to tenths at
// twice the displayed scale. A run of ordinary justified paragraphs can
// cross a page edge when those gaps are later written in DOCX twips.
// Align these inputs once, before pagination. Do not quantize measured
// line advances, column/cell content, fields or controls.
function wordBodySpacing(p: HTMLElement) {
  const style = p.style;
  if (p.tagName !== 'P' || style.textAlign !== 'justify' || !style.lineHeight.endsWith('px') ||
      !(parseFloat(style.marginTop) > 0 || parseFloat(style.marginBottom) > 0) ||
      !p.textContent?.trim() || p.querySelector('img,br,table,svg,[data-note-reference],[data-docx-tab],[data-document-field]')) return;
  for (const edge of ['marginTop', 'marginBottom'] as const) {
    const value = style[edge];
    if (value.endsWith('px') && parseFloat(value) > 0) style[edge] = Math.round(parseFloat(value) * 15) / 15 + 'px';
  }
  // Recover an integral twip only if it rounds back to the stored
  // hundredth of a pixel. Preserve any independently authored pitch.
  if (p.hasAttribute('data-hwp-body-line') || style.getPropertyValue('--hwp-body-line')) return;
  const height = parseFloat(style.lineHeight), exact = Math.round(height * 15) / 15;
  if (Math.round(exact * 100) / 100 === height) style.lineHeight = exact + 'px';
}

// Floating tables can grow when the text inside them wraps. The native
// editor sometimes leaves one line of the following text inside the
// painted border. Keep the text below the table, counting its original
// reservation only once. Require the complete series of blank lines and
// a final text origin below every stored row minimum.
function reservesFloatingRows(table: HTMLTableElement, box: HwpFlowBox, blocks: HTMLElement[],
  boxes: (HwpFlowBox | undefined)[], first: number, after: number) {
  const tail = boxes[after], p = blocks[after], end = box.y + box.height;
  if (!tail || tail.page !== box.page || tail.lines !== 1 || !(tail.y < end) ||
      p.tagName !== 'P' || !p.textContent?.trim() || p.querySelector('img,br,table') ||
      !p.style.lineHeight.endsWith('px') || end - tail.y > parseFloat(p.style.lineHeight) + (parseFloat(p.style.marginTop) || 0) ||
      table.rows.length < 2 || table.querySelector('table,img,[data-hwp-split-row-minimum]')) return false;
  let bottom = box.y;
  for (const row of table.rows) {
    const height = parseFloat(row.style.height);
    if (!row.style.height.endsWith('px') || !(height > 0)) return false;
    bottom += height;
  }
  if (bottom > tail.y + .2) return false;
  for (let k = first; k < after; k++) {
    const line = blocks[k], before = parseFloat(blocks[k + 1].style.marginTop) || 0;
    if (!line.style.lineHeight.endsWith('px') || boxes[k]!.width || before < 0 ||
        Math.abs(boxes[k + 1]!.y - boxes[k]!.y - parseFloat(line.style.lineHeight) - before) > .2) return false;
  }
  return true;
}

// Hancom stores the original width, pitch and position of a hanging
// paragraph separately from the selected font. If all of them still
// match, let the local renderer check the number of lines, regardless
// of platform. A matching font leaves the text untouched.
function measureBodyLines(el: HTMLElement, box: HwpFlowBox, next: HwpFlowBox | undefined,
  following: HTMLElement | undefined, windowsMetrics: boolean, tail: HwpFlowBox | undefined, pending?: PendingFits) {
  if (el.dataset.hwpFitLine || !(box.lines > 0 && box.lines <= 10 && box.width > 0 && box.width <= box.body * 1.05)) return;
  const wrap = parseHwpSourceWrap(el.dataset.hwpSourceWrap);
  const pitch = parseFloat(el.style.lineHeight);
  const lines = box.lines === 1 ? wrap?.authoredNativeLine : wrap?.authoredBodyLines;
  const authored = lines && wrap && lines.origin.page === box.page + 1 && wrap.ends.length === box.lines &&
    Math.abs(lines.origin.y - box.y) < .2 && Math.abs(lines.width - box.body) < .2 &&
    Math.abs(lines.pitch - pitch) < .2 &&
    Math.abs(lines.hanging + parseFloat(el.style.textIndent)) < .2 &&
    wrap.fingerprint === hwpWrapFingerprint(el.textContent ?? '');
  const hard = el.querySelectorAll('br').length;
  // The next ink origin includes that paragraph's own before-spacing.
  const gap = following?.style.marginTop.endsWith('px') ? parseFloat(following.style.marginTop) : 0;
  const delta = next?.page === box.page ? next.y - box.y - box.lines * pitch : NaN;
  const source = parseHwpBodyLine(el.style.getPropertyValue('--hwp-body-line').trim());
  // A new sheet may begin without a hard break. Confirm the last pitch
  // from the body edge and the next sheet's first ink. HWPX can omit
  // stored wrap offsets. In that case also require an exact preceding
  // blank, the mixed-run font metrics and a full line of painted ink.
  const previous = el.previousElementSibling;
  const terminal = box.lines > 1 && next?.page === box.page + 1 && next.lines > 0 && following?.tagName === 'P' &&
    Math.abs(next.y - next.top) < .2 && Math.abs(next.body - box.body) < .2 &&
    box.bottom - box.y >= box.lines * pitch - .2 && box.bottom - box.y < box.lines * pitch + box.height &&
    box.width <= box.body + .2 && box.width > box.body * .95 && (wrap ?
      wrap.ends.length === box.lines && Math.abs((wrap.bodyWidth ?? 0) - box.body) < .2 &&
      wrap.fingerprint === hwpWrapFingerprint(el.textContent ?? '') :
      !el.dataset.hwpSourceWrap && source?.align === 'mixed-top' && !source.cell && !hard &&
      Math.abs(source.font - box.height) < .1 && Math.abs(source.base - pitch) < .1 &&
      Math.abs(box.width - box.body) < .2 && tail?.page === box.page && !tail.lines && !tail.width &&
      previous instanceof HTMLParagraphElement && previous.matches(':empty') && previous.style.lineHeight.endsWith('px') &&
      Math.abs(box.y - tail.y - parseFloat(previous.style.lineHeight)) < .2);
  // An inline footnote is a control, so no plain-text wrap fingerprint
  // survives. Require its native mark and an independent confirmation
  // of the exact line count from the following paragraph's origin.
  if (!windowsMetrics && !authored && !terminal && !pending) {
    if (!source || source.cell || source.empty || Math.abs(source.base - pitch) > .1 ||
        Math.abs(source.font - box.height) > .1 || el.dataset.hwpSourceWrap || hard ||
        gap < 0 || gap >= box.height || !(Math.abs(delta - gap) < .2) ||
        !el.style.lineHeight.endsWith('px') || !(parseFloat(el.style.textIndent) < 0) ||
        !(Math.abs(parseFloat(el.style.marginLeft) + parseFloat(el.style.textIndent)) < .2) ||
        box.width < box.body * .8) return;
    const notes = el.querySelectorAll<HTMLElement>('[data-note-reference]');
    if (!notes.length || [...notes].some(note => note.dataset.noteKind !== 'footnote' ||
        !note.dataset.hwpFootnoteMark || note.textContent !== note.dataset.hwpFootnoteMark)) return;
  }
  const measured = box.lines >= 2 && hard < box.lines &&
    el.style.lineHeight.endsWith('px') && (authored || terminal || Math.abs(delta) < 1.5 ||
      gap > 0 && gap < box.height && Math.abs(delta - gap) < .3 ||
      following?.hasAttribute('data-page-break') &&
      Math.abs(box.bottom - box.y - box.lines * pitch) < 10);
  if ((box.lines >= 2 || box.lines === 1 && parseFloat(el.style.textIndent) < 0 &&
        box.width > box.body * .8) && (!el.dataset.hwpSourceWrap ||
        wrap && (box.lines === 1 && wrap.authoredNativeLine || measured && (wrap.authoredBodyLines ||
          wrap.ends.length === box.lines && Math.abs((wrap.bodyWidth ?? 0) - box.body) < 1))) &&
      (hard === box.lines - 1 || measured) &&
      !el.querySelector('img,svg,table,sup,sub,[data-hwp-source-tracking]') &&
      !/[\t\n]/.test(el.textContent ?? '')) {
    const width = box.body - (parseFloat(el.style.marginLeft) || 0) - (parseFloat(el.style.marginRight) || 0);
    if (width > box.body / 2) measuredFit(el, { body: [width, box.lines, 'body'].join(' ') }, pending);
  }
}

// The last glyph can overhang the HWP text area. When the next blank
// confirms the source pitch, request a real width check on this platform.
// The editor only adjusts a paragraph that actually adds a visual line.
function measureOverhangingBody(p: HTMLElement, box: HwpFlowBox, next: HwpFlowBox | undefined, following?: HTMLElement) {
  if (!next || next.lines || following?.tagName !== 'P' || following.textContent?.trim() ||
      following.querySelector('img,br,table') || p.dataset.hwpFitLine ||
      box.lines < 2 || box.lines > 10 || !(box.width > box.body && box.width <= box.body * 1.05) ||
      Math.abs(next.body - box.body) > .2 || !p.style.lineHeight.endsWith('px') ||
      p.style.textAlign !== 'justify' || parseFloat(p.style.textIndent) || parseFloat(p.style.marginLeft) ||
      parseFloat(p.style.marginRight) || p.querySelector('img,br,svg,table,sup,sub,[data-hwp-source-tracking]') ||
      /[\t\n]/.test(p.textContent ?? '')) return;
  const pitch = parseFloat(p.style.lineHeight), end = box.y + pitch * box.lines;
  if (p.dataset.hwpSourceWrap !== undefined) {
    const wrap = parseHwpSourceWrap(p.dataset.hwpSourceWrap);
    if (!wrap?.bodyWidth || wrap.ends.length !== box.lines || Math.abs(wrap.bodyWidth - box.body) > .2 ||
        hwpWrapFingerprint(p.textContent ?? '') !== wrap.fingerprint) return;
  } else {
    // HWPX may lack character offsets. Require independent agreement
    // between the native line metrics and the rendered text rectangle.
    const line = parseHwpBodyLine(p.style.getPropertyValue('--hwp-body-line').trim());
    if (!line || line.cell || line.empty || Math.abs(line.base - pitch) > .1 || Math.abs(line.font - box.height) > .1) return;
  }
  const before = parseFloat(following.style.marginTop) || 0;
  const samePage = next.page === box.page && before >= 0 && before < box.height && Math.abs(next.y - end - before) < 1.5;
  const newPage = next.page === box.page + 1 && Math.abs(next.y - next.top) < .2 &&
    end - pitch + box.height <= box.bottom + .2 && Math.abs(box.bottom - end) < pitch - box.height;
  if (samePage || newPage)
    p.dataset.hwpFitLine = [box.body, box.lines, 'body', 0, Math.min(box.width - box.body, box.height / 2)].join(' ');
}

// An inline table replaces its host paragraph. CSS collapses adjacent
// margins, but HWP may add the object's leading to paragraph spacing.
// Only restore a sum proved by the following line's stored position.
// A run of real empty paragraphs can belong at the top of the next
// sheet. If the prior page wraps a little shorter, losing only the first
// spacer also moves the following grid. Require consecutive measured
// advances all the way to the next text or inline table. The page guide
// remains optional if normal pagination has already reached that sheet.
function measuredTopSpacers(blocks: HTMLElement[], boxes: (HwpFlowBox | undefined)[], start: number) {
  const first = boxes[start], prior = boxes[start - 1];
  if (!first || !prior || prior.page + 1 !== first.page || Math.abs(first.y - first.top) > .15 ||
      Math.abs(prior.body - first.body) > .2 || !(prior.height > 0)) return false;
  // With blanks on both sides there is no ink to identify the cut. A
  // run with a measured advance on *each* sheet can still prove it if
  // the preceding spacer fits but another identical one would not.
  if (!prior.lines && !prior.width && blocks[start - 1].tagName === 'P') {
    const pitch = parseFloat(blocks[start - 1].style.lineHeight);
    const sameBlank = (i: number, page: number, y: number) => {
      const p = blocks[i], b = boxes[i];
      return b && b.page === page && !b.lines && !b.width && Math.abs(b.body - first.body) <= .2 &&
        Math.abs(b.height - first.height) <= .2 && Math.abs(b.y - y) <= .2 && p.matches('p:empty') &&
        p.style.lineHeight.endsWith('px') && Math.abs(parseFloat(p.style.lineHeight) - pitch) <= .1 &&
        !parseFloat(p.style.marginTop) && !parseFloat(p.style.marginBottom);
    };
    const end = prior.y + pitch + first.height - prior.bottom;
    if (!(pitch >= prior.height - .15 && prior.y + prior.height <= prior.bottom + .2) ||
        !blocks[start - 1].matches('p:empty') || !blocks[start - 1].style.lineHeight.endsWith('px') ||
        parseFloat(blocks[start - 1].style.marginTop) || parseFloat(blocks[start - 1].style.marginBottom)) return false;
    // At the rounding boundary, require a third independent baseline
    // on both sides. One empty pair is never enough to infer a page.
    const run = (end > .2 || end >= -.3 && sameBlank(start - 3, prior.page, prior.y - pitch * 2) &&
        sameBlank(start + 2, first.page, first.y + pitch * 2)) &&
        sameBlank(start - 2, prior.page, prior.y - pitch) && sameBlank(start - 1, prior.page, prior.y) &&
        sameBlank(start, first.page, first.y) && sameBlank(start + 1, first.page, first.y + pitch);
    // A measured inline table can also witness the cut. Before the
    // spacer, require it to end on the same sheet and the pitches to
    // match. After it, the loop below checks the actual origin and fit.
    const before = boxes[start - 2];
    const table = blocks[start + 1]?.tagName === 'TABLE' ||
        blocks[start - 2]?.tagName === 'TABLE' && !blocks[start - 2].dataset.tableAnchor &&
        before && before.page === prior.page && before.height > 0 &&
        before.y + before.height <= prior.y + .2 && prior.y - before.y - before.height <= pitch &&
        Math.abs(pitch - parseFloat(blocks[start].style.lineHeight)) < .2;
    if (!run && !(table && end > .2)) return false;
  }
  // If even the two ink boxes cannot fit, this is natural overflow.
  // A hard break here would leave an extra node after the preceding text
  // is shortened, preventing the blank lines from flowing back up.
  if (blocks[start - 1].tagName === 'P' && prior.lines === 1 && prior.bottom > prior.y &&
      prior.y + prior.height + first.height > prior.bottom + .2) return false;
  let y = first.top;
  for (let i = start; i < blocks.length; ++i) {
    const p = blocks[i], box = boxes[i];
    if (!box && i > start && p.dataset.sectionPage && continuousSection(p.dataset.sectionPage)) continue;
    if (!box || box.page !== first.page || Math.abs(box.body - first.body) > .2) return false;
    const gap = box.y - y;
    if (i > start && p.tagName === 'TABLE' && !p.dataset.tableAnchor && !p.querySelector('table') &&
        box.height > 0 && box.y + box.height <= box.bottom + .2)
      return gap >= -.2 && gap <= box.height && gap <= first.height;
    if (Math.abs(gap) > .2 || !(box.height > 0)) return false;
    if (i > start && box.lines > 0 && box.width > 0)
      return p.matches('p') && !!p.textContent?.trim() && !p.querySelector('br,svg,img,table');
    const pitch = parseFloat(p.style.lineHeight);
    if (!p.matches('p:empty') || box.width || box.lines || !p.style.lineHeight.endsWith('px') ||
        !(pitch >= box.height - .15) || parseFloat(p.style.marginTop) || parseFloat(p.style.marginBottom)) return false;
    y = box.y + pitch;
  }
  return false;
}

function inlineTableSpacing(blocks: HTMLElement[], boxes: (HwpFlowBox | undefined)[], i: number, first: boolean) {
  const table = blocks[i], box = boxes[i], next = boxes[i + 1];
  if (!box || !table.dataset.hwpInlineTableTop || table.dataset.hwpCenteredBorders || table.dataset.tableAnchor ||
      next?.page !== box.page || blocks[i + 1].tagName !== 'P') return;
  const top = Number(table.dataset.hwpInlineTableTop) / 75;
  const bottom = parseFloat(table.style.marginBottom);
  // An inline heading can start below the paper edge. Its host's outer
  // space no longer participates in block flow. Recover that advance only
  // when every intervening line reaches the measured start of a grid.
  if (!next.lines && first && top > 0 && top <= 12 && bottom > 0 && !blocks[i + 1].hasChildNodes() &&
      Math.abs(box.y - box.top - top) < .2 && Math.abs(next.y - box.y - box.height - bottom) < .2 &&
      box.width >= box.body * .95 && table.querySelectorAll('tr').length === 1) {
    for (let j = i + 1; j < blocks.length; j++) {
      const line = boxes[j], after = boxes[j + 1], p = blocks[j];
      if (line?.page !== box.page || after?.page !== box.page || p.tagName !== 'P' || line.lines > 1 ||
          !p.style.lineHeight.endsWith('px') || p.querySelector('br,img,table') ||
          Math.abs(after.y - line.y - parseFloat(p.style.lineHeight)) > .2) break;
      if (blocks[j + 1].tagName !== 'TABLE') continue;
      const grid = parseHwpTableContinuation(blocks[j + 1].dataset.hwpTableContinuation);
      if (grid && !grid.overhang && Math.abs(grid.tableTop - after.y + box.top) < .2 &&
          Math.abs(grid.bodyHeight - box.bottom + box.top) < .2 && Math.abs(grid.bodyWidth - box.body) < .2)
        table.style.marginBottom = (bottom + top) + 'px';
      break;
    }
    return;
  }
  if (!next.lines) return;
  const space = parseFloat(blocks[i + 1].style.marginTop);
  if (!(bottom > 0 && space > 0 && (space <= 8 || space <= next.height) &&
      Math.abs(next.y - box.y - box.height - bottom - space) < .2)) return;

  if (first && Math.abs(box.y - box.top) < .2 && top === 0 && table.querySelectorAll('tr').length === 1 &&
      box.width >= box.body * .95 && box.width <= box.body + .2) {
    table.style.marginBottom = (bottom + space) + 'px';
    return;
  }

  const before = boxes[i - 1], label = blocks[i - 1];
  if (before?.page !== box.page || before.lines !== 1 || label.tagName !== 'P' ||
      !label.style.lineHeight.endsWith('px') || !(top > 0 && top <= 12) || next.lines !== 1) return;
  const gap = box.y - before.y - parseFloat(label.style.lineHeight);
  const prior = parseFloat(label.style.marginTop) || 0;
  const collapsed = blocks[i - 2]?.tagName === 'TABLE' ? prior : 0;
  // Above the usual small gap, require independent evidence on both sides.
  const shared = Math.abs(space - prior) < .1 && Math.abs(gap - top - prior) < .2;
  if (!shared && space > 8) return;
  if ((shared || Math.abs(gap - top - collapsed) < .2) && !(parseFloat(label.style.marginBottom) > 0))
    label.style.marginBottom = gap + 'px';
  table.style.marginBottom = (bottom + space) + 'px';
}

// A multi-page grid's guide names its first sheet. Use its painted row
// cuts to locate the next page head, even when the heading would fit
// below the grid's final fragment in Word.
function startsAfterGrid(previous: HTMLElement | undefined, owner: HTMLElement,
                         tail: HwpFlowBox | undefined, box: HwpFlowBox) {
  if (!tail || box.page <= tail.page + 1 || !previous?.matches('table[data-hwp-flow-grid]') ||
      !owner.matches('p[data-hwp-flow-line]') || !owner.textContent?.trim() ||
      Math.abs(box.y - box.top) > .5 || Math.abs(box.body - tail.body) > .5) return false;
  const line = parseFlowLine(owner.dataset.hwpFlowLine);
  if (!line || line[6] || line[7][2][0]?.[1] !== 0 ||
      hwpWrapFingerprint(owner.textContent.replace(/[\u00a0\u2007]/g, ' ')) !== line[7][0]) return false;
  const grid = parseFlowGrid(previous.dataset.hwpFlowGrid);
  return !!grid && !grid[7] && grid[0] === line[0] && grid[1] === line[1] &&
    grid[6].reduce((end, c) => Math.max(end, c[3]), 0) === box.page - tail.page - 1;
}

export function applyHwpFlow(root: DocumentFragment, windowsMetrics = useWindowsHwpMetrics(), pending?: PendingFits) {
  for (const p of root.querySelectorAll<HTMLElement>('p[data-hwp-space-break]')) {
    const [start, available] = p.dataset.hwpSpaceBreak!.split(' ').map(Number);
    delete p.dataset.hwpSpaceBreak;
    const span = p.firstElementChild;
    if (p.children.length !== 1 || !span?.matches('span') || span.childNodes.length !== 1 ||
        span.firstChild?.nodeType !== Node.TEXT_NODE || p.textContent?.trim() !== span.textContent?.trim()) continue;
    const run = span.firstChild as Text;
    const chars = Array.from(run.data);
    if (!Number.isInteger(start) || start < 3 || chars.slice(start - 3, start + 6).join('') !== ' '.repeat(9)) continue;
    run.splitText(chars.slice(0, start).join('').length).before(root.ownerDocument.createElement('br'));
    delete p.dataset.hwpSourceWrap;
    p.dataset.hwpFitLine = available + ' 2 spaces';
  }
  const walkthroughs: ((cuts: Map<HTMLElement, number>) => void)[] = [];
  const blocks = [...root.children] as HTMLElement[];
  // Only the reader can identify an intact single-sheet grid. Keep its
  // border allowance out of ordinary non-Windows imports and saved DOCX.
  for (const grid of root.querySelectorAll<HTMLElement>('table[data-hwp-grid-inset]')) {
    delete grid.dataset.hwpGridInset;
    if (pending && grid.parentNode === root) measuredFit(grid, { reserveBorders: true }, pending);
  }
  for (const block of blocks) wordBodySpacing(block);
  const boxes: (HwpFlowBox | undefined)[] = blocks.map(el => {
    const values = el.dataset.hwpGuide?.split(' ').map(Number);
    if (!values || values.length !== 7 || !values.every(Number.isFinite)) return;
    const [page, y, height, width, lines, top, body] = values;
    const bottom = Number(el.dataset.hwpBodyBottom);
    delete el.dataset.hwpBodyBottom;
    // The -1 guide measures the picture itself. An image anchored above
    // its owner must not pull the preceding paragraph up by the same
    // distance again when the native anchor is restored.
    if (lines === -1 && el.tagName === 'P') {
      const img = el.querySelector<HTMLElement>('img[data-image-floating]');
      const v = img && imageFloating(img.dataset.imageFloating)?.verticalPosition;
      if (v?.relative === 'paragraph' && v.offset !== undefined && v.offset < 0 && !v.align)
        return { page, y: y - v.offset / 9525, height, width, lines, top, body, bottom };
    }
    return { page, y, height, width, lines, top, body, bottom };
  });
  for (const el of root.querySelectorAll<HTMLElement>('[data-hwp-guide]')) delete el.dataset.hwpGuide;
  alignFormCover(blocks, boxes);
  markCondensedLines(blocks, boxes);
  if (!boxes.some(Boolean)) {
    for (const el of blocks) delete el.dataset.hwpSplitLine;
    return;
  }
  for (let i = 0; i < blocks.length; i++) {
    const el = blocks[i], box = boxes[i], next = boxes[i + 1];
    // The preview adds a transparent stroke allowance around a drawing.
    // A single full-width banner and its leading space occupied one source
    // line. Borrow only this allowance from the empty right indent.
    if (box?.lines === -1 && el.tagName === 'P' && el.dataset.wordTextAlignment === 'top' &&
        box.width > box.body * .94 && box.width <= box.body && /^ +$/.test(el.textContent ?? '') &&
        el.querySelectorAll('img,br,table,a').length === 1 && !parseFloat(el.style.textIndent) &&
        !parseFloat(el.style.marginLeft) && el.style.marginRight.endsWith('px')) {
      const image = el.querySelector('img[data-inline-image]:not([data-image-floating])');
      const right = parseFloat(el.style.marginRight);
      const allowance = Number(image?.getAttribute('width')) - box.width;
      if (allowance > 0 && allowance <= Math.min(right, 12) &&
          Math.abs(Number(image?.getAttribute('height')) - box.height - allowance) < .15 &&
          next?.page === box.page && next.y >= box.y + box.height + allowance - 1)
        el.style.marginRight = (right - allowance) + 'px';
    }
    // A page-width drawing between two empty lines already occupies its
    // exact height in the native flow. An absolute Word picture can push
    // the preceding blank to the far side of its own exclusion zone.
    const prior = boxes[i - 1];
    if (box?.lines === -1 && el.tagName === 'P' && !el.textContent?.trim() &&
        prior?.page === box.page && prior.lines === 0 && blocks[i - 1].tagName === 'P' &&
        !blocks[i - 1].textContent?.trim() && !blocks[i - 1].querySelector('img,br,table,a,[id]') &&
        next?.page === box.page && next.lines === 0 && blocks[i + 1].matches('p:empty') &&
        box.width > box.body * .95 && box.width <= box.body && box.height > 60 &&
        Math.abs(prior.y + parseFloat(blocks[i - 1].style.lineHeight) - box.y) < .2 &&
        Math.abs(box.y + box.height - next.y) < .2 && el.querySelectorAll('img').length === 1) {
      const img = el.querySelector<HTMLImageElement>('img[data-image-floating]');
      const g = imageFloating(img?.dataset.imageFloating);
      if (img && g?.wrap?.type === 3 && !g.behindDocument && !g.layoutInCell &&
          g.verticalPosition.relative === 'page' && g.horizontalPosition.relative === 'page' &&
          Math.abs((g.verticalPosition.offset ?? 0) / 9525 - box.y) < .2 &&
          Math.abs(Number(img.getAttribute('height')) - box.height) < .2 &&
          Math.abs(Number(img.getAttribute('width')) - box.width) < .2) {
        delete img.dataset.imageFloating;
        el.dataset.wordTextAlignment = 'top';
        el.style.textAlign = 'left';
      }
    }
    // A blank at the very bottom of a sheet may have no trailing
    // leading. Confirm the preceding pitch and the next page's first
    // text line before using the height the file actually painted.
    if (box?.lines === 0 && box.width === 0 && box.height > 0 && el.matches('p:empty:not([id])') &&
        el.style.lineHeight.endsWith('px') && !parseFloat(el.style.marginTop) && !parseFloat(el.style.marginBottom) &&
        !el.style.getPropertyValue('--hwp-body-line') && el.style.fontSize.endsWith('pt') &&
        Math.abs(parseFloat(el.style.fontSize) * 4 / 3 - box.height) < .15 &&
        box.y + box.height <= box.bottom && box.bottom - box.y - box.height < 1) {
      const before = boxes[i - 1], priorLine = blocks[i - 1];
      const start = blocks[i + 1]?.matches('[data-page-break]') ? boxes[i + 2] : next;
      const pitch = parseFloat(el.style.lineHeight);
      if (before?.page === box.page && before.lines <= 1 && priorLine.tagName === 'P' &&
          priorLine.style.lineHeight.endsWith('px') && Math.abs(before.y + parseFloat(priorLine.style.lineHeight) - box.y) < .2 &&
          start?.page === box.page + 1 && start.lines > 0 && Math.abs(start.y - start.top) < .2 &&
          pitch > box.bottom - box.y && pitch < box.height * 2) el.style.lineHeight = box.height + 'px';
    }
    // A solitary return at a native page boundary accounts for an
    // empty line on either side. Word may collapse the trailing line
    // after a save, or move both lines together to the following page.
    if (box?.lines === 0 && el.matches('p:not([id])') && el.childNodes.length === 1 &&
        el.firstElementChild?.tagName === 'BR' && !el.firstElementChild.attributes.length &&
        el.style.lineHeight.endsWith('px') && next?.page === box.page + 1 && next.lines === 1 &&
        !parseFloat(el.style.marginTop) && !parseFloat(el.style.marginBottom) &&
        !el.style.getPropertyValue('--hwp-body-line')) {
      const pitch = parseFloat(el.style.lineHeight), available = box.bottom - box.y;
      if (box.height > 0 && available > box.height && Math.abs(available - pitch) < 3 &&
          Math.abs(next.y - next.top - pitch) < .2) {
        el.replaceChildren();
        el.after(el.cloneNode(false));
        el.style.lineHeight = Math.max(box.height, Math.min(pitch, available - 5)) + 'px';
      }
    }
    if (el.tagName === 'P' && (windowsMetrics || pending)) {
      if (windowsMetrics) fitWindowsLeading(blocks, boxes, i);
      fitMeasuredEnd(blocks, boxes, i, pending);
    } else delete el.dataset.hwpSplitLine;
    if (!box || el.tagName !== 'TABLE') continue;
    const table = el as HTMLTableElement;
    const legend = table.dataset.hwpLegend;
    delete table.dataset.hwpLegend;
    if (legend && next?.page === box.page && next.lines === 1 && Math.abs(next.y - box.y) <= 5 &&
        next.width + box.width < box.body * .85 && blocks[i + 1].tagName === 'P' &&
        inlineLegend(table, blocks[i + 1], legend)) {
      table.remove();
      blocks.splice(i, 1);
      boxes.splice(i--, 1);
      continue;
    }
    // A floating form table may be stored before its own caption, on top
    // of blank lines that reserve its space in the source paragraph flow.
    // Once the table is inline those exact empty lines become a second
    // copy of its height. Only consume the part covered by the table.
    const heading = blocks[i + 1];
    const tailPage = Number(heading?.dataset.hwpTailPage);
    if (heading) delete heading.dataset.hwpTailPage;
    if (table.dataset.hwpBlankTitle) {
      delete table.dataset.hwpBlankTitle;
      const first = table.rows[0], cell = first?.cells[0], blank = cell?.firstElementChild;
      // Keep the empty line on its source sheet. The visible title and
      // bottom border belong with the grid and must stay editable there.
      if (box.width >= box.body * .9 && box.bottom > box.y && box.bottom - box.y <= box.height + 32 &&
          first?.cells.length === 1 && cell.colSpan > 1 && cell.rowSpan === 1 && !cell.style.backgroundColor &&
          [cell.style.borderLeftStyle, cell.style.borderTopStyle, cell.style.borderRightStyle].every(s => s === 'none') &&
          blank instanceof HTMLParagraphElement && blank.matches('p:empty') && !blank.id &&
          blank.nextElementSibling?.textContent?.trim() && !cell.querySelector('img,table,br,[data-note-reference]')) {
        walkthroughs.push(cuts => {
          const cut = root.ownerDocument.createElement('div');
          cut.dataset.pageBreak = 'true';
          table.before(blank, cut);
          cuts.set(cut, box.page + 2);
        });
      }
    }
    const illustrated = table.dataset.hwpIllustrated;
    delete table.dataset.hwpIllustrated;
    if (!illustrated && !(tailPage > box.page)) alignIllustratedSheet(table);
    // A page-ending floating grid can precede the very heading that
    // belongs above it in the paint tree. Follow the measured positions
    // when consecutive sheets (or an explicit break) confirm the order.
    if (next?.page === box.page && next.lines === 1 && next.width > 0 && next.width < box.body * .85 &&
        heading.tagName === 'P' && heading.textContent?.trim() && heading.style.lineHeight.endsWith('px') &&
        !heading.querySelector('img:not([data-image-floating]),br,table,[data-note-reference]') &&
        !table.dataset.tableAnchor && table.dataset.hwpInlineTableTop === undefined &&
        table.rows.length > 2 && box.width >= box.body * .9 && box.height > 150 &&
        Math.abs(box.bottom - box.y - box.height) < 12 && box.y - next.y >= next.height &&
        Math.abs(box.y - next.y - parseFloat(heading.style.lineHeight)) <= 6 &&
        (!blocks[i + 2] || blocks[i + 2].hasAttribute('data-page-break') || boxes[i + 2]?.page === box.page + 1)) {
      if (heading.querySelector('img')) {
        const split = tailPage > box.page && illustrated && illustratedSheets(table, illustrated, box.page, tailPage);
        if (!split) continue;
        walkthroughs.push(split);
      }
      el.before(heading);
      [blocks[i], blocks[i + 1]] = [heading, el];
      [boxes[i], boxes[i + 1]] = [next, box];
      continue;
    }
    if (next?.page === box.page && heading.tagName === 'P' && heading.textContent?.trim() &&
        !heading.querySelector('img,br,table,[data-note-reference]') && next.lines >= 1 && next.lines <= 4 &&
        !table.dataset.tableAnchor && table.dataset.hwpInlineTableTop === undefined &&
        box.width >= box.body * .9 && box.y > next.y && heading.style.lineHeight.endsWith('px')) {
      const gap = box.y - next.y - parseFloat(heading.style.lineHeight) * next.lines;
      const end = box.y + box.height;
      let j = i + 2;
      while (boxes[j]?.page === box.page && boxes[j]!.y < end && boxes[j]!.lines === 0 &&
          blocks[j].tagName === 'P' && !blocks[j].hasChildNodes() && !blocks[j].id &&
          boxes[j]!.y > boxes[j - 1]!.y) j++;
      if (j >= i + 4 && gap >= -.2 && gap < 9 &&
          Math.abs(boxes[i + 2]!.y - box.y) < 7 && boxes[j]?.page === box.page &&
          (boxes[j]!.y >= end && boxes[j]!.y <= end + 18 ||
           reservesFloatingRows(table, box, blocks, boxes, i + 2, j))) {
        el.before(heading);
        for (let k = i + 2; k < j; k++) blocks[k].remove();
        [blocks[i], blocks[i + 1]] = [heading, el];
        [boxes[i], boxes[i + 1]] = [next, box];
        blocks.splice(i + 2, j - i - 2);
        boxes.splice(i + 2, j - i - 2);
        i++;
        continue;
      }
    }
    const title = blocks[i - 1];
    // A full-width floating notice and a title have independent baselines.
    // The image anchor has zero advance in Word. A native blank line and
    // the first table together establish the intended title position.
    if (i >= 2 && i <= 5 && box.page === 0 && box.width >= box.body * .9 &&
        !table.dataset.tableAnchor && !table.dataset.hwpInlineTableTop &&
        title.tagName === 'P' && title.style.textAlign === 'center' && title.textContent?.trim() &&
        title.style.lineHeight.endsWith('px')) {
      const prior = blocks.slice(0, i - 1);
      const blanks = prior.filter(block => !block.hasChildNodes() && block.style.lineHeight.endsWith('px'));
      const pictures = prior.flatMap(block => [...block.querySelectorAll<HTMLImageElement>('img[data-image-floating]')]);
      const banner = pictures.find(picture => Number(picture.getAttribute('width')) > box.body * .9);
      const offset = banner && imageFloating(banner.dataset.imageFloating)?.verticalPosition;
      const pitch = parseFloat(title.style.lineHeight);
      const room = box.y - box.top - pitch;
      if (blanks.length === 1 && offset?.relative === 'page' && typeof offset.offset === 'number' && banner &&
          prior.every(block => block.tagName === 'P' && !block.textContent?.trim() && !block.querySelector('br,img:not([data-image-floating])')) &&
          room >= parseFloat(blanks[0].style.lineHeight) && room < 96 &&
          Math.abs(offset.offset / 9525 + Number(banner.getAttribute('height')) - (box.y - pitch)) < pitch * .3) {
        blanks[0].style.lineHeight = room + 'px';
        const caption = title.querySelector<HTMLImageElement>('img[data-image-floating]');
        const pos = caption && imageFloating(caption.dataset.imageFloating);
        const row = table.rows[1], cell = row?.cells[0];
        if (caption && pos?.wrap?.type === 1 && pos.verticalPosition.relative === 'page' &&
            typeof pos.verticalPosition.offset === 'number' &&
            Number(caption.getAttribute('width')) < box.body * .5 &&
            row?.cells.length === 1 && cell.colSpan > 1 && !cell.textContent?.trim() &&
            cell.children.length && [...cell.children].every(child => child.tagName === 'P' && !child.hasChildNodes() && !child.id) &&
            Number(caption.getAttribute('height')) <= parseFloat(row.style.height)) {
          const y = pos.verticalPosition.offset / 9525 - box.y - parseFloat(table.rows[0].style.height);
          if (y >= 0 && y < parseFloat(row.style.height)) {
            delete caption.dataset.imageFloating;
            const p = table.ownerDocument.createElement('p');
            p.style.cssText = 'margin:0;text-align:left;line-height:1px';
            p.append(caption);
            cell.replaceChildren(p);
          }
        }
      }
    }
    containScans(table, box.height, box.width);
    const bodyHeight = box.bottom - box.top;
    const previous = blocks[i - 1];
    if (windowsMetrics || pending) fitMeasuredGrid(table, box, blocks, boxes, i, pending);
    // A one-page grid can extend below the text rectangle in the source.
    // Use its following page as proof, even without Windows font metrics.
    // An explicit page break inserted during the Word round trip has
    // no painted box. Locate the same following paragraph across it.
    const followingForm = !next && blocks[i + 1]?.matches('[data-page-break]') ? boxes[i + 2] : next;
    // Keep normally sized grids on the original platform policy.
    if ((windowsMetrics || box.y + box.height > box.bottom) && bodyHeight > 0 && box.y >= box.top - 1 && box.y <= box.top + 12 &&
        box.height >= bodyHeight * .93 && box.y + box.height < box.bottom + bodyHeight * .04 &&
        box.width >= box.body * .9 && table.dataset.hwpNativeGrid && !table.dataset.tableAnchor &&
        !table.querySelector('img,table') && table.rows.length > 3 &&
        (!previous || previous.matches('[data-page-break],[data-section-page]')) &&
        followingForm?.page === box.page + 1 && followingForm.y <= followingForm.top + 12) {
      table.dataset.hwpFitTable = (bodyHeight - 10) + ' form';
    }
    // A nested form whose measured bottom extends into the margin can
    // be narrower than the body. The following empty host and the next
    // page's first grid confirm the physical cutoff independently of fonts.
    const after = boxes[i + 2];
    const endsSheet = box.y + box.height > box.bottom && next?.page === box.page && !next.lines && !next.width &&
      blocks[i + 1].matches('p:empty') && Math.abs(next.y - box.y - box.height) < .2 &&
      after?.page === box.page + 1 && Math.abs(after.y - after.top) < 3 && blocks[i + 2].tagName === 'TABLE';
    if (bodyHeight > 0 && box.height > bodyHeight * .8 && box.width > box.body *
        ((windowsMetrics || endsSheet) && table.querySelector('table') && box.y <= box.top + 2 ? .85 : .9) &&
        box.y + box.height <= box.bottom + 15 && !table.dataset.tableAnchor) {
      const banner = previous?.tagName === 'P' && !previous.textContent?.trim() &&
        previous.querySelector('img:not([data-image-floating])');
      const scans = table.querySelectorAll('img:not([data-image-floating])');
      const nested = table.querySelectorAll('table').length;
      if (banner && Number(banner.getAttribute('width')) > box.body * .85 && !nested && !scans.length) {
        alignArtwork(previous, box.body);
        const available = bodyHeight - Number(banner.getAttribute('height')) - 10;
        table.dataset.hwpFitTable = String(Math.min(box.height, available));
      } else if (scans.length >= 3 && !nested && !table.querySelector('img[data-image-floating]')) {
        for (const p of table.querySelectorAll('p')) alignArtwork(p, box.width - 16);
        table.dataset.hwpFitTable = String(box.height);
      } else if (box.y >= box.top - 1 && box.y < box.top + 12 && box.y + box.height >= box.bottom - 1 &&
          table.dataset.hwpInlineTableTop && !table.querySelector('img,[data-table-anchor]') &&
          (!previous || previous.matches('[data-page-break],[data-section-page]')) &&
          (!blocks[i + 1] || blocks[i + 1].matches('[data-page-break],[data-section-page]')) &&
          table.rows.length >= 3 && [...table.rows].every(row => row.dataset.hwpGridRow && row.cells.length === 1) &&
          [...table.rows].some(row => parseFloat(row.style.height) > bodyHeight * .85)) {
        // A tall body row between a heading and footer may have no inner
        // tables. Keep the whole grid on its authored sheet, reserving
        // space for the inline offset and border/line rounding in DOCX.
        table.dataset.hwpFitTable = (bodyHeight - 12) + ' grid';
        for (const p of table.querySelectorAll<HTMLElement>('p[data-hwp-nested-lines]')) {
          const [width, count] = p.dataset.hwpNestedLines!.split(' ').map(Number);
          // A nested grid can narrow when Word constrains it to the parent
          // cell and rounds column edges. Budget 1% and one border pixel.
          p.dataset.hwpFitLine = (width * .99 - 1) + ' ' + count;
        }
      } else if ((windowsMetrics || pending) && nested >= 3 && table.rows.length === 1 &&
          table.rows[0].cells.length === 1 && box.height > bodyHeight * .9 &&
          !table.dataset.hwpInlineTableTop && Math.abs(box.bottom - box.y - box.height) < 8 &&
          previous?.tagName === 'P' && !previous.textContent?.trim() && previous.querySelector('img')) {
        // A deferred fit measures the final white space inside the frame.
        // Its banner and inset constrain the space left for all nested rows.
        const artwork = banner && Number(banner.getAttribute('height'));
        const height = pending && artwork && artwork > 0
          ? Math.min(box.height, bodyHeight - artwork - 10)
          : box.height - Math.min(24, box.height * .032);
        measuredFit(table, { table: { height, kind: 'frame' } }, pending);
      } else if (nested >= 2 && box.y + box.height > box.bottom && box.y < box.top + 12) {
        table.dataset.hwpFitTable = String(bodyHeight - 5);
      }
    }
    // In a shared HWP paragraph the table control may precede its own
    // heading in storage. Trust a single, non-overlapping line above it.
    const label = blocks[i + 1];
    const prefix = previous?.tagName === 'P' && !boxes[i - 1] && /^ +$/.test(previous.textContent ?? '') &&
      !previous.querySelector('br,img,table') && !previous.id;
    if (next?.page === box.page && next.lines === 1 && label.tagName === 'P' && !el.dataset.tableAnchor &&
        (Math.abs(box.bottom - box.y - box.height) < 2 || prefix) &&
        next.y + next.height <= box.y && label.style.lineHeight.endsWith('px') &&
        Math.abs(next.y + parseFloat(label.style.lineHeight) - box.y) < 1.5 &&
        !label.querySelector('img,br,table') && label.textContent?.trim()) {
      if (prefix) {
        // The control interrupted the paragraph after its leading spaces.
        // Rejoin the runs, without adding an extra empty line above the title.
        label.prepend(...previous.childNodes);
        previous.remove();
      }
      el.before(label);
      [blocks[i], blocks[i + 1]] = [label, el];
      [boxes[i], boxes[i + 1]] = [next, box];
      i++;
    }
  }
  for (const p of root.querySelectorAll<HTMLElement>('[data-hwp-nested-lines]')) delete p.dataset.hwpNestedLines;
  const cuts = new Map<HTMLElement, number>();
  for (const table of root.querySelectorAll<HTMLTableElement>('table[data-hwp-scan-sheet]'))
    separateScanSheet(table, cuts);
  let last = -1, boundary = true;
  for (let i = 0; i < blocks.length; i++) {
    const el = blocks[i], box = boxes[i], next = boxes[i+1];
    // A continuous story change can coincide with a natural page end.
    // The empty line ending the old frame and the first text at the top
    // of the next prove a break *before* the change. As with other HWP
    // guides, omit it if the editor already reached the new sheet.
    const tail = boxes[i - 1];
    if (!boundary && el.dataset.sectionPage && !box && tail && next && tail.page === last &&
        next.page === last + 1 && !tail.lines && !tail.width && tail.height > 0 &&
        Math.abs(tail.bottom - tail.y - tail.height) <= tail.height / 2 &&
        Math.abs(next.top - tail.top) < .2 && Math.abs(next.body - tail.body) < .2 &&
        next.lines > 0 && next.width > 0 && Math.abs(next.y - next.top) <= 4 &&
        blocks[i - 1].matches('p:empty') && blocks[i + 1].matches('p') && blocks[i + 1].textContent?.trim() &&
        !blocks[i + 1].querySelector('br,img,table') && continuousSection(el.dataset.sectionPage)) {
      const cut = root.ownerDocument.createElement('div');
      cut.dataset.pageBreak = 'true';
      el.before(cut);
      cuts.set(cut, next.page + 1);
    }
    if (el.matches('[data-page-break],[data-section-page],[data-column-count]')) {
      boundary = true;
      last = -1;
    }
    if (!box) continue;
    // A table which fills the next sheet can have paragraph spacing above
    // it. Its measured height and bottom also prove that it starts there.
    const sheetTable = el.tagName === 'TABLE' && !el.dataset.tableAnchor &&
      box.bottom > box.top && box.height >= (box.bottom - box.top) * .8 &&
      box.height + box.y <= box.bottom + 1 && box.y <= box.top + 32;
    const head = box.y >= box.top - 1 && (box.y <= box.top + 12 || sheetTable);
    // A blank sheet at the end of a section can consist of one empty
    // paragraph. Require measured pages on both sides of the section
    // boundary so a normal leading spacer never creates a page.
    const blankSheet = el.tagName === 'P' && !el.textContent?.trim() && !el.querySelector('br,img,table') &&
      !box.lines && box.width === 0 && blocks[i + 1]?.hasAttribute('data-section-page') &&
      boxes[i + 2]?.page === box.page + 1;
    // A page can start with an empty line after the previous page's
    // final blank used only the ink portion of its pitch. Both native
    // baselines must agree, including the text after the new spacer.
    const terminalBlank = tail && tail.page === box.page - 1 && !tail.lines && !tail.width &&
      !box.lines && !box.width && Math.abs(box.y - box.top) < .2 && Math.abs(box.body - tail.body) < .2 &&
      blocks[i - 1].matches('p:empty') && blocks[i - 1].style.lineHeight.endsWith('px') &&
      tail.height > 0 && tail.y + tail.height <= tail.bottom + .1 &&
      tail.y + parseFloat(blocks[i - 1].style.lineHeight) > tail.bottom + .1 &&
      el.matches('p:empty') && next?.lines === 1 && blocks[i + 1].matches('p') &&
      !blocks[i + 1].querySelector('br,img,table');
    const startsWithSpacer = (terminalBlank || blocks[i - 1]?.dataset.hwpFitTable) && el.tagName === 'P' && !el.textContent?.trim() &&
      next?.page === box.page && blocks[i + 1].textContent?.trim() && el.style.lineHeight.endsWith('px') &&
      Math.abs(next.y - box.y - parseFloat(el.style.lineHeight)) < .2;
    if (!boundary && (box.page === last + 1 ||
        (tail?.page === last && startsAfterGrid(blocks[i-1], el, tail, box)) ||
        (box.page > last + 1 && el.tagName === 'TABLE' &&
        box.height > box.body && el.querySelector('table'))) && head &&
        (el.textContent?.trim() || el.matches('table') || el.querySelector('img') || startsWithSpacer || blankSheet ||
          el.matches('p:empty') && measuredTopSpacers(blocks, boxes, i) ||
          next?.page === box.page && next.y < box.top + 13 && blocks[i + 1].textContent?.trim())) {
      // Do not let the wrapping area of a page-relative picture leak back onto
      // the preceding paper. A title can also fit there without its table.
      const cut = root.ownerDocument.createElement('div');
      cut.dataset.pageBreak = 'true';
      if (el.dataset.hwpPriorPicture) {
        const img = el.querySelector('img[data-image-floating]');
        if (img) {
          const anchor = root.ownerDocument.createElement('p');
          anchor.style.cssText = 'margin:0;line-height:1px';
          anchor.append(img);
          el.before(anchor);
        }
      }
      const key = terminalGuide(el.previousElementSibling, el);
      if (key) cut.dataset.hwpMeasuredCut = key;
      el.before(cut);
      cuts.set(cut, box.page + 1);
    }
    const first = boundary || box.page !== last;
    boundary = false;
    last = box.page;
    if (el.tagName === 'TABLE') inlineTableSpacing(blocks, boxes, i, first);
    if (el.tagName === 'TABLE' && el.dataset.hwpTableContinuation && !el.dataset.tableAnchor &&
        !el.dataset.hwpInlineTableTop && !el.dataset.hwpTableTopGap && box.y > box.top && !parseFloat(el.style.marginTop)) {
      const proof = parseHwpTableContinuation(el.dataset.hwpTableContinuation);
      const before = boxes[i - 1], p = blocks[i - 1];
      if (proof && !proof.overhang && Math.abs(proof.tableTop - box.y + box.top) < .2 &&
          Math.abs(proof.bodyWidth - box.body) < .2 && Math.abs(proof.bodyHeight - box.bottom + box.top) < .2 &&
          before?.page === box.page && p.tagName === 'P' && before.lines > 0 && before.lines < 5 &&
          p.style.lineHeight.endsWith('px') && !parseFloat(p.style.marginBottom) && !p.querySelector('img,br')) {
        const gap = box.y - before.y - before.lines * parseFloat(p.style.lineHeight);
        if (gap > 0 && gap <= 8) p.style.marginBottom = gap + 'px';
      }
    }
    if (el.tagName === 'P' && el.dataset.tabStops) fitContentsTab(el, box);
    // A full-width hanging item can wrap to a second line after font
    // substitution on any platform. Require the next painted origin to
    // confirm the single source advance. The detached probe changes only
    // a line which actually overflows at the current font metrics.
    if (el.tagName === 'P' && !el.dataset.hwpFitLine && !el.dataset.hwpSourceWrap &&
        box.lines === 1 && Math.abs(box.width - box.body) < .1 && next?.page === box.page &&
        blocks[i + 1].tagName === 'P' && el.style.lineHeight.endsWith('px') &&
        parseFloat(el.style.textIndent) < 0 && el.style.marginLeft.endsWith('px') &&
        Math.abs(parseFloat(el.style.textIndent) + parseFloat(el.style.marginLeft)) < .2 &&
        !parseFloat(el.style.marginRight) && !el.querySelector('img,br,svg,table,sup,sub,[data-hwp-source-tracking]') &&
        !/[\t\n]/.test(el.textContent ?? '')) {
      const gap = parseFloat(blocks[i + 1].style.marginTop) || 0;
      const width = box.body - parseFloat(el.style.marginLeft);
      if (width > box.body / 2 && Math.abs(next.y - box.y - gap - parseFloat(el.style.lineHeight)) < .2)
        el.dataset.hwpFitLine = [width, 1, 'body'].join(' ');
    }
    if (el.tagName === 'P') {
      measureOverhangingBody(el, box, next, blocks[i + 1]);
      measureBodyLines(el, box, next, blocks[i + 1], windowsMetrics, tail);
      if (pending && !el.dataset.hwpFitLine) measureBodyLines(el, box, next, blocks[i + 1], false, tail, pending);
      // A single measured line with no cell or ink mode can use the
      // same whole-twip tracking probe as an ordinary body paragraph.
      else if (pending && el.dataset.hwpFitLine && /^\d+(?:\.\d+)? 1$/.test(el.dataset.hwpFitLine) && box.lines === 1)
        measuredFit(el, { body: el.dataset.hwpFitLine + ' body' }, pending);
    }
    if (el.tagName !== 'P' || box.lines !== 1 || box.width < 12 || box.width > box.body + 1 ||
        !el.textContent?.trim() || /[\t\n]/.test(el.textContent) ||
        el.querySelector('img,br,svg,sup,sub,[data-hwp-source-tracking]')) continue;
    const centered = el.style.textAlign === 'center';
    // Some forms position a short label with a long run of typed spaces.
    // Only use the run's total advance when it includes the padding itself.
    if (!centered && !el.dataset.hwpSourceWrap && !el.dataset.hwpBodyLine &&
        el.children.length === 1 && /^ {24,}\S/.test(el.firstElementChild?.textContent ?? '') &&
        box.width > box.body / 2 && box.width < box.body - 2) {
      el.dataset.hwpFitLine = [box.body, 1, box.width].join(' ');
      continue;
    }
    if ((first && head || centered && box.height >= 18) && !el.dataset.hwpSourceWrap && !el.dataset.hwpBodyLine) {
      // Trailing fill spaces can belong to the run width but hang outside
      // its painted line. They are not a reliable measure of tracking.
      if (!/ {2,}$/.test(el.textContent)) el.dataset.hwpFitLine = [box.body, 1, box.width].join(' ');
      // Place the first line at the top of the type area, retaining the rest
      // of its leading below it. Extra space is real paragraph spacing.
      const pitch = parseFloat(el.style.lineHeight);
      if (first && head && el.style.lineHeight.endsWith('px') && pitch > box.height + 1 &&
          pitch < box.height * 2.2 && box.height >= 10 && next?.page === box.page &&
          !blocks[i + 1].dataset.tableAnchor) {
        const distance = next.y - box.y;
        if (distance >= box.height && Math.abs(distance - pitch) <= 10) {
          el.style.lineHeight = box.height + 'px';
          // A native grid already budgets its outside borders. Keep the
          // original paragraph advance in tightly filled forms.
          const advance = blocks[i + 1].dataset.hwpNativeGrid ? Math.min(pitch, distance) : distance;
          el.style.marginBottom = (advance - box.height) + 'px';
        }
      }
    }
  }
  for (const el of blocks) delete el.dataset.hwpPriorPicture;
  for (const split of walkthroughs) split(cuts);
  if (cuts.size) return [...root.querySelectorAll<HTMLElement>('[data-page-break]')].map(el => cuts.get(el) ?? 0);
}
