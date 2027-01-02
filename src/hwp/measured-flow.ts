import { tableAnchor } from '../table-anchor-data';
import { reserveHwpCellStrokes } from '../hwp-cell-insets';
import { hwpWrapFingerprint, parseHwpSourceWrap } from '../hwp-text-advances';

export type HwpFlowBox = {
  page: number; y: number; height: number; width: number; lines: number;
  top: number; body: number; bottom: number;
};
type Guides = ReadonlyArray<HwpFlowBox | undefined>;

type Fit = {
  lineHeight?: number;
  marginTop?: number;
  marginBottom?: number;
  clearBodyLine?: boolean;
  body?: string;
  reserveBorders?: boolean;
  labelHeight?: number;
  table?: { height: number; kind: 'inline' | 'diagram' | 'frame'; scaledLabels?: boolean };
};
export type PendingFits = Map<HTMLElement, Fit>;
export type OverflowFit = { index: number; tag: string; fingerprint: string; fit: Fit };

// The caption inside a merged box of a flow diagram may wrap in a
// substituted font. The row and terminal line must leave room for just
// one line, and the stored grid must account for the full cell width.
function fitDiagramCaptions(table: HTMLTableElement) {
  for (const p of table.querySelectorAll<HTMLParagraphElement>('td[colspan] > p:only-child')) {
    const cell = p.parentElement as HTMLTableCellElement, row = cell.parentElement!;
    if (cell.rowSpan !== 1 || cell.colSpan < 2 || p.style.textAlign !== 'center' ||
        p.dataset.hwpFitLine || p.dataset.hwpSourceWrap || !p.style.getPropertyValue('--hwp-cell-line') ||
        !row.style.height.endsWith('px') || !p.style.lineHeight.endsWith('px') ||
        !cell.style.width.endsWith('px') || p.querySelector('img,br,table') || !p.textContent?.trim()) continue;
    const height = parseFloat(row.style.height), line = parseFloat(p.style.lineHeight);
    const widths = cell.getAttribute('colwidth')?.split(',').map(Number);
    const outer = parseFloat(cell.style.width);
    if (height < line || height >= line * 2 || !widths || widths.length !== cell.colSpan ||
        Math.abs(outer - widths.reduce((a, b) => a + b, 0)) > 1) continue;
    const width = outer - parseFloat(cell.style.paddingLeft) - parseFloat(cell.style.paddingRight);
    if (width > 0) p.dataset.hwpFitLine = [width, 1].join(' ');
  }
}

function fitScaledLabels(table: HTMLTableElement) {
  // The label is measured before horizontal scaling. Only undo the
  // scale in the measurement width when the stored lines or source
  // rectangle agree. Keep the run's actual scale for display and DOCX.
  for (const p of table.querySelectorAll<HTMLParagraphElement>('td > p:only-child[data-hwp-fit-line]')) {
    const [width, count, extra] = p.dataset.hwpFitLine!.split(' ').map(Number);
    const cell = p.parentElement!;
    const outer = Number(cell.getAttribute('colwidth'));
    const span = p.querySelector<HTMLElement>(':scope > span:only-child > span:only-child');
    const scale = Number(span?.style.getPropertyValue('--word-character-scale'));
    const text = span?.textContent;
    if (extra !== undefined || !(outer >= width && width > 8 && Number.isInteger(count) && count >= 2 &&
        count <= 5 && scale >= 70 && scale < 100) ||
        !text || text.trim() !== p.textContent?.trim() || p.style.textAlign !== 'center') continue;
    if (p.dataset.hwpSourceWrap) {
      const proof = parseHwpSourceWrap(p.dataset.hwpSourceWrap);
      if (!proof?.cellWidth || count !== proof.ends.length || width !== proof.cellWidth.text ||
          hwpWrapFingerprint(text) !== proof.fingerprint || Math.abs(outer - proof.cellWidth.outer) > 1) continue;
    } else {
      // HWPX may have no stored wrap offsets. Require the actual text
      // rectangle to agree with the measured width on the object line.
      const inner = outer - parseFloat(cell.style.paddingLeft) - parseFloat(cell.style.paddingRight);
      if (!p.style.getPropertyValue('--hwp-cell-line') || !(Math.abs(inner - width) < .1) ||
          parseFloat(p.style.marginLeft) || parseFloat(p.style.marginRight) || parseFloat(p.style.textIndent)) continue;
    }
    p.dataset.hwpFitLine = [width * 100 / scale, count].join(' ');
  }
}

// Defer optional spacing changes on platforms whose usual fonts already
// fit the sheet. Keep only the measured numbers, never a second document
// or references into a detached DOM on the tablet.
export function measuredFit(el: HTMLElement, fit: Fit, pending?: PendingFits) {
  if (pending) {
    pending.set(el, { ...pending.get(el), ...fit });
    return;
  }
  if (el instanceof HTMLTableElement) {
    if (fit.reserveBorders && el.rows.length >= 5) {
      // The source rectangle includes both strokes. A collapsed CSS grid
      // can add a pixel on either side. Reuse only the existing padding.
      for (const row of el.rows) for (const cell of row.cells) reserveHwpCellStrokes(cell);
    }
    if (fit.labelHeight && el.rows.length === 1) {
      const row = el.rows[0];
      row.style.height = fit.labelHeight + 'px';
      for (const cell of row.cells) cell.style.height = row.style.height;
    }
    if (fit.table) {
      const { height, kind } = fit.table;
      if (fit.table.scaledLabels) fitScaledLabels(el);
      if (kind === 'diagram') {
        const nested = el.querySelector('table');
        if (!nested) return;
        nested.style.marginBottom = '0px';
      }
      el.dataset.hwpFitTable = height + ' ' + kind;
    }
    return;
  }
  if (fit.marginBottom !== undefined) el.style.marginBottom = fit.marginBottom + 'px';
  if (fit.clearBodyLine) el.style.removeProperty('--hwp-body-line');
  if (fit.lineHeight !== undefined) el.style.lineHeight = fit.lineHeight + 'px';
  if (fit.marginTop !== undefined) el.style.marginTop = fit.marginTop + 'px';
  if (fit.body) el.dataset.hwpFitLine = fit.body;
}

export function overflowFits(root: DocumentFragment, pending: PendingFits) {
  const fits: OverflowFit[] = [];
  if (pending.size) for (const [index, el] of [...root.children].entries()) {
    const fit = pending.get(el as HTMLElement);
    if (!fit || fit.table && el.hasAttribute('data-hwp-fit-table')) continue;
    fits.push({ index, tag: el.tagName, fingerprint: hwpWrapFingerprint(el.textContent ?? ''), fit });
  }
  return fits;
}

export function applyOverflowFits(html: string, fits: readonly OverflowFit[]) {
  const root = document.createElement('template');
  root.innerHTML = html;
  const blocks = root.content.children;
  for (const { index, tag, fingerprint, fit } of fits) {
    const el = blocks[index];
    if (!(el instanceof HTMLElement) || el.tagName !== tag || hwpWrapFingerprint(el.textContent ?? '') !== fingerprint) return;
    measuredFit(el, fit);
  }
  return root.innerHTML;
}

export function fitMeasuredEnd(blocks: HTMLElement[], boxes: Guides, i: number, pending?: PendingFits) {
  const el = blocks[i], box = boxes[i], next = boxes[i + 1];
  if (el.dataset.hwpSplitLine) {
    // For a paragraph that spans two sheets, count the last painted
    // line without its trailing leading. Only a preceding empty line in
    // the same uninterrupted run can supply the missing fraction.
    const [page, first, last, ink, top] = el.dataset.hwpSplitLine.split(' ').map(Number);
    delete el.dataset.hwpSplitLine;
    const prev = boxes[i - 1], pitch = parseFloat(el.style.lineHeight);
    if (!box && prev?.page === page && next?.page === page + 1 &&
        Math.abs(next.top - top) < .2 && Math.abs(prev.y + Math.max(1, prev.lines) * pitch - first) < .2 &&
        el.style.lineHeight.endsWith('px') && prev.bottom >= last + ink && ink > 0 &&
        last + pitch > prev.bottom && last + pitch - prev.bottom < Math.min(8, pitch * .18)) {
      const room = Math.ceil(last + pitch - prev.bottom + .25);
      for (let k = i - 1; k >= 0 && boxes[k]?.page === page; k--) {
        const p = blocks[k];
        if (p.tagName !== 'P' || p.style.lineHeight !== el.style.lineHeight || p.querySelector('img,br,table')) break;
        if (boxes[k]!.lines === 0 && !p.hasChildNodes() && !p.id && !p.style.getPropertyValue('--hwp-body-line') &&
            pitch - room > boxes[k]!.height) {
          measuredFit(p, { lineHeight: pitch - room }, pending);
          break;
        }
      }
    }
  }
  // HWP fits the last line by the ink edge. The Word paragraph also
  // consumes the trailing leading before the next explicit page break.
  if (box && el.tagName === 'P' && box.lines >= 1 && box.lines <= 4 &&
      box.bottom > box.top && el.style.lineHeight.endsWith('px') &&
      (blocks[i + 1]?.matches('[data-page-break]') || next?.page === box.page + 1 && next.y <= next.top + 18) &&
      !el.querySelector('img,table,a,sup,sub') &&
      (!el.querySelector('br') || el.querySelectorAll('br').length === box.lines - 1)) {
    const pitch = parseFloat(el.style.lineHeight);
    const excess = box.y + box.lines * pitch - box.bottom;
    if (excess > 0 && excess <= pitch - box.height + .2 && excess < 10) {
      // Fractional pixel line boxes can accumulate a few pixels of
      // rounding across a tightly packed page. Use the existing gaps
      // across a continuous run of paragraphs, preserving their leading.
      const margins: HTMLElement[] = [];
      let gaps = 0;
      for (let k = i; k >= 0 && boxes[k]?.page === box.page && blocks[k].tagName === 'P'; k--) {
        const p = blocks[k];
        if (!p.style.lineHeight.endsWith('px') || p.querySelector('img,table')) break;
        const gap = p.style.marginTop.endsWith('px') ? parseFloat(p.style.marginTop) : 0;
        if (gap >= 4) { gaps += gap; margins.push(p); }
      }
      const room = Math.ceil(excess + 1);
      if (margins.length >= 6 && gaps >= 60) {
        const fraction = Math.min(.2, (room + Math.min(12, margins.length)) / gaps);
        for (const p of margins) measuredFit(p, { marginTop: parseFloat(p.style.marginTop) * (1 - fraction) }, pending);
      } else if (box.lines === 1 && blocks[i - 1]?.tagName === 'TABLE' &&
          (next?.page === box.page + 1 ||
            blocks[i + 1]?.hasAttribute('data-page-break') && boxes[i - 1]?.page === box.page &&
            boxes[i + 2]?.page === box.page + 1 && blocks[i - 1].hasAttribute('data-hwp-flow-grid')) &&
          !el.dataset.hwpSourceWrap && !el.dataset.hwpBodyLine &&
          !el.style.getPropertyValue('--hwp-body-line') && box.height >= 12 &&
          pitch >= box.height && pitch < box.height * 2 && !/[\t\n]/.test(el.textContent ?? '')) {
        measuredFit(el, { lineHeight: Math.max(box.height, pitch - room) }, pending);
      } else if (box.lines > 1 && blocks[i + 1]?.matches('[data-page-break]')) {
        if (el.style.marginTop.endsWith('px') && parseFloat(el.style.marginTop) >= room) {
          measuredFit(el, { marginTop: parseFloat(el.style.marginTop) - room }, pending);
        } else if (!el.dataset.hwpSourceWrap && !el.dataset.hwpBodyLine &&
            pitch - room / box.lines >= box.height * 1.15) {
          measuredFit(el, { lineHeight: pitch - room / box.lines, clearBodyLine: true }, pending);
        }
      }
    }
  }
}

function fitGridSpacers(table: HTMLTableElement, box: HwpFlowBox, blocks: HTMLElement[], boxes: Guides,
    i: number, pending?: PendingFits) {
  const bodyHeight = box.bottom - box.top, next = boxes[i + 1];
  // A nearly zero-height spacer marks the end of an inline table.
  // When a run of blank lines fills the sheet after it, HWP measures
  // only the ink height of the last line. A collapsed border can grow
  // into that leading. Keep the blanks, using their native ink heights.
  if (!next && bodyHeight > 0 && table.dataset.hwpInlineTableTop && !table.dataset.tableAnchor &&
      box.width > box.body * .85 && box.y + box.height > box.bottom - bodyHeight * .15 &&
      blocks[i + 1]?.tagName === 'P' && blocks[i + 1].style.lineHeight === '0.1px' &&
      !blocks[i + 1].textContent?.trim() && !blocks[i + 1].querySelector('img,br,table')) {
    let j = i + 2;
    while (boxes[j]?.page === box.page && boxes[j]!.lines === 0 && boxes[j]!.height > 0 &&
        blocks[j].tagName === 'P' && !blocks[j].id && !blocks[j].textContent?.trim() &&
        !blocks[j].querySelector(':not(span),[id]') && blocks[j].style.lineHeight.endsWith('px') &&
        parseFloat(blocks[j].style.lineHeight) >= boxes[j]!.height) j++;
    const tail = boxes[j - 1], head = boxes[j];
    if (tail && j >= i + 5 && head?.page === box.page + 1 && Math.abs(head.y - head.top) < .2 &&
        Math.abs(boxes[i + 2]!.y - box.y - box.height) < 12 &&
        tail.y + tail.height <= box.bottom && tail.y + parseFloat(blocks[j - 1].style.lineHeight) > box.bottom) {
      for (let k = i + 2; k < j; k++) {
        measuredFit(blocks[k], { clearBodyLine: true, lineHeight: boxes[k]!.height }, pending);
      }
    }
  }
  // Consecutive empty lines can reserve the rest of the page after a
  // grid. In HWP blank lines can even occupy the same y position.
  // Keep the paragraphs in Word, respecting their native vertical budget.
  if (bodyHeight > 0 && box.width > box.body * .85 &&
      box.y + box.height > box.bottom - bodyHeight * .3 && box.y + box.height <= box.bottom + 8 &&
      next?.page === box.page && Math.abs(next.y - box.y - box.height) < 12 && !table.dataset.tableAnchor) {
    let j = i + 1;
    while (boxes[j]?.page === box.page && boxes[j]!.lines === 0 &&
        blocks[j].tagName === 'P' && !blocks[j].id && !blocks[j].hasChildNodes() &&
        blocks[j].style.lineHeight.endsWith('px') && !blocks[j].style.getPropertyValue('--hwp-body-line')) j++;
    const cut = boxes[j]?.page === box.page + 1 && boxes[j]!.y <= boxes[j]!.top + 16;
    const fill = j > i + 2 && boxes[j]?.page === box.page && boxes[j]!.lines === 0 &&
      blocks[j].tagName === 'P' && /^ +$/.test(blocks[j].textContent ?? '') &&
      blocks[j + 1]?.hasAttribute('data-page-break');
    const nearEnd = box.y + box.height > box.bottom - bodyHeight * .12;
    const compressed = j > i + 3 && boxes[i + 2]!.y >= next.y &&
      boxes[i + 2]!.y - next.y < parseFloat(blocks[i + 1].style.lineHeight) * .75;
    if (j > i + 1 && (nearEnd && (cut || fill) || compressed && cut)) {
      const tail = boxes[j - 1]!;
      const end = compressed ? Math.min(box.bottom - 4, tail.y + tail.height) : box.bottom - 4;
      const gap = Math.max(1, (end - next.y) / (j - i - 1));
      for (const blank of blocks.slice(i + 1, j)) {
        const pitch = parseFloat(blank.style.lineHeight);
        if (pitch > 4) measuredFit(blank, { lineHeight: Math.min(pitch, fill ? pitch - 1 : gap) }, pending);
      }
    }
  }
  const previous = blocks[i - 1];
  // Restore the native top inset when a blank above a small inline
  // table and the authored following blank both confirm the two gaps.
  const before = boxes[i - 1];
  if (before?.page === box.page && before.lines === 0 && next?.page === box.page && next.lines === 0 &&
      previous?.matches('p:empty') && blocks[i + 1].matches('p:empty') && blocks[i + 2]?.dataset.hwpSplitLine &&
      table.dataset.hwpInlineTableTop && !table.dataset.tableAnchor && table.rows.length === 1 &&
      table.rows[0].cells.length === 1 && box.height < 80 && box.width > box.body * .9 &&
      previous.style.lineHeight.endsWith('px') && !(parseFloat(previous.style.marginBottom) > 0)) {
    const gap = box.y - before.y - parseFloat(previous.style.lineHeight);
    const after = next.y - box.y - box.height;
    if (gap > 0 && gap < 8 && Math.abs(gap - Number(table.dataset.hwpInlineTableTop) / 75) < .2 &&
        Math.abs(after - parseFloat(table.style.marginBottom)) < .2) measuredFit(previous, { marginBottom: gap }, pending);
  }
}

export function fitMeasuredGrid(table: HTMLTableElement, box: HwpFlowBox, blocks: HTMLElement[], boxes: Guides,
    i: number, pending?: PendingFits) {
  fitGridSpacers(table, box, blocks, boxes, i, pending);
  const bodyHeight = box.bottom - box.top, next = boxes[i + 1];
  const anchor = tableAnchor(table.dataset.tableAnchor);
  const following = blocks[i + 1];
  // A floating label replaces the first line's font box. Account for
  // its extra height only when the following block independently
  // confirms the difference. Do not alter the text pitch or the label.
  if (anchor?.reference === 'paragraph' && anchor.wrap === 'right' && !anchor.bottom &&
      !anchor.y && Math.abs(anchor.x) < 2 && box.width < box.body * .5 &&
      table.rows.length === 1 && !table.querySelector('table,img') &&
      next?.page === box.page && Math.abs(next.y - box.y) < .2 && next.lines >= 2 && next.lines <= 4 &&
      following.tagName === 'P' && !following.querySelector('img,br,table') &&
      following.style.lineHeight.endsWith('px') && following.style.fontSize.endsWith('pt') &&
      !parseFloat(following.style.marginBottom) && !parseFloat(following.style.marginTop)) {
    const line = parseFloat(following.style.lineHeight), font = parseFloat(following.style.fontSize) * 4 / 3;
    const after = boxes[i + 2], extra = box.height - font;
    if (after?.page === box.page && box.height <= line && extra > 0 && extra < line / 2 &&
        Math.abs(after.y - next.y - line * next.lines - extra) < .2) {
      // Only a measured split below the label needs this extra space.
      // An intact table can use the full height of the page otherwise.
      for (let k = i + 2; boxes[k]?.page === box.page; k++) {
        const end = boxes[k]!;
        if (end.y + end.height >= end.bottom - 8 && end.y + end.height <= end.bottom &&
            blocks[k].matches('table[data-table-anchor]') && blocks[k].querySelector('tr[data-hwp-split-row-minimum]')) {
          following.style.marginBottom = Math.round(extra * 15) / 15 + 'px';
          break;
        }
      }
    }
  }
  // A single-line label should float beside just the first text line.
  // A rounded outside border can intrude into the second line by <1px.
  // Confirm the table, heading and following baseline on the same page.
  if (anchor?.wrap === 'right' && anchor.bottom === 0 && Math.abs(anchor.x) < 2 &&
      table.rows.length === 1 && !table.querySelector('table,img') &&
      next?.page === box.page && next.lines >= 2 && next.lines <= 4 &&
      box.width < box.body * .5 && Math.abs(next.y - box.y) < .2 &&
      following.tagName === 'P' && following.style.lineHeight.endsWith('px') &&
      !following.querySelector('br,img,table') && !following.dataset.hwpSourceWrap &&
      !following.dataset.hwpFitLine && !parseFloat(following.style.textIndent)) {
    const line = parseFloat(following.style.lineHeight), row = table.rows[0];
    const after = boxes[i + 2], height = parseFloat(row.style.height);
    const inset = parseFloat(following.style.marginLeft) || 0;
    const extra = after?.page === box.page ? after.y - next.y - line * next.lines : 0;
    if (height <= line && line - height < 1 && extra > 0 && extra < line * .5 &&
        Math.abs(height - box.height) < .2 && box.width > inset && next.width > box.body * .85 &&
        [...row.cells].every(cell => Math.abs(parseFloat(cell.style.height) - height) < .2)) {
      measuredFit(table, { labelHeight: line - 1.2 }, pending);
      const width = box.body - inset - (parseFloat(following.style.marginRight) || 0);
      measuredFit(following, { body: [width, next.lines, 'body', box.width + 1 - inset].join(' ') }, pending);
    }
  }
  const aligned = !table.dataset.tableAnchor || (anchor?.reference === 'paragraph' && !anchor.wrap &&
    !anchor.overlay && anchor.horizontal === 'margin' && Math.abs(anchor.x) <= 8 && Math.abs(anchor.y) < 4);
  if (box.height > 80 && box.height < 200 && box.width >= box.body * .85 && aligned &&
      table.rows.length === 1 && table.rows[0].cells.length === 1 && !table.querySelector('img') &&
      table.querySelectorAll('table').length === 1 && next && next.page >= box.page &&
      (next.page > box.page || next.y >= box.y + box.height - 1)) {
    const cell = table.rows[0].cells[0], nested = cell.querySelector('table')!;
    if (cell.children.length === 1 && nested.rows.length >= 3 && nested.rows.length <= 10 &&
        Math.abs(parseFloat(nested.style.width) - box.width) < 2 &&
        nested.style.marginBottom.endsWith('px') && parseFloat(nested.style.marginBottom) > 4) {
      fitDiagramCaptions(nested);
      measuredFit(table, { table: { height: box.height, kind: 'diagram' } }, pending);
    }
  }
  // A short inline grid can finish a full page, including a contents
  // box or the last pair of rows. Ignore headings and continuation rows.
  const atEnd = box.bottom - box.y - box.height < 12 &&
    (next?.page === box.page + 1 && next.y <= next.top + 12 || blocks[i + 1]?.hasAttribute('data-page-break'));
  const lastGrid = atEnd && table.dataset.hwpInlineTableTop !== undefined && table.rows.length > 0 &&
    table.rows.length <= 5 && !table.querySelector('tr[data-row-split]') && table.querySelectorAll('p').length >= 4;
  // A small inline illustration can share a measured row with text.
  // Its size is fixed. Fit the surrounding spacing only if the paragraph
  // below the grid independently confirms its bottom on this sheet.
  const fixedIllustrations = () => next?.page === box.page && next.lines === 1 &&
    next.y >= box.y + box.height - .2 && next.y < box.y + box.height + 20 &&
    table.dataset.hwpInlineTableTop !== undefined && box.height >= bodyHeight * .75 &&
    [...table.querySelectorAll('img')].every(img => {
      const row = img.closest('tr');
      const w = Number(img.getAttribute('width')), h = Number(img.getAttribute('height'));
      return row && row.style.height.endsWith('px') && img.hasAttribute('data-inline-image') &&
        !img.hasAttribute('data-image-floating') && w > 0 && w < box.width * .25 &&
        h > 0 && h < parseFloat(row.style.height) * .5;
    });
  if (bodyHeight > 0 && box.height > (lastGrid ? 160 : 200) && box.height < bodyHeight &&
      box.width >= box.body * .9 && box.y >= box.top && box.y + box.height <= box.bottom + 8 &&
      (table.dataset.hwpInlineTableTop !== undefined ||
        box.bottom - box.y - box.height < 60 && table.rows.length >= 10) && aligned &&
      (lastGrid || table.rows.length >= 5) && table.rows.length <= 50 && [...table.rows].every(row => row.dataset.hwpGridRow) &&
      !table.querySelector('table') && (!table.querySelector('img') || fixedIllustrations()) &&
      (next && (next.page === box.page &&
        next.y >= box.y + box.height - 1 && next.y < box.y + box.height + 20 ||
        next.page === box.page + 1 && next.y <= next.top + 12 && box.bottom - box.y - box.height < 12) ||
        blocks[i + 1]?.matches('[data-page-break]') && box.bottom - box.y - box.height < 14)) {
    const height = Math.min(box.height - 3, box.bottom - box.y - 10);
    measuredFit(table, { table: { height, kind: 'inline', scaledLabels: lastGrid } }, pending);
  }
}
