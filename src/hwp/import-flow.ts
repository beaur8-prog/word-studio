import { imageFloating } from '../image-floating';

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

// These measurements are local to the native reader. Consume them once, before
// HTML import. The resulting paragraphs and tables remain regular Word blocks.
export function applyHwpFlow(root: DocumentFragment) {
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
  const blocks = [...root.children] as HTMLElement[];
  const boxes = blocks.map(el => {
    const values = el.dataset.hwpGuide?.split(' ').map(Number);
    if (!values || values.length !== 7 || !values.every(Number.isFinite)) return;
    const [page, y, height, width, lines, top, body] = values;
    const bottom = Number(el.dataset.hwpBodyBottom);
    delete el.dataset.hwpBodyBottom;
    return { page, y, height, width, lines, top, body, bottom };
  });
  for (const el of root.querySelectorAll<HTMLElement>('[data-hwp-guide]')) delete el.dataset.hwpGuide;
  if (!boxes.some(Boolean)) return;
  for (let i = 0; i < blocks.length; i++) {
    const el = blocks[i], box = boxes[i], next = boxes[i + 1];
    if (!box || el.tagName !== 'TABLE') continue;
    const table = el as HTMLTableElement;
    containScans(table, box.height, box.width);
    const bodyHeight = box.bottom - box.top;
    const previous = blocks[i - 1];
    if (bodyHeight > 0 && box.height > bodyHeight * .8 && box.width > box.body * .9 &&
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
    if (el.matches('[data-page-break],[data-section-page],[data-column-count]')) {
      boundary = true;
      last = -1;
    }
    if (!box) continue;
    const head = box.y >= box.top - 1 && box.y <= box.top + 12;
    if (!boundary && (box.page === last + 1 || (box.page > last + 1 && el.tagName === 'TABLE' &&
        box.height > box.body && el.querySelector('table'))) && head &&
        (el.textContent?.trim() || el.matches('table') || el.querySelector('img') ||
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
      el.before(cut);
      cuts.set(cut, box.page + 1);
    }
    const first = boundary || box.page !== last;
    boundary = false;
    last = box.page;
    if (el.tagName === 'TABLE' && el.dataset.hwpInlineTableTop && !el.dataset.hwpCenteredBorders &&
        !el.dataset.tableAnchor && next?.page === box.page && next.lines === 1) {
      // In a paragraph/table/paragraph sequence the browser collapses the
      // two touching margins. Use the measured gap only when the native
      // spacing on both sides independently accounts for the difference.
      const before = boxes[i - 1], label = blocks[i - 1], following = blocks[i + 1];
      const top = Number(el.dataset.hwpInlineTableTop) / 75;
      const bottom = parseFloat(el.style.marginBottom);
      const space = parseFloat(following.style.marginTop);
      if (before?.page === box.page && before.lines === 1 && label.style.lineHeight.endsWith('px') &&
          top > 0 && top <= 12 && bottom > 0 && space > 0 && space <= 8 &&
          Math.abs(next.y - box.y - box.height - bottom - space) < .2) {
        const gap = box.y - before.y - parseFloat(label.style.lineHeight);
        const collapsed = blocks[i - 2]?.tagName === 'TABLE' ? parseFloat(label.style.marginTop) || 0 : 0;
        if (Math.abs(gap - top - collapsed) < .2 && !(parseFloat(label.style.marginBottom) > 0))
          label.style.marginBottom = gap + 'px';
        el.style.marginBottom = (bottom + space) + 'px';
      }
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
          pitch < box.height * 2.2 && box.height >= 10 && next?.page === box.page) {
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
  if (cuts.size) return [...root.querySelectorAll<HTMLElement>('[data-page-break]')].map(el => cuts.get(el) ?? 0);
}
