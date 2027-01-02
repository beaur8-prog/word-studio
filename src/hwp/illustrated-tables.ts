import { tableAnchor } from '../table-anchor-data';
import { imageFloating } from '../image-floating';

// Keep the legend's text editable. Only the empty colour samples need
// inline artwork, since a nested Word table always starts on a new line.
export function inlineLegend(table: HTMLTableElement, heading: HTMLElement, values: string) {
  const [right, ...gaps] = values.split(' ').map(Number);
  const owner = table.rows[0]?.cells[0];
  const protectedContent = 'img,br,a,[id],[data-note-reference],[data-page-number],[data-field],[data-bookmark]';
  if (!owner || owner.children.length < 2 || owner.children.length > 6 || !Number.isFinite(right) || right < 0 ||
      table.rows.length !== 1 || table.rows[0].cells.length !== 1 || table.querySelector(protectedContent) ||
      heading.style.textAlign !== 'center' || !heading.textContent?.trim() || heading.querySelector(protectedContent)) return false;
  const [label, ...samples] = [...owner.children] as HTMLElement[];
  if (label.tagName !== 'P' || !label.textContent?.trim() || gaps.length !== samples.length * 2 ||
      [...label.children].some(el => el.tagName !== 'SPAN' || el.children.length)) return false;
  if ([...label.childNodes].some(node => node.nodeType === Node.TEXT_NODE && node.textContent?.trim())) return false;
  const spans = [...label.children] as HTMLElement[];
  const markers = new Map<HTMLElement, HTMLImageElement>();
  let offset = 0;
  const ends = spans.map(span => offset += span.textContent?.length ?? 0);
  for (const [i, sample] of samples.entries()) {
    const index = ends.indexOf(gaps[i * 2]);
    const cell = sample.querySelector<HTMLElement>('td');
    if (index < 0 || index + 1 >= spans.length || sample.tagName !== 'TABLE' || sample.textContent?.trim() ||
        !cell || sample.querySelectorAll('td,th,tr,table').length !== 2) return false;
    const width = parseFloat(sample.style.width), height = parseFloat(cell.parentElement!.style.height);
    if (!(width >= 6 && width < 90 && height >= 5 && height <= 32 && Math.abs(gaps[i * 2 + 1] - width) <= 5)) return false;
    const s = cell.style;
    const border = s.borderTopStyle === 'solid' && s.borderTop === s.borderLeft && s.borderLeft === s.borderRight &&
      s.borderRight === s.borderBottom;
    if (!border && (!s.backgroundColor || s.borderTopStyle !== 'none')) return false;
    const canvas = document.createElement('canvas');
    canvas.width = Math.round(width * 3); canvas.height = Math.round(height * 3);
    const ctx = canvas.getContext('2d');
    if (!ctx) return false;
    if (s.backgroundColor) {
      ctx.fillStyle = s.backgroundColor;
      ctx.fillRect(0, 0, canvas.width, canvas.height);
    }
    if (border) {
      ctx.lineWidth = 3;
      ctx.strokeStyle = s.borderTopColor;
      ctx.strokeRect(1.5, 1.5, canvas.width - 3, canvas.height - 3);
    }
    const image = document.createElement('img');
    image.src = canvas.toDataURL();
    image.alt = '범례';
    image.dataset.inlineImage = 'true';
    image.width = Math.round(width); image.height = Math.round(height);
    if (markers.has(spans[index])) return false;
    markers.set(spans[index], image);
  }
  heading.style.textAlign = 'right';
  heading.style.marginRight = right + 'px';
  heading.append(' ');
  for (const span of spans) {
    heading.append(span);
    const marker = markers.get(span);
    if (marker) heading.append(marker);
  }
  return true;
}

// A one-column walkthrough may contain several full-width screenshots
// per cell, including a nested grid continued over a sheet boundary.
// Keep the heading's page-anchored annotations with the first screenshot.
// Split only at measured whole rows or a matching pair of nested rows.
export function illustratedSheets(table: HTMLTableElement, encoded: string, first: number, last: number) {
  if (table.tBodies.length !== 1 || table.tHead || table.tFoot || table.id ||
      table.querySelector('[id],a,[data-note-reference],thead,tfoot')) return;
  const bands = encoded.split(';').map(b => b.split(' ').map(Number));
  const rows = [...table.rows];
  if (bands.length > rows.length * 2 || bands[0]?.[0] !== first || bands.at(-1)?.[0] !== last ||
      bands.some(([page, index, y, height], n) =>
        !Number.isInteger(index) || !Number.isFinite(y) || !(height > 0) || !Number.isFinite(height) ||
        !Number.isInteger(page) || !rows[index] || n && (page < bands[n - 1][0] ||
          page > bands[n - 1][0] + 1 || index < bands[n - 1][1]))) return;
  const pieces = rows.map((row, i) => bands.filter(b => b[1] === i));
  const simple = (row: HTMLTableRowElement) => row.cells.length === 1 &&
    row.cells[0].rowSpan === 1 && row.cells[0].colSpan === 1;
  for (const [i, row] of rows.entries()) {
    const parts = pieces[i], cell = row.cells[0];
    if (!parts.length || !simple(row)) return;
    if (parts.length === 1) continue;
    const nested = cell.querySelector<HTMLTableElement>(':scope > table:only-of-type');
    if (parts.length !== 2 || parts[1][0] !== parts[0][0] + 1 ||
        !nested || nested.tBodies.length !== 1 || nested.rows.length !== 2 ||
        ![...nested.rows].every(r => simple(r) && r.querySelector('img')) ||
        [...cell.childNodes].some(node => node !== nested && !(node instanceof Element
          ? node.matches('p:empty') : !node.textContent?.trim()))) return;
  }
  return (cuts: Map<HTMLElement, number>) => {
    let sheet = table, current = first;
    for (const [i, row] of rows.entries()) {
      const parts = pieces[i];
      normalizeScreenshotCell(row.cells[0]);
      const pair = [row];
      if (parts.length > 1) {
        const tail = row.cloneNode(true) as HTMLTableRowElement;
        row.querySelector('table')!.deleteRow(1);
        tail.querySelector('table')!.deleteRow(0);
        pair.push(tail);
      }
      for (const [n, [page, , , height]] of parts.entries()) {
        const piece = pair[n];
        if (parts.length > 1) {
          delete piece.dataset.hwpSplitRowMinimum;
          piece.style.height = piece.cells[0].style.height = height + 'px';
        }
        if (page !== current) {
          const next = table.cloneNode(false) as HTMLTableElement;
          next.createTBody();
          const cut = table.ownerDocument.createElement('div');
          cut.dataset.pageBreak = 'true';
          sheet.after(cut, next);
          cuts.set(cut, page + 1);
          current = page;
          sheet = next;
        }
        if (sheet !== table) sheet.tBodies[0].append(piece);
      }
    }
  };
}

// After export an illustrated sheet is one ordinary table. HWP has no
// Word inline textAlignment flag. Without it the new baseline reserve
// under every full-width illustration can push a whole row off the page.
// Recover only the alignment, leaving all text, sizes and order intact.
export function alignIllustratedSheet(table: HTMLTableElement) {
  const anchor = tableAnchor(table.dataset.tableAnchor);
  if (anchor?.reference !== 'paragraph' || anchor.horizontal !== 'margin' || anchor.y ||
      anchor.wrap || anchor.overlay || table.rows.length < 3 || !table.querySelector('table') ||
      table.querySelector('img[data-image-floating],a,[data-note-reference],thead,tfoot') ||
      [...table.rows].some(row => row.cells.length !== 1 || row.cells[0].rowSpan !== 1 || row.cells[0].colSpan !== 1)) return;
  const paragraphs: HTMLElement[] = [];
  let stack = false;
  for (const p of table.querySelectorAll<HTMLElement>('p')) {
    const images = [...p.querySelectorAll('img')];
    const cell = p.closest('td');
    if (!images.length || !cell || p.dataset.wordTextAlignment || p.querySelector('br')) continue;
    const width = Number(cell.getAttribute('colwidth')) -
      parseFloat(cell.style.paddingLeft) - parseFloat(cell.style.paddingRight);
    if (!(width > 300) || !images.every(im => Math.abs(Number(im.getAttribute('width')) - width) <= 1)) continue;
    if (images.length >= 2) stack = true;
    paragraphs.push(p);
  }
  if (stack) for (const p of paragraphs) p.dataset.wordTextAlignment = 'top';
}

function normalizeScreenshotCell(cell: HTMLTableCellElement) {
  for (const empty of cell.querySelectorAll<HTMLElement>(':scope > table + p:empty'))
    empty.style.lineHeight = '1px';
  for (const p of cell.querySelectorAll<HTMLElement>('p')) {
    const images = [...p.querySelectorAll<HTMLImageElement>('img')];
    if (images.length === 1 && !p.textContent?.trim() && !images[0].dataset.imageFloating &&
        !p.querySelector('br') && p.style.lineHeight.endsWith('px')) {
      p.dataset.wordTextAlignment = 'top';
      p.style.fontSize = '1pt';
      p.style.lineHeight = '1px';
    }
    if (!images.length || !images.every(im => Number(im.getAttribute('width')) > 300 && (!im.dataset.imageFloating ||
        imageFloating(im.dataset.imageFloating)?.wrap?.type === 3))) continue;
    const top = (img: HTMLImageElement) => (imageFloating(img.dataset.imageFloating)?.verticalPosition.offset ?? 0) / 9525;
    const ordered = [...images].sort((a, b) => top(a) - top(b));
    if (ordered.length > 1 && images.every(im => im.dataset.imageFloating) &&
        ordered.every((im, n) => !n || top(im) >= top(ordered[n - 1]) + Number(ordered[n - 1].getAttribute('height')) - 6)) {
      p.append(...ordered);
    }
    for (const im of images) delete im.dataset.imageFloating;
    p.dataset.wordTextAlignment = 'top';
  }
}
