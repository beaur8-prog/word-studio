import { parseHwpTableContinuation, printedOverhangFingerprint, type HwpTableContinuation } from './hwp-table-continuation';
import { normalizeHwpWrapText, hwpWrapFingerprint } from './hwp-text-advances';

type MergedProjection = { table: HTMLTableElement; body: HTMLElement; rowIndex: number; bottom: number;
  boundary: number; prefixes: string[]; rowTop: number };
const frameTolerance = .1 + 1 / 15 + 2 / 64;
const complexCell = 'table,img,svg,br,canvas,video,[data-note-reference],[data-docx-tab],[data-document-field],[data-document-textbox]';

/** Verify authored breaks before print-only source-line marks are inserted. */
export function authoredMergedCuts(source: HTMLElement) {
  const verified = new WeakSet<HTMLTableElement>();
  for (const table of source.querySelectorAll<HTMLTableElement>('table[data-hwp-table-continuation]')) {
    const proof = parseHwpTableContinuation(table.dataset.hwpTableContinuation), merged = proof?.overhang?.merged;
    if (!proof || !merged || proof.rows !== table.rows.length) continue;
    const above = table.rows[proof.row-1], row = table.rows[proof.row];
    if (above.cells.length === merged.preceding.length && row.cells.length === proof.cells.length &&
        [...above.cells, ...row.cells].every(cell => !cell.querySelector(complexCell)) &&
        [...above.cells].every((cell,i) => printedOverhangFingerprint(cell) === merged.preceding[i]) &&
        [...row.cells].every((cell,i) => printedOverhangFingerprint(cell) === proof.cells[i])) verified.add(table);
  }
  return verified;
}

export function measuredMergedCut(table: HTMLTableElement, group: HTMLTableRowElement[], body: HTMLElement,
  proof: HwpTableContinuation, physicalPage: number): MergedProjection | undefined {
  const overhang = proof.overhang, merged = overhang?.merged, paper = body.closest<HTMLElement>('.print-page');
  if (!paper || !overhang || !merged || physicalPage !== overhang.page || Number(paper.dataset.printedNumber) !== merged.number ||
      group.length !== 2 || body.lastElementChild !== table || getComputedStyle(table).borderCollapse !== 'collapse' ||
      table.closest('[data-column-count],[data-document-textbox]') || paper.querySelector('.print-footnotes')?.childElementCount) return;
  const [above,row] = group, owner = above.cells[0];
  if (above.cells.length !== merged.preceding.length || row.cells.length !== proof.cells.length ||
      above.rowIndex + 1 !== row.rowIndex || table.rows[table.rows.length-1] !== row ||
      !owner || owner.rowSpan !== 2 || owner.textContent?.trim()) return;
  const whole = [...above.cells, ...row.cells];
  if (whole.some(cell => cell.tagName !== 'TD' || cell.colSpan !== 1 || cell !== owner && cell.rowSpan !== 1)) return;
  const frame = body.getBoundingClientRect(), sheet = paper.getBoundingClientRect(), rowBox = row.getBoundingClientRect();
  const stroke = Math.max(...whole.map(cell => parseFloat(getComputedStyle(cell).borderBottomWidth) || 0));
  const tolerance = frameTolerance + stroke;
  const bottom = frame.top + overhang.end;
  if (Math.abs(frame.width - proof.bodyWidth) > frameTolerance || Math.abs(frame.height - proof.bodyHeight) > frameTolerance ||
      bottom >= sheet.bottom || Math.abs(rowBox.top - frame.top - merged.rowTop) > tolerance ||
      Math.abs(above.getBoundingClientRect().top - frame.top - merged.ownerTop) > tolerance ||
      Math.abs(owner.getBoundingClientRect().left - frame.left - merged.left) > tolerance ||
      [...row.cells].some((cell,i) => Math.abs(cell.getBoundingClientRect().width - merged.widths[i]) > tolerance)) return;
  // The reader records the cell edge, while splitMergedRow takes the outer
  // edge of the table. Preserve the measured half of a collapsed outer stroke.
  const inset = Math.max(0,table.getBoundingClientRect().bottom - rowBox.bottom);
  return { table, body, rowIndex: row.rowIndex, bottom, boundary: bottom + inset, prefixes: merged.prefixes, rowTop: rowBox.top };
}

function textRects(element: Element) {
  const walker = document.createTreeWalker(element, NodeFilter.SHOW_TEXT);
  const range = document.createRange(), rectangles: DOMRect[] = [];
  while (walker.nextNode()) {
    const text = walker.currentNode as Text;
    if (!text.data.trim()) continue;
    range.selectNodeContents(text);
    rectangles.push(...[...range.getClientRects()].filter(rect => rect.width > 0 && rect.height > 0));
  }
  return rectangles;
}

/** Grant only this measured head its own original extent. Footer text is
 * laid out with the actual section's page number and checked for collision. */
export function visibleMergedCut(cut: MergedProjection | undefined, last: Element | null, body: HTMLElement) {
  if (!cut || cut.table !== last || cut.body !== body) return;
  const table = cut.table, row = table.rows[table.rows.length-1], paper = body.closest('.print-page');
  const footer = paper?.querySelector('.print-footer'), frame = body.getBoundingClientRect();
  if (!row || row.rowIndex !== cut.rowIndex || !footer || paper?.querySelector('.print-footnotes')?.childElementCount ||
      footer.querySelector('img,svg,table,canvas,video,[data-document-textbox],[data-page-number="NUMPAGES"]') ||
      row.cells.length !== cut.prefixes.length || Math.abs(row.getBoundingClientRect().top-cut.rowTop) > frameTolerance ||
      Math.abs(row.getBoundingClientRect().bottom-cut.bottom) > frameTolerance + .5 ||
      table.getBoundingClientRect().bottom > cut.boundary + .5) return;
  const story = textRects(footer);
  for (const [i,cell] of [...row.cells].entries()) {
    if (hwpWrapFingerprint(normalizeHwpWrapText(cell.textContent ?? '')) !== cut.prefixes[i]) return;
    const box = cell.getBoundingClientRect();
    for (const glyph of textRects(cell)) {
      if (glyph.left < box.left - frameTolerance || glyph.right > box.right + frameTolerance ||
          glyph.top < box.top - frameTolerance || glyph.bottom > cut.bottom + frameTolerance ||
          glyph.left < frame.left - frameTolerance || glyph.right > frame.right + frameTolerance ||
          story.some(ink => ink.left < glyph.right && glyph.left < ink.right && ink.top < glyph.bottom && glyph.top < ink.bottom)) return;
    }
  }
  return cut.boundary;
}
