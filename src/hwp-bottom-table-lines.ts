import { parseHwpCellLine } from './hwp-cell-line';
import { documentScale } from './document-scale';
import { horizontalInkFits, lineOpportunities, sourceLineBoundaries } from './hwp-source-cell-lines';
import { hwpWrapFingerprint, normalizeHwpWrapText, parseHwpSourceWrap } from './hwp-text-advances';
import { layoutTableAnchors, tableAnchor } from './table-anchor';

function paintLines(p: HTMLElement, cell: HTMLTableCellElement) {
  const proof = parseHwpSourceWrap(p.dataset.hwpSourceWrap);
  const bounds = cell.getBoundingClientRect();
  const scale = documentScale(cell);
  const text = p.textContent ?? '';
  if (!proof?.cellWidth || proof.ends.length < 2 || Math.abs(proof.cellWidth.outer - bounds.width / scale) > 1 ||
      hwpWrapFingerprint(text) !== proof.fingerprint || normalizeHwpWrapText(text).length !== proof.ends.at(-1) ||
      !p.hasAttribute('data-exact-line-height') || p.querySelector(':not(span,strong,em,b,i),[id],[contenteditable],[data-docx-bookmark],[data-document-field],[data-docx-tab],[data-symbol-font],[data-flow-widget],[data-hwp-bottom-line]')) return;
  const terminal = p === cell.lastElementChild ? parseHwpCellLine(p.dataset.hwpCellLine) : null;
  const advance = terminal?.advance ?? parseFloat(getComputedStyle(p).lineHeight);
  if (!(advance > 0) || p === cell.lastElementChild && !terminal) return;
  const maxFont = terminal?.end ?? advance;
  if ([p, ...p.querySelectorAll('*')].some(run => parseFloat(getComputedStyle(run).fontSize) > maxFont + .1)) return;
  const cuts = sourceLineBoundaries(p, proof.ends.slice(0, -1));
  if (!cuts) return;
  const range = document.createRange();
  const lines = lineOpportunities(p, cuts, range);
  for (const br of lines.querySelectorAll('wbr')) br.remove();
  for (const band of Array.from(lines.children) as HTMLElement[]) {
    const height = band === lines.lastElementChild && terminal ? terminal.end : advance;
    band.dataset.hwpBottomLine = 'true';
    band.style.display = 'block';
    band.style.lineHeight = band.style.height = height + 'px';
    if (band.previousElementSibling) band.style.textIndent = '0';
  }
  const original = [...p.childNodes];
  const restore = () => p.replaceChildren(...original);
  p.replaceChildren(lines);
  if (p.textContent !== text || !horizontalInkFits(p, range, bounds, scale)) { restore(); return; }
  return restore;
}

/** Use the source's soft lines only in detached print output. Keep the
 * editable paragraphs intact and recheck the above/below wrap after sizing. */
export function layoutHwpBottomTableLines(root: HTMLElement) {
  for (const table of root.querySelectorAll<HTMLTableElement>('table.table-overlay-active[data-table-anchor]')) {
    if (!tableAnchor(table.dataset.tableAnchor)?.avoidText || table.rows.length !== 1 ||
        table.rows[0].cells.length !== 1) continue;
    const content = table.closest<HTMLElement>('.print-content');
    if (!content || content.querySelectorAll('table[data-table-anchor]').length !== 1) continue;
    const cell = table.rows[0].cells[0];
    const restore = [];
    for (const p of cell.querySelectorAll<HTMLElement>(':scope > p[data-hwp-source-wrap]')) {
      const undo = paintLines(p, cell);
      if (undo) restore.push(undo);
    }
    if (!restore.length) continue;
    layoutTableAnchors(content);
    if (!table.classList.contains('table-overlay-active')) {
      for (const undo of restore) undo();
      layoutTableAnchors(content);
    }
  }
}
