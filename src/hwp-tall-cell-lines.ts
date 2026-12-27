import { tableAnchor } from './table-anchor-data';
import { documentScale } from './document-scale';
import { horizontalInkFits, insertSourceBreaks, sourceLineBoundaries } from './hwp-source-cell-lines';
import { hwpWrapFingerprint, normalizeHwpWrapText, parseHwpSourceWrap } from './hwp-text-advances';
import { paragraphLineOffsets } from './paragraph-fragments';

type Measurement = { width: number; cuts?: number[] };

// In a row taller than the paper, losing even one line of a list moves
// subsequent text onto earlier pages. A nested table has its own flow.
// Measure only unchanged plain paragraphs in a verified cell.
export function tallCellBreaks(p: HTMLElement, paperHeight: number, prior?: Measurement) {
  const cell = p.parentElement, row = cell?.parentElement;
  if (!(cell instanceof HTMLTableCellElement) || cell.tagName !== 'TD' || !(row instanceof HTMLTableRowElement) ||
      cell.rowSpan !== 1 || cell.colSpan !== 1 ||
      // A split-row minimum already fits the physical first and last
      // fragments. Its import-only grid flag need not survive in DOCX.
      row.hasAttribute('data-hwp-split-row-minimum') ||
      row.dataset.rowSplit !== 'allow' || row.dataset.wordRowRule === 'exact' ||
      row.parentElement?.closest('td,th') || cell.querySelector('table') ||
      p.dataset.hwpCellLine || p.querySelector('img,svg,a,sup,sub,[data-note-reference],[data-document-field],' +
        '[data-docx-tab],[data-word-overlap],[style*="--word-character-scale"],br:not([data-hwp-editor-break])')) return;
  const proof = parseHwpSourceWrap(p.dataset.hwpSourceWrap), text = p.textContent || '';
  if (!proof?.cellWidth || proof.ends.length < 2 || proof.ends.length > 10 ||
      hwpWrapFingerprint(text) !== proof.fingerprint || normalizeHwpWrapText(text).length !== proof.ends.at(-1)) return;
  // A paragraph-anchored form may be a single cell flowing over many
  // sheets. Its row minimum contains just padding. Use the live height,
  // and require the source hanging indent and measured two-line wrap.
  if (row.cells.length === 1) {
    const table = row.closest('table'), anchor = tableAnchor(table?.dataset.tableAnchor);
    if (!table || table.rows.length !== 1 || anchor?.reference !== 'paragraph' || anchor.wrap || anchor.overlay ||
        !(parseFloat(p.style.textIndent) < 0 && Math.abs(parseFloat(p.style.marginLeft) + parseFloat(p.style.textIndent)) < .2) ||
        proof.ends.length !== 2 || !(paperHeight > 0 && row.getBoundingClientRect().height > paperHeight * documentScale(row))) return;
  } else if (row.dataset.hwpGridRow !== 'true' || !row.style.height.endsWith('px') ||
      !(paperHeight > 0 && parseFloat(row.style.height) > paperHeight)) return;
  const css = getComputedStyle(p), pitch = parseFloat(css.lineHeight), style = getComputedStyle(cell);
  const scale = documentScale(cell), box = p.getBoundingClientRect(), outer = cell.getBoundingClientRect();
  const width = box.width / scale;
  const tolerance = parseFloat(style.borderLeftWidth) + parseFloat(style.borderRightWidth) + .05 + 1 / 15;
  if (css.transform !== 'none' || !(pitch > 0) || Math.abs(outer.width / scale - proof.cellWidth.outer) > tolerance ||
      Math.abs(width - proof.cellWidth.text) > tolerance) return;
  if (prior && Math.abs(prior.width - width) < 1 / 64) return prior;
  const result: Measurement = { width };
  const lines = proof.ends.length;
  // Existing break widgets and pagination spacers belong to a previous
  // view and have no place in the measurement or in the DOCX.
  const decorated = p.querySelector('[data-hwp-editor-break],.pagination-cell-gap');
  if (!decorated && Math.abs(box.height / scale - pitch * (lines - 1)) > .4) return result;
  const host = document.createElement('div');
  host.className = 'tiptap';
  host.style.cssText = 'position:fixed;left:-50000px;top:0;visibility:hidden;pointer-events:none;padding:0;width:' +
    width + 'px';
  const copy = p.cloneNode(true) as HTMLElement;
  if (decorated) for (const mark of copy.querySelectorAll('[data-hwp-editor-break],.pagination-cell-gap')) mark.remove();
  copy.style.width = width + 'px'; copy.style.margin = '0';
  copy.style.wordBreak = css.wordBreak; copy.style.whiteSpace = css.whiteSpace;
  copy.style.overflowWrap = css.overflowWrap; copy.style.lineHeight = pitch + 'px';
  host.append(copy); document.body.append(host);
  try {
    if (copy.textContent !== text || paragraphLineOffsets(copy).length + 2 !== lines) return result;
    const boundaries = sourceLineBoundaries(copy, proof.ends.slice(0, -1));
    if (!boundaries) return result;
    const cuts = boundaries.slice(1, -1).map(b => b.offset), range = document.createRange();
    insertSourceBreaks(boundaries, range);
    const offsets = paragraphLineOffsets(copy);
    const left = copy.getBoundingClientRect().left - (box.left - outer.left) / scale;
    if (Math.abs(copy.getBoundingClientRect().height - lines * pitch) < .4 &&
        offsets.length === cuts.length && offsets.every((offset, i) => offset === cuts[i] + 1 + i) &&
        horizontalInkFits(copy, range, { left, right: left + outer.width / scale })) result.cuts = cuts;
    return result;
  } finally { host.remove(); }
}

export function layoutTallCellBreaks(table: HTMLTableElement, paperHeight: number) {
  for (const p of table.querySelectorAll<HTMLParagraphElement>(
      ':is(tr[data-hwp-grid-row],table[data-table-anchor] > tbody > tr:only-child)[data-row-split="allow"] > td > p[data-hwp-source-wrap]:not([data-hwp-cell-line])')) {
    if (p.closest('table') !== table || !tallCellBreaks(p, paperHeight)?.cuts) continue;
    const proof = parseHwpSourceWrap(p.dataset.hwpSourceWrap)!;
    const boundaries = sourceLineBoundaries(p, proof.ends.slice(0, -1));
    if (boundaries) insertSourceBreaks(boundaries, document.createRange());
  }
}
