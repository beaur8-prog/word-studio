import { cssPixels } from './hwp-cell-line';
import { hwpWrapFingerprint } from './hwp-text-advances';

export const hwpIntactRowAttribute = 'data-hwp-intact-top-row';

export type HwpIntactRow = {
  height: number;
  widths: number[];
  fingerprint: string;
  groupHeight?: number;
};

export function parseHwpIntactRow(value: unknown): HwpIntactRow | undefined {
  if (typeof value !== 'string' || value.length > 220) return;
  try {
    const { height, widths, fingerprint, groupHeight } = JSON.parse(value);
    if (Number.isFinite(height) && height > 0 && height <= 2000 && Array.isArray(widths) &&
        widths.length >= 2 && widths.length <= 6 &&
        widths.every(width => Number.isFinite(width) && width > 0 && width <= 10000) &&
        typeof fingerprint === 'string' && /^[0-9a-f]{16}$/.test(fingerprint) &&
        (groupHeight === undefined || (Number.isFinite(groupHeight) && groupHeight > height && groupHeight <= 2000)))
      return { height, widths, fingerprint, ...(groupHeight !== undefined && {groupHeight}) };
  } catch { /* The row can still use its ordinary split permission. */ }
}

/** The original row was intact. Only use that placement while the editable
 * row still has the same text and fits the measured source geometry. */
export function matchesHwpIntactTopRow(row: HTMLTableRowElement, height: number, scale: number) {
  const proof = parseHwpIntactRow(row.getAttribute(hwpIntactRowAttribute));
  const minimum = cssPixels(row.style.height);
  if (!proof || proof.groupHeight !== undefined || row.dataset.rowSplit !== 'allow' || row.dataset.wordRowRule === 'exact' || minimum === null ||
      Math.abs(height - proof.height) > .2 || Math.abs(minimum - proof.height) > .16 ||
      row.cells.length !== proof.widths.length ||
      row.querySelector('img,table,svg,br:not(.ProseMirror-trailingBreak),[data-note-reference],[data-document-field],[data-document-textbox]')) return false;
  const text: string[][] = [];
  for (const [index, cell] of [...row.cells].entries()) {
    if (cell.tagName !== 'TD' || cell.rowSpan !== 1 || cell.colSpan !== 1 ||
        Math.abs(cell.getBoundingClientRect().width / scale - proof.widths[index]) > .75 ||
        cell.style.verticalAlign !== 'top') return false;
    const paragraphs = [...cell.children].filter(block => !block.classList.contains('ProseMirror-widget'));
    if (!paragraphs.length || paragraphs.some(block => block.tagName !== 'P')) return false;
    text.push(paragraphs.map(block => block.textContent ?? ''));
  }
  return hwpWrapFingerprint(JSON.stringify(text)) === proof.fingerprint;
}

/** Keep the two rows together only while their editable cells still describe
 * the same native group. A taller edit resumes ordinary CELL pagination. */
export function matchesHwpIntactMerge(rows: readonly HTMLTableRowElement[], height: number, scale: number) {
  if (rows.length !== 2 || !rows[0].hasAttribute(hwpIntactRowAttribute)) return false;
  const proof = parseHwpIntactRow(rows[0].getAttribute(hwpIntactRowAttribute));
  if (!proof?.groupHeight || Math.abs(height - proof.groupHeight) > .75 ||
      Math.abs(rows[0].getBoundingClientRect().height / scale - proof.height) > .75 ||
      rows[0].cells.length !== proof.widths.length || rows[1].cells.length !== proof.widths.length - 1 ||
      [...rows[0].cells].filter(cell => cell.rowSpan === 2).length !== 1) return false;
  const stories = [];
  for (const [i,row] of rows.entries()) {
    if (row.dataset.rowSplit !== 'allow' || row.dataset.wordRowRule === 'exact' ||
        row.querySelector('img,table,svg,br:not(.ProseMirror-trailingBreak),[data-note-reference],[data-document-field],[data-document-textbox]')) return false;
    const cells = [];
    for (const [column,cell] of [...row.cells].entries()) {
      if (cell.tagName !== 'TD' || cell.colSpan !== 1 || cell.rowSpan > (i ? 1 : 2) ||
          !i && Math.abs(cell.getBoundingClientRect().width / scale - proof.widths[column]) > .75) return false;
      const blocks = [...cell.children].filter(block => !block.classList.contains('ProseMirror-widget'));
      if (!blocks.length || blocks.some(block => block.tagName !== 'P')) return false;
      cells.push([cell.rowSpan, ...blocks.map(p => p.textContent ?? '')]);
    }
    stories.push(cells);
  }
  return hwpWrapFingerprint(JSON.stringify(stories)) === proof.fingerprint;
}
