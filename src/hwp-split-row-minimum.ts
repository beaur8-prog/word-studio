import { parseHwpTableContinuation } from './hwp-table-continuation';
import type { JSONContent } from '@tiptap/core';
import { hwpWrapFingerprint } from './hwp-text-advances';
import { matchingSplitNestedTable, splitParagraphLiteral, validSplitNestedTable, type HwpSplitNestedTable } from './hwp-split-nested-table';

export const hwpSplitRowMinimumAttribute = 'data-hwp-split-row-minimum';

export type HwpSplitRowMinimum = {
  height: number;
  fragment: number;
  widths: number[];
  fingerprint: string;
  nested?: HwpSplitNestedTable;
  parts?: [number, number];
};

export function parseHwpSplitRowMinimum(value: unknown): HwpSplitRowMinimum | undefined {
  if (typeof value !== 'string' || value.length > 240) return;
  try {
    const { height, fragment, widths, fingerprint, nested, parts } = JSON.parse(value);
    if (Number.isFinite(height) && height > 0 && height <= 2000 &&
        Number.isFinite(fragment) && fragment > 0 && fragment < height &&
        Array.isArray(widths) && widths.length > 0 && widths.length <= 12 &&
        widths.every(n => Number.isFinite(n) && n > 0 && n <= 10000) &&
        typeof fingerprint === 'string' && /^[0-9a-f]{16}$/.test(fingerprint) &&
        (nested === undefined || validSplitNestedTable(nested, widths.length)) &&
        (parts === undefined || !nested && widths.length === 2 && Array.isArray(parts) && parts.length === 2 &&
          parts.every(h => Number.isFinite(h) && h > 0 && h <= 2000) && Math.min(...parts) === fragment &&
          Math.abs(parts[0] + parts[1] - height) <= .15 * height))
      return { height, fragment, widths, fingerprint, ...(nested && { nested }), ...(parts && { parts }) };
  } catch { /* Invalid optional metadata leaves the standard row height in effect. */ }
}

export function splitRowPartsForBody(proof: HwpSplitRowMinimum | undefined, continuation: unknown, bodyHeight: number) {
  if (!Number.isFinite(bodyHeight) || !proof?.parts || proof.parts.some(h => h >= bodyHeight)) return;
  const frame = parseHwpTableContinuation(continuation);
  if (frame && Math.abs(frame.bodyHeight - bodyHeight) <= .2 && frame.cells.length === proof.widths.length)
    return proof.parts;
}

export function splitRowTailHeight([head, tail]: [number, number], available: number) {
  return Math.max(tail, head + tail - available);
}

// Word stores the smallest fragment as the row minimum. For the printed
// layout of a verified two-page row, the original two heights are a better
// guide than subtracting a reflowed head from the unbroken row minimum.
export function measuredSplitRowParts(row: HTMLTableRowElement, bodyHeight: number) {
  if (!row.dataset.hwpSplitRowMinimum || row.dataset.rowSplit !== 'allow' || row.dataset.wordRowRule === 'exact' ||
      row.cells.length !== 2 || !row.style.height.endsWith('px')) return;
  const proof = parseHwpSplitRowMinimum(row.dataset.hwpSplitRowMinimum);
  if (!proof?.parts || Math.abs(parseFloat(row.style.height) - proof.height) > .1) return;
  const table = row.closest('table');
  if (!table || !splitRowPartsForBody(proof, table.dataset.hwpTableContinuation, bodyHeight) ||
      table.rows[0]?.cells.length !== 2 || ![...table.rows[0].cells].every(c => c.tagName === 'TH') ||
      table.closest('td,th,[data-column-count]') || row.querySelector('table,br,img,svg,[data-docx-tab],[data-note-reference],[data-document-field]')) return;
  const literals: string[][] = [];
  for (const [i, cell] of [...row.cells].entries()) {
    if (cell.tagName !== 'TD' || cell.rowSpan !== 1 || cell.colSpan !== 1 ||
        Math.abs(cell.getBoundingClientRect().width - proof.widths[i]) > 1 ||
        !cell.children.length || [...cell.children].some(child => child.tagName !== 'P')) return;
    literals.push([...cell.children].map(p => p.textContent ?? ''));
  }
  if (hwpWrapFingerprint(JSON.stringify(literals)) === proof.fingerprint) return proof.parts;
}

/** Recheck the ungapped cell order, live column widths and paragraphs before
 * projecting an authored whole-row minimum onto its shortest source fragment. */
export function matchingHwpSplitRow(row: JSONContent, columnTwips: readonly number[], minimum: number) {
  const proof = parseHwpSplitRowMinimum(row.attrs?.hwpSplitRowMinimum);
  if (!proof || row.attrs?.rowSplit !== 'allow' || row.attrs.wordRowRule === 'exact' ||
      Math.abs(proof.height - minimum) > .1 || row.content?.length !== proof.widths.length ||
      columnTwips.length !== proof.widths.length) return;
  const text: string[][] = [];
  for (const [i, cell] of row.content.entries()) {
    if (cell.type !== 'tableCell' || Number(cell.attrs?.rowspan ?? 1) !== 1 ||
        Number(cell.attrs?.colspan ?? 1) !== 1 || Math.abs(columnTwips[i] / 15 - proof.widths[i]) > 1 ||
        !cell.content?.length) return;
    const paragraphs: string[] = [];
    if (proof.nested?.cell === i && proof.nested.block >= cell.content.length) return;
    for (const [block, p] of cell.content.entries()) {
      if (proof.nested?.cell === i && proof.nested.block === block) {
        if (!matchingSplitNestedTable(p, proof.nested)) return;
        paragraphs.push('');
        continue;
      }
      const literal = splitParagraphLiteral(p);
      if (literal === undefined) return;
      paragraphs.push(literal);
    }
    text.push(paragraphs);
  }
  return hwpWrapFingerprint(JSON.stringify(text)) === proof.fingerprint ? proof : undefined;
}
