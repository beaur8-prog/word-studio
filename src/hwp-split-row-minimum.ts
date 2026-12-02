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
};

export function parseHwpSplitRowMinimum(value: unknown): HwpSplitRowMinimum | undefined {
  if (typeof value !== 'string' || value.length > 240) return;
  try {
    const { height, fragment, widths, fingerprint, nested } = JSON.parse(value);
    if (Number.isFinite(height) && height > 0 && height <= 2000 &&
        Number.isFinite(fragment) && fragment > 0 && fragment < height &&
        Array.isArray(widths) && widths.length > 0 && widths.length <= 12 &&
        widths.every(n => Number.isFinite(n) && n > 0 && n <= 10000) &&
        typeof fingerprint === 'string' && /^[0-9a-f]{16}$/.test(fingerprint) &&
        (nested === undefined || validSplitNestedTable(nested, widths.length)))
      return { height, fragment, widths, fingerprint, ...(nested && { nested }) };
  } catch { /* Invalid optional metadata leaves the standard row height in effect. */ }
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
