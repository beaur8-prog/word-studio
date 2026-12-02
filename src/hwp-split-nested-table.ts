import type { JSONContent } from '@tiptap/core';
import { hwpWrapFingerprint } from './hwp-text-advances';

export type HwpSplitNestedTable = {
  cell: number; block: number; hash: string; heights: number[]; after: number;
};

export function validSplitNestedTable(proof: HwpSplitNestedTable | null, cellCount: number): boolean {
  return !!proof && Number.isSafeInteger(proof.cell) && proof.cell >= 0 && proof.cell < cellCount &&
    Number.isSafeInteger(proof.block) && proof.block >= 0 && typeof proof.hash === 'string' &&
    /^[0-9a-f]{16}$/.test(proof.hash) && Array.isArray(proof.heights) && proof.heights.length > 0 &&
    proof.heights.length <= 12 && proof.heights.every(h => Number.isFinite(h) && h > 0 && h <= 2000) &&
    Number.isFinite(proof.after) && proof.after >= 0 && proof.after <= 2000;
}

export type SplitNestedCell = [rowSpan: number, colSpan: number, widths: number[], paragraphs: string[]];

export function splitParagraphLiteral(p: JSONContent) {
  if (p.type !== 'paragraph') return;
  let literal = '';
  for (const part of p.content ?? []) {
    if (part.type === 'text' && typeof part.text === 'string') literal += part.text;
    else if (part.type === 'documentTab') literal += '\t';
    else if (part.type === 'hardBreak') literal += '\n';
    else return;
  }
  return literal;
}

export function matchingSplitNestedTable(table: JSONContent, proof: HwpSplitNestedTable) {
  if (proof.heights.length !== 1 || table.type !== 'table' || table.content?.length !== 1 ||
      table.attrs?.tableAnchor || table.attrs?.cellTablePosition ||
      table.attrs?.wordTableLayout === 'autofit' || table.attrs?.wordTableWidthAuto) return false;
  const margin = table.attrs?.tableSpacing;
  if (typeof margin !== 'string' || !/^\d+(?:\.\d+)?px$/.test(margin) ||
      Math.abs(parseFloat(margin) - proof.after) > 1 / 15 + .001) return false;
  const rows: SplitNestedCell[][] = [];
  for (const [i, row] of table.content.entries()) {
    const height = row.attrs?.rowHeight;
    // A round trip converts the grid minimum to twips after cell inset and
    // border subtraction. Retain one twip of tolerance when reading it back.
    if (row.type !== 'tableRow' || typeof height !== 'number' || !Number.isFinite(height) ||
        Math.abs(height - proof.heights[i]) > 1 / 15 + .001 || row.attrs?.wordRowRule === 'exact' ||
        !row.content?.length || row.content.length > 32) return false;
    const cells: SplitNestedCell[] = [];
    for (const c of row.content) {
      if (c.type !== 'tableCell' || !c.content?.length) return false;
      const { rowspan = 1, colspan = 1, colwidth } = c.attrs ?? {};
      if (!Array.isArray(colwidth) || colwidth.length !== colspan) return false;
      const paragraphs: string[] = [];
      for (const p of c.content) {
        const text = splitParagraphLiteral(p);
        if (text === undefined) return false;
        paragraphs.push(text);
      }
      cells.push([rowspan, colspan, colwidth, paragraphs]);
    }
    rows.push(cells);
  }
  return hwpWrapFingerprint(JSON.stringify(rows)) === proof.hash;
}
