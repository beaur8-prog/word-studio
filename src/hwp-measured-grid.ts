import type { Attributes } from '@tiptap/core';

export const measuredGridAttribute = 'data-hwp-measured-grid';

// Widths are in DOCX twips. The recorded body width distinguishes an
// authored overhang into the paper margin from a later, narrower section.
export function measuredGridFits(value: unknown, total: number, available: number): boolean {
  if (typeof value !== 'string' || !/^[1-9]\d{0,5} [1-9]\d{0,5}$/.test(value)) return false;
  const [table, body] = value.split(' ').map(Number);
  return table <= 31680 && body <= 31680 && Math.abs(total - table) < .01 && Math.abs(available - body) <= 2;
}

export function validMeasuredGrid(value: unknown): value is string {
  if (typeof value !== 'string') return false;
  const [table, body] = value.split(' ').map(Number);
  return measuredGridFits(value, table, body);
}

export function measuredCellAttributes(parent: Attributes): Attributes {
  const existing = parent.colwidth;
  return {...parent, colwidth: {...existing, parseHTML: (cell: HTMLElement) => {
    const attr = cell.getAttribute('colwidth');
    if (attr?.includes('.') && cell.closest('table')?.hasAttribute(measuredGridAttribute)) {
      const parts = attr.split(',');
      if (parts.length === (Number(cell.getAttribute('colspan')) || 1) && parts.length <= 1000 &&
          parts.every(part => /^\d{1,4}(?:\.\d{1,17})?$/.test(part) && Number(part) >= 1))
        return parts.map(Number);
    }
    return existing.parseHTML?.(cell);
  }}};
}
