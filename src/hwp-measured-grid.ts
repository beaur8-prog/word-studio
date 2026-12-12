import type { Attributes } from '@tiptap/core';
import { hwpNativeGridAttribute, parseHwpNativeGrid } from './hwp-native-grid';

export const measuredGridAttribute = 'data-hwp-measured-grid';

// Widths are in DOCX twips. The recorded body width distinguishes an
// authored overhang into the paper margin from a later, narrower section.
export function measuredGridFits(value: unknown, total: number, available: number): boolean {
  if (typeof value !== 'string' || !/^[1-9]\d{0,5} [1-9]\d{0,5}(?: (?:0|[1-9]\d{0,4}))?$/.test(value)) return false;
  const [table, body, origin = 0] = value.split(' ').map(Number);
  return origin <= body && table <= 31680 && body <= 31680 && Math.abs(total - table) < .01 && Math.abs(available - body) <= 2;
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


// The HWP cursor sits on the source grid line. In a collapsed CSS table,
// that line can be inside the outer box by half the winning border.
// Measure it after layout, while the editable widths and indent still agree.
function measuredGridInset(table: HTMLTableElement): number {
  const measured = table.getAttribute(measuredGridAttribute);
  if (!validMeasuredGrid(measured)) return 0;
  const origin = measured.split(' ')[2];
  if (origin === undefined || table.dataset.tableAnchor || table.closest('td,th,[data-column-count]')) return 0;
  const native = parseHwpNativeGrid(table.getAttribute(hwpNativeGridAttribute));
  if (!native) return 0;
  const columns = [...table.querySelectorAll<HTMLTableColElement>(':scope > colgroup > col')];
  const widths = columns.map(col => col.style.width.endsWith('px') ? parseFloat(col.style.width) : NaN);
  if (widths.length !== native[1].length || widths.some(w => !Number.isFinite(w)) ||
      native[2].some(([start, span, size]) =>
        Math.abs(widths.slice(start, start + span).reduce((sum, w) => sum + w, 0) * 75 - size) > 5.01)) return 0;
  const parent = table.parentElement;
  const flow = parent?.classList.contains('tableWrapper') ? parent.parentElement : parent;
  const paper = flow?.closest<HTMLElement>('.print-page,.document-section-content,.document-stack');
  const cell = table.rows[0]?.cells[0];
  if (!paper || !flow?.matches('.print-content,.section-editable,.tiptap') || !cell) return 0;
  const tableStyle = getComputedStyle(table);
  if (tableStyle.direction !== 'ltr' || tableStyle.borderCollapse !== 'collapse') return 0;
  const scale = paper.getBoundingClientRect().width / parseFloat(getComputedStyle(paper).width);
  if (!(scale > 0)) return 0;
  const flowStyle = getComputedStyle(flow);
  const bodyX = flow.getBoundingClientRect().left + scale * (parseFloat(flowStyle.paddingLeft) + parseFloat(flowStyle.borderLeftWidth));
  const x = table.getBoundingClientRect().left;
  const prior = parseFloat(table.style.getPropertyValue('--hwp-grid-origin-shift')) || 0;
  if (Math.abs((x - bodyX) / scale - prior - Number(origin) / 15) > .16) return 0;
  return Math.max(0, (cell.getBoundingClientRect().left - x) / scale);
}

export function alignHwpMeasuredGrid(table: HTMLTableElement) {
  if (!table.hasAttribute(measuredGridAttribute) && !table.hasAttribute('data-hwp-grid-origin-active')) return;
  const inset = measuredGridInset(table);
  if (inset > 0) {
    table.style.setProperty('--hwp-grid-origin-shift', `${-inset}px`);
    table.setAttribute('data-hwp-grid-origin-active', '');
  } else if (table.hasAttribute('data-hwp-grid-origin-active')) {
    table.removeAttribute('data-hwp-grid-origin-active');
    table.style.removeProperty('--hwp-grid-origin-shift');
  }
}
