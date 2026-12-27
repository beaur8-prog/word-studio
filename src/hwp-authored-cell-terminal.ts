import { parseHwpCellLine } from './hwp-cell-line';
import { cellLineInk, layoutHwpCellLines, measureHwpTerminal, terminalTolerance } from './hwp-cell-line-metrics';

/** Compensate for a browser's extra text strut only in a print copy. Text,
 * sizing, padding and the authored row minimum stay in the editable model. */
export function layoutHwpAuthoredCellTerminals(table: HTMLTableElement) {
  const candidates = [...table.querySelectorAll<HTMLParagraphElement>('td > p[data-hwp-cell-line^="2 "]')];
  if (!candidates.length) return;
  const mergedRows = new Set<HTMLTableRowElement>(), rows = Array.from(table.rows);
  for (const [index, row] of rows.entries()) for (const cell of row.cells) {
    if (cell.rowSpan > 1) for (const merged of rows.slice(index, index + cell.rowSpan)) mergedRows.add(merged);
  }
  const range = document.createRange();
  layoutHwpCellLines(table);
  const measured = candidates.flatMap(p => {
    const line = parseHwpCellLine(p.dataset.hwpCellLine);
    if (!line || p.closest('table') !== table) return [];
    const measurement = measureHwpTerminal(p, line, range);
    if (!measurement || measurement.centered && mergedRows.has(measurement.row)) return [];
    return [{ p, ...measurement }];
  });
  for (const item of measured) item.p.style.height = `${item.end}px`;
  const rejected = new Set(measured.filter(({ p, cell, minimum, ink }) => {
    const size = cell.getBoundingClientRect(), actual = cellLineInk(p, size, range);
    return size.height < minimum - terminalTolerance || actual.length !== ink.length ||
      actual.some((r, index) => r[0] < -.5 || r[1] < -.5 || r[2] > size.width + .5 || r[3] > size.height - .5 ||
        r.some((value, edge) => Math.abs(value - ink[index][edge]) > terminalTolerance));
  }));
  // Two centered cells can affect the same row height. Keep their geometry
  // together if any trial in that row changes the previously measured ink.
  const centeredRows = new Set(measured.filter(item => item.centered).map(item => item.row));
  const rejectedRows = new Set([...rejected].map(item => item.row).filter(row => centeredRows.has(row)));
  for (const item of measured) if (rejected.has(item) || rejectedRows.has(item.row)) item.p.style.removeProperty('height');
}
