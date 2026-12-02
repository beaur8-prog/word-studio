import type { HwpDocument } from '@rhwp/core';
import { hwpWrapFingerprint } from '../hwp-text-advances';
import type { HwpSplitNestedTable, SplitNestedCell } from '../hwp-split-nested-table';
import { hwpTableGrid } from './table-grid';

/** A control-only paragraph may be represented by one inline editable table.
 * Bind its position and complete nested grid to the same paint witness. */
export function sourceSplitNestedTable(doc: HwpDocument, section: number, paragraph: number, control: number,
  cellIndices: number[], literals: string[][]): HwpSplitNestedTable | null | undefined {
  if (!literals.some(cell => cell.includes(''))) return;
  try {
    let witness: HwpSplitNestedTable | undefined;
    for (const [col, blocks] of literals.entries()) for (const [block, text] of blocks.entries()) {
      const owner = { controlIndex: control, cellIndex: cellIndices[col], cellParaIndex: block };
      const metric = JSON.parse(doc.getParagraphLineMetrics(section, paragraph, JSON.stringify([owner])));
      if (metric.controlCount === 0) continue;
      if (witness || text !== '' || blocks.length < 2 || !metric.stored || metric.controlCount !== 1 ||
          metric.tables?.length !== 1 || metric.tables[0].inline !== true || metric.lines?.length !== 1) return;
      const table = metric.tables[0];
      const address = (cellIndex: number, cellParaIndex = 0) => JSON.stringify([owner,
        { controlIndex: table.index, cellIndex, cellParaIndex }]);
      const first = address(0);
      const dims = JSON.parse(doc.getTableDimensionsByPath(section, paragraph, first));
      // A reduced outer minimum can strand the heading of a multirow
      // nested table on the preceding page in Word.
      if (dims.rowCount > 1) return null;
      if (dims.rowCount !== 1 || !(dims.colCount > 0 && dims.colCount <= 32 &&
          dims.cellCount > 0 && dims.cellCount <= dims.colCount)) return;
      const cells = Array.from({ length: dims.cellCount }, (_, index) => ({ index,
        ...JSON.parse(doc.getCellInfoByPath(section, paragraph, address(index))),
        ...JSON.parse(doc.getCellPropertiesByPath(section, paragraph, first, index)),
      })).sort((a, b) => a.row - b.row || a.col - b.col);
      const widths = hwpTableGrid(cells, 'col', dims.colCount).map(w => Math.max(1, Math.round(w)));
      const heights = hwpTableGrid(cells, 'row', dims.rowCount);
      const rows: SplitNestedCell[][] = Array.from({ length: dims.rowCount }, () => []);
      for (const c of cells) {
        const count = doc.getCellParagraphCountByPath(section, paragraph, address(c.index));
        if (c.isHeader || !Number.isSafeInteger(count) || count < 1) return;
        const paragraphs: string[] = [];
        for (let p = 0; p < count; p++) {
          const path = address(c.index, p);
          if (JSON.parse(doc.getParagraphLineMetrics(section, paragraph, path)).controlCount !== 0) return;
          paragraphs.push(doc.getTextInCellByPath(section, paragraph, path, 0, 0xffffffff));
        }
        rows[c.row].push([c.rowSpan, c.colSpan, widths.slice(c.col, c.col + c.colSpan), paragraphs]);
      }
      const after = Math.round((Math.max(0,table.outerBottom) + Math.max(0,metric.lines[0].spacing)) * 100) / 100;
      witness = { cell: col, block, hash: hwpWrapFingerprint(JSON.stringify(rows)), heights, after };
    }
    return witness;
  } catch { /* Missing native control or grid data leaves the original height in effect. */ }
}
