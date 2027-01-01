import { wordLayoutOptions } from './word-trailing-spaces';
import { withoutEditorReflow } from './editor-layout-task';
import { generateHTML } from '@tiptap/core';
import type { JSONContent } from '@tiptap/core';
import { measureHwpQuestionPair } from './hwp-question-pair';
import { editorExtensions } from './extensions';
import { createPrintLayout } from './print-layout';
import type { StudioDocument } from './types';
import { activeHwpCellLine, hwpCellAdvance, hwpCellFont, type HwpAuthoredCellTerminal } from './hwp-cell-line';
import { hwpCellHasMultipleLines } from './hwp-cell-line-metrics';
import { activeHwpBodyLine } from './hwp-body-line';
import { hwpWrapFingerprint } from './hwp-text-advances';
import { cellTablePosition } from './cell-table-position';
import { tableAnchor } from './table-anchor-data';
import { hwpCellRasterFillAttribute, parseHwpCellRasterFill } from './hwp-cell-raster-fill';

/** At a half twip either integer is equally close to the imported tracking.
 * When rounding both runs upwards breaks an authored line, use the other
 * nearest value on one existing run, after checking the actual printed fit. */
export function fitCellRunTracking(node: JSONContent, p: HTMLElement, source: HwpAuthoredCellTerminal,
  result: WeakMap<JSONContent, number>) {
  const runs = node.content;
  if (runs?.length !== 2 || p.children.length !== 2 || runs.some(r => r.type !== 'text' || !r.text?.trim())) return;
  const spans = Array.from(p.children);
  if (!spans.every((s): s is HTMLSpanElement => s instanceof HTMLSpanElement && !s.children.length)) return;
  const [first, second] = spans;
  const tracking = first.style.letterSpacing;
  if (!tracking.endsWith('px') || tracking !== second.style.letterSpacing ||
      first.style.fontFamily === second.style.fontFamily || first.style.fontSize !== second.style.fontSize ||
      !runs.every((r,i) => r.text === spans[i].textContent &&
        r.marks?.find(m => m.type === 'textStyle')?.attrs?.letterSpacing === tracking)) return;
  const twips = parseFloat(tracking) * 15, upper = Math.round(twips);
  if (!(twips < 0 && Math.abs(upper - twips - .5) < .000001) ||
      hwpWrapFingerprint(p.textContent || '') !== source.text) return;
  const cell = p.parentElement;
  if (!(cell instanceof HTMLTableCellElement) || cell.children.length !== 1 ||
      cell.colSpan !== 1 || cell.rowSpan !== 1) return;
  const box = cell.getBoundingClientRect();
  if (Math.abs(box.width - source.width) > 1 || hwpCellHasMultipleLines(p)) return;
  const range = document.createRange();
  range.selectNodeContents(p);
  const ink = range.getBoundingClientRect(), line = p.getBoundingClientRect();
  if (line.right - ink.right > (p.textContent?.length || 0) / 30 + .12) return;
  const roundedRun = first.textContent!.length <= second.textContent!.length ? 0 : 1;
  try {
    first.style.letterSpacing = second.style.letterSpacing = upper / 20 + 'pt';
    if (!hwpCellHasMultipleLines(p)) return;
    spans[roundedRun].style.letterSpacing = (upper - 1) / 20 + 'pt';
    const projected = range.getBoundingClientRect();
    if (!hwpCellHasMultipleLines(p) && projected.left >= box.left && projected.right <= box.right)
      result.set(runs[roundedRun], upper - 1);
  } finally {
    first.style.letterSpacing = second.style.letterSpacing = tracking;
  }
}

/** Measure export geometry against print's current table/column widths and
 * loaded fonts. A wrapped cell uses its full native advance. A nested table
 * pair uses standard cell-relative anchors only while its rendered fit holds. */
export async function measureHwpExportLayout(doc: StudioDocument, interactive = false) {
  const nodes: JSONContent[] = [], tables: JSONContent[] = [], pairs: JSONContent[] = [], filledCells: JSONContent[] = [];
  const heights = new WeakMap<JSONContent, number>(), positionedPairs = new WeakSet<JSONContent>();
  const rasterCells = new WeakMap<JSONContent, { width: number; height: number; paragraphOffset: number }>();
  const runTracking = new WeakMap<JSONContent, number>();
  const questionPairs = new WeakSet<JSONContent>();
  const pageReferences=new Map<string,string>();
  let hasPageReferences=false;
  const result = { heights, positionedPairs, rasterCells, runTracking, questionPairs, pageReferences };
  const walk = (node: JSONContent) => {
    if(node.type==='referenceField' && /^PAGEREF /i.test(node.attrs?.code))hasPageReferences=true;
    const body = activeHwpBodyLine(node.attrs);
    if (activeHwpCellLine(node.attrs) || body?.terminalPage || body?.terminalColumn || body?.questionPair || body?.columnFit) nodes.push(node);
    if (node.type === 'table' && tableAnchor(node.attrs?.tableAnchor)?.overlay) tables.push(node);
    if (node.type === 'table' && cellTablePosition(node.attrs?.cellTablePosition)) pairs.push(node);
    if (node.type === 'tableCell' && parseHwpCellRasterFill(node.attrs?.hwpCellRasterFill)) filledCells.push(node);
    node.content?.forEach(walk);
  };
  walk(doc.content);
  if (!nodes.length && !tables.length && !pairs.length && !filledCells.length && !hasPageReferences) return result;
  const root = document.createElement('div'); root.innerHTML = generateHTML(doc.content, editorExtensions);
  const paragraphs = [...root.querySelectorAll<HTMLElement>('[data-hwp-cell-line], [data-hwp-body-line^="8 "], [data-hwp-body-line^="15 "], [data-hwp-body-line^="16 "], [data-hwp-body-line^="17 "]')];
  if (paragraphs.length !== nodes.length) return result;
  const text = paragraphs.map(p => p.textContent);
  paragraphs.forEach((p, i) => p.dataset.hwpExportLine = String(i));
  const floating = [...root.querySelectorAll<HTMLElement>('table[data-table-anchor]')].filter(t => tableAnchor(t.dataset.tableAnchor)?.overlay);
  if (floating.length === tables.length) floating.forEach((t, i) => t.dataset.hwpExportTable = String(i));
  const nested = [...root.querySelectorAll<HTMLElement>('table[data-cell-table-position]')];
  const pairedTables = new Map<Element, number[]>();
  const fills = [...root.querySelectorAll<HTMLElement>(`td[${hwpCellRasterFillAttribute}]`)];
  if (fills.length === filledCells.length) fills.forEach((cell, index) => { cell.dataset.hwpExportRasterCell = String(index); });
  if (nested.length === pairs.length) nested.forEach((table, index) => {
    const owner = table.parentElement?.closest('td');
    if (!owner) return;
    const indices = pairedTables.get(owner) ?? [];
    indices.push(index);
    pairedTables.set(owner, indices);
    table.dataset.hwpExportCellPair = String(index);
  });
  return withoutEditorReflow(async () => {
    // Menu-driven DOCX saves use the same row-group checkpoints as live
    // print. The detached tree stays intact when the renderer yields.
    const layout = await createPrintLayout(root.innerHTML, doc.page, undefined, undefined, {
      ...(hasPageReferences ? wordLayoutOptions(doc):{}),paintHwpCellLines:false,interactive });
    try {
      if(hasPageReferences)for(const anchor of layout.element.querySelectorAll<HTMLElement>('[data-docx-bookmark]')){
        const printed=anchor.closest<HTMLElement>('.print-page')?.dataset.printedNumber;
        if(printed)pageReferences.set(anchor.dataset.docxBookmark!,printed);
      }
      const fragments = new Map<number, HTMLElement[]>();
      for (const cell of layout.element.querySelectorAll<HTMLElement>('[data-hwp-export-raster-cell]')) {
        const index = Number(cell.dataset.hwpExportRasterCell), entries = fragments.get(index) ?? [];
        entries.push(cell);
        fragments.set(index, entries);
      }
      for (const [index, entries] of fragments) {
        const node = filledCells[index], paragraph = entries[0].firstElementChild;
        if (!node || entries.length !== 1 || !paragraph?.matches('p,h1,h2,h3,h4,h5,h6')) continue;
        const { width, height, top } = entries[0].getBoundingClientRect();
        const paragraphOffset = Math.max(0, paragraph.getBoundingClientRect().top - top);
        if (width >= 1 && height >= 1 && width < 10000 && height < 10000 && paragraphOffset <= height)
          rasterCells.set(node, { width, height, paragraphOffset });
      }
      for (const table of layout.element.querySelectorAll<HTMLElement>('table.table-overlay-active[data-hwp-export-table]')) {
        const node = tables[Number(table.dataset.hwpExportTable)];
        if (node) heights.set(node, table.getBoundingClientRect().height);
      }
      const pairFit = new Map<number, boolean>();
      for (const table of layout.element.querySelectorAll<HTMLElement>('table[data-hwp-export-cell-pair]')) {
        const index = Number(table.dataset.hwpExportCellPair);
        const active = table.parentElement?.classList.contains('cell-table-frame') ?? false;
        pairFit.set(index, active && pairFit.get(index) !== false);
      }
      // A rejected fragment of either table retires the pair together.
      // The standard DOCX must not float the other table on its own.
      for (const pair of pairedTables.values()) {
        if (pair.length === 2 && pair.every(index => pairFit.get(index)))
          for (const index of pair) positionedPairs.add(pairs[index]);
      }
      const measured = new Map<number, HTMLElement[]>();
      for (const p of layout.element.querySelectorAll<HTMLElement>('[data-hwp-export-line]')) {
        const index = Number(p.dataset.hwpExportLine), values = measured.get(index) || [];
        values.push(p); measured.set(index, values);
      }
      for (const [index, fragments] of measured) {
        const node = nodes[index], line = node && activeHwpCellLine(node.attrs);
        if (!line) {
          const bodyLine = activeHwpBodyLine(node?.attrs), terminal = bodyLine?.terminalPage ?? bodyLine?.terminalColumn;
          const p = fragments[0];
          if (bodyLine?.columnFit?.hang && fragments.length === 1 && p.dataset.hwpExportIntactRuns === 'true' &&
              p.textContent === text[index] && hwpWrapFingerprint(p.textContent ?? '') === bodyLine.columnFit.fingerprint &&
              p.getBoundingClientRect().height > 0 && !hwpCellHasMultipleLines(p)) heights.set(node, bodyLine.font);
          if (bodyLine?.questionPair && fragments.length === 1 && p.textContent === text[index] &&
              measureHwpQuestionPair(p, bodyLine.questionPair)) questionPairs.add(node);
          if (bodyLine && terminal && fragments.length === 1 && p.textContent === text[index] &&
              hwpWrapFingerprint(p.textContent ?? '') === terminal.fingerprint &&
              !hwpCellHasMultipleLines(p)) heights.set(node, bodyLine.font);
          continue;
        }
        const advance = hwpCellAdvance(line, hwpCellFont(node, line));
        // Repeated headers retain their complete paragraph text; split body
        // fragments do not. A paragraph split into one line per page still
        // needs full advance in the unfragmented DOCX paragraph.
        const fragmented = fragments.some(p => p.textContent !== text[index]);
        const height = fragmented ? advance : Math.max(...fragments.map(p => p.dataset.hwpCellTerminal ? Number(p.dataset.hwpCellAdvance) : parseFloat(getComputedStyle(p).lineHeight)));
        if (Number.isFinite(height) && height > 0) heights.set(node, height);
        if (line.authoredTerminal && !fragmented && fragments.length === 1)
          fitCellRunTracking(node, fragments[0], line.authoredTerminal, runTracking);
      }
    } finally { layout.dispose(); }
    return result;
  });
}
