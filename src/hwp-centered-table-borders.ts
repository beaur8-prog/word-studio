import { isHwpInlineBorderMode } from './hwp-table-border-mode';
import { paragraphLineOffsets } from './paragraph-fragments';
import { hwpInlineTableTop, tableAnchor } from './table-anchor-data';

const topPadding = '--hwp-centered-padding-top';
const bottomPadding = '--hwp-centered-padding-bottom';
const centeredTables = 'table:is([data-hwp-centered-borders="true"],[data-hwp-centered-borders="inline"],[data-hwp-centered-borders="contentRows"],[data-hwp-centered-borders="initialFormRows"],[data-hwp-centered-borders="continuation"])';
let nextTableScope = 0;

type CellInset = { cell: HTMLTableCellElement; row: number; column: number; top: string; bottom: string };

type CellEdges = { element: HTMLTableCellElement; start: number; end: number; endRow: number;
  top: number; bottom: number; paddingTop: number; paddingBottom: number };

function rowEdges(rows: HTMLTableRowElement[], inline: boolean, continuation: boolean): CellEdges[][] | null {
  const result: CellEdges[][] = [];
  const allowedBorders = inline ? ['solid', 'none', 'double'] : ['solid', 'none'];
  let open: CellEdges[] = [];
  let columns = 0;
  for (const [index, row] of rows.entries()) {
    open = open.filter(previous => previous.endRow > index);
    const occupied = open.slice().sort((a, b) => a.start - b.start);
    const cells: CellEdges[] = [];
    let column = 0, interval = 0;
    const skipSpans = () => {
      while (occupied[interval]?.start === column) column = occupied[interval++].end;
    };
    for (const cell of row.cells) {
      skipSpans();
      const css = getComputedStyle(cell);
      // A page boundary inside a continued cell is a view decoration.
      // Counting it as content disables inset correction for the entire
      // table on the second layout, accumulating a half-stroke per edge.
      const children = [...cell.children].filter(child => !(continuation &&
        child.matches('span.pagination-cell-gap.ProseMirror-widget')));
      if ((!inline && !continuation && children.length !== 1) ||
          cell.rowSpan < 1 || index + cell.rowSpan > rows.length || !children.length ||
          children.some(child => child.tagName !== 'P') ||
          !allowedBorders.includes(css.borderTopStyle) || !allowedBorders.includes(css.borderBottomStyle) ||
          !cell.style.paddingTop.endsWith('px') || !cell.style.paddingBottom.endsWith('px')) return null;
      const end = column + cell.colSpan;
      if (occupied[interval] && occupied[interval].start < end) return null;
      const edge = { element: cell, start: column, end, endRow: index + cell.rowSpan,
        top: parseFloat(css.borderTopWidth), bottom: parseFloat(css.borderBottomWidth),
        paddingTop: parseFloat(cell.style.paddingTop), paddingBottom: parseFloat(cell.style.paddingBottom) };
      cells.push(edge);
      if (cell.rowSpan > 1) open.push(edge);
      column = end;
    }
    skipSpans();
    if (!index) columns = column;
    if (!cells.length || column !== columns || interval !== occupied.length) return null;
    result.push(cells);
  }
  return result;
}

// Editor inset rules use original row and cell indices. Fragment probes
// contain a different subset of rows and can split a rowspan into more cells.
// Freeze each source inset before the copy changes position.
export function copyHwpCenteredInsets(source: HTMLTableRowElement, copy: HTMLTableRowElement) {
  for (let i = 0; i < source.cells.length; i++) {
    const css = getComputedStyle(source.cells[i]);
    copy.cells[i].style.setProperty(topPadding, css.paddingTop);
    copy.cells[i].style.setProperty(bottomPadding, css.paddingBottom);
  }
}

/** The repeated header now shares a stroke with a different body row.
 * Only recalculate the two sides of that join on this print fragment. */
export function layoutHwpRepeatedHeaderEdge(table: HTMLTableElement, headerCount: number) {
  if (table.dataset.hwpCenteredBorders !== 'continuation' || table.dataset.hwpCenteredBordersActive !== 'true') return;
  const insets = planInsets(table);
  if (!insets) return;
  for (const { cell, row, top, bottom } of insets) {
    if (row < headerCount && row + cell.rowSpan === headerCount) cell.style.setProperty(bottomPadding, bottom);
    if (row === headerCount) cell.style.setProperty(topPadding, top);
  }
}

/** Paint the usual collapsed borders. Only the half-stroke that Chromium
 * reserves inside a cell belongs to its original padding budget. */
export function layoutHwpCenteredTableBorders(table: HTMLTableElement, paintInlineGrid = true): void {
  if (!table.matches(centeredTables)) return;
  if (table.dataset.hwpCenteredBorders === 'initialFormRows') {
    const leading = hwpInlineTableTop(table.dataset.hwpInlineTableTop);
    if (leading !== undefined) table.style.setProperty('--hwp-first-table-top', `${leading / 75}px`);
  }
  const active = planInsets(table, paintInlineGrid);
  if (!active) { delete table.dataset.hwpCenteredBordersActive; return; }
  if (table.dataset.hwpCenteredBorders === 'initialFormRows') {
    const current = new Set(active.map(inset => inset.cell));
    for (const row of table.rows) for (const cell of row.cells) {
      if (!current.has(cell) && cell.style.getPropertyValue(topPadding)) {
        cell.style.removeProperty(topPadding);
        cell.style.removeProperty(bottomPadding);
      }
    }
  }
  for (const { cell, top, bottom } of active) {
    const previous = cell.style;
    if (previous.getPropertyValue(topPadding) !== top) previous.setProperty(topPadding, top);
    if (previous.getPropertyValue(bottomPadding) !== bottom) previous.setProperty(bottomPadding, bottom);
  }
  if (table.dataset.hwpCenteredBordersActive !== 'true') table.dataset.hwpCenteredBordersActive = 'true';
}

/** ProseMirror redraws cell style from the model. Keep measured padding in
 * a view stylesheet, scoped to the live table and its copied headers. */
export function layoutEditorHwpCenteredBorders(root: HTMLElement, style: HTMLStyleElement) {
  const rules: string[] = [];
  for (const table of root.querySelectorAll<HTMLTableElement>(centeredTables)) {
    const insets = planInsets(table);
    if (!insets) { delete table.dataset.hwpCenteredBordersActive; continue; }
    if (!table.dataset.hwpBorderScope) table.dataset.hwpBorderScope = String(++nextTableScope);
    if (table.dataset.hwpCenteredBordersActive !== 'true') table.dataset.hwpCenteredBordersActive = 'true';
    const scope = `table[data-hwp-centered-borders-active="true"][data-hwp-border-scope="${table.dataset.hwpBorderScope}"]`;
    // Long continued tables usually share one inset pair. Match that
    // pair once and reserve positional selectors for the exceptions.
    // Partial projections (entry rows) must never style unrelated cells.
    const selectors = new Map<string, string[]>();
    // A merged row carried to the next page adds a view-only top inset.
    // Preserve that offset even under a more specific per-cell rule.
    const padding = (top: string, bottom: string) =>
      `padding-top:var(--pagination-visible-padding, ${top})!important;padding-bottom:${bottom}!important`;
    const common = table.dataset.hwpCenteredBorders === 'continuation'
      ? insets[0] : undefined;
    if (common) rules.push(`${scope}>:is(tbody,thead)>tr:where(:not(.ProseMirror-widget,.pagination-gap))>:where(th,td)` +
      `{${padding(common.top, common.bottom)}}`);
    for (const { row, column, top, bottom } of insets) {
      if (common && top === common.top && bottom === common.bottom) continue;
      const properties = padding(top, bottom);
      const group = selectors.get(properties) ?? [];
      group.push(`${scope}>:is(tbody,thead)>tr:nth-child(${row + 1} of :not(.ProseMirror-widget,.pagination-gap))>:nth-child(${column + 1})`);
      selectors.set(properties, group);
    }
    for (const [declaration, cells] of selectors) rules.push(`${cells.join(',')}{${declaration}}`);
  }
  const css = rules.join('\n');
  if (style.textContent !== css) style.textContent = css;
}

function planInsets(table: HTMLTableElement, paintInlineGrid = true): CellInset[] | null {
  const anchor = tableAnchor(table.dataset.tableAnchor);
  const mode = table.dataset.hwpCenteredBorders;
  const inline = isHwpInlineBorderMode(mode);
  const continuation = table.dataset.hwpCenteredBorders === 'continuation';
  if (inline && anchor || table.parentElement?.closest('td,th,[data-column-count]:not([data-column-count="1"])') ||
    anchor && (anchor.reference !== 'paragraph' || anchor.wrap || anchor.overlay) || table.dataset.wordTableWidthAuto === 'true' || getComputedStyle(table).borderCollapse !== 'collapse' ||
    table.querySelector('table,img,svg,[data-note-reference],[data-document-textbox],[data-docx-tab]') ||
    !continuation && table.querySelector('br:not(.ProseMirror-trailingBreak)')) return null;
  const rows = [...table.rows].filter(row => !row.matches('.ProseMirror-widget,.pagination-gap'));
  if (rows.length < 2 || !rows[0].cells.length) return null;
  const edges = rowEdges(rows, inline, continuation);
  if (!edges) return null;
  const entryRows = mode === 'initialFormRows';
  if (!entryRows && (mode === 'contentRows' || [...rows[0].cells].some(cell => cell.tagName !== 'TH'))) {
    const cells = edges.flat();
    const separators = cells.filter(cell => cell.element.rowSpan > 1);
    if (!paintInlineGrid || !inline || cells.some(cell => cell.element.tagName !== 'TD')) return null;
    if (separators.length) {
      if (mode === 'contentRows' || rows.length < 3 || separators.some(cell => !edges[0].includes(cell) || cell.endRow !== rows.length ||
          cell.top || cell.bottom || cell.element.children.length !== 1 || cell.element.textContent?.trim())) return null;
    } else if (mode !== 'contentRows' || cells.some(cell => cell.element.colSpan !== 1 ||
        !(cell.paddingTop > 0 && cell.paddingBottom > 0))) return null;
    if (cells.some(cell => cell.element.rowSpan === 1 && !(cell.top > 0 && cell.bottom > 0))) return null;
  }
  const ending: CellEdges[][] = Array.from({ length: rows.length + 1 }, () => []);
  for (const cells of edges) for (const cell of cells) ending[cell.endRow].push(cell);

  const result: CellInset[] = [];
  for (const [row, cells] of edges.entries()) {
    // Only consecutive blank paragraphs consume the native entry pitch.
    // Typing in the row restores its ordinary editable insets.
    if (entryRows && (!paintInlineGrid || cells.some(({ element }) => element.rowSpan !== 1 ||
        element.tagName !== 'TD' || element.textContent ||
        element.querySelector('br:not(.ProseMirror-trailingBreak),[contenteditable=false]')))) continue;
    for (const [column, cell] of cells.entries()) {
      if (entryRows && (cell.element.children.length < 2 ||
          !cell.element.lastElementChild?.hasAttribute('data-hwp-cell-line'))) continue;
      const overlaps = (other: CellEdges) => other.start < cell.end && cell.start < other.end;
      const above = ending[row].filter(overlaps);
      const below = edges[cell.endRow]?.filter(overlaps) ?? [];
      const top = Math.max(cell.top, ...above.map(other => other.bottom)) / 2;
      const bottom = Math.max(cell.bottom, ...below.map(other => other.top)) / 2;
      if (!continuation && !(cell.paddingTop >= top && cell.paddingBottom >= bottom)) return null;
      result.push({ cell: cell.element, row, column, top: `${Math.max(0, cell.paddingTop - top)}px`,
        bottom: `${Math.max(0, cell.paddingBottom - bottom)}px` });
    }
  }
  return result.length ? result : null;
}

/** The logical HWP grid uses the authored row minimum or the exact line
 * plus its cell insets. A collapsed CSS border and mixed inline baselines
 * can add a different fractional amount in each Chromium version. */
function centeredRowsFit(table: HTMLTableElement, last: HTMLTableRowElement, bottom: number): boolean {
  const pixels = (value: string) => value.endsWith('px') ? parseFloat(value) : NaN;
  const paragraphs: HTMLParagraphElement[] = [];
  let logicalBottom = table.rows[0].getBoundingClientRect().top;
  for (const row of table.rows) {
    if (row.dataset.wordRowRule === 'exact') return false;
    let height = pixels(row.style.height) || 0;
    for (const cell of row.cells) {
      const paragraph = cell.firstElementChild;
      if (!(paragraph instanceof HTMLParagraphElement) ||
          paragraph.dataset.wordLineRule !== 'exact' && !paragraph.hasAttribute('data-exact-line-height') ||
          paragraph.dataset.printParagraphFragment || paragraph.querySelector('br,img,svg,sub,sup,[data-word-overlap],[data-page-number],[data-document-field]'))
        return false;
      const line = pixels(paragraph.style.lineHeight);
      const padding = pixels(cell.style.paddingTop) + pixels(cell.style.paddingBottom);
      const margins = (parseFloat(paragraph.style.marginTop) || 0) + (parseFloat(paragraph.style.marginBottom) || 0);
      if (!(line > 0) || !(padding >= 0) || margins !== 0) return false;
      height = Math.max(height, pixels(cell.style.height) || 0, line + padding);
      paragraphs.push(paragraph);
    }
    logicalBottom += height;
    if (logicalBottom > bottom) return false;
  }
  // A new line or resized row must reserve normal DOM space. Keep the
  // original paint and permit only the bottom inset to reach into the margin.
  if (paragraphs.some(paragraph => paragraphLineOffsets(paragraph).length)) return false;
  const range = document.createRange();
  for (const cell of last.cells) {
    const bounds = cell.getBoundingClientRect();
    range.selectNodeContents(cell.firstElementChild!);
    for (const box of range.getClientRects()) {
      if (box.width > 0 && box.height > 0 && (box.bottom > bottom || box.left < bounds.left || box.right > bounds.right))
        return false;
    }
  }
  return true;
}

/** The stroke's outside half can enter free page margin. Its physical box
 * remains inside the sheet and clear of page furniture. */
export function tableBorderFits(element: HTMLElement, body: HTMLElement, bottom: number): boolean {
  if (!(element instanceof HTMLTableElement) || element.dataset.hwpCenteredBordersActive !== 'true' ||
      element.dataset.hwpCenteredBorders === 'initialFormRows') return false;
  const row = element.rows[element.rows.length - 1], sheet = body.closest('.print-page');
  if (!row || !sheet || sheet.querySelector('.print-footnotes [data-document-note]')) return false;
  const rowBottom = row.getBoundingClientRect().bottom, outside = element.getBoundingClientRect().bottom;
  const footer = sheet.querySelector('.print-footer .document-furniture')?.getBoundingClientRect();
  return rowBottom < outside && outside <= sheet.getBoundingClientRect().bottom &&
    (!footer?.height || outside <= footer.top) &&
    (rowBottom <= bottom || centeredRowsFit(element, row, bottom));
}
