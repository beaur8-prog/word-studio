type Policy = 'allow' | 'avoid';
/** Keep a direct setting separate from the inherited DOCX rendering policy.
 * Native/HWP rows with neither attribute retain their existing atomic flow. */
export function rowSplitPolicy(attrs: Record<string, unknown> | null | undefined): Policy | null {
  for (const value of [attrs?.rowSplit, attrs?.wordRowSplit])
    if (value === 'allow' || value === 'avoid') return value;
  return null;
}
/** Styles are flattened on export. Materialize inherited avoidance and native
 * atomic rows, but preserve an omitted Word default instead of inventing a
 * direct false override that could mask later external table-style edits. */
export function exportedRowCantSplit(attrs: Record<string, unknown> | null | undefined, continuingMerge: boolean): boolean | undefined {
  if (attrs?.rowSplit === 'allow' || attrs?.rowSplit === 'avoid') return attrs.rowSplit === 'avoid';
  if (attrs?.wordRowSplit === 'allow') return undefined;
  if (attrs?.wordRowSplit === 'avoid') return true;
  return !continuingMerge;
}

/** cantSplit moves a fitting row intact. A row taller than an entire body must
 * still continue at its original font size; an exact-height row stays exact. */
export function rowCanContinue(attrs: Record<string, unknown> | null | undefined, height: number, bodyHeight: number): boolean {
  return attrs?.wordRowRule !== 'exact' && (rowSplitPolicy(attrs) === 'allow' || height > bodyHeight + .5);
}

/** Older HWP conversions can have an outer, centred Word cell with
 * measured paragraphs and a nested table, but no direct cantSplit flag. */
function legacyWordFrame(row: HTMLTableRowElement) {
  if (row.dataset.rowSplit || row.dataset.wordRowSplit !== 'allow' || row.dataset.wordRowRule === 'exact' ||
      row.cells.length !== 1 || !(parseFloat(row.style.height) > 0)) return;
  const cell = row.cells[0], table = row.closest('table');
  if (!table || cell.tagName !== 'TD' || cell.rowSpan !== 1 || cell.colSpan !== 1 ||
      table.parentElement?.closest('td,th') || [...table.rows].some(r => r !== row && !r.classList.contains('ProseMirror-widget')) ||
      !cell.querySelector(':scope table p[data-hwp-cell-line]') ||
      cell.querySelector('[data-note-reference],[data-document-textbox],img:not(.ProseMirror-separator)')) return;
  // The editor temporarily paints split cells top-aligned.
  return cell.style.verticalAlign === 'middle' ? cell : undefined;
}

/** A shaded frame ending in an authored, empty HWP paragraph keeps its
 * minimum height on the final sheet when that paragraph alone moves.
 * The caller must first verify the break. Never create a page for it. */
export function hwpWordFrameEnd(row: HTMLTableRowElement, bodyHeight: number) {
  const cell = legacyWordFrame(row), end = cell?.lastElementChild;
  if (!cell || !end?.matches('p[data-hwp-cell-line]') || end.textContent?.trim() ||
      end.querySelector('br:not(.ProseMirror-trailingBreak),[data-docx-tab],[data-document-field]') ||
      !cell.style.backgroundColor || !row.style.height.endsWith('px')) return;
  const height = parseFloat(row.style.height);
  const style = getComputedStyle(cell);
  const edges = parseFloat(style.borderTopWidth) + parseFloat(style.borderBottomWidth);
  if (height + edges <= bodyHeight && style.backgroundColor !== 'rgba(0, 0, 0, 0)')
    return { end, height };
}

/** Do not strand one line of the opening paragraph above the page break.
 * Only move the start. The rest of an oversized row may still split. */
export function deferHwpFrameStart(row: HTMLTableRowElement, available: number, scale = 1): boolean {
  const cell = legacyWordFrame(row);
  if (!cell) return false;
  const first = cell.querySelector<HTMLElement>(':scope > :not(.ProseMirror-widget)');
  if (!first?.matches('p[data-exact-line-height][data-word-paragraph-style]') || !first.textContent?.trim()) return false;
  const style = getComputedStyle(cell), pitch = parseFloat(getComputedStyle(first).lineHeight);
  if (!(pitch > 0) || first.getBoundingClientRect().height / scale < 2 * pitch - .5) return false;
  const edges = parseFloat(style.paddingTop) + parseFloat(style.paddingBottom) +
    parseFloat(style.borderTopWidth) + parseFloat(style.borderBottomWidth);
  return available + .5 < 2 * pitch + edges;
}

/** An observed HWP placement only applies while the row still fits intact
 * on fresh paper. Standard split permission continues to apply otherwise. */
export function prefersIntactCenteredRow(row: HTMLTableRowElement): boolean {
  return row.dataset.hwpRowIntact === 'true' && row.dataset.rowSplit === 'allow' &&
    row.dataset.wordRowRule !== 'exact' && row.cells.length > 1 && [...row.cells].every(cell =>
      cell.tagName === 'TD' && cell.rowSpan === 1 && cell.colSpan === 1 && cell.style.verticalAlign === 'middle' &&
      !cell.hasAttribute('data-print-merge-continuation')) &&
    !row.querySelector('table, img, [data-note-reference], [data-document-textbox]');
}

/** A source header may be followed by one complete vertical merge. Keep the
 * observed group intact only while its structure and split policy survive.
 * The caller also checks the current size including header and notes. */
export function prefersIntactHwpMerge(group: HTMLTableRowElement[]) {
  if (group.length < 2 || group[0].dataset.hwpRowIntact !== 'true') return false;
  const owner = group[0].cells[0];
  if (!owner || owner.rowSpan !== group.length || owner.style.verticalAlign !== 'middle') return false;
  return group.every(row => row.dataset.hwpRowIntact === 'true' && row.dataset.rowSplit === 'allow' &&
    row.dataset.wordRowRule !== 'exact' && row.cells.length > 1 && [...row.cells].every(cell =>
      cell.tagName === 'TD' && cell.colSpan === 1 && (cell === owner || cell.rowSpan === 1) &&
      !cell.hasAttribute('data-print-merge-continuation')) &&
    !row.querySelector('table,img,[data-note-reference],[data-document-textbox]'));
}
