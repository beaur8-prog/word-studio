import { measuredRowStarts } from './hwp-flow-starts';
import { parseHwpTableContinuation } from './hwp-table-continuation';
import { dispatchLayoutDecorations } from './editor-layout-decorations';
import { alignHwpMeasuredGrid } from './hwp-measured-grid';
import { layoutWordAutoFitTables } from './word-table-autofit';
import { canMeasureMergedFragments } from './editor-merged-fragments';
import { canSplitProtectedMergedRows, protectedTablePlacement } from './table-fragments';
import { editorLayoutResume, editorLayoutSuspended } from './editor-layout-task';
import { wordFlowHasWrappingAnchors, wordKeepParagraph, wordKeepPrefixHeight } from './word-keep-policy';
import { deferHwpFrameStart, prefersIntactHwpMerge, prefersIntactCenteredRow, rowCanContinue, rowSplitPolicy } from './row-split-policy';
import { matchesHwpIntactTopRow, parseHwpIntactRow } from './hwp-intact-row';
import { documentScale } from './document-scale';
import { Extension } from '@tiptap/core';
import { Plugin, PluginKey } from '@tiptap/pm/state';
import { Decoration, DecorationSet, type EditorView } from '@tiptap/pm/view';
import type { Node as PMNode } from '@tiptap/pm/model';
import { imageOutsidePaper, imageFloating } from './image-floating';
import { paginateCellRow, paginateMergedRows } from './editor-cell-pagination';
import { layoutColumns } from './column-layout';
import { editorRelatedTables } from './hwp-related-table-editor';
import { layoutTableAnchors, tableFollowingParagraph } from './table-anchor';
import { hwpTableTopGap } from './table-anchor-data';
import { layoutEditorHwpCenteredBorders } from './hwp-centered-table-borders';
import { paginateParagraph } from './editor-paragraph-pagination';
import { paragraphFitBottom } from './paragraph-fit';
import { editorHwpNoteEnd, type EditorNoteEnd } from './hwp-note-end-editor';
import { editorLineTopGap, editorSourceBodyEnd, hangingPairBottom } from './hwp-body-end-editor';
import { wholeListItem } from './list-fragments';
import { canHideEmptyPageLine, hiddenEmptyLineClass } from './page-empty-lines';

const key = new PluginKey('studioPagination');
type RepeatingHeader = { table: HTMLTableElement; rows: HTMLTableRowElement[]; height: number; topGap: number };
type Piece = { pos: number; end: number; top: number; height: number; columns?: number; columnFlow?: boolean; cellRow?: HTMLTableRowElement; listItem?: PMNode; mergedRows?: HTMLTableRowElement[]; explicit?: 'pageBreak' | 'sectionBreak'; breakType?: string; empty?: boolean; references?: { id: string; offset: number }[]; header?: RepeatingHeader; protectedHeader?: RepeatingHeader; protectedRows?: boolean; tableTop?: number; tableStart?: number };

/** Printed continuations have a new table edge. Measuring only the original
 * header rows omits its collapsed half border and can admit an extra line. */
function continuationHeaderHeight(table: HTMLTableElement, headers: HTMLTableRowElement[], nextRow: HTMLTableRowElement, scale: number): number | undefined {
  if (!(scale > 0) || headers.some((row, i) => [...row.cells].some(cell => i + cell.rowSpan > headers.length))) return;
  const width = table.getBoundingClientRect().width / scale;
  if (!(width > 0)) return;
  const host = document.createElement('div'); host.className = 'tiptap'; host.setAttribute('aria-hidden', 'true');
  host.style.cssText = `position:fixed;visibility:hidden;pointer-events:none;left:-100000px;top:0;padding:0;min-height:0;width:${width}px`;
  const probe = table.cloneNode(false) as HTMLTableElement; probe.style.margin = '0'; probe.style.width = `${width}px`;
  const columns = table.querySelector(':scope > colgroup'); if (columns) probe.append(columns.cloneNode(true));
  const body = document.createElement('tbody'); body.append(...headers.map(row => row.cloneNode(true)));
  const next = document.createElement('tr'); next.style.height = '0px';
  for (const cell of [...nextRow.cells]) {
    const clone = cell.cloneNode(false) as HTMLTableCellElement;
    clone.className = ''; clone.style.height = '0px'; clone.style.minHeight = '0px'; next.append(clone);
  }
  body.append(next); probe.append(body); host.append(probe); document.body.append(host);
  try {
    const height = next.getBoundingClientRect().top - probe.getBoundingClientRect().top;
    return Number.isFinite(height) && height > 0 ? height : undefined;
  } finally { host.remove(); }
}

/** Use real block/row geometry. A form is often one large table cell containing
 * paragraphs and nested tables, so treating only top-level nodes as indivisible
 * blocks lets text run straight through page margins. */
function pieces(view: EditorView, usableHeight: number, scale: number, removed: { top: number; height: number }[], root: PMNode, start: number, domRoot: HTMLElement, pairs: ReadonlyMap<HTMLElement, number>, canPlaceProtectedTable: (table: HTMLTableElement) => boolean) {
  const origin = domRoot.getBoundingClientRect().top;
  const result: Piece[] = [];
  const rect = (element: HTMLElement) => {
    const box = element.getBoundingClientRect();
    const top = (box.top - origin) / scale, bottom = (box.bottom - origin) / scale;
    return { top: top - removed.filter(g => g.top < top - .5).reduce((n, g) => n + g.height, 0),
      height: (box.height / scale) - removed.filter(g => g.top >= top - .5 && g.top < bottom - .5).reduce((n, g) => n + g.height, 0) };
  };
  const walk = (node: PMNode, pos: number) => {
    const dom = view.nodeDOM(pos) as HTMLElement | null;
    if (!dom?.getBoundingClientRect) return;
    if (node.type.name === 'table' && (dom.classList.contains('table-overlay-active') || dom.querySelector(':scope > .table-overlay-active'))) return;
    const box = rect(dom);
    const pair = pairs.get(dom);
    if (pair !== undefined) {
      if (pair) result.push({ pos, end: pos + node.nodeSize, top: box.top, height: pair });
      return;
    }
    // Print continues a list at item boundaries. Measuring the outer list
    // as one block pushes fitting items off the current sheet. Keep each
    // item atomic here so its marker and paragraph move together.
    if (node.type.name === 'orderedList' || node.type.name === 'bulletList') {
      node.forEach((child, offset) => walk(child, pos + 1 + offset)); return;
    }
    if (node.type.name === 'listItem' && !wholeListItem(box.height, usableHeight)) {
      node.forEach((child, offset) => walk(child, pos + 1 + offset)); return;
    }
    if (node.type.name === 'columnGroup' && node.attrs.count === 1) { node.forEach((child, offset) => walk(child, pos + 1 + offset)); return; }
    if (node.type.name === 'columnGroup') {
      const prefix = parseFloat(dom.style.getPropertyValue('--column-prefix')) || 0;
      box.top += prefix; box.height = Math.max(0, box.height - prefix);
    }
    // Absolute floating pictures still occupy paper. Include their extent so
    // a short anchor near the bottom moves with its picture to the next page.
    for (const img of dom.querySelectorAll<HTMLElement>('img[data-image-floating]')) {
      if (imageOutsidePaper(img) || imageFloating(img.dataset.imageFloating)?.wrap?.type === 0) continue;
      const picture = rect(img); box.height = Math.max(box.height, picture.top + picture.height - box.top);
    }
    if (node.type.name === 'documentNote' && node.attrs.kind === 'footnote') return;
    // A break reached here is in ordinary or one-column flow. Multi-column
    // groups are measured as a whole, with their own column fragmentation.
    if (node.type.name === 'pageBreak' || node.type.name === 'columnBreak' || node.type.name === 'sectionBreak') {
      let breakType = '';
      if (node.type.name === 'sectionBreak') { try { breakType = JSON.parse(node.attrs.page).breakType || ''; } catch { /* Validated on file input. */ } }
      result.push({ pos, end: pos + node.nodeSize, ...box, height: 0, explicit: node.type.name === 'columnBreak' ? 'pageBreak' : node.type.name, breakType }); return;
    }
    if (node.type.name === 'table' && dom.classList.contains('table-wrap-frame')) {
      const following = tableFollowingParagraph(dom);
      if (following) {
        const walker = document.createTreeWalker(following, NodeFilter.SHOW_TEXT);
        while (walker.nextNode()) {
          const text = walker.currentNode as Text, offset = text.data.search(/\S/); if (offset < 0) continue;
          const range = document.createRange(); range.setStart(text, offset); range.setEnd(text, offset + 1);
          const first = range.getBoundingClientRect(), leading = parseFloat(getComputedStyle(text.parentElement!).lineHeight) || 0;
          const firstBottom = (first.bottom - origin) / scale;
          const naturalBottom = firstBottom - removed.filter(g => g.top < firstBottom - .5).reduce((sum, g) => sum + g.height, 0);
          box.height = Math.max(box.height, naturalBottom - box.top, leading); break;
        }
      }
      result.push({ pos, end: pos + node.nodeSize, ...box }); return;
    }
    if (node.type.name !== 'table') { result.push({ pos, end: pos + node.nodeSize, ...box, listItem: node.type.name === 'listItem' ? node : undefined, columnFlow: node.type.name === 'columnGroup',
      empty: !node.textContent.trim() && !dom.matches('img,hr') && !dom.querySelector('img,table,hr,[data-note-reference]') }); return; }
    const rows: { node: PMNode; pos: number; dom: HTMLElement }[] = [];
    node.forEach((row, offset) => {
      const rowPos = pos + 1 + offset, rowDom = view.nodeDOM(rowPos) as HTMLElement;
      if (rowDom) rows.push({ node: row, pos: rowPos, dom: rowDom });
    });
    const table = rows[0]?.dom.closest('table');
    const protectedTableFlow = !!table && canPlaceProtectedTable(table);
    let headerEnd = 0;
    while (headerEnd < rows.length && rows[headerEnd].node.childCount > 0 && rows[headerEnd].node.content.content.every(cell => cell.type.name === 'tableHeader')) headerEnd++;
    const header: RepeatingHeader | undefined = headerEnd && headerEnd < rows.length ? {
      table: rows[0].dom.closest('table')!, rows: rows.slice(0, headerEnd).map(r => r.dom as HTMLTableRowElement),
      height: rect(rows[headerEnd - 1].dom).top + rect(rows[headerEnd - 1].dom).height - rect(rows[0].dom).top,
      topGap: hwpTableTopGap(table?.dataset.hwpTableTopGap) ?? 0,
    } : undefined;
    let starts: ReadonlyMap<number, number> | undefined;
    if (header && node.attrs.hwpFlowGrid && node.attrs.hwpTableContinuation) {
      const css = getComputedStyle(domRoot);
      const width = domRoot.clientWidth - (parseFloat(css.paddingLeft) || 0) - (parseFloat(css.paddingRight) || 0);
      starts = measuredRowStarts(node.attrs.hwpFlowGrid, parseHwpTableContinuation(node.attrs.hwpTableContinuation),
        rows.length, headerEnd, width, usableHeight);
    }
    const headerHeights = new Map<string, number>();
    const headerFor = (row: HTMLTableRowElement) => {
      if (!header) return undefined;
      const key = [...row.cells].map(cell => `${cell.colSpan}:${cell.rowSpan}:${cell.style.borderTopWidth}:${cell.style.borderTopStyle}`).join('|');
      if (!headerHeights.has(key)) headerHeights.set(key, continuationHeaderHeight(header.table, header.rows, row, scale) ?? header.height);
      return { ...header, height: headerHeights.get(key)! };
    };
    for (let i = 0; i < rows.length;) {
      let end = i === 0 && headerEnd ? Math.min(rows.length, headerEnd + 1) : i + 1;
      for (let j = i; j < end; j++) rows[j].node.forEach(cell => { end = Math.min(rows.length, Math.max(end, j + Number(cell.attrs.rowspan || 1))); });
      const first = rect(rows[i].dom), last = rect(rows[end - 1].dom);
      const height = last.top + last.height - first.top;
      const row = rows[i];
      if (i === 0 && headerEnd && end > headerEnd + 1 &&
        rows.slice(0, headerEnd).every((r, index) => r.node.content.content.every(c => index + Number(c.attrs.rowspan || 1) <= headerEnd)) &&
        rows.slice(headerEnd, end).every(r => rowSplitPolicy(r.node.attrs) !== 'avoid' && r.node.attrs.wordRowRule !== 'exact' &&
          rect(r.dom).height <= usableHeight + .5) &&
        canMeasureMergedFragments(rows.slice(headerEnd, end).map(r => r.dom as HTMLTableRowElement))) {
        let columns = 0; row.node.forEach(cell => { columns += Number(cell.attrs.colspan || 1); });
        const body = rect(rows[headerEnd].dom);
        // Keep the header with the first legal body row; let the permitted
        // merge then use its own measured row-boundary continuation.
        result.push({ pos: row.pos, end: rows[headerEnd - 1].pos + rows[headerEnd - 1].node.nodeSize,
          top: first.top, height: body.top + body.height - first.top, columns });
        i = headerEnd; continue;
      }
      if (i === 0 && headerEnd && height > usableHeight && rows[headerEnd] && rowCanContinue(rows[headerEnd].node.attrs, rect(rows[headerEnd].dom).height, usableHeight)) {
        const headers = rect(rows[headerEnd - 1].dom);
        const paragraph = rows[headerEnd].dom.querySelector('p');
        const line = paragraph ? parseFloat(getComputedStyle(paragraph).lineHeight) || 24 : 24;
        let columns = 0; row.node.forEach(cell => { columns += Number(cell.attrs.colspan || 1); });
        const headerHeight = headers.top + headers.height - first.top;
        // Keep the repeated headers with the start of an oversized protected
        // row. This is a fit budget; it never changes the header's real height.
        const budget = rowSplitPolicy(rows[headerEnd].node.attrs) === 'avoid' ? usableHeight : headerHeight + line;
        result.push({ pos: row.pos, end: rows[headerEnd - 1].pos + rows[headerEnd - 1].node.nodeSize, top: first.top, height: budget, columns });
        i = headerEnd; continue;
      }
      let containsTable = false;
      if (row.node.childCount === 1) row.node.firstChild!.forEach(block => { if (block.type.name === 'table') containsTable = true; });
      const continues = rowCanContinue(row.node.attrs, height, usableHeight);
      if ((height > usableHeight || containsTable) && end === i + 1 && row.node.childCount === 1 && !continues) {
        const cell = row.node.firstChild!;
        cell.forEach((block, offset) => walk(block, row.pos + 2 + offset));
      } else {
        let columns = 0; row.node.forEach(cell => { columns += Number(cell.attrs.colspan || 1); });
        const cellRow = end === i + 1 && continues && row.node.content.content.every(c => Number(c.attrs.rowspan || 1) === 1)
          ? row.dom as HTMLTableRowElement : undefined;
        const mergedRows = end > i + 1 ? rows.slice(i, end).map(r => r.dom as HTMLTableRowElement) : undefined;
        const protectedRows = protectedTableFlow && mergedRows && canSplitProtectedMergedRows(i >= headerEnd && header ? [...header.rows, ...mergedRows] : mergedRows);
        const protectedHeader = i === 0 && header && protectedRows ? headerFor(rows[headerEnd].dom as HTMLTableRowElement) : undefined;
        result.push({ pos: row.pos, end: rows[end - 1].pos + rows[end - 1].node.nodeSize, top: first.top, height, columns, cellRow,
          header: i >= headerEnd ? headerFor(row.dom as HTMLTableRowElement) : undefined,
          protectedHeader, protectedRows, tableTop: rect(rows[0].dom).top, tableStart: starts?.get(i), mergedRows });
      }
      i = end;
    }
  };
  root.forEach((node, offset) => walk(node, start + offset));
  for (const piece of result) {
    const dom = view.nodeDOM(piece.pos) as HTMLElement;
    piece.references = [...dom.querySelectorAll<HTMLElement>('[data-note-reference]')].map(ref => ({ id: ref.dataset.noteReference!, offset: rect(ref).top - piece.top }));
  }
  return result;
}

export const Pagination = Extension.create({
  name: 'pagination',
  addProseMirrorPlugins() {
    return [new Plugin({
      key,
      state: { init: () => DecorationSet.empty, apply: (tr, old) => {
        const explicit = tr.getMeta(key); if (explicit) return explicit;
        const mapped = old.map(tr.mapping, tr.doc);
        if (!tr.docChanged) return mapped;
        // Reveal a formerly blank line in the same input transaction. Layout
        // waits during IME composition, but the composition must remain visible.
        return mapped.remove(mapped.find().filter(decoration => {
          const spec = decoration.spec;
          if (spec.hwpNoteEnd) return true;
          if (spec.hwpScaleNode) return tr.doc.nodeAt(decoration.from) !== spec.hwpScaleNode;
          if (spec.hwpBodyEndNode) return tr.doc.nodeAt(decoration.from) !== spec.hwpBodyEndNode ||
            tr.doc.resolve(decoration.from).nodeBefore !== spec.hwpBodyEndPredecessor;
          if (!spec.hiddenEmptyLine) return false;
          const node = tr.doc.nodeAt(decoration.from);
          return !node || !!node.textContent.trim() || node.content.content.some(child => child.type.name !== 'text');
        }));
      } },
      props: { decorations: state => key.getState(state) },
      view(view) {
        let scheduled = 0, signature = '', lastDocument: PMNode | undefined;
        let previousGaps = new Map<number, number>();
        const overlays = document.createElement('div'); overlays.className = 'pagination-headers'; overlays.setAttribute('aria-hidden', 'true');
        const centeredBorderStyle = document.createElement('style'); document.head.append(centeredBorderStyle);
        const calculate = () => {
          // View transactions and resize callbacks can both request layout
          // in the same frame. Measure the current view once instead of
          // cancelling a pending calculation until those requests stop.
          if (scheduled) return;
          scheduled = requestAnimationFrame(() => {
            scheduled = 0;
            if (editorLayoutSuspended() || !view.dom.isConnected || view.composing || view.dom.classList.contains('table-row-resizing')) return;
            const sheet = view.dom.closest<HTMLElement>('.document-stack'); if (!sheet) return;
            // Column prefixes depend on the previous page gaps. Resolve them
            // before measuring; min-height can keep the root's ResizeObserver
            // silent even when column fragments have moved inside the sheet.
            layoutWordAutoFitTables(view.dom);
            layoutEditorHwpCenteredBorders(view.dom, centeredBorderStyle);
            view.dom.querySelectorAll<HTMLTableElement>('table[data-hwp-measured-grid],table[data-hwp-grid-origin-active]').forEach(alignHwpMeasuredGrid);
            layoutTableAnchors(view.dom); layoutColumns(view.dom); layoutTableAnchors(view.dom);
            view.dom.classList.add('pagination-measuring-cells');
            try {
            const dec: Decoration[] = [], signatures: string[] = [];
            const gaps = new Map<number, number>();
            const repeated: { header: RepeatingHeader; top: number; left: number; width: number }[] = [];
            const contexts: { node: PMNode; start: number; dom: HTMLElement; sheet: HTMLElement }[] = [];
            view.state.doc.forEach((node, pos) => {
              if (node.type.name === 'sectionContent') {
                const element = view.nodeDOM(pos) as HTMLElement, dom = element?.querySelector<HTMLElement>('.section-editable');
                if (dom) contexts.push({ node, start: pos + 1, dom, sheet: element });
              }
            });
            if (contexts.length) view.state.doc.forEach((node, pos) => {
              if (node.type.name === 'sectionBreak') dec.push(Decoration.node(pos, pos + node.nodeSize, { style: 'height:24px;margin:0' }));
            });
            else contexts.push({ node: view.state.doc, start: 0, dom: view.dom, sheet });
            let totalCount = 0;
            const placedNotes = new Set<string>();
            const wrappingAnchors = wordFlowHasWrappingAnchors(view.dom);
            const canPlaceProtectedTable = protectedTablePlacement(view.dom);
            for (const context of contexts) {
              const h = Number(context.sheet.dataset.pageHeight) || Number(sheet.dataset.pageHeight) || 1122.52;
              const top = Number(context.sheet.dataset.margin ?? sheet.dataset.margin ?? 96);
              const bottom = Number(context.sheet.dataset.bottomMargin ?? sheet.dataset.bottomMargin ?? top), stride = h + 24, usable = h - top - bottom;
              const hideEmptyLines = (context.sheet.dataset.hideEmptyLines ?? sheet.dataset.hideEmptyLines) === 'true';
              const suppressBottomSpacing = (context.sheet.dataset.suppressBottomSpacing ?? sheet.dataset.suppressBottomSpacing) !== 'false';
              const hiddenEmptyLines = new Map<number, number>();
              const origin = context.dom.getBoundingClientRect().top, scale = documentScale(context.dom);
              const pairs = editorRelatedTables(view, context.node, context.start, context.dom, scale, usable, dec, signatures);
              const removed = [...context.dom.querySelectorAll<HTMLElement>('.pagination-gap,.page-break,.column-break,.section-break')].map(el => {
                const r = el.getBoundingClientRect(); return { top: (r.top - origin) / scale, height: r.height / scale };
              });
              const noteNodes = new Map<string, { pos: number; end: number; height: number }>();
              view.state.doc.descendants((node, position) => {
                if (node.type.name !== 'documentNote' || node.attrs.kind !== 'footnote') return;
                const pos = position, dom = view.nodeDOM(pos) as HTMLElement;
                if (dom) {
                  const css = getComputedStyle(dom);
                  const height = dom.getBoundingClientRect().height / scale - ['paddingTop', 'paddingBottom', 'borderTopWidth', 'borderBottomWidth']
                    .reduce((sum, property) => sum + (parseFloat(css[property as 'paddingTop']) || 0), 0);
                  noteNodes.set(String(node.attrs.id), { pos, end: pos + node.nodeSize, height });
                }
                return false;
              });
              const assigned = new Map<string, number>(), onPage = new Map<number, Set<string>>();
              const assignNotes = (refs: { id: string; page: number }[]) => {
                for (const ref of refs) if (!assigned.has(ref.id)) {
                  assigned.set(ref.id, ref.page); const ids = onPage.get(ref.page) || new Set<string>(); ids.add(ref.id); onPage.set(ref.page, ids);
                }
              };
              const noteEnds = new Map<number, EditorNoteEnd>();
              const reserve = (page: number, candidate: { id: string; page: number }[]) => {
                const ids = new Set([...(onPage.get(page) || []), ...candidate.filter(ref => ref.page === page).map(ref => ref.id)]);
                const native = noteEnds.get(page);
                if (native && ids.size === native.notes.size && [...ids].every(id => native.notes.has(id))) return native.reserve;
                // Match the printed note group: 12px separation, 1px rule,
                // 6px padding and a 4px gap before each note.
                return ids.size ? 19 + [...ids].reduce((sum, id) => sum + 4 + (noteNodes.get(id)?.height || 0), 0) : 0;
              };
              let extra = 0, sectionJustStarted = false;
              const tablePages = new Map<HTMLTableElement, number>(), headerPages = new Map<HTMLTableElement, Set<number>>();
              const repeat = (header: RepeatingHeader | undefined, page: number) => {
                if (!header || page <= (tablePages.get(header.table) ?? page)) return 0;
                const shown = headerPages.get(header.table) ?? new Set<number>();
                if (!shown.has(page)) {
                  shown.add(page); headerPages.set(header.table, shown);
                  const box = header.table.getBoundingClientRect(), sheetBox = sheet.getBoundingClientRect();
                  repeated.push({ header, top: (origin - sheetBox.top) / scale + page * stride + top + header.topGap,
                    left: (box.left - sheetBox.left) / scale, width: box.width / scale });
                  signatures.push(`header:${view.posAtDOM(header.table, 0)}:${page}:${header.height + header.topGap}`);
                }
                return header.height + header.topGap;
              };
              const insertGap = (piece: Piece, measured: number, tableEdge = 0) => {
                // At large page offsets the transformed DOM rectangles can
                // alternate by one CSS layout unit after each redraw. Reuse
                // only an unchanged document's gap, including it in extra so
                // rounding at one boundary cannot drift into later pages.
                const previous = lastDocument === view.state.doc ? previousGaps.get(piece.pos) : undefined;
                const gap = previous !== undefined && Math.abs(previous - measured) <= 1 / 64 ? previous : measured;
                gaps.set(piece.pos, gap);
                if (piece.explicit) dec.push(Decoration.node(piece.pos, piece.end, { style: `height:${gap}px` }));
                else dec.push(Decoration.widget(piece.pos, () => {
                  const el = document.createElement(piece.columns ? 'tr' : 'div');
                  el.className = `pagination-gap${piece.columns ? ' pagination-row-gap' : ''}`;
                  el.style.height = `${gap + tableEdge}px`; el.contentEditable = 'false'; el.setAttribute('aria-hidden', 'true');
                  if (piece.columns) { const cell = document.createElement('td'); cell.colSpan = piece.columns; cell.style.height = `${gap + tableEdge}px`; el.append(cell); }
                  return el;
                }, { side: -1, key: `gap-${piece.pos}-${gap}-${tableEdge}` }));
                extra += gap; signatures.push(`${piece.pos}:${gap.toFixed(3)}`);
              };
              const uniformTableBody = context.sheet.dataset.uniformTablePageBody === 'true';
              const paper = { width: context.sheet.clientWidth, height: h, top, bottom };
              const canPlaceTable = (table: HTMLTableElement) => uniformTableBody && canPlaceProtectedTable(table, paper);
              const flow = pieces(view, usable, scale, removed, context.node, context.start, context.dom, pairs, canPlaceTable);
              // Print removes automatically-created trailing blank sheets.
              // Retain the empty paragraphs in the model, but do not insert
              // page gaps for them until they contain text or an object.
              // Explicit breaks still keep intentionally blank final sheets.
              let lastContent = flow.length - 1;
              while (lastContent >= 0 && flow[lastContent].empty && !flow[lastContent].explicit) lastContent--;
              const queue = flow.slice(0, lastContent + 1);
              const protectedKeeps = new Set<number>();
              for (let index = 0; index < queue.length; index++) {
                const piece = queue[index];
                if (piece.explicit === 'sectionBreak' && piece.breakType === 'continuous') {
                  dec.push(Decoration.node(piece.pos, piece.end, { style: 'height:0;margin:0' })); signatures.push(`continuous:${piece.pos}`); continue;
                }
                if (piece.explicit === 'pageBreak' && sectionJustStarted) {
                  dec.push(Decoration.node(piece.pos, piece.end, { style: 'height:0;margin:0' })); signatures.push(`coalesced:${piece.pos}`); sectionJustStarted = false; continue;
                }
                // Measure a whole keep chain before any member moves. The
                // last paragraph contributes only its first legal prefix.
                const paragraph = view.nodeDOM(piece.pos);
                if (!piece.explicit && !piece.columns && paragraph instanceof HTMLElement && wordKeepParagraph(paragraph)) {
                  let budget = 0;
                  if (paragraph.dataset.wordKeepNext === 'true' && !protectedKeeps.has(piece.pos)) {
                    const group = [{ piece, paragraph }]; let cursor = index;
                    while (group[group.length - 1].paragraph.dataset.wordKeepNext === 'true' && cursor + 1 < queue.length) {
                      const next = queue[cursor + 1], dom = view.nodeDOM(next.pos);
                      if (next.explicit || next.columns || !(dom instanceof HTMLElement) || !wordKeepParagraph(dom) || dom.parentElement !== paragraph.parentElement) break;
                      group.push({ piece: next, paragraph: dom }); cursor++;
                    }
                    if (group.length > 1) {
                      for (const item of group.slice(0, -1)) protectedKeeps.add(item.piece.pos);
                      const last = group[group.length - 1];
                      budget = last.piece.top - piece.top + wordKeepPrefixHeight(last.paragraph, usable, scale);
                    }
                  }
                  // Oversized keep-lines paragraphs start on fresh paper and
                  // then continue at real lines instead of shrinking or looping.
                  if (!budget && paragraph.dataset.wordKeepLines === 'true' && piece.height > usable + .5) budget = piece.height;
                  if (budget) {
                    const y = piece.top + extra, page = Math.max(0, Math.floor((y - top + .5) / stride));
                    // Space-before at the start of a fresh page is not
                    // preceding content. Do not create an empty extra sheet
                    // for an oversized first paragraph/chain.
                    const before = Math.max(0, parseFloat(getComputedStyle(paragraph).marginTop) || 0);
                    if (y - before > page * stride + top + .5 && y + budget > page * stride + h - bottom - reserve(page, []) + .5) {
                      const gap = Math.max(0, Math.ceil(((page + 1) * stride + top - y) * 64) / 64);
                      dec.push(Decoration.widget(piece.pos, () => {
                        const spacer = document.createElement('div'); spacer.className = 'pagination-gap'; spacer.style.height = `${gap}px`;
                        spacer.contentEditable = 'false'; spacer.setAttribute('aria-hidden', 'true'); return spacer;
                      }, { side: -1, key: `keep-${piece.pos}-${gap}` }));
                      extra += gap; signatures.push(`keep:${piece.pos}:${gap}`);
                    }
                  }
                }
                // A backward wrap that cannot share paper with its short
                // anchor starts that paragraph on fresh paper. Use the normal
                // page-gap budget so the drawing never adds a second spacer.
                const ownerParagraph = view.nodeDOM(piece.pos);
                if (ownerParagraph instanceof HTMLElement && ownerParagraph.dataset.floatingStartPage === 'true') {
                  const ownY = piece.top + extra, ownPage = Math.max(0, Math.floor((ownY - top + .5) / stride));
                  if (ownY > ownPage * stride + top + .5) {
                    const gap = Math.max(0, Math.ceil(((ownPage + 1) * stride + top - ownY) * 64) / 64);
                    dec.push(Decoration.widget(piece.pos, () => {
                      const spacer = document.createElement('div'); spacer.className = 'pagination-gap';
                      spacer.dataset.floatingAnchorGap = 'true'; spacer.style.height = `${gap}px`;
                      spacer.contentEditable = 'false'; spacer.setAttribute('aria-hidden', 'true'); return spacer;
                    }, { side: -1, key: `float-start-page:${piece.pos}:${gap}` }));
                    extra += gap; signatures.push(`float-start-page:${piece.pos}:${gap}`);
                  }
                }
                let y = piece.top + extra, page = Math.max(0, Math.floor((y - top + .5) / stride));
                if (piece.header && !tablePages.has(piece.header.table)) tablePages.set(piece.header.table,
                  Math.max(0, Math.floor(((piece.tableTop ?? piece.top) + extra - top + .5) / stride)));
                // As in print layout, only advance a still-intact row one
                // sheet, and only when the current body already has content.
                // Split a tall row using the ordinary live measurements below.
                if (piece.header && piece.columns && piece.tableStart !== undefined &&
                    piece.tableStart === page + 1 - tablePages.get(piece.header.table)! &&
                    y > page * stride + top + piece.header.height + piece.header.topGap + .5 &&
                    !piece.references?.length) {
                  const gap = Math.ceil(((page + 1) * stride + top + repeat(piece.header, page + 1) - y) * 64) / 64;
                  insertGap(piece, gap);
                  y = piece.top + extra;
                  page++;
                }
                const trialPages = new Set<number>();
                const measureRepeatAt = (page: number) => !piece.header || page <= (tablePages.get(piece.header.table) ?? page) ? 0
                  : piece.header.height + piece.header.topGap;
                const repeatAt = (page: number) => {
                  const height = measureRepeatAt(page);
                  if (height) trialPages.add(page); return height;
                };
                const commitHeaders = () => trialPages.forEach(page => repeat(piece.header, page));
                const candidate = () => (piece.references || []).filter(ref => noteNodes.has(ref.id) && !assigned.has(ref.id) && !placedNotes.has(ref.id))
                  .map(ref => ({ id: ref.id, page: Math.max(0, Math.floor((piece.top + extra + ref.offset - top + .5) / stride)) }));
                let refs = candidate();
                const end = page * stride + h - bottom - reserve(page, refs);
                // An item shorter than the full paper can still be too tall
                // once its notes (including references near its end) follow
                // it. Expand only that item into the existing paragraph flow.
                if (piece.listItem && !wholeListItem(piece.height, usable - reserve(page, refs.map(ref => ({ ...ref, page }))))) {
                  const children = pieces(view, usable, scale, removed, piece.listItem, piece.pos + 1, context.dom, pairs, canPlaceTable);
                  queue.splice(index, 1, ...children); index--; continue;
                }

                if (hideEmptyLines && piece.empty && !piece.explicit && !piece.columnFlow && piece.height > 0 && piece.height <= usable &&
                  y > page * stride + top + .5 && y + piece.height > end + .5 && (hiddenEmptyLines.get(page) || 0) < 2) {
                  const paragraph = view.nodeDOM(piece.pos);
                  if (paragraph instanceof HTMLElement && canHideEmptyPageLine(paragraph)) {
                    hiddenEmptyLines.set(page, (hiddenEmptyLines.get(page) || 0) + 1);
                    dec.push(Decoration.node(piece.pos, piece.end, { class: hiddenEmptyLineClass }, { hiddenEmptyLine: true }));
                    signatures.push(`empty-line:${piece.pos}:${page}`); extra -= piece.height; continue;
                  }
                }
                // A permitted merge may be shorter than a whole sheet but
                // still need a row-boundary break after preceding content.
                if (piece.mergedRows && y + piece.height > end + .5 &&
                    !(piece.header && prefersIntactHwpMerge(piece.mergedRows) &&
                      piece.height + measureRepeatAt(page + 1) + reserve(page + 1, []) <= usable + .5)) {
                  const protectedRows = piece.protectedRows === true;
                  const header = protectedRows ? piece.protectedHeader : undefined;
                  const measureHeader = (target: number) => target > page && header ? header.height + header.topGap : 0;
                  const flow = paginateMergedRows(view, piece.mergedRows, { origin, scale, top, bottom, height: h, extra, removed,
                    repeatAt: header ? target => {
                      const height = measureHeader(target);
                      if (height) trialPages.add(target);
                      return height;
                    } : repeatAt,
                    measureRepeatAt: header ? measureHeader : measureRepeatAt,
                    continuationHeaders: (header ?? piece.header)?.rows,
                    longProtectedGroup: Boolean(header),
                    reserveAt: page => reserve(page, refs) }, protectedRows);
                  if (flow) {
                    if (header) {
                      tablePages.set(header.table, page);
                      trialPages.forEach(target => repeat(header, target));
                    } else commitHeaders();
                    dec.push(...flow.decorations); signatures.push(...flow.signatures); extra += flow.extra; sectionJustStarted = false; continue;
                  }
                }
                if (piece.cellRow && y + piece.height > end + .5 &&
                  !(piece.height <= usable && (prefersIntactCenteredRow(piece.cellRow) || deferHwpFrameStart(piece.cellRow, end - y, scale) ||
                    matchesHwpIntactTopRow(piece.cellRow, piece.height, scale, !piece.header) &&
                    (view.state.doc.resolve(piece.pos).parent.attrs.hwpTableContinuation ||
                      parseHwpIntactRow(piece.cellRow.dataset.hwpIntactTopRow)?.paintedBoundary)) &&
                    piece.height + measureRepeatAt(page + 1) + reserve(page + 1, []) <= usable + .5)) {
                  const flow = paginateCellRow(view, piece.cellRow, piece.pos, { origin, scale, top, bottom, height: h, extra, removed, repeatAt,
                    references: (piece.references ?? []).filter(ref => refs.some(r => r.id === ref.id)).map(ref => ({ id: ref.id, top: piece.top + ref.offset })),
                    reserveAt: (page, own) => reserve(page, own ?? []) });
                  if (flow) { assignNotes(flow.references); commitHeaders(); dec.push(...flow.decorations); signatures.push(...flow.signatures); extra += flow.extra; sectionJustStarted = false; continue; }
                }
                let fitHeight = piece.height;
                if (!piece.columns && !piece.explicit && y + fitHeight > end + .5) {
                  const paragraph = view.nodeDOM(piece.pos);
                  if (paragraph instanceof HTMLElement) {
                    const nativeEmptyLine = hideEmptyLines && hiddenEmptyLines.get(page) === 2;
                    fitHeight -= Math.max(0, paragraph.getBoundingClientRect().bottom -
                      paragraphFitBottom(paragraph, suppressBottomSpacing, nativeEmptyLine)) / scale;
                    if (suppressBottomSpacing && y + fitHeight > end + .5 && !piece.references?.length &&
                        paragraph.dataset.hwpSourceWrap?.includes('"terminalInk"') && !reserve(page, []))
                      fitHeight = hangingPairBottom(paragraph, scale, end - y) ?? fitHeight;
                    if (suppressBottomSpacing && paragraph instanceof HTMLParagraphElement &&
                        paragraph.dataset.hwpSourceWrap?.includes('"noteTerminal"') &&
                        !onPage.has(page) && refs.length === 2 && refs.every(ref => ref.page === page)) {
                      const stories = refs.map(ref => view.nodeDOM(noteNodes.get(ref.id)!.pos));
                      const native = editorHwpNoteEnd(paragraph, stories, scale, y - page * stride - top, usable);
                      if (native) {
                        dec.push(Decoration.node(piece.pos, piece.end, { 'data-hwp-editor-note-end': 'true',
                          style: 'transform:' + native.transform }, { hwpNoteEnd: true }));
                        noteEnds.set(page, native);
                        signatures.push('hwp-note-end:' + piece.pos + ':' + native.transform + ':' + native.reserve);
                        fitHeight = end - y;
                      }
                    }
                    if (suppressBottomSpacing && paragraph instanceof HTMLParagraphElement &&
                        (y + fitHeight > end + .5 || paragraph.dataset.hwpEditorBodyEnd === 'true') && paragraph.dataset.hwpBodyLayout === 'mixed-top' && !piece.references?.length && !reserve(page, [])) {
                      const prior = queue[index - 1], previous = prior && view.nodeDOM(prior.pos);
                      if (prior && previous instanceof HTMLParagraphElement &&
                          Math.abs(prior.top + prior.height - piece.top) <= .08 &&
                          y - prior.height >= page * stride + top - .05) {
                        const placement = editorSourceBodyEnd(paragraph, previous, scale, end - y);
                        if (placement) {
                          dec.push(Decoration.node(piece.pos, piece.end, { 'data-hwp-editor-body-end': 'true', style: placement.style },
                            { hwpBodyEndNode: view.state.doc.nodeAt(piece.pos), hwpBodyEndPredecessor: view.state.doc.nodeAt(prior.pos) }));
                          signatures.push(`hwp-body-end:${piece.pos}:${placement.style}`);
                          fitHeight = placement.bottom;
                        }
                      }
                    }
                  }
                }
                if (!piece.columns && !piece.explicit && y + fitHeight > end + .5) {
                  const paragraph = view.nodeDOM(piece.pos);
                  if (paragraph instanceof HTMLElement && /^(P|H[1-6])$/.test(paragraph.tagName)) {
                    const flow = paginateParagraph(view, paragraph, { origin, scale, top, bottom, height: h, extra, removed, wrappingAnchors,
                      references: (piece.references ?? []).filter(ref => refs.some(r => r.id === ref.id)).map(ref => ({ id: ref.id, top: piece.top + ref.offset })),
                      reserveAt: (page, own) => reserve(page, own) });
                    if (flow) { assignNotes(flow.references); dec.push(...flow.decorations); signatures.push(...flow.signatures); extra += flow.extra; sectionJustStarted = false; continue; }
                  }
                }
                // Multi-column groups already fragment across paper rows in
                // layoutColumns. Moving their outer box as an atomic block
                // adds a second page gap and feeds it back into column-prefix.
                if (piece.explicit || (!piece.columnFlow && y + fitHeight > end + .5 && piece.height <= usable)) {
                  let destination = page + 1;
                  if (piece.breakType === 'oddPage' || piece.breakType === 'evenPage') {
                    const parity = piece.breakType === 'oddPage' ? 1 : 0;
                    if ((totalCount + destination + 1) % 2 !== parity) destination++;
                  }
                  // A first source row starts inside the collapsed table edge.
                  // Keep that inset on new paper; the spacer TR also replaces
                  // the old outer half border, so its physical height is larger
                  // than the logical displacement of the document content.
                  let tableEdge = 0;
                  const row = piece.columns ? view.nodeDOM(piece.pos) as HTMLTableRowElement : null;
                  const table = row?.closest('table');
                  const firstRow = table && [...table.rows].find(r => !r.classList.contains('ProseMirror-widget')) === row;
                  if (row && table && firstRow && getComputedStyle(table).borderCollapse === 'collapse')
                    tableEdge = Math.max(0, (row.getBoundingClientRect().top - table.getBoundingClientRect().top) / scale);
                  const tableTopGap = firstRow && table ? hwpTableTopGap(table.dataset.hwpTableTopGap) ?? 0 : 0;
                  const space = piece.columns || piece.explicit ? 0 :
                    editorLineTopGap(view.nodeDOM(piece.pos), totalCount + destination + 1, top, scale);
                  const measured = Math.max(0, Math.ceil((destination * stride + top + repeat(piece.header, destination) -
                    y + tableEdge + tableTopGap + space) * 64) / 64);
                  insertGap(piece, measured, tableEdge); refs = candidate();
                }
                assignNotes(refs);
                if (piece.explicit === 'sectionBreak') sectionJustStarted = true;
                else if (!piece.empty && !piece.explicit) sectionJustStarted = false;
              }
              const padding = getComputedStyle(context.dom), left = parseFloat(padding.paddingLeft) || 0;
              const width = context.dom.clientWidth - left - (parseFloat(padding.paddingRight) || 0);
              const globalTop = (context.dom.getBoundingClientRect().top - view.dom.getBoundingClientRect().top) / scale;
              const globalLeft = (context.dom.getBoundingClientRect().left - view.dom.getBoundingClientRect().left) / scale;
              for (const [page, ids] of onPage) {
                let y = page * stride + h - bottom - reserve(page, []) + 12, first = true;
                for (const id of ids) {
                  const note = noteNodes.get(id)!;
                  const native = noteEnds.get(page), placement = native?.notes.get(id);
                  if (native && placement) {
                    const style = 'position:absolute;margin:0;border:0;padding:0;top:' +
                      (globalTop + page * stride + top + placement.top) + 'px;left:' + (globalLeft + left) +
                      'px;width:' + native.width + 'px;font:' + placement.font + ';' + placement.separator;
                    dec.push(Decoration.node(note.pos, note.end, { class: 'pagination-footnote hwp-note-end', style },
                      { hwpNoteEnd: true }));
                    dec.push(Decoration.node(note.pos + 1, note.end - 1, { 'data-hwp-footnote-label': placement.label },
                      { hwpNoteEnd: true }));
                    placedNotes.add(id);
                    signatures.push('hwp-note:' + id + ':' + style);
                    continue;
                  }
                  if (!first) y += 4;
                  dec.push(Decoration.node(note.pos, note.end, { class: 'pagination-footnote',
                    style: `position:absolute;top:${globalTop + y}px;left:${globalLeft + left}px;width:${width}px;margin:0;border:${first ? '1px solid #77818b' : '0'};border-width:${first ? '1px 0 0' : '0'};padding:${first ? '10px 0 0' : '0'}` }));
                  placedNotes.add(id);
                  y += note.height + (first ? 11 : 0); first = false; signatures.push(`note:${id}:${page}:${note.height}`);
                }
              }
              const last = flow[lastContent];
              const naturalBottom = last ? last.top + last.height : top;
              const count = Math.max(1, Math.ceil((naturalBottom + extra + bottom - .5) / stride), ...[...onPage.keys()].map(page => page + 1));
              if (context.sheet !== sheet) context.sheet.dataset.pages = String(count);
              totalCount += count; signatures.push(`${context.start}:${h}:${top}:${bottom}:${count}`);
            }
            sheet.dataset.pages = String(totalCount); sheet.dispatchEvent(new CustomEvent('pagecount', { bubbles: true, detail: totalCount }));
            if (!overlays.isConnected) sheet.append(overlays);
            // Avoid detaching the entire set of repeated rows for every
            // layout transaction. These nodes are visual copies, outside
            // the editor document, and still follow edits to the source.
            repeated.forEach((item, index) => {
              const box = document.createElement('div'); box.className = 'tiptap';
              Object.assign(box.style, { position: 'absolute', top: `${item.top}px`, left: `${item.left}px`, width: `${item.width}px`, minHeight: '0', padding: '0' });
              const table = item.header.table.cloneNode(false) as HTMLTableElement;
              table.style.width = `${item.width}px`; table.style.margin = '0';
              const columns = item.header.table.querySelector(':scope > colgroup'); if (columns) table.append(columns.cloneNode(true));
              const body = document.createElement('tbody'); body.append(...item.header.rows.map(row => row.cloneNode(true))); table.append(body); box.append(table);
              const old = overlays.children[index];
              if (!old) overlays.append(box);
              else if (!old.isEqualNode(box)) old.replaceWith(box);
            });
            while (overlays.children.length > repeated.length) overlays.lastElementChild!.remove();
            const next = signatures.join('|');
            if (signature !== next || lastDocument !== view.state.doc) {
              previousGaps = gaps; signature = next; lastDocument = view.state.doc;
              dispatchLayoutDecorations(view, key, DecorationSet.create(view.state.doc, dec));
            }
            } finally { view.dom.classList.remove('pagination-measuring-cells'); }
          });
        };
        calculate(); document.addEventListener(editorLayoutResume, calculate);
        const observer = new ResizeObserver(calculate); observer.observe(view.dom);
        document.fonts.addEventListener('loadingdone', calculate); view.dom.addEventListener('compositionend', calculate);
        return { update: calculate, destroy() { overlays.remove(); centeredBorderStyle.remove(); cancelAnimationFrame(scheduled); observer.disconnect();
          document.removeEventListener(editorLayoutResume, calculate); document.fonts.removeEventListener('loadingdone', calculate); view.dom.removeEventListener('compositionend', calculate); } };
      },
    })];
  },
});
