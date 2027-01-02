import { parseHwpCellLine } from '../hwp-cell-line';
import { imageFloating } from '../image-floating';
import type { PrintedBox } from './export-textbox-projection';
import { hwpWrapFingerprint, normalizeHwpWrapText, parseHwpSourceWrap } from '../hwp-text-advances';
import { paragraphLineOffsets, paragraphTextWalker } from '../paragraph-fragments';

/** A disposable description of the printed body, measured after pagination.
 * Offsets count visible UTF-16 units. XML controls, tabs and list markers
 * are reconciled against the actual exported paragraph in the worker. */
export type PrintedParagraph = {
  page: number;
  top: number;
  pitch: number;
  font: number;
  width: number;
  normalLine?: { borderGap: number };
  leading?: boolean;
  clearance?: [number, number];
  nextImage?: { top: number; width: number; height: number };
  square?: { width: number; height: number; right: number; offset: number };
  inline?: { width: number; height: number; advance: number };
  lines: string[];
  align?: number;
  tabs?: number[];
  list?: { marker: number; left: number; before: number; after: number };
};

const units = (px: number) => Math.round(px * 75);

export function collectPrintedParagraphs(
  body: Element,
  page: number,
  output: PrintedParagraph[],
  cell = false,
  boxes: readonly PrintedBox[] = [],
  existingLines?: ReadonlySet<string>,
  illustrated = false,
) {
  const origin = body.getBoundingClientRect();
  const width = units(origin.width);
  if (width < 750) return;
  for (const p of body.querySelectorAll<HTMLElement>('p,h1,h2,h3,h4,h5,h6')) {
    const li = p.parentElement?.matches('li[data-list-label]') ? p.parentElement : null;
    if (p.parentElement !== body && !(li && li.parentElement?.parentElement === body && li.children.length === 1))
      continue;
    if (existingLines && !li && !p.querySelector('img[data-inline-image]')) continue;
    if (
      !p.textContent?.trim() ||
      p.textContent.length > 16384 ||
      ((!existingLines || !li) && p.matches('[data-hwp-body-line],[data-hwp-column-lines],[data-hwp-flow-line]')) ||
      p.querySelector(
        'svg,sub,sup,table,[data-document-field],[data-note-reference],[data-page-number],[data-word-overlap]',
      )
    )
      continue;
    const sourceWrap = cell ? parseHwpSourceWrap(p.dataset.hwpSourceWrap) : undefined;
    if (p.hasAttribute('data-hwp-source-wrap') && !sourceWrap?.fixedCell && !(existingLines && li)) continue;
    const floating = p.querySelector<HTMLImageElement>('img[data-image-floating]');
    if (
      floating &&
      (li ||
        cell ||
        boxes.length ||
        floating.parentElement !== p ||
        p.querySelectorAll('img').length !== 1 ||
        p.querySelector('br:not([data-flow-widget]),[data-docx-tab]') ||
        p.hasAttribute('data-print-paragraph-fragment'))
    )
      continue;
    const image = floating ? null : p.querySelector('img');
    if (
      image &&
      (cell ||
        li ||
        boxes.length ||
        image !== p.firstChild ||
        !image.matches('[data-inline-image]:not([data-image-floating])') ||
        p.querySelectorAll('img').length !== 1 ||
        p.querySelector('br,[data-docx-tab]') ||
        p.hasAttribute('data-print-paragraph-fragment'))
    )
      continue;
    const rect = p.getBoundingClientRect();
    const style = getComputedStyle(p);
    const font = units(parseFloat(style.fontSize));
    // Chromium reports "normal" rather than a numeric pitch for some
    // Word styles. A heading with explicit breaks can supply a pitch
    // if each authored line occupies exactly one printed row.
    const heading =
      !li &&
      !cell &&
      p.matches('h1,h2,h3,h4,h5,h6') &&
      p.dataset.wordLineRule === 'auto' &&
      p.dataset.wordLine === 'normal';
    const natural =
      style.lineHeight === 'normal' &&
      (heading || p.hasAttribute('data-print-word-body-line')) &&
      ![style.paddingTop, style.borderTopWidth, style.borderBottomWidth].some((v) => parseFloat(v));
    const clearance =
      heading && p.hasAttribute('data-word-paragraph-bottom-border') ? parseFloat(style.paddingBottom) : 0;
    const count = heading && natural ? p.querySelectorAll('br').length + 1 : 1;
    const pitch = units(
      natural ? (rect.height - clearance) / count : parseFloat(style.lineHeight) || parseFloat(p.style.lineHeight),
    );
    if (
      !Number.isFinite(font + pitch) ||
      font < 100 ||
      pitch < font * 0.9 ||
      pitch > 30000 ||
      rect.top < origin.top - 2 ||
      rect.width < origin.width * 0.4
    )
      continue;
    const walker = paragraphTextWalker(p);
    let raw = '';
    while (walker.nextNode()) raw += walker.currentNode instanceof Text ? walker.currentNode.data : '\n';
    if (li && existingLines?.has(hwpWrapFingerprint('• ' + raw.replace(/[\u00a0\u2007]/g, ' ')))) continue;
    const offsets = [0, ...paragraphLineOffsets(p)];
    const lines = offsets.map((from, i) => raw.slice(from, offsets[i + 1]).replace(/\s/gu, ''));
    if (lines.length > 256) continue;
    let cellPitch: number | undefined;
    if (sourceWrap?.fixedCell) {
      let end = 0;
      if (
        hwpWrapFingerprint(raw) !== sourceWrap.fingerprint ||
        Math.abs(units(sourceWrap.fixedCell.outer) - width) > 38 ||
        lines.length !== sourceWrap.ends.length
      )
        continue;
      const live = illustrated ? parseHwpCellLine(p.dataset.hwpCellLine) : null;
      const compact = lines.join('');
      // During native export the terminal line is already shortened.
      // Its height is not the advance for every line. Reuse verified
      // endpoints only for the same text, column and full set of rows.
      if (
        live &&
        normalizeHwpWrapText(compact) === compact &&
        Math.abs(rect.width - sourceWrap.fixedCell.text) < 0.15 &&
        Math.abs(rect.height - ((lines.length - 1) * live.advance + live.end)) < 0.15 &&
        sourceWrap.ends.at(-1) === compact.length
      ) {
        cellPitch = units(live.advance);
        lines.splice(0, lines.length, ...sourceWrap.ends.map((n, i) => compact.slice(sourceWrap.ends[i - 1] ?? 0, n)));
      } else if (lines.some((line, i) => (end += normalizeHwpWrapText(line).length) !== sourceWrap.ends[i])) continue;
    }
    if (natural && lines.length !== count) continue;
    const advance = units(rect.height - (natural ? clearance : 0)) - (lines.length - 1) * pitch;
    let inline: PrintedParagraph['inline'];
    if (image) {
      // Only a real, leading inline object can grow this first line. Measure
      // the extra ascent independently from the following text-only lines.
      const size = image.getBoundingClientRect();
      const h = units(size.height),
        w = units(size.width);
      if (
        lines.length < 2 ||
        h <= pitch ||
        w < 75 ||
        w + font > width ||
        Math.abs(size.top - rect.top) > 1 ||
        Math.abs(size.left - rect.left) > 1 ||
        advance < h ||
        advance > h + pitch ||
        style.direction !== 'ltr' ||
        !['left', 'start', 'justify'].includes(style.textAlign)
      )
        continue;
      inline = { width: w, height: h, advance };
    } else if (!cellPitch && Math.abs(advance - pitch) > 360) continue;
    const leading =
      boxes.length && !lines[0] && raw.startsWith('\n') && p.querySelector('br') ? lines.findIndex(Boolean) : 0;
    if (leading > 0) lines.splice(0, leading);
    if (lines.some((line) => !line)) continue;
    const top = Math.max(0, units(rect.top - origin.top) + leading * pitch);
    const measure: PrintedParagraph = { page, top, pitch: cellPitch ?? pitch, font, width, lines };
    if (inline) measure.inline = inline;
    if (floating && !measureSquare(measure, floating, style, rect, origin)) continue;
    if (natural && !image && !floating && !cell && p.dataset.wordLine === 'normal' && pitch <= 2 * font)
      measure.normalLine = { borderGap: units(clearance) };
    if (leading > 0) measure.leading = true;
    if (
      boxes.length &&
      !li &&
      ['left', 'start', 'justify'].includes(style.textAlign) &&
      !parseFloat(style.textIndent) &&
      !parseFloat(style.marginLeft) &&
      !parseFloat(style.marginRight)
    ) {
      // Only whole paragraphs beside a floating shape have a single pair
      // of margins. Leave partial wraps to the ordinary native engine.
      let left = 0,
        right = 0;
      for (const { bounds, box } of boxes) {
        const [t, r, b, l] = box.square!.margins;
        if (bounds.top - t > rect.top + 2 || bounds.bottom + b < rect.bottom - pitch / 75) continue;
        if (bounds.left <= origin.left && bounds.right > origin.left)
          left = Math.max(left, units(bounds.right + r - origin.left));
        if (bounds.left > origin.left + origin.width / 2 && bounds.right + r >= origin.right - 3)
          right = Math.max(right, units(origin.right - bounds.left + l));
      }
      if (left + right > 0 && width - left - right > font * 3) measure.clearance = [left, right];
    }
    if (style.direction === 'ltr' && (style.textAlign === 'left' || style.textAlign === 'start')) measure.align = 1;
    const tabs = Array.from(p.querySelectorAll<HTMLElement>('[data-docx-tab]'), (t) =>
      units(t.getBoundingClientRect().width),
    );
    if (tabs.length) measure.tabs = tabs;
    if (li) {
      const left = units(parseFloat(p.style.marginLeft) || rect.left - origin.left);
      const marker = Math.max(0, left + units(parseFloat(p.style.textIndent || style.textIndent)));
      if (!Number.isFinite(marker) || marker >= left || left >= width) continue;
      measure.list = {
        marker,
        left,
        before: units(parseFloat(style.marginTop)),
        after: units(parseFloat(style.marginBottom)),
      };
    }
    if (cell && (li || p.hasAttribute('data-print-paragraph-fragment'))) continue;
    // A physically separate inline picture following the paragraph can
    // otherwise keep a zero vertical origin and be read as a new sheet.
    const next = p.nextElementSibling;
    if (
      !cell &&
      !li &&
      next?.matches('p') &&
      !next.textContent?.trim() &&
      !next.querySelector('br,svg,[data-image-floating],[data-word-deletion]')
    ) {
      const images = next.querySelectorAll('img');
      if (images.length === 1) {
        const image = images[0].getBoundingClientRect();
        if (
          image.width > 0 &&
          image.height > 0 &&
          image.top >= rect.bottom - 1 &&
          image.left >= origin.left - 1 &&
          image.right <= origin.right + 1
        )
          measure.nextImage = {
            top: units(image.top - origin.top),
            width: units(image.width),
            height: units(image.height),
          };
      }
    }
    output.push(measure);
  }
}

// A paragraph entirely to one side of an aligned, square-wrapped
// picture has a constant measure. Do not coerce a partial wrap, run
// through a shape, or lock a line that is allowed to cross the full width.
function measureSquare(
  sample: PrintedParagraph,
  image: HTMLImageElement,
  css: CSSStyleDeclaration,
  paragraph: DOMRect,
  body: DOMRect,
) {
  const g = imageFloating(image.dataset.imageFloating);
  if (
    !g ||
    g.wrap?.type !== 1 ||
    g.hwpBodyFlow ||
    g.drawingGroup ||
    g.verticalPosition.relative !== 'paragraph' ||
    css.direction !== 'ltr' ||
    !['left', 'start', 'justify'].includes(css.textAlign) ||
    [css.textIndent, css.marginLeft, css.marginRight].some((value) => parseFloat(value)) ||
    Math.abs(paragraph.width - body.width) > 1 ||
    sample.lines.length < 2
  )
    return false;
  const box = image.getBoundingClientRect();
  const left = Math.abs(box.left - body.left) < 0.5;
  const gap = g.margins;
  const offset = Math.round((g.verticalPosition.offset ?? 0) / 127);
  if (
    (!left && Math.abs(box.right - body.right) > 0.5) ||
    box.width < 1 ||
    box.height < 1 ||
    Math.abs(box.top - paragraph.top - offset / 75) > 0.5 ||
    box.top - (gap?.top ?? 0) / 9525 >= paragraph.top + sample.pitch / 75 ||
    box.bottom + (gap?.bottom ?? 0) / 9525 < paragraph.bottom - sample.pitch / 75
  )
    return false;
  const right = Math.round((gap?.right ?? 0) / 127);
  const inset = units(box.width) + (left ? right : Math.round((gap?.left ?? 0) / 127));
  if (right < 0 || right > sample.width / 4 || inset <= 0 || inset + sample.font * 3 > sample.width) return false;
  const walker = paragraphTextWalker(image.parentElement!);
  const range = document.createRange();
  while (walker.nextNode()) {
    if (!(walker.currentNode instanceof Text) || !walker.currentNode.data.trim()) continue;
    range.selectNodeContents(walker.currentNode);
    for (const r of range.getClientRects()) {
      if (r.width > 0 && (left ? r.left < body.left + inset / 75 - 1 : r.right > body.right - inset / 75 + 1))
        return false;
    }
  }
  sample.clearance = left ? [inset, 0] : [0, inset];
  sample.square = { width: units(box.width), height: units(box.height), right, offset };
  return true;
}

// A table shrinking back onto the preceding sheet can also move the
// following body or unrelated table. Verify those moves using the print
// output of this save, including repeated paragraphs and cell contents.
export function printedPageKeys(sheets: HTMLElement[]) {
  let budget = 32000;
  const pages: string[][] = [];
  for (const sheet of sheets) {
    const keys: string[] = [];
    for (const p of sheet.querySelectorAll('.print-content :is(p,h1,h2,h3,h4,h5,h6)')) {
      if (--budget < 0) return;
      const text = p.textContent?.replace(/\s/gu, '');
      // Native HTML paste supplies its own visible marker for an item.
      const prefix = p.parentElement?.matches('ul > li[data-list-format="bullet"], ol > li[data-list-format="decimal"]')
        ? '•'
        : '';
      if (text) keys.push(hwpWrapFingerprint(prefix + text));
    }
    pages.push(keys);
  }
  return pages;
}

type PrintedCell = {
  span: number;
  width: number;
  paragraphs: PrintedParagraph[];
  picture?: { width: number; height: number; page: number };
};
type PrintedRow = { height: number; pages: number[]; cells: PrintedCell[] };
export type PrintedGrid = { left: number; top: number; rows: PrintedRow[] };

/** The paginator can split a logical row on a paragraph boundary. Keep
 * its text once, the minimum of the largest piece and the printed pitch
 * of each contained paragraph. Skip repeated headings, vertical merges,
 * explicit heights, fields and nested controls here. */
export function printedWordGrids(sheets: HTMLElement[], wordBody: boolean) {
  const grids = new Map<string, PrintedGrid | null>();
  let budget = 4096;
  for (const [page, paper] of sheets.entries()) {
    const content = paper.querySelector('.print-content');
    if (!content) continue;
    const origin = content.getBoundingClientRect();
    for (const table of content.querySelectorAll<HTMLTableElement>(':scope > table[data-export-grid]')) {
      const id = table.dataset.exportGrid!;
      if (grids.get(id) === null || !table.rows.length) continue;
      if ((budget -= table.rows.length) < 0) return [];
      // After a round trip an auto-height grid carries measured minima.
      // Only reuse intact single-line rows on one sheet. A split, explicit
      // fixed row, new paragraph, or different number of lines opts out.
      const measured =
        table.matches(
          ':is([data-table-anchor],[data-word-table-layout="autofit"])[data-hwp-measured-grid]:not([data-hwp-flow-grid],[data-hwp-table-continuation])',
        ) &&
        [...table.rows].every(
          (r) =>
            r.matches('[data-hwp-grid-row][data-row-split="allow"]') &&
            !r.hasAttribute('data-row-height-rule') &&
            [...r.cells].every(
              (c) => c.children.length === 1 && c.firstElementChild?.matches('p[data-hwp-cell-line^="1 "]'),
            ),
        );
      // Word minimum-pitch cells can also contain manual line breaks.
      // Re-measure only when all non-empty cells retain that rule and
      // the live lines still fit their authored rows on a single sheet.
      const minimum =
        !wordBody &&
        !measured &&
        table.matches('[data-table-anchor]:not([data-hwp-flow-grid],[data-hwp-table-continuation])') &&
        !!table.querySelector('p[data-word-line-rule="atLeast"] br') &&
        [...table.rows].every(
          (r) =>
            r.matches('[data-hwp-grid-row][data-row-split="allow"]') &&
            !r.hasAttribute('data-row-height-rule') &&
            [...r.cells].every(
              (c) =>
                c.children.length === 1 &&
                (!c.textContent?.trim() || c.firstElementChild?.matches('p[data-word-line-rule="atLeast"]')),
            ),
        );
      const illustrated =
        !wordBody &&
        !minimum &&
        !measured &&
        table.rows.length === 1 &&
        table.matches('[data-table-anchor]:not([data-hwp-flow-grid],[data-hwp-table-continuation])') &&
        table.rows[0].matches('[data-hwp-grid-row][data-row-split="allow"]:not([data-row-height-rule])') &&
        !!table.querySelector('img[data-inline-image]') &&
        !!table.querySelector('p[data-hwp-source-wrap*="fixedCell"]');
      if (!wordBody && !measured && !minimum && !illustrated) continue;
      if ((measured || minimum || illustrated) && grids.has(id)) {
        grids.set(id, null);
        continue;
      }
      const box = table.getBoundingClientRect();
      const grid: PrintedGrid = grids.get(id) ?? {
        left: units(box.left - origin.left),
        top: units(box.top - origin.top),
        rows: [],
      };
      const ok = [...table.rows].every((row) => {
        const index =
          measured || minimum || illustrated
            ? row.rowIndex
            : Number(row.dataset.exportAutoRow ?? row.dataset.exportPictureRow);
        if (
          !Number.isInteger(index) ||
          index < 0 ||
          index > grid.rows.length ||
          index < grid.rows.length - 1 ||
          (budget -= row.cells.length) < 0
        )
          return false;
        const height = units(row.getBoundingClientRect().height);
        if (height < 100 || height > 100000 || !row.cells.length) return false;
        if ((minimum || illustrated) && !(Math.abs(units(parseFloat(row.style.height)) - height) <= 75)) return false;
        const current = grid.rows[index];
        if (current && (current.pages.at(-1) !== page - 1 || current.cells.length !== row.cells.length)) return false;
        const line: PrintedRow = current ?? { height, pages: [], cells: [] };
        line.height = Math.max(height, line.height);
        line.pages.push(page);
        grid.rows[index] = line;
        return [...row.cells].every((cell, j) => {
          if (
            cell.rowSpan !== 1 ||
            cell.querySelector(':scope > :not(p,h1,h2,h3,h4,h5,h6),svg,table,[data-document-field]')
          )
            return false;
          const width = units(cell.getBoundingClientRect().width);
          const c: PrintedCell = line.cells[j] ?? { width, span: cell.colSpan, paragraphs: [] };
          if (width < 750 || c.span !== cell.colSpan || Math.abs(width - c.width) > 15) return false;
          const image = cell.querySelector('img');
          // A picture can move as a unit while its neighbour splits.
          // Those two fragments do not supply an intact row height.
          if (line.pages.length > 1 && (image || c.picture)) return false;
          if (image) {
            // A decorative image cell must be left intact. Measure text
            // only in its siblings, never around or behind the picture.
            if (
              (!wordBody && !illustrated) ||
              c.picture ||
              c.paragraphs.length ||
              cell.children.length !== 1 ||
              cell.textContent?.trim() ||
              !image.matches('p > img[data-inline-image]:only-child:not([data-image-floating])') ||
              cell.querySelector('br') ||
              image.parentElement !== cell.firstElementChild
            )
              return false;
            const rect = image.getBoundingClientRect();
            const w = units(rect.width),
              h = units(rect.height);
            if (w < 75 || h < 75 || w > width + 15 || h > height + 15) return false;
            c.picture = { width: w, height: h, page };
          } else if (c.picture && cell.children.length) return false;
          const paragraphs: PrintedParagraph[] = [];
          collectPrintedParagraphs(cell, page, paragraphs, true, [], undefined, illustrated);
          if (paragraphs.length !== [...cell.children].filter((p) => p.textContent?.trim()).length) return false;
          if (measured && paragraphs.some((p) => p.lines.length !== 1)) return false;
          if (illustrated && paragraphs.some((p) => p.top + p.font + (p.lines.length - 1) * p.pitch > height + 15))
            return false;
          if (minimum && paragraphs.some((p) => p.pitch * p.lines.length > height + 75)) return false;
          c.paragraphs.push(...paragraphs);
          line.cells[j] = c;
          return true;
        });
      });
      grids.set(id, ok ? grid : null);
    }
  }
  return Array.from(grids.values()).filter((g): g is PrintedGrid => !!g);
}
