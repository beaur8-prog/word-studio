import { measureColumnAnchors, type ColumnAnchor } from './print-column-anchors';
import { restoreHwpInsets } from '../hwp-cell-insets';
import { nativePasteHtml } from './markup-ranges';
import { fitCondensedLines, fitHeadingTracking, markExpandedLines, restoreCondensedLines } from './condensed-lines';
import { captureBullets, projectBulletLines, restoreBulletLists } from './print-bullets';
import { captureFlowLines, parseFlowLine } from '../hwp-flow-line';
import { parseFlowGrid } from '../hwp-flow-grid';
import { markContents, restoreHancomReferences } from './reference-bridge';
import { nativeOverhangOriginAttribute } from '../hwp-table-continuation';
import { clearHwpSingleCellLineProjection } from '../hwp-source-cell-lines';
import { hwpCenteredCellLabelsAttribute, hwpNativeCompactRowAttribute, markHwpNativeCompactRow } from '../hwp-centered-cell-labels';
import { activeHwpLatinFont, hwpLatinFontAttribute } from '../hwp-latin-font';
import { characterScaleProperty } from '../character-scale';
import { clearHwpNestedCellFaceProjection } from '../hwp-nested-cell-face-print';
import { clearHwpNativeCellWidthProjection } from '../hwp-source-cell-lines';
import { hwpSourceAdvanceRun } from '../hwp-text-advance-layout';
import { generateHTML } from '@tiptap/core';
import { editorExtensions, parseDocumentHtml } from '../extensions';
import { sanitizeImportedHtml } from '../document-html';
import type { PageSettings, StudioDocument } from '../types';
import { placeSectionFrames, sameSectionFrameSettings } from '../section-frame-settings';
import { HwpReaderSession } from './reader';
import { layoutCheckpoint, type LayoutCheckpoint } from '../editor-layout-task';
import { checkHwpHtmlSize, hwpHtmlBytes, type EditableHwp } from './conversion';
import { createPrintLayout } from '../print-layout';
import { setHwpPrintMeasureScale, useWindowsHwpMetrics } from './layout-platform';
import { fitWindowsTerminalSpacing } from './windows-flow';
import { hwpPageCutSource } from '../hwp-page-cut';
import { applyOverflowFits } from './measured-flow';
import { hwpWrapFingerprint, parseHwpSourceWrap } from '../hwp-text-advances';
import { fitMixedCellLines } from './fit-mixed-cell-lines';
import { collectPrintedParagraphs, printedPageKeys, printedWordGrids, type PrintedGrid, type PrintedParagraph } from './print-paragraphs';
import { wordLayoutOptions } from '../word-trailing-spaces';
import { pageMargins, paperDimensions, wordContentLanguage } from '../types';
import { measuredPicturePosition } from './picture-placement';
import { imageFloating, imageOutsidePaper } from '../image-floating';
import { layoutTabs, parseTabStops } from '../document-tabs';
import { paintHwpProgress, type HwpProgressReporter } from './progress';
import { cssPixels, hwpCellAdvance, parseHwpCellLine } from '../hwp-cell-line';
import { unwrapHwpCellPrefixes } from '../hwp-cell-terminal';
import { encodeHwpBodyLine, parseHwpBodyLine } from '../hwp-body-line';
import { questionPairTypography } from '../hwp-question-pair';
import { tableAnchor } from '../table-anchor';
import { sealHwpRowReserves } from '../hwp-row-reserve';
import { nativeBoxAnchor, measurePrintedBox, prepareHwpExportTextBoxes, type PrintedBox } from './export-textbox-projection';
import { measuredTableLead } from './export-table-lead';
import { blankMasterCover } from './master-cover';
import { measuredContinuationPlacement, measuredPaperForm, measuredPaperHeaderTable, measuredRasterTablePair, nativeContinuedTableAttribute, type PaperHeaderTable,
  type RasterTablePair, type TablePlacement } from './export-table-placement';
import { measuredStandalonePictureSources, nativeStandalonePictureAttribute, type StandalonePictureMeasurement } from './export-picture-line';
import { measuredTerminalEmptyFonts, type TerminalEmptyFonts } from './export-empty-paragraph-format';
import { measuredAuthoredSingleLines, type AuthoredSingleLine, measuredAuthoredTerminalWrap, measuredTerminalPageBreak, type AuthoredTerminalWrap, type TerminalPageBreak } from './export-terminal-page-break';
import { measuredNativePageHead, type NativePageHead } from './export-page-head';
import { measuredNativeTableFragment } from './export-native-table-fragment';
import type { AuthoredNativeTableFragment } from '../table-anchor-data';
import { nativeNumberSpacing } from './fixed-pitch-numbers';
import { measuredSplitTableGaps, type SplitTableGap } from './export-table-gap';
import { recordCellStrokes, captureNativeTables } from './table-design';
import { measuredEmptyTableRows, type EmptyTableRows } from './export-empty-table-rows';

// The standalone Word paragraph represents trailing spaces on one native
// inline-object line. Rejoin only the measured tail, using this section's
// actual column width, not the size of the document's first sheet.
function measureInlineTableTails(content: Element) {
  for (const p of content.querySelectorAll<HTMLElement>('table[data-hwp-inline-table-top] + p[data-hwp-inline-table-spaces="after"]')) {
    const table = p.previousElementSibling as HTMLTableElement;
    const text = p.textContent || '';
    if (!/^ {1,256}$/.test(text) || p.closest('td,th') || Math.round((cssPixels(p.style.lineHeight) ?? 0) * 15) !== 2 ||
        p.querySelector('br,img,svg,a,[data-document-field],[data-note-reference],[data-docx-tab]')) continue;
    // One terminal separator does not print. A longer run can wrap if
    // there is insufficient room for its half-em spaces beside the grid.
    const right = Math.min(content.getBoundingClientRect().right, p.parentElement!.getBoundingClientRect().right);
    const available = right - table.getBoundingClientRect().right;
    const size = parseFloat(getComputedStyle(p).fontSize);
    if (text.length === 1 || text.length * size / 2 <= available)
      table.dataset.exportTableTail = String(text.length);
  }
}

// The print paginator inserts real page markers between its sheets. A
// blank line can be the original spacer immediately after an inline
// heading. Carry only that exact, unedited adjacency across pagination.
function inlineGridSpacers(source: HTMLElement) {
  const guides = new Map<string, string>();
  for (const p of source.querySelectorAll<HTMLElement>(':scope > table[data-hwp-flow-grid] + p[data-hwp-flow-line]:empty')) {
    const raw = p.dataset.hwpFlowLine!;
    const line = parseFlowLine(raw);
    if (!line || line[5] || line[6] || line[7][2].length !== 1) continue;
    const table = p.previousElementSibling!;
    const measure = table.getAttribute('data-hwp-flow-grid')!;
    const grid = parseFlowGrid(measure);
    if (!grid || !grid[7] || grid[7][1] !== -1 || grid[7][2] !== 1 || grid[8] ||
        grid[0] !== line[0] || grid[1] !== line[1]) continue;
    const head = grid[2][2][0];
    if (head[1] === 0 && head[2] + head[5] === line[7][2][0][1]) guides.set(raw, guides.has(raw) ? '' : measure);
  }
  return (root: HTMLElement) => {
    for (const marker of root.querySelectorAll<HTMLElement>(':scope > [data-page-break]')) {
      const prev = marker.previousElementSibling as HTMLElement | null;
      const next = marker.nextElementSibling as HTMLElement | null;
      if (!prev || !next) continue;
      // The prefix is the leading space on the same line as the table.
      // Do not leave its Word-only paragraph stranded on a blank page.
      if (prev.matches('p[data-hwp-inline-table-spaces="true"]') && /^ {1,256}$/.test(prev.textContent ?? '') &&
          !prev.querySelector('br,img,a,[data-document-field],[data-docx-tab]') &&
          next.matches('table[data-hwp-kept-table-page][data-hwp-inline-table-top]')) {
        prev.before(marker);
      } else if (prev.dataset.hwpFlowGrid && next.matches('p[data-hwp-flow-line]:empty') &&
          guides.get(next.dataset.hwpFlowLine!) === prev.dataset.hwpFlowGrid) {
        marker.remove();
      }
    }
  };
}

async function renderedBody(root: HTMLElement, doc: StudioDocument, printed: ReadonlyMap<string, PrintedBox>, checkpoint?: LayoutCheckpoint) {
  // HTML does not carry editor CSS. Resolve the document defaults and heading
  // appearance before handing it to a parser that understands inline styles.
  const margins = pageMargins(doc.page);
  const [width] = paperDimensions(doc.page);
  root.className = 'tiptap';
  root.style.cssText = `position:fixed;visibility:hidden;pointer-events:none;left:-100000px;top:0;padding:0;min-height:0;width:${(width - margins.left - margins.right) * 96 / 25.4}px;`;
  document.body.append(root);
  try {
    const textBoxes = prepareHwpExportTextBoxes(root, printed);
    // The native style bridge temporarily tags complete text-style
    // runs by color. Preserve the inherited ink on scaled Word text too.
    const styledRuns = [...root.querySelectorAll<HTMLElement>(
      `span[${hwpLatinFontAttribute}],span[style*="${characterScaleProperty}"]`)]
      .filter(span => activeHwpLatinFont(span.getAttribute(hwpLatinFontAttribute), span.style.fontFamily) ||
        !span.style.color && span.style.getPropertyValue(characterScaleProperty))
      .map(span => ({ span, color: getComputedStyle(span).color }));
    const emptyText = 'WORDSTUDIO-EMPTY-PARAGRAPH-' + crypto.randomUUID();
    const literal = root.textContent ?? '';
    // Fixed line boxes emitted by the Hancom pagination bridge can
    // describe painted ink, with a different authored em or pitch.
    // The native restoration passes already replay those measurements.
    const projected = !!root.querySelector('[data-hwp-flow-line],[data-hwp-body-line],[data-hwp-flow-grid],[data-hwp-column-lines],[data-hwp-source-wrap]');
    const emptyCellText = ['\u2060', '\u200b', '\ue000', '\ue001', '\ue002'].find(text => !literal.includes(text));
    let emptyCount = 0, emptyCells = 0;
    // Read the same rendered source before changing any of its paragraphs.
    // Interleaving computed styles with replacements forces Chromium to
    // recalculate the large attached tree for each paragraph.
    const replacements: { element: HTMLElement; paragraph: HTMLParagraphElement; span: HTMLSpanElement }[] = [];
    for (const element of root.querySelectorAll<HTMLElement>('p,h1,h2,h3,h4,h5,h6')) {
      const computed = getComputedStyle(element), paragraph = document.createElement('p'), span = document.createElement('span');
      paragraph.style.cssText = element.style.cssText;
      if (element.dataset.hwpColumnLines) paragraph.dataset.hwpColumnLines = element.dataset.hwpColumnLines;
      if (element.dataset.tabStops) paragraph.dataset.tabStops = element.dataset.tabStops;
      for (const property of ['text-align', 'line-height', 'margin-top', 'margin-bottom', 'margin-left', 'margin-right', 'text-indent']) paragraph.style.setProperty(property, computed.getPropertyValue(property));
      // The engine's fixed-pixel line spacing uses a different internal scale.
      // Relative spacing preserves the measured CSS line box without halving it.
      const font = parseFloat(computed.fontSize), policy = parseHwpCellLine(element.dataset.hwpCellLine);
      const bodyLine = parseFloat(computed.lineHeight) === 0 && parseHwpBodyLine(element.dataset.hwpBodyLine);
      const line = policy ? hwpCellAdvance(policy, font) : parseFloat(computed.lineHeight);
      if (bodyLine) paragraph.style.lineHeight = `${bodyLine.percent}%`;
      else if (line > 0 && font > 0) paragraph.style.lineHeight = `${Math.round(line / font * 100)}%`;
      for (const property of ['font-family', 'font-size', 'font-weight', 'font-style', 'color']) span.style.setProperty(property, computed.getPropertyValue(property));
      // Word's minimum is the authored floor, not the temporary height
      // used to paint a larger run, formula or picture in the editor.
      const rule = element.dataset.wordLineRule;
      if (policy && (policy.rule === 'Fixed' || policy.rule === 'Minimum') &&
          (element.closest('td[colspan],th[colspan]') && policy.rule === 'Fixed' ||
           policy.base === policy.advance && rule === (policy.rule === 'Fixed' ? 'exact' : 'atLeast')))
        paragraph.dataset.exportLeading = (policy.rule === 'Fixed' ? 'exact ' : 'atLeast ') + Math.round(policy.advance * 15);
      if (!projected && !policy && (rule === 'atLeast' || rule === 'exact')) {
        const authored = cssPixels(element.dataset.wordLine) ?? cssPixels(element.style.lineHeight);
        if (authored && authored >= 1 / 15 && authored <= 2000)
          paragraph.dataset.exportLeading = rule + ' ' + Math.round(authored * 15);
      }
      const heading = /^H([1-6])$/.exec(element.tagName)?.[1];
      const id = element.dataset.wordParagraphStyle;
      if (heading || id && id !== 'Normal') {
        paragraph.dataset.exportKey = heading && (!id || id === 'Normal') ? 'Heading' + heading : id!;
        paragraph.dataset.exportName = element.dataset.wordParagraphStyleName || (heading ? 'Heading ' + heading : id!);
      }
      // CSSOM collapses the margins to shorthand, which the native HTML
      // reader ignores. It also adds a positive first-line indent to the
      // entire paragraph. Counteract that once in the transport, not in
      // the editable document or at each subsequent re-open.
      const indent = parseFloat(computed.textIndent) || 0;
      const left = (parseFloat(computed.marginLeft) || 0) - Math.max(0, indent);
      // An authored empty line is a spacer of exactly its own height.
      // Never turn the editor's default paragraph gap into another 10 px
      // of native spacing. Explicit before/after values still round-trip.
      const blankLine = element.tagName === 'P' && !element.childNodes.length && element.style.fontSize &&
        element.style.lineHeight && font > 0 && line > 0;
      const before = blankLine && !element.style.marginTop ? '0px' : computed.marginTop;
      const after = blankLine && !element.style.marginBottom ? '0px' : computed.marginBottom;
      const insets = 'margin-left:' + left + 'px;margin-right:' + computed.marginRight +
        ';margin-top:' + before + ';margin-bottom:' + after + ';';
      paragraph.setAttribute('style', paragraph.style.cssText.replace(/(?:^|;)\s*margin(?:-(?:left|right|top|bottom))?\s*:[^;]*/gi, '') + ';' + insets);
      if (element.tagName === 'P' && !element.childNodes.length && element.style.fontSize && font > 0 && line > 0) {
        const parent = element.parentElement;
        const compactCellLine = parent?.matches('td,th') &&
          parent.closest('table')?.hasAttribute(nativeContinuedTableAttribute) &&
          [element.previousElementSibling, element.nextElementSibling].every(neighbor => {
            if (neighbor?.tagName !== 'P' || !neighbor.textContent?.trim()) return false;
            const style = getComputedStyle(neighbor);
            return font < parseFloat(style.fontSize) && line < parseFloat(style.lineHeight);
          });
        // A spacer between matching native continuation runs is measured
        // relative to its own em. A second carrier outside that run would
        // assign the default character shape to the empty paragraph.
        if (compactCellLine) delete paragraph.dataset.exportLeading;
        // The native HTML parser drops empty spans. Carry the authored
        // character style without broadening a table's automatic cell width.
        if (parent === root) {
          span.textContent = emptyText;
          emptyCount++;
        } else if (emptyCellText && (compactCellLine ||
            // An empty cell or spacer has no run for the native paste to
            // style. Without this marker a 3 pt rule becomes a 10 pt line
            // on the next import. Leave unstyled defaults on their fast path.
            parent?.matches('td,th') && (Math.round(font*75) < 1000 || !!paragraph.dataset.exportLeading) ||
            // Empty lines above or between nested grids still reserve their
            // own em. Defaulting to 10pt can hide the final row of the cell.
            parent?.matches('td,th') && parent.querySelector(':scope > table'))) {
          span.textContent = emptyCellText;
          emptyCells++;
        }
      }
      replacements.push({ element, paragraph, span });
      const pause = checkpoint?.();
      if (pause) await pause;
    }
    for (const { element, paragraph, span } of replacements) {
      if (!span.hasChildNodes()) span.append(...element.childNodes);
      // Native HTML paste trims a whole cell paragraph of spaces, even
      // though the same text is preserved inside a longer paragraph.
      // Terminate its last run temporarily, retaining all style boundaries.
      if (emptyCellText && element.parentElement?.matches('td,th') &&
          /^[ \t\u00a0\u2007\u2005\u3000]+$/.test(span.textContent ?? '') &&
          !span.querySelector('br,img,[data-document-note],[data-document-field]')) {
        const walker = document.createTreeWalker(span, NodeFilter.SHOW_TEXT);
        let tail: Text | undefined;
        for (let node = walker.nextNode(); node; node = walker.nextNode())
          if (node.textContent) tail = node as Text;
        if (tail) { tail.appendData(emptyCellText); emptyCells++; }
      }
      paragraph.append(span);
      element.replaceWith(paragraph);
      const pause = checkpoint?.();
      if (pause) await pause;
    }
    for (const { span, color } of styledRuns) span.style.color = color;
    // The Hancom parser reads cell dimensions, rather than Tiptap's grid attrs
    // and TR heights. Materialize the same grid in TD CSS before serialization.
    // Read all sizes before any writes. A plain table created in Studio has
    // CSS defaults but no inline padding, borders or vertical alignment.
    // Hancom's own defaults differ from those of the editor.
    const measuredCells: { cell: HTMLTableCellElement; width: number; height: number; defaults: [string, string][] }[] = [];
    for (const table of root.querySelectorAll<HTMLTableElement>('table')) {
      const rows = Array.from(table.rows);
      const heights = rows.map(row => parseFloat(row.style.height) || row.getBoundingClientRect().height);
      for (const [index, row] of rows.entries()) {
        for (const cell of row.cells) {
          const widths = cell.getAttribute('colwidth')?.split(',').map(Number);
          const width = widths?.length && widths.every(n => Number.isFinite(n) && n > 0)
            ? widths.reduce((sum, n) => sum + n, 0) : cell.getBoundingClientRect().width;
          const height = heights.slice(index, index + cell.rowSpan).reduce((sum, value) => sum + value, 0);
          const css = getComputedStyle(cell), defaults: [string, string][] = [];
          const include = (key: string) => {
            if (!cell.style.getPropertyValue(key)) defaults.push([key, css.getPropertyValue(key)]);
          };
          include('vertical-align');
          if (cell.tagName === 'TH') include('background-color');
          for (const side of ['top', 'right', 'bottom', 'left']) {
            include('padding-' + side);
            for (const part of ['style', 'color', 'width']) include('border-' + side + '-' + part);
          }
          measuredCells.push({ cell, width, height, defaults });
        }
        const pause = checkpoint?.();
        if (pause) await pause;
      }
    }
    for (const { cell, width, height, defaults } of measuredCells) {
      for (const [property, value] of defaults) cell.style.setProperty(property, value);
      restoreHwpInsets(cell);
      recordCellStrokes(cell);
      cell.style.width = width + 'px';
      if (height) cell.style.height = height + 'px';
    }
    nativeNumberSpacing(root);
    const html = nativePasteHtml(root.innerHTML) || '<p></p>';
    const cells = emptyCells && emptyCellText ? { text: emptyCellText, count: emptyCells } : undefined;
    return { html, ...textBoxes, emptyParagraphs: emptyCount || cells ? { text: emptyText, count: emptyCount, cells } : undefined };
  } finally { root.remove(); }
}

// Measure the same break opportunities as the editable paragraph. Use a
// common line box so native leading and last-line policy don't affect the
// count. Never lock lines or clip text after an edit.
function fitWrappedText(p: HTMLElement, runs: HTMLElement[], copy: HTMLElement, probe: HTMLElement, width: number, count: number, body = false, overhang = 0) {
  if (!Number.isInteger(count) || count < 1 || count > 10 || !Number.isFinite(width) || width <= 8) return;
  const targets = [...copy.querySelectorAll<HTMLElement>('span')].filter(isFontRun);
  const cell = p.closest<HTMLTableCellElement>('td,th');
  // The collapsed border and Word's rounded column grid can each
  // consume a pixel in a measured multi-line cell.
  const windows = useWindowsHwpMetrics();
  const label = width <= 128 && p.style.textAlign === 'center' &&
    runs.some(s => parseFloat(s.style.letterSpacing) < 0);
  // DOCX stores column edges in twips. The whole-pixel grid can
  // hand a fractional pixel to a neighbouring column. Compare the
  // actual text area with the smaller width, allowing for the source
  // reader rounding its width and its two padding values independently.
  const outer = parseFloat(cell?.style.width ?? '');
  const padded = width + parseFloat(cell?.style.paddingLeft ?? '') + parseFloat(cell?.style.paddingRight ?? '');
  const rounding = cell && !windows && (count > 1 || label) && cell.colSpan === 1 &&
    Number(cell.getAttribute('colwidth')) === Math.ceil(outer) && Math.abs(outer - padded) < .15 &&
    cell.closest('table')?.matches(':is([data-table-anchor],[data-hwp-inline-table-top]):not([data-hwp-measured-grid])')
    ? Math.min(1, Math.max(0, padded - Math.floor(outer))) : 0;
  // A fixed one-line cell can sit exactly on the right border in HWP,
  // then wrap after DOCX rounds *both* collapsed edges to pixels. Apply
  // this margin only to outlined, measured cells with a Latin word.
  const outlined = count === 1 && cell?.colSpan === 1 && cell.rowSpan === 1 &&
    cell.closest('table')?.matches('[data-hwp-measured-grid]') &&
    parseFloat(cell.style.borderLeftWidth) > 0 && parseFloat(cell.style.borderRightWidth) > 0 &&
    /\p{Script=Latin}{2}/u.test(p.textContent ?? '');
  const inset = !cell ? 0 : outlined || windows && (count > 1 || label) ? 2 : 1 + rounding;
  copy.style.cssText += `;width:${width - inset}px;margin:0;white-space:break-spaces;overflow-wrap:break-word;line-height:64px;font-variant-ligatures:none`;
  for (const s of copy.querySelectorAll<HTMLElement>('span')) s.style.lineHeight = '64px';
  probe.replaceChildren(copy);
  // Different font ascents may add a pixel to the common 64px box.
  // Do not mistake it for a full additional line.
  const mixedAscent = body || windows;
  const fitsLines = () => copy.offsetHeight <= count * 64 + (mixedAscent ? 8 : 0);
  if (fitsLines()) {
    // A substituted Latin face at Hancom's negative tracking may fit
    // two stored lines into one. Relax only the affected runs, only
    // when the exact cell and text survive and two lines still fit.
    if (windows && cell && count === 2 && copy.offsetHeight < 80 &&
        /\p{Script=Latin}{2}/u.test(p.textContent ?? '') && targets.length === runs.length) {
      const wrap = parseHwpSourceWrap(p.dataset.hwpSourceWrap);
      if (wrap?.ends.length === 2 && wrap.cellWidth && Math.abs(wrap.cellWidth.text - width) < .2 &&
          wrap.fingerprint === hwpWrapFingerprint(p.textContent ?? '')) {
        const narrow = targets.map(t => (parseFloat(t.style.letterSpacing) || 0) < -1 &&
          /\p{Script=Latin}{2}/u.test(t.textContent ?? ''));
        targets.forEach((target, i) => { if (narrow[i]) target.style.letterSpacing = '0px'; });
        if (copy.offsetHeight > 100 && fitsLines())
          runs.forEach((run, i) => { if (narrow[i]) run.style.letterSpacing = '0px'; });
      }
    }
    return;
  }
  const spacing = targets.map(s => parseFloat(s.style.letterSpacing) || 0);
  const fonts = targets.map(s => parseFloat(getComputedStyle(s).fontSize));
  // Body spacing is stored by Word in twips (15 per CSS pixel). Apply
  // the 11% limit per run, including smaller annotations. Table cells
  // retain the existing tenths-of-a-pixel measurement and scale limits.
  const units = body ? 15 : 10;
  const font = Math.min(...fonts);
  const scales = targets.map(s => Number(s.firstElementChild instanceof HTMLElement &&
    s.childNodes.length === 1 ? s.firstElementChild.style.getPropertyValue(characterScaleProperty) : 0) || 100);
  const mixed = scales.some(s => s !== scales[0]);
  const limits = scales.map((scale, i) => {
    if (body) return Math.floor(fonts[i] * .11 * units);
    if (mixedAscent && cell && count > 1 && scale < 100 && p.dataset.hwpSourceWrap)
      return Math.floor(fonts[i] * 1.1);
    const scaled = cell && (cell.colSpan > 1 || cell.rowSpan > 1 || mixed) && scale >= 70 && scale < 100;
    return Math.floor(font * Math.max(1.05, scaled ? (100 - scale) / 10 : 0));
  });
  let low = 1, high = Math.min(3 * units, Math.max(...limits));
  const adjusted = (i: number, amount: number) => (body ? Math.round(spacing[i] * units) / units : spacing[i]) -
    Math.min(amount, limits[i]) / units;
  const fits = (amount: number) => {
    targets.forEach((s, i) => s.style.letterSpacing = adjusted(i, amount) + 'px');
    return fitsLines();
  };
  if (high < low) return;
  if (!fits(high)) {
    // Some justified source lines extend past the right text boundary.
    // Only use measured overhang if even the tightest setting adds a
    // line. Keep within half an em and DOCX's whole-twip precision.
    const extra = Math.floor(overhang * 15) / 15;
    if (!body || cell || !(extra > 0 && extra <= font / 2) || parseFloat(p.style.marginRight)) return;
    copy.style.width = width + extra + 'px';
    if (!fitsLines()) return;
    p.style.marginRight = -extra + 'px';
    low = 0;
  }
  while (low < high) {
    const mid = Math.floor((low + high) / 2);
    if (fits(mid)) high = mid;
    else low = mid + 1;
  }
  runs.forEach((s, i) => s.style.letterSpacing = adjusted(i, low) + 'px');
}

function isFontRun(s: HTMLElement) {
  return s.style.letterSpacing.endsWith('px') || !!s.style.fontSize;
}

// A form can align several fields with literal spaces. A Windows
// fallback face may paint these much narrower than Hancom. Use the
// measured line extent, adjusting just the blank runs in whole twips.
function fitBlankFields(p: HTMLElement, copy: HTMLElement, probe: HTMLElement, ink: number, width: number) {
  if (!(ink > width * .5 && ink <= width - 5) || !p.closest('td,th') ||
      p.querySelector(':not(span)') || /[\t\n\r]/.test(p.textContent ?? '')) return false;
  const runs = [...p.children] as HTMLElement[];
  if (!runs.length || runs.some(r => r.tagName !== 'SPAN' || r.childNodes.length !== 1 ||
      (r.children.length && r.firstElementChild!.children.length) || !r.style.fontSize || r.id || r.querySelector('[id]'))) return false;
  const fields = runs.flatMap(run => run.textContent?.match(/ {3,}/g) ?? []);
  const length = fields.join('').length;
  if (fields.length < 2 || length < 12 || !fields.some(value => value.length >= 6)) return false;
  copy.style.cssText += ';width:max-content;white-space:pre;margin:0;text-indent:0';
  probe.replaceChildren(copy);
  const extra = Math.floor((ink - copy.getBoundingClientRect().width) * 15 / length);
  if (extra > 60 && runs.length === 1 && /^[\x20-\x7E]+$/.test(p.textContent ?? '') &&
      /[A-Za-z]{3}/.test(p.textContent ?? '') && parseFloat(runs[0].style.letterSpacing) <= -1) {
    // Some Latin forms use negative tracking across the entire run.
    // Filling the field alone would make each space wider than a digit.
    const target = copy.firstElementChild as HTMLElement;
    target.style.letterSpacing = '0px';
    if (Math.abs(copy.getBoundingClientRect().width - ink) < ink * .04) {
      runs[0].style.letterSpacing = '0px';
      return true;
    }
  }
  if (extra <= 1 || extra > 60) return false;
  for (const run of runs) {
    const parts = run.textContent?.split(/( {3,})/).filter(Boolean);
    if (!parts?.some(text => /^ {3,}$/.test(text))) continue;
    const base = Math.floor((parseFloat(run.style.letterSpacing) || 0) * 15 + .001);
    run.replaceWith(...parts.map(text => {
      const span = run.cloneNode(true) as HTMLElement;
      (span.firstElementChild ?? span).textContent = text;
      if (/^ {3,}$/.test(text)) span.style.letterSpacing = (base + extra) / 15 + 'px';
      return span;
    }));
  }
  return true;
}

// A Windows fallback can add a fraction of a pixel at the last
// tab stop. Keep the stop, every visible glyph and the trailing space.
// Change only the space's advance, in units that survive DOCX.
function fitColumnTabSpace(p: HTMLElement, copy: HTMLElement, probe: HTMLElement, width: number) {
  const tabs = p.querySelectorAll('[data-docx-tab]');
  const stops = parseTabStops(p.dataset.tabStops);
  const run = [...p.querySelectorAll('span')].at(-1);
  if (!tabs.length || !stops.length || stops.some(stop => stop.type !== 'left' || stop.leader) ||
      !run || run.id || run.childNodes.length !== 1 || !(run.firstChild instanceof Text) ||
      !/\S $/.test(run.firstChild.data) || !p.textContent?.endsWith(run.firstChild.data) ||
      !Number.isFinite(width) || width <= 0) return;
  copy.style.whiteSpace = 'pre';
  copy.style.textAlign = 'left';
  copy.style.width = width + 'px';
  probe.replaceChildren(copy);
  layoutTabs(probe);
  const end = [...copy.querySelectorAll('span')].at(-1)?.firstChild;
  if (!(end instanceof Text) || end.data !== run.firstChild.data) return;
  const range = document.createRange();
  range.setStart(end, end.length - 1); range.setEnd(end, end.length);
  const space = range.getBoundingClientRect();
  const overflow = space.right - copy.getBoundingClientRect().right;
  if (overflow <= 0 || overflow + .2 > space.width * .75) return;
  const blank = run.cloneNode(false) as HTMLElement;
  blank.textContent = ' ';
  const prior = parseFloat(getComputedStyle(end.parentElement!).letterSpacing) || 0;
  blank.style.letterSpacing = Math.floor((prior - overflow - .2) * 15) / 15 + 'px';
  run.firstChild.deleteData(end.length - 1, 1);
  run.after(blank);
}

// Some inline text frames consist of a single merged text cell and
// an empty grid around it. CSS paints half the outside border beyond
// the grid. Recover only those two measured halves when the native
// advances and unmodified insets account for the entire cell height.
function fitFrameBorders(p: HTMLElement, count: number, probe: HTMLElement) {
  const cell = p.parentElement;
  if (!(cell instanceof HTMLTableCellElement) || cell.rowSpan < 2 || cell.childElementCount !== 1 ||
      cell.style.verticalAlign !== 'middle' || cell.style.borderTopStyle !== 'none' || cell.style.borderBottomStyle !== 'none') return;
  const table = cell.closest('table'), line = parseHwpCellLine(p.dataset.hwpCellLine);
  if (!line || !table?.hasAttribute('data-hwp-inline-table-top') || table.dataset.hwpCenteredBorders ||
      table.rows.length !== cell.rowSpan + 2 || cell.parentElement !== table.rows[1] ||
      table.textContent?.trim() !== p.textContent?.trim() || table.querySelector('img,table,svg,br,th')) return;
  const top = parseFloat(cell.style.paddingTop), bottom = parseFloat(cell.style.paddingBottom);
  const used = line.advance * (count - 1) + line.end + top + bottom;
  if (!(Math.abs(used - parseFloat(cell.style.height)) < .2 && top > 1 && bottom > 1)) return;
  const edge = (row: HTMLTableRowElement, side: 'borderTop' | 'borderBottom') => {
    const sample = row.cells[0], style = side === 'borderTop' ? 'borderTopStyle' : 'borderBottomStyle';
    if (!sample || sample.style[style] !== 'solid' ||
        ![...row.cells].every(c => c.style[side] === sample.style[side])) return 0;
    const copy = sample.cloneNode(false) as HTMLTableCellElement;
    probe.replaceChildren(copy);
    const css = getComputedStyle(copy);
    return parseFloat(side === 'borderTop' ? css.borderTopWidth : css.borderBottomWidth) / 2;
  };
  const above = edge(table.rows[0], 'borderTop'), below = edge(table.rows[table.rows.length - 1], 'borderBottom');
  if (above > 0 && above <= 1 && below > 0 && below <= 1) {
    cell.style.paddingTop = top - above + 'px';
    cell.style.paddingBottom = bottom - below + 'px';
  }
}

export function fitMeasuredHwpLines(root: HTMLElement) {
  markExpandedLines(root);
  const lines = root.querySelectorAll<HTMLElement>('p[data-hwp-fit-line]');
  const windowsMetrics = useWindowsHwpMetrics();
  if (!lines.length) return;
  const probe = document.createElement('div');
  probe.className = 'document-furniture';
  probe.style.cssText = 'position:fixed;left:-100000px;top:0;visibility:hidden;pointer-events:none';
  document.body.append(probe);
  try {
    for (const p of lines) {
      const [lineWidth, lineCount, measure, firstInset, overhang] = p.dataset.hwpFitLine!.split(' ');
      const width = Number(lineWidth), count = lineCount === undefined ? undefined : Number(lineCount);
      const ink = Number(measure);
      delete p.dataset.hwpFitLine;
      const length = Array.from(p.textContent ?? '').length;
      if (!(width > 0) || length < 2 || length > 1000 || p.querySelector('img:not([data-image-floating]),svg,table') ||
          (p.querySelector('br') && !(count === 2 && measure === 'spaces') &&
            !(measure === 'cell' && windowsMetrics && count && p.closest('td') && p.querySelectorAll('br').length < count) &&
            !(measure === 'body' && count && !p.closest('td,th') && p.querySelectorAll('br').length < count))) continue;
      const runs = [...p.querySelectorAll<HTMLElement>('span')].filter(isFontRun);
      if (!runs.length) continue;
      if (!measure && count && Number.isInteger(count) && count > 1 && count <= 10) fitFrameBorders(p, count, probe);
      // Some HWPX runs repeat the Korean family in one quoted fallback
      // name (e.g. A, "A,B"). DOCX keeps A for these Hangul-only lines.
      // Let Windows measure with the same installed serif before matching
      // a painted label's advance. Keep genuine bilingual font pairs.
      if (windowsMetrics && count === 1 && ink > 0 && !p.closest('td,th') &&
          /[가-힣]/u.test(p.textContent ?? '') && !/\p{Script=Latin}/u.test(p.textContent ?? '')) {
        for (const element of [p, ...runs]) {
          const family = element.style.fontFamily.match(/^([가-힣]+),\s*"\1,[가-힣]+"$/u);
          if (family) element.style.fontFamily = family[1];
        }
      }
      const copy = p.cloneNode(true) as HTMLElement;
      // Use the print sheet's font rules on the detached measurement
      // copy, including nested HWP Latin/Hangul font pairs.
      const column = windowsMetrics && p.parentElement?.dataset.columnCount === '2';
      probe.classList.toggle('tiptap', column);
      if (column) copy.dataset.hwpColumnSerifPrint = 'true';
      copy.querySelectorAll('img[data-image-floating]').forEach(image => image.remove());
      if ((measure === 'condensed' || measure === 'expanded') && count) {
        fitCondensedLines(p, copy, probe, width, count, measure === 'expanded');
        continue;
      }
      if (measure === 'cell') {
        if (windowsMetrics && count && firstInset) {
          const offsets = firstInset.split(',').map(Number);
          if (offsets.length === count) fitMixedCellLines(p, copy, probe, width, offsets);
        }
        continue;
      }
      if (measure === 'tab') {
        if (column && count === 1) fitColumnTabSpace(p, copy, probe, width);
        continue;
      }
      if (measure === 'label' && count === 1 && p.closest('td,th') && Number(firstInset) < width / 2) {
        // The leading spaces already reserve part of the label's width.
        // Align the first visible glyph without deleting spaces or
        // letting the floating picture indent the next row.
        const prefix = copy.textContent?.match(/^ {3,}/)?.[0];
        const text = document.createTreeWalker(copy, NodeFilter.SHOW_TEXT).nextNode();
        if (prefix && text?.textContent?.startsWith(prefix)) {
          copy.style.cssText += ';width:max-content;white-space:pre;margin:0;text-indent:0';
          probe.replaceChildren(copy);
          const range = document.createRange();
          range.selectNodeContents(text);
          range.setEnd(text, prefix.length);
          const extra = Number(firstInset) - range.getBoundingClientRect().width;
          if (extra > 0 && extra + copy.getBoundingClientRect().width < width - 2)
            p.style.marginLeft = extra + 'px';
          continue;
        }
      }
      if (measure === 'fields' && count === 1 && windowsMetrics &&
          fitBlankFields(p, copy, probe, Number(firstInset), width)) continue;
      if (count === 1 && ink > 0 && ink <= width && length >= 3 && runs.every(run => !run.querySelector('span'))) {
        copy.style.cssText += ';width:max-content;white-space:pre;margin:0;text-indent:0';
        probe.replaceChildren(copy);
        const actual = copy.getBoundingClientRect().width;
        const gap = (ink - actual) / length;
        const prefix = runs.length === 1 ? runs[0].textContent?.match(/^ {24,}/)?.[0].length ?? 0 : 0;
        // Electron and the browser may choose different fallback glyphs.
        // For a padded label, make up the lost advance on the spaces alone.
        if (prefix > length * .7 && ink > actual && ink - actual <= prefix * 4 &&
            runs[0].childNodes.length === 1 && runs[0].firstChild instanceof Text) {
          const text = runs[0].firstChild.data;
          const spaces = text.length - text.replaceAll(' ', '').length;
          const tracking = (parseFloat(runs[0].style.letterSpacing) || 0) + (ink - actual) / spaces;
          const parts = text.match(/ +|[^ ]+/g)!;
          runs[0].replaceWith(...parts.map(part => {
            const span = runs[0].cloneNode(false) as HTMLElement;
            span.textContent = part;
            if (part.startsWith(' ')) span.style.letterSpacing = tracking.toFixed(3) + 'px';
            return span;
          }));
          continue;
        }
        // A self-contained title with absolute Word leading may have a
        // different measured ink width with a fallback font. If both ink
        // boxes fit, folding that font delta into the authored tracking
        // would apply it anew every time the document is reopened.
        const inset = (parseFloat(p.style.marginLeft) || 0) + (parseFloat(p.style.marginRight) || 0) +
          (parseFloat(p.style.textIndent) || 0);
        if ((p.dataset.wordLineRule === 'atLeast' || p.dataset.wordLineRule === 'exact') &&
            Math.max(actual, ink) + Math.max(0, inset) + 1 < width &&
            !/ {3,}|\t/.test(p.textContent ?? '') && !p.closest('td,th')) continue;
        const centeredTitle = p.style.textAlign === 'center' && parseFloat(getComputedStyle(copy).fontSize) >= 20;
        const heading = centeredTitle && gap > 0;
        if (Math.abs(gap) <= (heading ? 4 : 2.5) &&
            Math.abs(ink - actual) <= actual * (heading ? .25 : .18) && Math.abs(gap) > .02) {
          const tight = centeredTitle && inset > 0 && Math.abs(width - inset - ink) < 1;
          if (heading && fitHeadingTracking(p, runs, gap, tight)) continue;
          for (const run of runs) {
            const spacing = (parseFloat(run.style.letterSpacing) || 0) + gap;
            // A justified single-line label can occupy its entire inset
            // width. Don't round the final letter beyond it on DOCX save.
            run.style.letterSpacing = (tight ? Math.floor(spacing * 15 + .001) / 15 : spacing.toFixed(3)) + 'px';
          }
          continue;
        }
        copy.style.cssText = p.style.cssText;
      }
      if (count !== undefined) {
        if (measure === 'body' && Number(firstInset) > 0 && Number(firstInset) < width)
          copy.style.textIndent = firstInset + 'px';
        const body = measure === 'body' || (!measure && windowsMetrics && !p.closest('td,th'));
        fitWrappedText(p, runs, copy, probe, width, count, body, Number(overhang));
        continue;
      }
      copy.style.cssText += ';width:max-content;white-space:pre;margin:0';
      probe.replaceChildren(copy);
      const excess = copy.getBoundingClientRect().width - width + (width < 100 ? 1.3 : 2);
      if (excess <= 0) continue;
      const adjustment = Math.ceil(excess / length * 10) / 10;
      if (adjustment > 1.1 || excess > width * .12) {
        fitWrappedText(p, runs, copy, probe, width, 1);
        continue;
      }
      for (const run of runs) run.style.letterSpacing = ((parseFloat(run.style.letterSpacing) || 0) - adjustment) + 'px';
    }
  } finally { probe.remove(); }
}

// Fit near-full-page forms before they enter the editor. Only reduce spare
// leading or graphic scale, never clip the cell or lock it after an edit.
function fitPageTables(root: HTMLElement) {
  const tables = root.querySelectorAll<HTMLTableElement>('table[data-hwp-fit-table]');
  if (!tables.length) return;
  const probe = document.createElement('div');
  probe.className = 'document-furniture';
  probe.style.cssText = 'position:fixed;left:-100000px;top:0;visibility:hidden;pointer-events:none';
  document.body.append(probe);
  try {
    for (const table of tables) {
      const [height, kind] = table.dataset.hwpFitTable!.split(' ');
      const target = Number(height);
      delete table.dataset.hwpFitTable;
      if (!(target > (kind === 'diagram' ? 80 : kind === 'inline' ? 150 : 200) && target < 4000) || table.closest('td,th') || !table.style.width.endsWith('px')) continue;
      const copy = table.cloneNode(true) as HTMLTableElement;
      copy.style.tableLayout = 'fixed';
      // A first row with a merged heading otherwise distributes its
      // width evenly between the columns. Measure the same column grid
      // that will be built for Word. Never change the source column widths.
      const columns = kind === 'inline' || copy.querySelector('table') ? measurementColumns(copy) : undefined;
      if (columns) copy.prepend(columns);
      // The editor renders empty paragraphs as full lines. An unmounted
      // HTML paragraph would otherwise contribute zero to the measurement.
      const spacers = [...copy.querySelectorAll('p:empty')].map(p => p.appendChild(document.createElement('br')));
      const paragraphs = [...copy.querySelectorAll('p')];
      const styles = paragraphs.map(p => [p.style.whiteSpace, p.style.wordBreak, p.style.overflowWrap]);
      // On the second pass fonts have loaded. Use the print sheet's
      // treatment of spaces in a nested frame, including spaces at a
      // line break. The Windows first pass uses its existing reserve.
      const frame = kind === 'frame' && !useWindowsHwpMetrics();
      for (const p of paragraphs) {
        p.style.whiteSpace = frame ? 'break-spaces' : 'pre-wrap';
        p.style.wordBreak = 'keep-all';
        p.style.overflowWrap = 'anywhere';
      }
      probe.style.width = copy.style.width;
      probe.replaceChildren(copy);
      // A fractional display border changes the height of a full-page
      // grid. Compare its unscaled print height to the HWP target.
      const measuredCells = copy.querySelector('td > p[data-hwp-source-wrap*="nestedMeasure"],td > p[data-hwp-source-wrap*="cellWidth"]');
      const scale = measuredCells ? setHwpPrintMeasureScale(probe) : 1;
      if (!measuredCells) probe.style.removeProperty('zoom');
      const fitRows = kind === 'grid' || kind === 'form' || kind === 'inline' || !!copy.querySelector('table');
      const lines = paragraphs.map(p => ({ p, line: parseFloat(p.style.lineHeight),
        font: parseFloat(getComputedStyle(p).fontSize) }));
      // A narrow proportional fallback can hide lines the HWP reader
      // painted in a fixed-pitch cell. Measure the full authored line
      // budget for this grid, without adding any breaks or heights to it.
      const fixedLines = !useWindowsHwpMetrics() && measuredCells ? lines.flatMap(({p,line}) => {
        if (!p.matches('td > p[data-hwp-source-wrap]') || !(line > 0) ||
            !/^(?:돋움체|DotumChe)$/i.test(p.style.fontFamily.replace(/["']/g,''))) return [];
        const wrap = parseHwpSourceWrap(p.dataset.hwpSourceWrap);
        if (!wrap || !(wrap.cellWidth || wrap.nestedMeasure) || wrap.ends.length < 2 ||
            wrap.fingerprint !== hwpWrapFingerprint(p.textContent || '')) return [];
        return [{p, count: wrap.ends.length, minHeight:p.style.minHeight}];
      }) : [];
      const reserveLines = () => {
        for (const {p,count} of fixedLines) p.style.minHeight = parseFloat(p.style.lineHeight) * count + 'px';
      };
      reserveLines();
      const images = kind === 'inline' ? [] : [...copy.querySelectorAll('img:not([data-image-floating])')].map(img =>
        ({ img, width: Number(img.getAttribute('width')), height: Number(img.getAttribute('height')) }));
      const rows = [...copy.querySelectorAll<HTMLElement>('tr,td,th')].map(row => ({ row, height: parseFloat(row.style.height) }));
      const adjust = (amount: number) => {
        for (const {p, line, font} of lines) {
          if (!(line > 0) || !p.style.lineHeight.endsWith('px') || p.querySelector('img')) continue;
          const min = p.textContent?.trim() ? Math.min(line, font * 1.04) : line * .35;
          p.style.lineHeight = Math.max(min, line * (1 - amount)) + 'px';
        }
        for (const {img, width, height} of images) if (width > 0 && height > 0) {
          const factor = 1 - Math.min(.09, amount);
          img.setAttribute('width', String(width * factor));
          img.setAttribute('height', String(height * factor));
        }
        if (fitRows) for (const {row, height} of rows) if (height > 0)
          row.style.height = (height * (1 - Math.min(amount, .1))) + 'px';
        reserveLines();
        return copy.getBoundingClientRect().height / scale;
      };
      const natural = copy.getBoundingClientRect().height / scale;
      if (natural <= target + 1 || natural > target * (kind === 'diagram' ? 1.55 : 1.4)) continue;
      if (kind === 'form' && !useWindowsHwpMetrics() && natural <= target + 10) continue;
      let lo = 0, hi = kind === 'form' ? .055 : kind === 'inline' ? .09 : .22;
      if (adjust(hi) >= natural - 1) continue;
      for (let i = 0; i < 5; i++) {
        const mid = (lo + hi) / 2;
        if (adjust(mid) <= target + 1) hi = mid; else lo = mid;
      }
      adjust(hi);
      for (const {p,minHeight} of fixedLines) p.style.minHeight = minHeight;
      columns?.remove();
      spacers.forEach(br => br.remove());
      paragraphs.forEach((p, i) => {
        [p.style.whiteSpace, p.style.wordBreak, p.style.overflowWrap] = styles[i];
      });
      table.replaceWith(copy);
    }
  } finally { probe.remove(); }
}

function measurementColumns(table: HTMLTableElement) {
  const first = table.rows[0];
  if (!first || table.querySelector('colgroup') || ![...first.cells].some(cell => cell.colSpan > 1)) return;
  const widths: number[] = [];
  for (const cell of first.cells) {
    const values = cell.getAttribute('colwidth')?.split(',').map(Number);
    if (!values || values.length !== cell.colSpan || !values.every(w => Number.isFinite(w) && w > 0)) return;
    widths.push(...values);
  }
  if (Math.abs(widths.reduce((a, b) => a + b, 0) - parseFloat(table.style.width)) > 2) return;
  const columns = document.createElement('colgroup');
  for (const width of widths) {
    const col = document.createElement('col');
    col.style.width = width + 'px';
    columns.append(col);
  }
  return columns;
}

// A short label and the following text can share a single justified
// HWP paragraph. Keep its manual break. Word otherwise stretches the
// label across the whole line, even when it contains just two letters.
function hasJustifiedManualBreak(node: StudioDocument['content']): boolean {
  if (node.type === 'paragraph' || node.type === 'heading') {
    if (node.attrs?.textAlign !== 'justify') return false;
    let hasText = false;
    for (const run of node.content ?? []) {
      if (run.text?.trim()) hasText = true;
      if (hasText && run.type === 'hardBreak') return true;
    }
    return false;
  }
  return node.content?.some(hasJustifiedManualBreak) ?? false;
}

function removeEngineIndentation(root: Node) {
  // Engine HTML is pretty-printed. Its indentation/newlines between P/SPAN
  // tags are markup, not HWP text. Preserve actual run whitespace inside SPAN.
  const walker = document.createTreeWalker(root, NodeFilter.SHOW_TEXT), remove: Text[] = [];
  while (walker.nextNode()) {
    const text = walker.currentNode as Text;
    if (/[\r\n]/.test(text.data) && !/[^\t\r\n ]/.test(text.data) && /^(P|TD|TH|TR|TABLE|TBODY|DIV)$/.test(text.parentElement?.tagName ?? '')) remove.push(text);
  }
  remove.forEach(text => text.remove());
  return remove.length;
}

// Word's rich-story parser preserves hard breaks. If a formatted header
// brings the native clipboard's line feed before its first span, that feed
// otherwise becomes an extra Word line on every save and moves the body.
function cleanStoryIndentation(page: PageSettings) {
  let result = page;
  for (const key of ['headerHtml', 'footerHtml', 'firstHeaderHtml', 'firstFooterHtml', 'evenHeaderHtml', 'evenFooterHtml'] as const) {
    const html = page[key];
    if (typeof html !== 'string' || !/[\r\n]/.test(html)) continue;
    const template = document.createElement('template');
    template.innerHTML = html;
    if (!removeEngineIndentation(template.content)) continue;
    if (result === page) result = { ...page };
    result[key] = template.innerHTML;
  }
  return result;
}

export function importEditableHwp(source: EditableHwp, name: string): StudioDocument {
  checkHwpHtmlSize(hwpHtmlBytes(source.html));
  const clean = sanitizeImportedHtml(source.html);
  const root = document.createElement('div'); root.innerHTML = clean.html;
  removeEngineIndentation(root);
  const page = cleanStoryIndentation(source.page);
  for (const marker of root.querySelectorAll<HTMLElement>('div[data-section-page]')) {
    const value = marker.dataset.sectionPage;
    if (!value || !/\\[rn]/.test(value)) continue;
    const settings = JSON.parse(value) as PageSettings;
    const cleanPage = cleanStoryIndentation(settings);
    if (cleanPage !== settings) marker.dataset.sectionPage = JSON.stringify(cleanPage);
  }
  const textNodes: Text[] = [], tabs = document.createTreeWalker(root, NodeFilter.SHOW_TEXT);
  while (tabs.nextNode()) if (tabs.currentNode.textContent?.includes('\t') && tabs.currentNode.parentElement?.closest('[data-tab-stops]')) textNodes.push(tabs.currentNode as Text);
  for (const node of textNodes) {
    const parts = node.data.split('\t'), fragment = document.createDocumentFragment();
    parts.forEach((part, i) => { if (i) { const tab = document.createElement('span'); tab.dataset.docxTab = 'true'; tab.textContent = '\t'; fragment.append(tab); } fragment.append(document.createTextNode(part)); });
    node.replaceWith(fragment);
  }
  fitMeasuredHwpLines(root);
  // DOCX stores character spacing in twentieths of a point. Rounding a
  // negative half-twip toward zero can add a whole line to a narrow cell
  // or column. A scaled Latin run can also move a word over a page break
  // in a mixed-face hanging paragraph.
  const roundTracking = (span: HTMLElement) => {
    const spacing = span.style.letterSpacing;
    if (spacing.endsWith('px') && parseFloat(spacing) < 0)
      span.style.letterSpacing = Math.floor(parseFloat(spacing) * 15 + .001) / 15 + 'px';
  };
  root.querySelectorAll<HTMLElement>('td span[style],th span[style],[data-column-count="2"] span[style]').forEach(roundTracking);
  for (const p of root.querySelectorAll<HTMLElement>('p[data-hwp-body-line^="2 "]')) {
    if (!p.style.fontFamily.includes(',') || !(parseFloat(p.style.textIndent) < 0) ||
        p.closest('td,th')) continue;
    for (const span of p.querySelectorAll<HTMLElement>(':scope > span[style*="letter-spacing"]')) {
      // The parent run can include a separate fallback for a number or
      // symbol before the scaled text, all sharing the same spacing.
      const parts = span.querySelectorAll<HTMLElement>(':scope > span');
      if ([...parts].some(run => run.style.getPropertyValue(characterScaleProperty) &&
          /\p{Script=Latin}{3}/u.test(run.textContent ?? ''))) roundTracking(span);
    }
  }
  // A soft page split can change when even half a twip moves the first
  // character of the continuation. Use Word's nearest twip for this
  // paragraph before measuring its two parts on any platform.
  for (const p of root.querySelectorAll<HTMLParagraphElement>('p[data-hwp-source-wrap*="pageCut"]')) {
    if (!hwpPageCutSource(p)) continue;
    for (const run of p.querySelectorAll<HTMLElement>('span[style*="letter-spacing"]')) {
      const spacing = run.style.letterSpacing;
      if (spacing.endsWith('px')) run.style.letterSpacing = Math.round(parseFloat(spacing) * 15) / 15 + 'px';
    }
  }
  // Small inline labels in column text already fit the authored line.
  // Letting DOCX switch the entire paragraph to "at least" can grow
  // every line on the next column, even when no picture remains there.
  for (const p of root.querySelectorAll<HTMLElement>('[data-column-count="2"] > p:has(img[data-inline-image])')) {
    if (p.dataset.wordLineRule || !p.style.lineHeight.endsWith('px') || !p.textContent?.trim() ||
        p.querySelector('br,table,[data-image-floating]')) continue;
    const height = parseFloat(p.style.lineHeight);
    if ([...p.querySelectorAll('img')].every(img => img.height > 0 && img.height + 1 <= height &&
        img.width > 0 && img.width < height * 8)) p.dataset.wordLineRule = 'exact';
  }
  // On a grid that may split across sheets, even a fraction of a pixel
  // per row can change where the final line lands. Use Word's vertical
  // cell margins on the first pass as well as when reopening the DOCX.
  for (const cell of root.querySelectorAll<HTMLElement>('tr[data-hwp-grid-row][data-row-split="allow"] > :is(td,th)')) {
    for (const side of ['paddingTop', 'paddingBottom'] as const) {
      const value = cell.style[side];
      if (value.endsWith('px')) cell.style[side] = Math.round(parseFloat(value) * 15) / 15 + 'px';
    }
    // A sub-line blank at the end of a splittable form cell can become a
    // separate row if the preceding text gains even a fraction of a pixel
    // on DOCX reopen. Give regular text the same exact pitch on both passes.
    const tail = cell.lastElementChild;
    const blank = tail instanceof HTMLParagraphElement && !tail.textContent?.trim() && !tail.querySelector('img,br,svg') &&
      tail.style.lineHeight.endsWith('px') && parseFloat(tail.style.lineHeight) <= 2;
    // The same rounding accumulates across a continued row under a
    // repeated heading. Only its measured paragraphs have an exact
    // source pitch. Leave native cell metrics and nested grids alone.
    const continued = cell.parentElement?.dataset.hwpRowContinued === 'true' &&
      cell.closest('table')?.matches('[data-hwp-table-continuation][data-hwp-header-edge="true"]');
    if (!blank && !continued) continue;
    for (const p of cell.querySelectorAll<HTMLParagraphElement>(':scope > p:not([data-hwp-cell-line])')) {
      if (!blank && !p.dataset.hwpSourceWrap) continue;
      const height = p.style.lineHeight;
      if (!p.textContent?.trim() || !height.endsWith('px') || p.dataset.wordLineRule && p.dataset.wordLineRule !== 'exact' ||
          p.querySelector('br,img,svg,[data-note-reference]')) continue;
      p.style.lineHeight = Math.round(parseFloat(height) * 15) / 15 + 'px';
      if (p.style.getPropertyValue('--exact-line-height')) p.style.setProperty('--exact-line-height', p.style.lineHeight);
    }
  }
  fitPageTables(root);
  sealHwpRowReserves(root);
  // Only native HWP import may bind a new witness. Reparsing an edited DOCX
  // must retain its original typography signature.
  for (const p of root.querySelectorAll<HTMLElement>('p[data-hwp-body-line^="17 "]')) {
    const line = parseHwpBodyLine(p.dataset.hwpBodyLine);
    if (line?.questionPair && !line.questionPair.typography) {
      const typography = questionPairTypography(p);
      p.dataset.hwpBodyLine = encodeHwpBodyLine({ ...line, questionPair: typography ? { ...line.questionPair, typography } : undefined });
    }
  }
  // The preview is imported again when switching to editing. Its frames
  // must survive as-is, including any compatible continuous boundaries.
  if (!root.querySelector(':scope > [data-section-content]')) {
    const markers = [...root.querySelectorAll<HTMLElement>(':scope > [data-section-page]')];
    if (markers.length) {
      const pages = [page, ...markers.map(marker => JSON.parse(marker.dataset.sectionPage!) as PageSettings)];
      placeSectionFrames(root, root, pages, 'hwp');
    }
  }
  restoreHancomReferences(root);
  restoreBulletLists(root);
  const content = parseDocumentHtml(root.innerHTML);
  return { format: 'word-studio', version: 1, id: crypto.randomUUID(), title: name.replace(/\.(hwp|hwpx)$/i, ''),
    ...(hasJustifiedManualBreak(content) ? { wordDoNotExpandShiftReturn: true } : {}),
    content, page, comments: [], updatedAt: new Date().toISOString() };
}

export async function previewEditableHwp(source: EditableHwp, name: string, onProgress?: HwpProgressReporter, signal?: AbortSignal): Promise<EditableHwp> {
  const { overflowFits, ...ordinary } = source;
  const first = await measureEditableHwp(ordinary, name, onProgress, signal);
  // Leave working layouts alone. A different font can make the same grid
  // or last line overflow elsewhere. Try the measured source spacing once,
  // and keep it only when it restores the exact count without new warnings.
  if (!overflowFits?.length || !ordinary.originalPages || !first.editorPages ||
      first.editorPages <= ordinary.originalPages || useWindowsHwpMetrics()) return first;
  signal?.throwIfAborted();
  try {
    const html = applyOverflowFits(ordinary.html, overflowFits);
    if (!html || html === ordinary.html) return first;
    const retry = await measureEditableHwp({ ...ordinary, html }, name, onProgress, signal);
    signal?.throwIfAborted();
    return retry.editorPages === ordinary.originalPages &&
      retry.warnings.every(warning => first.warnings.includes(warning)) ? retry : first;
  } catch (error) {
    // The first layout is usable even if the optional measurement fails.
    signal?.throwIfAborted();
    if (error instanceof Error && error.name === 'AbortError') throw error;
    return first;
  }
}

async function measureEditableHwp(source: EditableHwp, name: string, onProgress?: HwpProgressReporter, signal?: AbortSignal): Promise<EditableHwp> {
  signal?.throwIfAborted();
  if (onProgress) { onProgress({ label: 'Word 편집 형식과 서식을 준비하는 중…' }); await paintHwpProgress(); signal?.throwIfAborted(); }
  const doc = importEditableHwp(source, name);
  const html = generateHTML(doc.content, editorExtensions);
  const { pageTargets, ...original } = source;
  const hwpBreaks = pageTargets && { targets: pageTargets, omitted: new Set<number>() };
  let fittedMarkup: string | undefined;
  const measure = async (markup: string, guides?: typeof hwpBreaks) => {
    const layout = await createPrintLayout(markup, doc.page, onProgress, signal,
      { ...wordLayoutOptions(doc), nativeDesktop: !!window.wordDesktop, interactive: !!signal, hwpBreaks: guides });
    try {
      if (guides && guides === hwpBreaks && useWindowsHwpMetrics() && source.originalPages && layout.pages > source.originalPages)
        fittedMarkup = fitWindowsTerminalSpacing(markup, layout.element, guides.targets);
      return { ...original, html: markup, editorPages: layout.pages, warnings: [...new Set([...source.warnings, ...layout.warnings])] };
    }
    finally { layout.dispose(); }
  };
  const measured = await measure(html, hwpBreaks);
  if (!hwpBreaks && source.originalPages === 1 && measured.editorPages === 2) {
    const root = document.createElement('div');
    root.innerHTML = html;
    // A native single-sheet bulletin can run out of room for its final
    // anchored grid on any platform. Never touch a sheet that already
    // fits. Keep the original unless a second layout fits all rows.
    const end = root.lastElementChild;
    const measuredGrid = end?.matches('table[data-table-anchor][data-hwp-measured-grid]') &&
      root.querySelector(':scope > table[data-hwp-inline-table-top]') && root.querySelector(':scope > p[data-hwp-source-wrap]');
    if (end?.tagName === 'TABLE' && (measuredGrid || useWindowsHwpMetrics()) &&
        !root.querySelector('[data-section-page],[data-page-break],[data-column-count]')) {
      const blanks = [...root.querySelectorAll<HTMLElement>(':scope > p:empty')].filter(p =>
        p.style.lineHeight.endsWith('px') && parseFloat(p.style.lineHeight) >= 8 && !p.dataset.hwpBodyLine);
      if (blanks.length >= 2) {
        for (const blank of blanks) {
          blank.style.lineHeight = (parseFloat(blank.style.lineHeight) * .72) + 'px';
          blank.style.setProperty('--exact-line-height', blank.style.lineHeight);
        }
        const fitted = await measure(root.innerHTML);
        if (fitted.editorPages === 1) return fitted;
      }
    }
  }
  if (!hwpBreaks) return measured;
  const without = (all: boolean, markup = html, breaks = hwpBreaks) => {
    const fragment = document.createElement('template');
    fragment.innerHTML = markup;
    const cuts = fragment.content.querySelectorAll('[data-page-break]');
    if (cuts.length !== breaks.targets.length) return markup;
    cuts.forEach((cut, index) => {
      if (breaks.omitted.has(index) || (all && breaks.targets[index])) cut.remove();
    });
    return fragment.innerHTML;
  };
  const remeasure = async (markup: string, targets: number[]) => {
    const retry = { targets, omitted: new Set<number>() };
    const candidate = await measure(markup, retry);
    return retry.omitted.size ? measure(without(false, markup, retry)) : candidate;
  };
  if (fittedMarkup) {
    const verified = await remeasure(fittedMarkup, hwpBreaks.targets);
    if (verified.editorPages === source.originalPages) return verified;
  }
  // Only retain breaks which are still needed after Word pagination.
  // Never remove a break explicitly authored in the HWP.
  const verified = hwpBreaks.omitted.size ? await measure(without(false)) : measured;
  if (source.originalPages && verified.editorPages > source.originalPages) {
    // A paragraph can spill over a suggested boundary, causing every
    // subsequent guide to be skipped even across explicit page breaks.
    // Let the affected run flow naturally, then measure the later guides
    // again on their own pages. A zero target is always an authored break.
    const { targets, omitted } = hwpBreaks;
    let last = targets.length - 1;
    while (last >= 0 && (!targets[last] || omitted.has(last))) last--;
    if (last >= 0 && targets[last + 1] === targets[last] + 1) {
      let start = last, end = last + 1;
      while (targets[start - 1]) start--;
      while (targets[end]) end++;
      if (targets.slice(end).some(Boolean)) {
        const skip = new Set<number>();
        for (let i = start; i < end; i++) skip.add(i);
        const partial = without(false, html, { targets, omitted: skip });
        const retry = await remeasure(partial, targets.filter((_, i) => !skip.has(i)));
        if (retry.editorPages === source.originalPages) return retry;
      }
    }
    const natural = await measure(without(true));
    if (Math.abs(natural.editorPages - source.originalPages) < verified.editorPages - source.originalPages) return natural;
  }
  return verified;
}

/** Explicitly inventory information that the shared HTML bridge cannot carry.
 * These warnings precede the save dialog, including when the writer reports no loss. */
// An intentionally blank first header/footer is a native page-hiding
// control. Splitting it into another section would change columns, the
// ordinal of the following body and its measured paragraph positions.
function canHideFirstStories(page: PageSettings) {
  if (blankMasterCover(page)) return true;
  if (!page.differentFirstPage || page.firstPageNumbers || page.firstHeader?.trim() || page.firstFooter?.trim()) return false;
  const blank = (story?: string) => !story?.trim() ||
    (/^\s*<p\b[^>]*>\s*(?:<br\s*\/?>\s*)?<\/p>\s*$/i.test(story) &&
      !/border|background|data-(?:page-number|document-)/i.test(story));
  return blank(page.firstHeaderHtml) && blank(page.firstFooterHtml);
}

// The native writer assembles editable paragraphs and row fragments.
// Its temporary layout can paginate differently from the Studio print
// surface (especially in tall cells). Only the latter is a user baseline.
export async function measuredPages(doc: StudioDocument, signal?: AbortSignal, onProgress?: HwpProgressReporter,
    source = generateHTML(doc.content, editorExtensions)) {
  signal?.throwIfAborted();
  const print = await createPrintLayout(source, doc.page, onProgress, signal,
    { ...wordLayoutOptions(doc), interactive: !!signal || !!onProgress, nativeDesktop: !!window.wordDesktop });
  try { return print.pages; } finally { print.dispose(); }
}

export async function exportEditableHwp(doc: StudioDocument, format: 'hwp' | 'hwpx', onProgress?: HwpProgressReporter,
    signal?: AbortSignal, measuredInput?: { document: StudioDocument; pages: number }) {
  signal?.throwIfAborted();
  if (onProgress) { onProgress({ label: '저장할 본문과 서식을 준비하는 중…' }); await paintHwpProgress(); }
  const root = document.createElement('div');
  const source = generateHTML(doc.content, editorExtensions);
  checkHwpHtmlSize(hwpHtmlBytes(source));
  // The regression probe already measured this immutable reopened model.
  const wordPages = measuredInput?.document === doc && Number.isSafeInteger(measuredInput.pages) && measuredInput.pages > 0
    ? measuredInput.pages : await measuredPages(doc, signal, onProgress, source);
  signal?.throwIfAborted();
  root.innerHTML = sanitizeImportedHtml(source).html;
  const warnings: string[] = [];
  if (doc.wordTrackRevisions || root.querySelector('[data-word-insertion],[data-word-deletion],[data-word-inserted-break]')) {
    warnings.push('한글 파일에는 추적 이력을 제외한 최종 본문을 저장합니다. 검토가 필요하면 DOCX 사본을 보관하세요.');
    root.querySelectorAll('[data-word-deletion]').forEach(el=>el.remove());
    root.querySelectorAll('[data-word-insertion]').forEach(el=>el.replaceWith(...el.childNodes));
  }
  const measuredCuts: string[] = [];
  const bullets = captureBullets(root);
  const flowLines = captureFlowLines(root, measuredCuts, projectBulletLines);
  const alignGridSpacers = inlineGridSpacers(root);
  const warn = (selector: string, message: string) => { if (root.querySelector(selector)) warnings.push(message); };
  if ([...root.querySelectorAll<HTMLElement>('[data-section-page]')].some(el => JSON.parse(el.dataset.sectionPage!).breakType === 'continuous')) warnings.push('같은 쪽의 연속 구역은 인쇄 쪽 단위로 저장합니다. 쪽 안에서 바뀌는 여백·머리말은 첫 구역 설정을 따를 수 있습니다.');
  const notes = [...root.querySelectorAll<HTMLElement>('[data-document-note]')].map(note => note.cloneNode(true) as HTMLElement);
  if (notes.some(note => !/^\d+$/.test(note.dataset.noteLabel || ''))) warnings.push('각주·미주의 사용자 지정 표시는 한글의 숫자 번호로 바뀝니다. 본문 참조와 각주·미주 내용은 유지합니다.');
  if ([...root.querySelectorAll<HTMLElement>('[data-tab-stops]')].some(p => parseTabStops(p.dataset.tabStops).some(s => s.position < 0)))
    warnings.push('한글 형식에는 음수 탭 위치를 저장하지 않습니다. 양수 탭 위치와 본문은 유지합니다. 원래 탭 설정은 DOCX 또는 백업으로 보관하세요.');
  let projectedPicture = false;
  if ([...root.querySelectorAll<HTMLElement>('[data-image-floating]')].some(el => { const g = imageFloating(el.dataset.imageFloating); return g?.polygon || g?.wrap?.type === 2 || g?.wrap?.type === 4; })) warnings.push('그림 윤곽을 따르는 감싸기는 사각형 감싸기로 저장합니다. 표시된 그림과 쪽 위치는 유지합니다.');
  warn('[data-hwp-boxed-digit]', '네모 숫자는 한글로 저장할 때 숫자 텍스트로 유지됩니다. 네모 서식은 DOCX 또는 백업으로 보관하세요.');
  warn('[data-word-reference],[data-word-toc]', '목차와 캡션은 편집 가능한 문구로, 연결 가능한 쪽 참조는 한글 참조로 저장합니다. 한글에서 자동 갱신되지 않는 번호가 있을 수 있습니다.');
  warn('[data-word-overlap]', '겹쳐 쓰기와 특수 문자는 표시된 텍스트로 저장합니다.');
  warn('table', '표의 병합과 내용은 저장하지만 복잡한 셀 너비·테두리·쪽 나눔은 달라질 수 있습니다.');
  if (doc.comments.length) warnings.push(`검토 메모 ${doc.comments.length}개는 한글 파일에 저장되지 않습니다. Word Studio 백업을 함께 보관하세요.`);
  const allSettings = [doc.page, ...[...root.querySelectorAll<HTMLElement>('[data-section-page]')].map(el => JSON.parse(el.dataset.sectionPage!))];
  if (allSettings.some(page => page.differentFirstPage && !canHideFirstStories(page))) warnings.push('첫 쪽만 다른 머리말·꼬리말은 별도의 한글 구역으로 저장해 현재 쪽의 모양을 유지합니다.');
  if (allSettings.some(page => [page.headerHtml, page.footerHtml, page.evenHeaderHtml, page.evenFooterHtml].some(html => html?.includes('data-image-floating')))) warnings.push('머리말·꼬리말의 그림은 저장하지만 떠 있는 개체의 좌표·겹침은 달라질 수 있습니다.');
  // A continuous section starts on the preceding sheet. Its one-time
  // cover settings have expired on the next sheet. Comparing those flags
  // here would insert a new Hancom section, hide another header and shift
  // the owner of every following row split. Real section starts are handled
  // separately by the sheet's section-first flag.
  const paperSettings = (page: PageSettings): PageSettings => ({
    ...page, pageNumberStart: undefined, columns: page.columns?.count === 1 ? undefined : page.columns,
    differentFirstPage: undefined, firstHeader: undefined, firstHeaderHtml: undefined,
    firstFooter: undefined, firstFooterHtml: undefined, firstPageNumbers: undefined,
  });
  // Measure the same hanging spaces, list tabs and line struts as Word
  // print. Omitting them moves the cut into a different paragraph.
  const printOptions = wordLayoutOptions(doc);
  const wordBody = printOptions.wordBodyStrut && !flowLines?.length;
  const logicalTables = captureNativeTables(!!wordBody);
  // Retain native line starts where they survive a round trip. Edited
  // lists and text beside an inline image can need a fresh measurement.
  const existingLines = !wordBody && (bullets?.length || (!flowLines?.length && source.includes('data-inline-image')))
    ? new Set(flowLines?.map(line => line[7][0])) : undefined;
  const layout = await createPrintLayout(source, doc.page, onProgress, signal, { paintHwpCellLines: false, hwpNativeExport: true,
    captureHwpTable: logicalTables.capture,
    ...(wordBody || source.includes('data-hwp-column-lines=') ? printOptions : {language:wordContentLanguage(doc.wordDefaultLanguage)}), interactive: !!onProgress });
  let rendered: Awaited<ReturnType<typeof renderedBody>>, exportPage = doc.page;
  const checkpoint = onProgress || signal ? layoutCheckpoint(() => signal?.throwIfAborted()) : undefined;
  const planPages = layout.pages;
  const paragraphs: PrintedParagraph[] = [];
  const printedBoxes = new Map<string, PrintedBox>();
  let grids: PrintedGrid[] | undefined;
  let gridPageKeys: string[][] | undefined;
  const tableLeads: NonNullable<ReturnType<typeof measuredTableLead>>[] = [];
  const continuations: TablePlacement[] = [];
  const rasterTablePairs: RasterTablePair[] = [];
  const terminalEmptyFonts: TerminalEmptyFonts[] = [];
  const terminalPageBreaks: TerminalPageBreak[] = [];
  const authoredTerminalWraps: AuthoredTerminalWrap[] = [];
  const emptyTableRows: EmptyTableRows[] = [];
  const authoredSingleLines: AuthoredSingleLine[] = [];
  const pageHeads: NativePageHead[] = [];
  const authoredTableFragments: AuthoredNativeTableFragment[] = [];
  let splitGaps: SplitTableGap[] = [];
  let paperHeaderTable: PaperHeaderTable | undefined;
  const columnAnchors: ColumnAnchor[] = [];
  const standalonePictures: StandalonePictureMeasurement[] = [];
  try {
    if (onProgress) { onProgress({ label: '한글 문서의 쪽 나누기를 준비하는 중…' }); await paintHwpProgress(); }
    warnings.push(...layout.warnings);
    // Preserve Word's measured page boundaries. Letting one enormous HTML table
    // reflow in the engine can collapse hundreds of pages into a few dozen.
    let previousPage = doc.page;
    const sheets = [...layout.element.querySelectorAll<HTMLElement>('.print-page')], pages: string[] = [];
    if (planPages <= 512 && (wordBody || source.includes('data-hwp-measured-grid=') ||
        (source.includes('data-hwp-grid-row=') && ((source.includes('data-word-line-rule="atLeast"') && source.includes('<br')) ||
         (source.includes('data-inline-image=') && source.includes('fixedCell'))))))
      grids = printedWordGrids(sheets, !!wordBody);
    if (grids?.length) gridPageKeys = printedPageKeys(sheets);
    logicalTables.measure(layout.element);
    splitGaps = measuredSplitTableGaps(layout.element);
    // Measure intact containers before the print-only border and end-of-cell
    // rules disappear. In an HWP grid the declared minimum may be shorter
    // than the nested rows. Using that minimum can clip the final child.
    // Explicit exact heights and split fragments keep their own policy.
    const measuredContainers = [...layout.element.querySelectorAll<HTMLTableRowElement>(
      '.print-content table[data-hwp-inline-table-top] > tbody > tr:has(> :is(td,th) > table)',
    )].filter(row => (!row.style.height || row.dataset.hwpGridRow === 'true') &&
        row.dataset.wordRowRule !== 'exact' && row.dataset.rowSplit !== 'allow' &&
        !row.closest('[data-print-continued-inside-row],[data-hwp-row-continued],[data-hwp-table-continuation]'))
      .map(row => ({ row, height: row.getBoundingClientRect().height }))
      .filter(({row, height}) => !row.style.height || height > parseFloat(row.style.height) + 1);
    for (const {row, height} of measuredContainers) if (height > 0) row.dataset.exportHeight = String(height);
    for (const [index, sheet] of sheets.entries()) {
      const head = index && measuredNativePageHead(sheets[index - 1], sheet);
      if (head) pageHeads.push(head);
      const paper = sheet.getBoundingClientRect();
      for (const table of sheet.querySelectorAll<HTMLElement>('table.table-overlay-active')) {
        const anchor = tableAnchor(table.dataset.tableAnchor); if (!anchor?.overlay) continue;
        const box = table.getBoundingClientRect();
        // Resolve the current body edge before the page fragment is detached.
        table.dataset.tableAnchor = JSON.stringify({ x: box.left - paper.left,
          y: Math.max(0, paper.bottom - box.bottom), bottom: 0, overlay: 'paper-bottom', ...(anchor.avoidText ? {avoidText:true} : {}) });
      }
      for (const image of sheet.querySelectorAll<HTMLElement>('.print-content img[data-image-floating]')) {
        const g = imageFloating(image.dataset.imageFloating); if (!g) continue;
        // Print hides drawings wholly outside their paper. Their empty
        // client rectangle has no page coordinates to project.
        if (imageOutsidePaper(image)) continue;
        const mapped = measuredPicturePosition(image, g, paper);
        if (mapped.horizontalPosition.relative !== g.horizontalPosition.relative ||
            mapped.verticalPosition.relative !== g.verticalPosition.relative ||
            mapped.horizontalPosition.align !== g.horizontalPosition.align ||
            mapped.verticalPosition.align !== g.verticalPosition.align) projectedPicture = true;
        image.dataset.imageFloating = JSON.stringify(mapped);
      }
      const content = sheet.querySelector('.print-content');
      const boxes: PrintedBox[] = [];
      if (content && planPages <= 512) {
        for (const container of content.querySelectorAll<HTMLElement>(':scope > [data-textbox-position="floating"]')) {
          if (printedBoxes.size >= 100) break;
          const item = measurePrintedBox(container, paper);
          if (!item) continue;
          container.setAttribute(nativeBoxAnchor, item.box.marker);
          printedBoxes.set(item.box.marker, item);
          boxes.push(item);
        }
        if (wordBody || existingLines) collectPrintedParagraphs(content, index, paragraphs, false, boxes, existingLines);
      }
      if (content && planPages <= 256 && source.includes('data-hwp-column-lines='))
        measureColumnAnchors(content, paper, index, columnAnchors);
      if (!index && content) paperHeaderTable = measuredPaperHeaderTable(content, sheet);
      if (content) standalonePictures.push(...measuredStandalonePictureSources(content, paper));
      const lead = content && index + 1 < planPages ? measuredTableLead(content,index) : undefined;
      if (lead) tableLeads.push(lead);
      const placement = content && (measuredContinuationPlacement(content, sheet, index) ?? measuredPaperForm(content, sheet, index));
      if (placement) continuations.push(placement);
      const rasterPair = content && measuredRasterTablePair(content,paper);
      if (rasterPair) rasterTablePairs.push(rasterPair);
      const emptyFonts = content && index+1 < planPages ? measuredTerminalEmptyFonts(content,index) : undefined;
      if (emptyFonts) terminalEmptyFonts.push(emptyFonts);
      const terminalBreak = content && index+1 < planPages ? measuredTerminalPageBreak(content,index) : undefined;
      if (terminalBreak) terminalPageBreaks.push(terminalBreak);
      const wrap = content && !terminalBreak && index+1 < planPages ? measuredAuthoredTerminalWrap(content, index) : undefined;
      if (wrap) authoredTerminalWraps.push(wrap);
      if (content) authoredSingleLines.push(...measuredAuthoredSingleLines(content, index));
      if (content) emptyTableRows.push(...measuredEmptyTableRows(content));
      const fragment = format === 'hwpx' && content && measuredNativeTableFragment(content, sheet);
      if (fragment) authoredTableFragments.push(fragment);
      for (const box of content?.querySelectorAll(':scope > [data-textbox-position="floating"]') ?? []) {
        const frame = box.querySelector(':scope > [data-textbox-content]');
        if (!frame?.querySelector('p[data-hwp-source-wrap*="floatingTextBox"]')) continue;
        const bounds = frame.getBoundingClientRect();
        const x = bounds.left - paper.left, y = bounds.top - paper.top;
        const centered = Math.abs(x * 2 + bounds.width - paper.width) < .3 && Math.abs(y * 2 + bounds.height - paper.height) < .3;
        box.setAttribute(nativeBoxAnchor, `${x} ${y} ${Number(centered)}`);
      }
      if (content) measureInlineTableTails(content);
      const terminalTable = content?.lastElementChild;
      if (content && terminalTable instanceof HTMLTableElement) markHwpNativeCompactRow(terminalTable, content);
      if (content) clearHwpSingleCellLineProjection(content);
      const body = content?.innerHTML || '<p></p>';
      const original = layout.pageSettings.get(sheet) ?? previousPage;
      const first = sheet.getAttribute('data-section-first') === 'true' || sheet.hasAttribute('data-number-restart');
      const separateCover = original.differentFirstPage && !canHideFirstStories(original);
      let settings = separateCover ? first ? { ...original, differentFirstPage: false, differentOddEven: false,
        header: original.firstHeader ?? '', footer: original.firstFooter ?? '', headerHtml: original.firstHeaderHtml, footerHtml: original.firstFooterHtml, pageNumbers: original.firstPageNumbers ?? false }
        : { ...original, differentFirstPage: false, pageNumberStart: undefined } : original;
      // Word grows a first-page story past the configured top margin.
      // The separate native section needs the measured body boundary,
      // while its header must still start at the authored distance.
      if (wordBody && separateCover && first && content && !settings.gutterTop) {
        const margins = pageMargins(settings);
        const top = (content.getBoundingClientRect().top - paper.top) * 25.4 / 96;
        if (top > margins.top + .1 && top < paper.height * 25.4 / 96 - margins.bottom - 10)
          settings = { ...settings, margins: { ...margins, top } };
      }
      if (!index) exportPage = settings;
      // A continuous column switch may clear a previous numbering restart.
      // Its column controls are already in the body. Do not turn a later
      // ordinary page break into a new Hancom section in that case.
      const section = first || settings !== previousPage &&
        !sameSectionFrameSettings(paperSettings(previousPage), paperSettings(settings));
      const marker = document.createElement('div');
      if (section) marker.dataset.sectionPage = JSON.stringify(first ? settings :
        { ...settings, differentFirstPage: false, pageNumberStart: undefined });
      else marker.dataset.pageBreak = 'true';
      previousPage = settings;
      pages.push((index ? marker.outerHTML : '') + body + (sheet.querySelector('.print-footnotes')?.innerHTML || ''));
      const pause = checkpoint?.();
      if (pause) await pause;
    }
    if (projectedPicture) warnings.push('일부 떠 있는 그림은 원래 기준점과 인쇄 위치가 달라 용지 기준 좌표로 저장합니다. 문단을 옮길 때 그림 위치를 확인하세요.');
    root.innerHTML = pages.join('');
    for (const run of root.querySelectorAll<HTMLElement>('span[data-hwp-prior-tracking]')) {
      run.style.letterSpacing=run.dataset.hwpPriorTracking ?? '';
      delete run.dataset.hwpPriorTracking;
    }
    restoreCondensedLines(root);
    logicalTables.restore(root, warnings);
    alignGridSpacers(root);
    for (const row of root.querySelectorAll<HTMLElement>('tr[data-export-height]')) {
      if (row.dataset.wordRowRule !== 'exact' &&
          (!row.style.height || parseFloat(row.style.height) < Number(row.dataset.exportHeight)))
        row.style.height = row.dataset.exportHeight + 'px';
      delete row.dataset.exportHeight;
    }
    markContents(root);
    root.querySelectorAll('[data-flow-widget]').forEach(widget => widget.remove());
    unwrapHwpCellPrefixes(root);
    clearHwpNestedCellFaceProjection(root);
    clearHwpNativeCellWidthProjection(root);
    // Browser fallback advances help measure a page with the available
    // faces. The native writer has its own metrics and must keep the
    // authored run spacing instead of serializing those temporary spans.
    for (const span of root.querySelectorAll(`span[${hwpSourceAdvanceRun}]`))
      span.replaceWith(...span.childNodes);
    // Native paste needs the authored font and width run without the
    // print-only strut that wraps its text.
    const nativeRuns = `span:is([${hwpLatinFontAttribute}],[style*="${characterScaleProperty}"]) span[data-hwp-body-run="true"]`;
    for (const span of root.querySelectorAll(nativeRuns))
      if (span.attributes.length === 1) span.replaceWith(...span.childNodes);
    const anchors = [...root.querySelectorAll<HTMLElement>('[data-document-textbox]')].map(box =>
      [box.dataset.documentTextbox, box.getAttribute(nativeBoxAnchor)] as const);
    const tableProofs = [...root.querySelectorAll<HTMLTableElement>('table')].map(table => ({
      tail: table.dataset.exportTableTail,
      anchor: table.hasAttribute(nativeContinuedTableAttribute) ? table.dataset.tableAnchor : undefined,
      flow: table.dataset.exportFlowGrid ? table.dataset.hwpTableContinuation || table.dataset.hwpFlowGrid : undefined,
      source: table.hasAttribute(nativeOverhangOriginAttribute) ? table.dataset.hwpTableContinuation : undefined,
    }));
    const compactRows = root.querySelector(`tr[${hwpNativeCompactRowAttribute}]`)
      ? [...root.querySelectorAll<HTMLTableRowElement>('tr')].map(row =>
        [row.getAttribute(hwpNativeCompactRowAttribute), row.cells[0]?.getAttribute(hwpCenteredCellLabelsAttribute)] as const)
      : undefined;
    root.innerHTML = sanitizeImportedHtml(root.innerHTML).html;
    if (compactRows) {
      const rows = root.querySelectorAll<HTMLTableRowElement>('tr');
      if (rows.length === compactRows.length) rows.forEach((row, index) => {
        const [height, label] = compactRows[index];
        if (height && label && row.cells[0]?.getAttribute(hwpCenteredCellLabelsAttribute) === label)
          row.setAttribute(hwpNativeCompactRowAttribute, height);
      });
    }
    const tables = root.querySelectorAll<HTMLTableElement>('table');
    if (tables.length === tableProofs.length) tables.forEach((table, index) => {
      const { anchor, source, flow, tail } = tableProofs[index];
      if (tail && Number(tail) > 0 && Number(tail) <= 256 && table.nextElementSibling?.matches('p[data-hwp-inline-table-spaces="after"]') &&
          table.nextElementSibling.textContent === ' '.repeat(Number(tail))) table.dataset.exportTableTail = tail;
      if (flow && (table.dataset.hwpTableContinuation || table.dataset.hwpFlowGrid) === flow) table.dataset.exportFlowGrid = 'true';
      if (anchor && table.dataset.tableAnchor === anchor) table.setAttribute(nativeContinuedTableAttribute, '');
      if (source && table.dataset.hwpTableContinuation === source) table.setAttribute(nativeOverhangOriginAttribute, 'true');
    });
    if (standalonePictures.length) {
      const images = [...root.querySelectorAll('img')];
      const pictureMargins = new Map(standalonePictures.map(({ source, before }) => [source, before]));
      for (const [source, before] of pictureMargins) {
        const matching = images.filter(image => image.getAttribute('src') === source);
        if (matching.length === 1) matching[0].setAttribute(nativeStandalonePictureAttribute, String(before));
      }
    }
    const savedBoxes = root.querySelectorAll<HTMLElement>('[data-document-textbox]');
    if (savedBoxes.length === anchors.length) savedBoxes.forEach((box, i) => {
      const [frame, coords] = anchors[i];
      if (coords && frame === box.dataset.documentTextbox) box.setAttribute(nativeBoxAnchor, coords);
    });
    // Print places footnotes at page bottoms. Save their complete source
    // stories once, including notes that continued onto another print page.
    root.querySelectorAll('[data-document-note]').forEach(note => note.remove());
    root.append(...notes);
    root.querySelectorAll('[data-docx-tab]').forEach(el => el.replaceWith(document.createTextNode('\t')));
    rendered = await renderedBody(root, doc, printedBoxes, checkpoint);
    if (rendered.simplified) warnings.push('한글 저장 시 글상자의 글과 위치를 보존하고 일부 그룹 도형과 그라데이션을 단색 사각형으로 단순화했습니다.');
    if (rendered.fallback) warnings.push('복잡한 글상자는 한글 저장 시 일반 문단으로 바뀝니다. 원래 위치와 도형은 DOCX 또는 백업으로 보관하세요.');
  } finally { layout.dispose(); }
  signal?.throwIfAborted();
  const session = new HwpReaderSession();
  const stop = () => session.close();
  signal?.addEventListener('abort', stop, { once: true });
  try {
    const result = await session.export(rendered.html, exportPage, format, onProgress, rendered.boxes,
      { pages: planPages, paragraphs, bullets, grids, gridPageKeys, columnAnchors, flowLines, measuredCuts, splitGaps, tableLeads, continuations, paperHeaderTable, rasterTablePairs, terminalEmptyFonts, terminalPageBreaks, authoredTerminalWraps, authoredSingleLines, pageHeads, authoredTableFragments, emptyTableRows, emptyParagraphs: rendered.emptyParagraphs });
    warnings.push(`쪽 수 비교: Word Studio 인쇄 ${wordPages}쪽 → ${format.toUpperCase()} 원본 보기 ${result.pages}쪽.` + (wordPages !== result.pages ? ' 쪽 배치가 달라졌습니다. 정확한 쪽 참조가 필요한 문서는 원본과 대조하세요.' : ' 쪽 수가 같아도 세부 배치는 다를 수 있습니다.'));
    return { wordPages, outputPages: result.pages, blob: new Blob([new Uint8Array(result.bytes)], { type: format === 'hwp' ? 'application/x-hwp' : 'application/vnd.hancom.hwpx' }), warnings: [...new Set([...warnings, ...result.warnings])] };
  } finally { signal?.removeEventListener('abort', stop); session.close(); }
}
