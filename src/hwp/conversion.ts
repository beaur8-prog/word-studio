import { wordPicturePosition } from './picture-placement';
import { sourcePicturePosition, inlinePositionAttribute } from '../inline-picture-position';
import { parseReference } from '../reference-data';
import { sourceTabbedColumnTail } from '../hwp-tabbed-column-tail';
import { clippedShadowGroup, restoreTextFrame } from './inline-group-bounds';
import { sourceMergedTailHeight } from './source-merge-tail';
import { sourceCellInk } from './source-cell-ink';
import { paintedCellTabStops } from './painted-tabs';
import { sourceJoinedColumnMetrics } from './source-mixed-latin';
import { rowInsidePaintedMerge, sourceColumnRuns, sourceJustifiedCellRuns } from './source-column-runs';
import type { HwpCenteredBorderMode } from '../hwp-table-border-mode';
import { hwpCellDiagonals } from './cell-diagonals';
import { hwpNativeGrid, hwpNativeGridAttribute } from '../hwp-native-grid';
import { restoreHwpExportTextBoxes, restoreNativeBoxPaint, type NativeBoxPaint, type HwpExportTextBox } from './export-textboxes';
import { sourceFloatingNestedTextBox, sourceInlineTextBox, sourceSquareTextBox } from './source-inline-textbox';
import { hwpRelatedTableLayoutAttribute } from '../hwp-related-table-layout';
import { sourceRelatedTableLayout } from './source-related-table-layout';
import { hwpNestedTableLayoutAttribute } from '../hwp-nested-table-layout';
import { sourceNestedParagraphMargins, sourceNestedTableLayout } from './source-nested-table-layout';
import { boxedDigitHtml } from '../hwp-boxed-digit';
import { circledCompositionHtml } from './circled-composition';
import { characterScaleProperty } from '../character-scale';
import { columnDefinitionWrap, finalGridGap } from './source-cell-geometry';
import { hwpSourceSpacesAttribute, fixedHwpCellWrap, hwpScaledCellFace, hwpShortCellExpression, hwpShortCellLabel, hwpSourceWrapAttribute, hwpWrapFingerprint, normalizeHwpWrapText, parseHwpSourceWrap, type HwpSourceWrap } from '../hwp-text-advances';
import type { HwpDocument } from '@rhwp/core';
import { activeHwpHorizontalMargin, parseHwpHorizontalMargins, type PageSettings } from '../types';
import documentLimits from '../../electron/document-limits.json';
import type { HwpProgressReporter } from './progress';
import type { HwpLayoutMetadata } from './layout-metadata';
import { planTableDesigns } from './table-design';
import { stageParagraphStyles, paragraphStyleReader } from './paragraph-styles';
import { hancomLinkTarget } from './hyperlinks';
import { cellContents, restoreCellContent, restoreHardLineBreaks, entities, type CellPath } from './cell-content';
import { serializedParts } from './serialized-parts';
import { olePreview } from './ole-preview';
import { objectImageSizes, pictureCrop, watermarkOpacities } from './object-image-sizes';
import { importMasterTables } from './master-tables';
import { fitPageNumberFooter, headerDefinitions, headerPreviewPage, headerLayer, hiddenStories, pageNumberAfterCover, sourcePageNumberRestarts, editableHeaderStories, initialBlankHeaderStory, initialPageNumberStory } from './header-stories';
import { stageHwpFields } from './export-fields';
import { importHwpNotes, stageHwpNotes } from './note-stories';
import { hwpFootnoteLayoutAttribute, hwpFootnoteMarkAttribute, parseHwpFootnoteLayout } from '../hwp-footnote-layout';
import { reclaimTerminalSheets, restoreBinarySheetProfile } from './export-terminal-sheets';
import { readFlowLines, restoreFlowLines, restoreGridsWithParagraphs, fitSingleGrids } from './native-flow-lines';
import { layoutSource, readFlowGrids, type RepeatedGrid } from './native-flow-grid';
import { alignRepeatedRows } from './native-continued-rows';
import { restoreColumnAnchors } from './native-column-anchors';
import { readColumnLines, restoreColumnLines } from './native-column-lines';
import { stageHwpColumns } from './export-columns';
import { stageHwpSections } from './export-sections';
import { stageHwpFurniture } from './export-furniture';
import { stageHwpPictures } from './export-pictures';
import { hwpBookmark, hwpExplicitTabStops, hwpTabAttribute, stageHwpTextNavigation } from './text-navigation';
import { measuredGridAttribute } from '../hwp-measured-grid';
import { hwpTableGrid, measuredHwpColumns, repeatedGridBodyWidth, measuredVerticalOverhang, mergedCellFinalMinimum, widthsPreserveSoftWrap } from './table-grid';
import { sourceCentersContinuedBorders, sourceCentersMultilineRowBorders, sourceCentersTableBorders } from './source-centered-table-borders';
import { sourceMergedOverhang } from './source-merged-overhang';
import {
  sourceMatchesRowHeights, sourceMatchesIntactRow, sourceCenteredRowMinimum, sourceCoverRowHeights, sourceFittedPageRows, sourceExpandedFirstRows, sourceMergeAfterHeader, sourceSplitGridHeight,
  sourceSplitRowMinimum, sourceStandaloneTail, sourceRepeatsFirstRow, sourceRepeatedBandEnds, sourceAlignedHeaderEnds, sourceCellAfterGaps,
  sourceContinuedRowReserve, sourceEmptyMergeCuts, sourceFirstTableOverhang, sourceIntactTopRow, sourceTableContinuation,
  sourceUnsplitHeaderStarts,
} from './source-table-continuation';
import { hwpIntactRowAttribute, type HwpIntactRow } from '../hwp-intact-row';
import { sourceCenteredCellLabels, sourceCompactContinuedCell } from './source-centered-cell-labels';
import { sourceCellCaptionLine, sourceScaledCellLine, sourceHangingCellLine, sourcePaintedHangingLines, sourceMixedIndentCellLines, type NativeCellInkRun } from './source-caption-cell-line';
import { sourceOverhangFollowRow } from './source-overhang-follow-row';
import { sourceSplitCellSpacing } from './source-split-cell-spacing';
import { sourceHwpCompactCellFace, type CompactCellFacePosition } from './source-cell-face';
import { encodeHwpCellRasterFill, hwpCellRasterFillAttribute, type HwpCellRasterPicture } from '../hwp-cell-raster-fill';
import { hwpCellInsetsAttribute, projectedHwpInsets } from '../hwp-cell-insets';
import { hwpCenteredCellLabelsAttribute } from '../hwp-centered-cell-labels';
import { sourceHwpBodyEndFit, sourceHwpColumnEndFit, sourceHwpForcedBodyEnd, sourceHwpMixedColumnPitch } from './source-column-end';
import { sourceFootnoteTerminal } from './source-footnote-terminal';
import { sourceIntactCellInkHeight, sourceCellTerminal, sourceTableTerminalBoxes } from './source-cell-terminal';
import { nestedTableGeometry } from './nested-tables';
import { hwpCellBorders, hwpCompoundBorderAttributes, hwpExplicitWhiteFill, opaqueWhiteCellFills } from './cell-borders';
import { physicalLineHeight, paragraphCss, sourceLinePitches, sourcePreciseColumnPitch, sourceSplitBodyWidth, cellParagraphCss, paragraphAutoSpace, hwpBodyTextAtLineTop, sourceStoredMixedLine, sourceMixedBodyLinePair, sourceUniformMixedLinePair, sourceTerminalTextAtLineTop, sourceTextAfterInlineTableFits, sourceCenteredTerminalLine, sourcePictureTableGap, sourceInitialTableLead, sourceHostBeforeFloatingTable, sourceHostOnPriorPage, sourceTerminalEmptyLine, sourceTerminalEmptyLineAfterTable, sourceInlineStrokeHeight, sourceKeptInlineTable, sourceKeptInlineTableAfterBody, sourceMixedCellLeading, sourceBlankAutoCellFits, sourceCompactLabelGaps, sourceIntactCellBefore, sourceSplitCellBefore, sourcePaintedCellBefore, sourceReducedContinuationGap, sourceWholeParagraphPeerRow, sourceInlinePeerInMiddleFragment, sourceColumnCellWrap, sourceBeforeNestedCellTail, sourceCellBoundsTolerance, sourceScaledCellRun, sourceBodyPictureFlow, sourceInlineGroupReserve, sourcePaperHeadingLine, sourceTightInlinePicture, sourceInlineColumnTableIndent, type HwpPaintedLine, connectedHwpBorderGroup } from './paragraph-layout';
import { hwpRunText, nativeLineTypography, preserveHwpBodyLineEnds, preserveHwpColumnLineEnds, preserveHwpSourceSpaces, restoreUniformLatinMetrics, restoreScriptFonts, sourceFontRuns, type HwpScriptTypography } from './script-fonts';
import { restoreHwpFixedSpaces } from './fixed-spaces';
import { metafilePreview, renderMetafile } from './metafile-preview';
import { emptyLineCompatibilityWarning } from '../page-empty-lines';
import { encodeHwpCellLine, parseHwpCellLine } from '../hwp-cell-line';
import { encodeHwpBodyLine } from '../hwp-body-line';
import { restoreNativeContinuationPlacement, restoreNativePaperHeaderTable, restoreNativeRasterTablePair } from './export-table-placement';
import { restoreStandalonePictureLines } from './export-picture-line';
import { repairBinaryTerminalEmptyPage, restorePastedEmptyParagraphs, restoreTerminalEmptyFonts, withoutPastedEmptyCarriers } from './export-empty-paragraph-format';
import { restoreAuthoredNativeSingleLine, restoreAuthoredTerminalWrap, restoreTerminalPageBreak } from './export-terminal-page-break';
import { restoreNativeEmptyTableRows } from './export-empty-table-rows';
import { restoreNativePageHead } from './export-page-head';
import { sourceHwpPageHead } from './source-page-head';
import { sourceNativeTableFragment } from './source-native-table-fragment';
import { restoreNativeTableFragment } from './export-native-table-fragment';
import { stageHwpTables } from './export-tables';
import { sourceHwpQuestionPair } from '../hwp-question-pair';
import { witnessHwpCellTopLeading } from '../hwp-cell-top-leading';
import { tableCaptionDefinitions, renderTableCaptions, restoreTableCaptions } from './table-captions';
import { hwpInlineTableBottom, hwpInlineTableBottomAttribute, hwpInlineTableTop, hwpInlineTableTopAttribute, hwpTableTopGap } from '../table-anchor-data';
import { formCoverGuide, bottomTableParagraphGaps, hwpBottomColumnTableAnchor, hwpColumnLabel, hwpPaperFormAnchor, hwpMarginCenteredTableAnchor, hwpSideBySideTableAnchor } from './table-position';
import { elementRanges, topLevelHwpPasteBlocks } from './markup-ranges';
import { stageHwpCharacterStyles } from './export-character-width';
import { restoreNativeBullets } from './native-bullets';
import { restorePrintedGrids, restorePrintedLabels } from './native-print-grids';
import { restorePrintedParagraphs } from './native-print-paragraphs';
import { planHwpGridRows, planNestedGridWidths } from './export-grid-rows';
import { repairBinaryExtraPage } from './export-binary-pages';
import { restoreSplitTableGaps } from './export-table-gap';
import { restoreNativeTableLead, type NativePrintPlan } from './export-table-lead';

export interface EditableHwp {
  html: string; page: PageSettings; warnings: string[]; editorPages?: number; originalPages?: number;
  pageTargets?: number[]; overflowFits?: import('./measured-flow').OverflowFit[];
}
export const HWP_CONVERSION_NOTICE = '본문, 기본 글자·문단 서식, 표와 그림을 변환합니다. 한글과 Word의 조판 방식이 달라 줄바꿈과 쪽 수가 달라질 수 있습니다. 원본 파일은 유지하고 변환한 문서는 새 파일로 저장하세요.';
// Expanded HTML includes base64 pictures, so a 21 MB image document already
// needs about 28 MB before markup. This is separate from the source-file cap.
export const HWP_HTML_LIMIT = documentLimits.hwpEditableHtmlBytes;
export function hwpHtmlBytes(value: string): number {
  // Do not allocate another document-sized buffer just to measure the Worker input.
  let bytes = value.length;
  for (let i = 0; i < value.length; i++) {
    const c = value.charCodeAt(i);
    if (c <= 0x7f) continue;
    if (c <= 0x7ff) bytes++;
    else {
      bytes += 2;
      if (c >= 0xd800 && c <= 0xdbff && i + 1 < value.length) {
        const next = value.charCodeAt(i + 1);
        if (next >= 0xdc00 && next <= 0xdfff) i++;
      }
    }
  }
  return bytes;
}
export function checkHwpHtmlSize(bytes: number) {
  if (bytes > HWP_HTML_LIMIT) throw new Error(`편집용 변환 데이터가 약 ${Math.ceil(bytes / 1024 / 1024 * 10) / 10} MiB로 한도 ${HWP_HTML_LIMIT / 1024 / 1024} MiB를 넘습니다. 원본 파일 크기가 아니라 압축을 푼 본문·그림을 편집 형식으로 변환한 크기입니다. 그림을 줄이거나 문서를 나눠 주세요.`);
}
const escape = (text: string) => text.replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' })[c]!);
const fragment = (html: string) => html.match(/<!--StartFragment-->([\s\S]*?)<!--EndFragment-->/)?.[1].trim() ?? html;
type Control = { list: number; para: number; controlIndex: number; pos: number; ctrlId: string; userDesc: string; props: { TreatAsChar?: number; Height?: number } };
type PageDef = { width: number; height: number; landscape: boolean; marginTop: number; marginRight: number; marginBottom: number; marginLeft: number; marginHeader: number; marginFooter: number; marginGutter: number };
const mm = (value: number) => Math.round(value * 25.4 / 7200 * 100) / 100;
const hu = (value: number) => Math.round(value * 7200 / 25.4);
const px = (value: number) => Math.round(value / 75 * 100) / 100;
const cssStyle = (tag: string, css: string) => /\sstyle="/.test(tag) ? tag.replace(/(?<=\s)style="([^"]*)"/, (_, old) => `style="${old};${css}"`) : tag.replace(/>$/, ` style="${css}">`);


type LeadingReader = (shape: number) => string | undefined;
function absoluteLine(tag: string, props: Record<string, any>, shape?: LeadingReader): string {
  const fixed = props?.lineSpacingType === 'Fixed';
  if ((!fixed && props?.lineSpacingType !== 'Minimum') || !(props.lineSpacing > 0)) return tag;
  if (fixed && /data-hwp-(?:body-line|cell-line)=/.test(tag)) return tag;
  // The query API rounds to 0.1px. Recover the authored spacing in
  // twips from the matching live paragraph shape to avoid 1-twip drift.
  const xml = shape?.(props.paraShapeId) ?? '';
  // Binary-origin HWPX has a compatibility switch. The default
  // element uses twice the units of the preceding case.
  const definition = [...xml.matchAll(/<hh:lineSpacing\b[^>]*>/g)].at(-1)?.[0];
  if (!definition?.includes(fixed ? 'type="FIXED"' : 'type="AT_LEAST"')) return tag;
  const declared = Number(/\bvalue="(\d+)"/.exec(definition ?? '')?.[1]);
  const value = Math.round(Math.abs(declared / 150 - props.lineSpacing) < .051 ?
    declared / 10 : props.lineSpacing * 15);
  if (!(value > 0 && value <= 30000) || tag.includes('data-word-line-rule=')) return tag;
  // A last-line ink pitch is for painting. It must never replace the
  // editable minimum, even when one run is taller than the floor.
  // Leave an exact whole-pixel strut in native units. The HTML paste
  // path reads the final pixel rule for terminal paragraphs in cells.
  // Keep the terminal-line policy live when the user later changes
  // the font or column. The line editor sees the authored advance,
  // not the smaller last line of a paragraph that currently fits.
  tag = tag.replace(/--hwp-cell-line:([^;"]+)/, (css, data) => {
    const line = parseHwpCellLine(data);
    const advance = value / 15;
    if (!line || line.authoredTerminal || line.rule !== props.lineSpacingType ||
        Math.abs(line.advance - props.lineSpacing) > .1 || advance < line.end) return css;
    return '--hwp-cell-line:' + encodeHwpCellLine({ ...line, base: advance, advance });
  });
  const pitch = fixed && value % 15 === 0 ? value / 15 + 'px' : value / 20 + 'pt';
  return cssStyle(tag, 'line-height:' + pitch + ';').replace(/>$/,
    ' data-word-line-rule="' + (fixed ? 'exact' : 'atLeast') + '" data-word-line="' + value / 20 + 'pt">');
}

function tableGeometry(doc: HwpDocument, section: number, para: number, control: number, paragraphControls: Control[], html: string, pitches: Map<string, number>, splitCellLines: Map<string, HwpPaintedLine[]>, nextPageBreak: boolean, whiteFills: ReadonlySet<number>, tabs?: (cell: number, paragraph: number) => string, hwpxFontSpace?: readonly boolean[], rasterFills?: Readonly<Record<number, HwpCellRasterPicture>>, fixedSpaces?: (cell: number, p: number) => readonly number[] | undefined, paired = false, windowsMetrics = false, measureFlow = false, readShape?: LeadingReader, keepCells?: ReadonlySet<number>): string {
  const dims = JSON.parse(doc.getTableDimensions(section, para, control));
  if (dims.cellCount > 50000 || dims.colCount > 1000 || dims.rowCount > 10000) throw new Error('편집할 표의 셀 수가 너무 많습니다.');
  const tableProperties = JSON.parse(doc.getTableProperties(section, para, control));
  const cells = Array.from({ length: dims.cellCount }, (_, index) => ({
    index, ...JSON.parse(doc.getCellInfo(section, para, control, index)), ...JSON.parse(doc.getCellProperties(section, para, control, index)),
  })).map(cell => {
    // Stored cell padding is inactive unless hasMargin is enabled. Inherited
    // table padding can be much smaller; using the inactive values wraps
    // short headings into extra lines and increases every following row.
    for (const side of ['Left', 'Right', 'Top', 'Bottom']) {
      const key = 'padding' + side;
      if (!cell.applyInnerMargin || Number(cell[key]) < 0) cell[key] = Math.max(0, Number(tableProperties[key]) || 0);
    }
    return cell;
  }).sort((a, b) => a.row - b.row || a.col - b.col);
  const pageBoxes = JSON.parse(doc.getTableCellBboxes(section, para, control)) as { cellIdx: number; pageIndex: number; row: number; x: number; y: number; h: number; w: number }[];
  // A merged cell may have no stored width. Accept painted widths only
  // when the entire grid agrees with the other cells and table edges.
  if (cells.some(c => c.width === 0) && !tableProperties.cellSpacing && pageBoxes.length === cells.length) {
    const widths = new Map(pageBoxes.map(b => [b.cellIdx, b.w]));
    const left = Math.min(...pageBoxes.map(b => b.x));
    const right = Math.max(...pageBoxes.map(b => b.x + b.w));
    if (Math.abs(right - left - px(tableProperties.tableWidth)) < .2 &&
        cells.every(c => (widths.get(c.index) ?? 0) > 0 &&
          (!c.width || Math.abs(px(c.width) - widths.get(c.index)!) < .15))) {
      for (const c of cells) if (c.width === 0) c.width = Math.round(widths.get(c.index)! * 75);
    }
  }
  // Solve cumulative grid edges from both merged and unmerged cells. Dividing
  // every merged width equally expands the fine grids used by Hancom forms.
  const grid = (axis: 'col' | 'row', length: number) => {
    if (axis === 'row' && cells.some(c => c.height === 0)) {
      // Zero-height cells are automatic rows, not zero-length grid edges.
      // Pinning such an edge puts all remaining merged-cell height in the
      // final row, then CSS grows the earlier automatic rows again.
      const heights: (number | undefined)[] = Array.from({ length }, (_, row) => {
        const values = cells.filter(c => c.row === row && c.rowSpan === 1 && c.height > 0).map(c => c.height);
        return values.length ? Math.max(...values) : undefined;
      });
      const constraints = cells.filter(c => c.rowSpan > 1 && c.height > 0)
        .sort((a, b) => a.rowSpan - b.rowSpan).map(c => ({ start: c.row, count: c.rowSpan, height: c.height }));
      constraints.push({ start: 0, count: length, height: Math.max(0, Number(tableProperties.tableHeight) || 0) });
      for (const constraint of constraints) {
        const indexes = Array.from({ length: constraint.count }, (_, i) => constraint.start + i).filter(i => i < length);
        const unknown = indexes.filter(i => heights[i] === undefined);
        if (!unknown.length || !constraint.height) continue;
        const remaining = Math.max(0, constraint.height - indexes.reduce((sum, i) => sum + (heights[i] ?? 0), 0));
        for (const i of unknown) heights[i] = remaining / unknown.length;
      }
      return heights.map(height => Math.max(1, px(height ?? 0)));
    }
    return hwpTableGrid(cells, axis, length);
  };
  const columns = grid('col', dims.colCount), rows = grid('row', dims.rowCount);
  // CELL (native value 2) explicitly permits breaking within a cell, even
  // if the stored row currently fits one sheet. An edit/font change must not
  // turn that permission into an atomic DOCX row. For other policies retain
  // observed source continuations; repeated headers are not such evidence.
  // Inline tables do not activate the multiple-page option. Keep native
  // observed continuations, but do not grant a new split to an inline form.
  const declaredCellBreak = Number(tableProperties.pageBreak) === 2 && !tableProperties.treatAsChar;
  const continuationRows = new Set<number>();
  const observedSplitRows = new Set<number>();
  const rowReserves = new Map<number, number>();
  const mergesByRow = new Map<number, number[]>();
  const cellsByRow = new Map<number, typeof cells>();
  for (const cell of cells) {
    const own = cellsByRow.get(cell.row) ?? [];
    own.push(cell); cellsByRow.set(cell.row, own);
  }
  for (const cell of cells) if (cell.rowSpan > 1) {
    for (let row = cell.row; row < Math.min(dims.rowCount, cell.row + cell.rowSpan); row++) {
      const merges = mergesByRow.get(row) ?? [];
      merges.push(cell.index);
      mergesByRow.set(row, merges);
    }
  }
  const nestedLayout = declaredCellBreak && !tableProperties.hasCaption && dims.cellCount === 1 &&
    dims.rowCount === 1 && dims.colCount === 1 && !cells[0].isHeader && !cells[0].textDirection
    ? sourceNestedTableLayout(doc, section, para, control, pageBoxes) : undefined;
  const nestedParagraphMargins = nestedLayout && sourceNestedParagraphMargins(nestedLayout);
  const terminalBoxes = sourceTableTerminalBoxes(tableProperties, pageBoxes);
  const authoredCellWidths = new Map<number, number>();
  const cellPages = new Map<number, Set<number>>();
  const boxesByRow = new Map<number, typeof pageBoxes>();
  for (const box of pageBoxes) {
    const width = authoredCellWidths.get(box.cellIdx);
    if (width === undefined) authoredCellWidths.set(box.cellIdx, box.w);
    else if (Math.abs(width - box.w) > .1) authoredCellWidths.set(box.cellIdx, NaN);
    const pages = cellPages.get(box.cellIdx) ?? new Set<number>(); pages.add(box.pageIndex); cellPages.set(box.cellIdx, pages);
    const own = boxesByRow.get(box.row) ?? [];
    own.push(box); boxesByRow.set(box.row, own);
  }
  const pageBodies = new Map<number, { columns: number | undefined; top: number; bottom: number }>();
  const sourceBody = (pageIndex: number) => {
    let body = pageBodies.get(pageIndex);
    if (body) return body;
    const page = JSON.parse(doc.getPageInfo(pageIndex));
    body = { columns: page.columns?.length, top: Number(page.marginTop) + Number(page.marginHeader),
      bottom: Number(page.footerArea?.y ?? (page.height - page.marginBottom - page.marginFooter)) };
    pageBodies.set(pageIndex, body);
    return body;
  };
  const repeatEntireRow = declaredCellBreak && tableProperties.repeatHeader && !tableProperties.hasCaption &&
    !tableProperties.cellSpacing && !tableProperties.allowOverlap &&
    sourceRepeatsFirstRow(cells, pageBoxes, dims.colCount, sourceBody, px(tableProperties.outerTop));
  // A collapsed CSS grid still charges a device-pixel border per row.
  // In a dense form the native grid already includes those edges.
  // Absorb the extra strut in the vertical insets, never clip edited text.
  const compactForm = (() => {
    const first = pageBoxes[0];
    const inlineGrid = tableProperties.treatAsChar && tableProperties.pageBreak === 2 &&
      paragraphControls.filter(c => c.ctrlId === 'tbl').length === 1 &&
      !doc.getTextRange(section, para, 0, 0xffffffff).trim() && rows.length >= 5;
    if (!first || !(declaredCellBreak || inlineGrid) || (!mergesByRow.size && !inlineGrid) || tableProperties.hasCaption ||
        tableProperties.cellSpacing || (!inlineGrid && tableProperties.textWrap !== 'TopAndBottom') ||
        pageBoxes.length !== cells.length || !pageBoxes.every(b => b.pageIndex === first.pageIndex)) return false;
    const body = sourceBody(first.pageIndex);
    const end = pageBoxes.reduce((max, b) => Math.max(max, b.y + b.h), first.y);
    const slack = body.bottom - end;
    return body.columns === 1 && first.y >= body.top - .15 && slack >= -.15 && (inlineGrid || slack < rows.length) &&
      end - first.y > (body.bottom - body.top) * .8 &&
      Math.abs(end - first.y - px(tableProperties.tableHeight)) < .2;
  })();
  // A repeated heading is painted again on the next sheet, so its box
  // count may exceed the number of logical cells.
  const continuedGrid = !tableProperties.treatAsChar && tableProperties.repeatHeader &&
    tableProperties.textWrap === 'TopAndBottom' && !tableProperties.cellSpacing && !tableProperties.hasCaption &&
    rows.length >= 10 && mergesByRow.size > 0 && pageBoxes.some(b => b.pageIndex !== pageBoxes[0].pageIndex);
  // Intact inline grids expose both a stored and a painted line count.
  // Check widths locally when they agree. Windows reserves collapsed
  // borders at import. Elsewhere defer that allowance until the preview
  // actually overflows the recorded number of sheets.
  const singlePageGrid = tableProperties.treatAsChar && !tableProperties.hasCaption && !tableProperties.cellSpacing &&
    rows.length >= 5 && rows.length <= 50 && dims.colCount >= 2 && pageBoxes.length === cells.length &&
    pageBoxes.length > 0 && cellPages.size === cells.length && pageBoxes.every(b => b.pageIndex === pageBoxes[0].pageIndex) &&
    sourceBody(pageBoxes[0].pageIndex).columns === 1;
  const narrowGrid = tableProperties.treatAsChar && !tableProperties.hasCaption && !tableProperties.cellSpacing &&
    dims.colCount >= 8 && rows.length >= 5 && pageBoxes.length === cells.length &&
    cells.some(c => c.width > 0 && px(c.width) < 60) && pageBoxes.every(b => b.pageIndex === pageBoxes[0].pageIndex);
  // A stacked inline form can have several tables in one host. Its
  // vertical padding is included in the measured row heights.
  const paddedGrid = tableProperties.treatAsChar && !tableProperties.hasCaption && !tableProperties.cellSpacing &&
    tableProperties.pageBreak === 2 && rows.length >= 5 && dims.colCount <= 3 &&
    px(tableProperties.paddingTop) >= 8 && px(tableProperties.paddingBottom) >= 8 &&
    pageBoxes.length === cells.length && pageBoxes.every(b => b.pageIndex === pageBoxes[0].pageIndex) &&
    (compactForm || paragraphControls.filter(c => c.ctrlId === 'tbl').length > 1);
  const columnLabel = tableProperties.treatAsChar && !tableProperties.hasCaption && !tableProperties.cellSpacing &&
    rows.length <= 2 && pageBoxes.length === cells.length && pageBoxes.length > 0 &&
    pageBoxes.every(b => b.pageIndex === pageBoxes[0].pageIndex) && sourceBody(pageBoxes[0].pageIndex).columns === 2 &&
    tableProperties.pageBreak === 0 && px(tableProperties.paddingTop) > 3;
  const horizontalInset = (value: number, width: number) => Math.max(0, px(value) -
    ((compactForm || narrowGrid) && px(width) < 85 ? Math.min(px(value) * .4, 2.5) : compactForm ? .75 : 0));
  const paintedRows = new Map<number, number>();
  if (!tableProperties.treatAsChar && !tableProperties.cellSpacing && !tableProperties.hasCaption &&
      !tableProperties.allowOverlap && tableProperties.pageBreak === 2 && dims.colCount > 1) {
    const fitted = sourceFittedPageRows(cells, pageBoxes, rows, sourceBody,
      tableProperties.restrictInPage && tableProperties.vertRelTo === 'Para' &&
      tableProperties.textWrap === 'TopAndBottom' ? px(tableProperties.tableHeight) : undefined);
    fitted?.forEach((height, row) => paintedRows.set(row, height));
  }
  if (compactForm || paired || paddedGrid) {
    const single = new Set(cells.filter(c => c.rowSpan === 1).map(c => c.index));
    for (const box of pageBoxes) if (single.has(box.cellIdx) && box.h > 0)
      paintedRows.set(box.row, box.h);
  }
  // A split title row with a single empty line on the first sheet
  // can leave all its visible text on the second. Only plain borderless
  // leading space can be separated from the grid without losing ink.
  const firstBox = pageBoxes[0], head = [section, para, control, 0].join(':');
  const splitTitle = measureFlow && continuedGrid && firstBox?.row === 0 && firstBox.cellIdx === 0 &&
    firstBox.h > 0 && firstBox.h < 90 && sourceBody(firstBox.pageIndex).bottom - firstBox.y <= firstBox.h + 32 &&
    pageBoxes[1]?.pageIndex === firstBox.pageIndex + 1 && pageBoxes[1].cellIdx === 0 &&
    cells[0]?.colSpan === dims.colCount && cells[0].rowSpan === 1 && !cells[0].isHeader &&
    !cells[0].borderTop?.type && !cells[0].borderLeft?.type && !cells[0].borderRight?.type &&
    pitches.get('page:' + head + ':0') === firstBox.pageIndex && !splitCellLines.has(head + ':0') &&
    splitCellLines.get(head + ':1')?.[0].page === firstBox.pageIndex + 1 &&
    splitCellLines.get(head + ':2')?.[0].page === firstBox.pageIndex + 1;
  if (splitTitle) {
    const single = new Set(cells.filter(c => c.rowSpan === 1 && cellPages.get(c.index)?.size === 1).map(c => c.index));
    for (const box of pageBoxes) if (box.pageIndex === firstBox.pageIndex + 1 && (box.cellIdx === 0 || single.has(box.cellIdx)) && box.h > 0)
      paintedRows.set(box.row, box.h);
  }
  if (measureFlow && continuedGrid && tableProperties.horzRelTo === 'Para' && tableProperties.vertRelTo === 'Para' &&
      tableProperties.vertOffset > 0 && tableProperties.restrictInPage && !tableProperties.allowOverlap &&
      firstBox?.pageIndex === 0) {
    const heights = sourceCoverRowHeights(cells, pageBoxes, rows, dims.colCount, sourceBody);
    heights?.forEach((height, row) => paintedRows.set(row, height));
  }
  const centeredLinesBesideMerge = new Set<number>();
  if (declaredCellBreak && tableProperties.repeatHeader && !tableProperties.hasCaption &&
      !tableProperties.allowOverlap && !tableProperties.cellSpacing) {
    const owners = new Map(cells.filter(cell => cell.rowSpan > 1).map(cell => [cell.index, cell]));
    for (const [row, merged] of mergesByRow) {
      if (merged.length !== 1) continue;
      const owner = owners.get(merged[0]), peers = cellsByRow.get(row), boxes = boxesByRow.get(row);
      if (!owner || !peers?.length || !boxes?.length || owner.row >= row || row + 1 >= owner.row + owner.rowSpan ||
          cellPages.get(owner.index)?.size !== 1 || doc.getCellParagraphCount(section, para, control, owner.index) !== 1) continue;
      const ownerPath = JSON.stringify([{ controlIndex: control, cellIndex: owner.index, cellParaIndex: 0 }]);
      if (doc.getTextInCellByPath(section, para, ownerPath, 0, 0xffffffff) ||
          JSON.parse(doc.getParagraphLineMetrics(section, para, ownerPath)).controlCount) continue;
      const first = boxes[0], ownerBoxes = boxesByRow.get(owner.row)?.filter(box => box.cellIdx === owner.index);
      if (boxes.length !== peers.length || ownerBoxes?.length !== 1 || !rowInsidePaintedMerge(ownerBoxes[0], boxes) ||
          sourceBody(first.pageIndex).columns !== 1) continue;
      // Every ordinary neighbour has the authored row height and paints a
      // single centered line. The spanning cell contributes no text or object.
      if (peers.every(peer => {
        const box = boxes.find(b => b.cellIdx === peer.index);
        if (!box || box.pageIndex !== first.pageIndex || peer.rowSpan !== 1 || peer.colSpan !== 1 ||
            peer.verticalAlign !== 1 || peer.isHeader || peer.textDirection || peer.diagonalSlash || peer.diagonalBackSlash ||
            peer.paddingTop !== peer.paddingBottom || doc.getCellParagraphCount(section, para, control, peer.index) !== 1 ||
            Math.abs(box.y - first.y) > sourceCellBoundsTolerance || Math.abs(box.h - px(peer.height)) > sourceCellBoundsTolerance ||
            Math.abs(box.h - first.h) > sourceCellBoundsTolerance || Math.abs(box.w - px(peer.width)) > sourceCellBoundsTolerance) return false;
        const ink = splitCellLines.get(`${section}:${para}:${control}:${peer.index}:0`);
        return ink?.length === 1 && ink[0].page === box.pageIndex &&
          Math.abs(ink[0].y + ink[0].h / 2 - box.y - box.h / 2) <= sourceCellBoundsTolerance;
      })) centeredLinesBesideMerge.add(row);
    }
  }
  if (declaredCellBreak && !tableProperties.hasCaption && tableProperties.cellSpacing === 0 &&
      tableProperties.restrictInPage && !tableProperties.allowOverlap && tableProperties.textWrap === 'TopAndBottom') {
    if (cells.some(c => c.height === 0)) {
      for (const owner of cells) {
        if (owner.rowSpan <= 1) continue;
        const minimum = mergedCellFinalMinimum(owner, rows, cellsByRow, boxesByRow, mergesByRow);
        if (minimum !== undefined) rows[owner.row + owner.rowSpan - 1] = minimum;
      }
    }
    for (const [row, merged] of mergesByRow) {
      if (merged.length !== 1) continue;
      const owner = cells.find(cell => cell.index === merged[0]);
      const peers = cellsByRow.get(row);
      const boxes = boxesByRow.get(row);
      if (!owner || owner.row >= row || owner.row + owner.rowSpan !== row + 1 ||
          cellPages.get(owner.index)?.size !== 2 || peers?.length !== 2 || boxes?.length !== 2 ||
          peers.some(cell => cell.isHeader || cell.rowSpan !== 1 || cell.colSpan !== 1 || cell.height <= 0)) continue;
      const [head, tail] = boxes;
      const height = px(peers[0].height), paper = sourceBody(head.pageIndex);
      if (peers[0].height !== peers[1].height || height <= rows[row] + .1 || paper.columns !== 1 ||
          head.y < paper.top - .1 || head.y + height > paper.bottom + .1 ||
          head.pageIndex !== tail.pageIndex || Math.abs(head.y - tail.y) > .1 ||
          boxes.some(box => Math.abs(box.h - height) > .1)) continue;
      const fragment = pageBoxes.find(box => box.cellIdx === owner.index && box.pageIndex === head.pageIndex);
      // The authored height of an intact ordinary row is independent of
      // the short stored height on the earlier spanning cell.
      if (fragment && fragment.y < head.y && Math.abs(fragment.y + fragment.h - head.y - height) <= .1)
        rows[row] = height;
    }
  }
  const columnCellBox = dims.cellCount === 1 && dims.rowCount === 1 && dims.colCount === 1 && pageBoxes.length === 1 &&
    tableProperties.restrictInPage && !tableProperties.allowOverlap && !tableProperties.hasCaption &&
    !tableProperties.cellSpacing ? pageBoxes[0] : undefined;
  const columnCellBody = columnCellBox ? sourceBody(columnCellBox.pageIndex) : undefined;
  const intactColumnCell = columnCellBox && columnCellBody?.columns === 2 && columnCellBox.y >= columnCellBody.top - .1 &&
    columnCellBox.y + columnCellBox.h <= columnCellBody.bottom + .1 ? columnCellBox : undefined;
  const expandableCells = new Map<number, typeof pageBoxes[number]>();
  const tablePage = pageBoxes[0]?.pageIndex;
  const cellRasterFills = new Map<number, string>();
  const intactInlineGrid = () => {
    if (dims.rowCount === 1) return dims.colCount === dims.cellCount;
    // An inline form can paint independently only when every row has the
    // same measured outside edges and no cells run through row boundaries.
    if (!tableProperties.treatAsChar || cells.some(cell => cell.rowSpan !== 1) ||
        !pageBoxes.every(box => box.pageIndex === tablePage) || cellPages.size !== cells.length) return false;
    const close = (a: number, b: number) => Math.abs(a - b) <= sourceCellBoundsTolerance;
    let left = 0, right = 0, bottom = 0;
    for (let row = 0; row < dims.rowCount; row++) {
      const band = [...(boxesByRow.get(row) ?? [])].sort((a, b) => a.x - b.x);
      const first = band[0], last = band.at(-1);
      if (!first || !last || band.some((box, i) =>
        box.w <= 0 || box.h <= 0 || !close(first.y, box.y) || !close(first.h, box.h) ||
        i > 0 && !close(box.x, band[i - 1].x + band[i - 1].w))) return false;
      if (row === 0) {
        left = first.x;
        right = last.x + last.w;
      } else if (!close(first.x, left) || !close(last.x + last.w, right) || !close(first.y, bottom)) return false;
      bottom = first.y + first.h;
    }
    return true;
  };
  if (rasterFills && tablePage !== undefined && pageBoxes.length === cells.length &&
      !tableProperties.hasCaption && !tableProperties.allowOverlap && !tableProperties.cellSpacing && intactInlineGrid()) {
    const body = sourceBody(tablePage);
    for (const cell of cells) {
      const picture = rasterFills[cell.borderFillId], box = pageBoxes.find(box => box.cellIdx === cell.index);
      if (!picture || !box || box.pageIndex !== tablePage || box.y < body.top - sourceCellBoundsTolerance ||
          box.y + box.h > body.bottom + sourceCellBoundsTolerance || box.w < 1 || box.h < 1 || box.w >= 10000 || box.h >= 10000 ||
          cell.fillType !== 'none' || cell.isHeader || cell.rowSpan !== 1 || cell.textDirection ||
          cell.diagonalSlash || cell.diagonalBackSlash || Math.abs(box.w - cell.width / 75) > sourceCellBoundsTolerance) continue;
      const paragraphCount = doc.getCellParagraphCount(section, para, control, cell.index);
      if (paragraphCount !== 1) {
        // A horizontal merge can carry text over an intact picture fill.
        // Require each original text paragraph to paint inside this one
        // physical cell. Empty stored paragraphs keep their ordinary flow.
        if (paragraphCount < 2 || dims.rowCount < 2 || cell.colSpan < 2 ||
            box.h + sourceCellBoundsTolerance < cell.height / 75) continue;
        let hasText = false;
        const intactText = Array.from({ length: paragraphCount }, (_, index) => index).every(index => {
          const address = JSON.stringify([{ controlIndex: control, cellIndex: cell.index, cellParaIndex: index }]);
          const metrics = JSON.parse(doc.getParagraphLineMetrics(section, para, address));
          if (!metrics.stored || metrics.controlCount || !metrics.lines?.length) return false;
          const text = doc.getTextInCellByPath(section, para, address, 0, 0xffffffff);
          const ink = splitCellLines.get(`${section}:${para}:${control}:${cell.index}:${index}`);
          if (!text.trim()) return metrics.lines.length === 1 && !ink?.length;
          hasText = true;
          return !!ink && ink.length === metrics.lines.length && ink.every(line => line.page === tablePage &&
            line.y >= box.y - sourceCellBoundsTolerance && line.y + line.h <= box.y + box.h + sourceCellBoundsTolerance);
        });
        if (intactText && hasText)
          cellRasterFills.set(cell.index, encodeHwpCellRasterFill(box.w, box.h, picture.source, picture.brightness));
        continue;
      }
      const address = JSON.stringify([{ controlIndex: control, cellIndex: cell.index, cellParaIndex: 0 }]);
      const metrics = JSON.parse(doc.getParagraphLineMetrics(section, para, address));
      if (cell.colSpan !== 1 || Math.abs(box.h - cell.height / 75) > sourceCellBoundsTolerance) {
        // Empty horizontal frames may stretch to a neighbouring cell's
        // proven row height. The cell itself still contains no drawable text.
        if (dims.rowCount < 2 || !metrics.stored || box.h + sourceCellBoundsTolerance < cell.height / 75 ||
            doc.getTextInCellByPath(section, para, address, 0, 0xffffffff).trim()) continue;
      }
      if (!metrics.controlCount && metrics.lines?.length === 1)
        cellRasterFills.set(cell.index, encodeHwpCellRasterFill(box.w, box.h, picture.source, picture.brightness));
    }
  }
  if ((hwpxFontSpace || cells.some(c => c.colSpan > 1)) && tablePage !== undefined &&
      tableProperties.treatAsChar && !tableProperties.allowOverlap &&
      !tableProperties.hasCaption && !tableProperties.cellSpacing && dims.colCount >= 2 && (dims.colCount <= 6 || cells.some(c => c.colSpan > 1)) &&
      pageBoxes.length === cells.length && pageBoxes.every(box => box.pageIndex === tablePage) &&
      sourceBody(tablePage).columns === 1) {
    const body = sourceBody(tablePage);
    const mergedGrid = cells.some(c => c.colSpan > 1) && intactInlineGrid();
    for (const [row, rowCells] of cellsByRow) {
      const merged = mergedGrid && rowCells.some(c => c.colSpan > 1) &&
        rowCells.reduce((columns, cell) => columns + cell.colSpan, 0) === dims.colCount;
      const boxes = boxesByRow.get(row), first = boxes?.[0];
      if (!first || boxes.length !== rowCells.length || !merged && (rowCells.length !== dims.colCount || dims.colCount > 6) ||
          mergesByRow.has(row) || first.y < body.top - sourceCellBoundsTolerance ||
          first.y + first.h > body.bottom + sourceCellBoundsTolerance ||
          first.h <= Math.max(...rowCells.map(cell => cell.height / 75)) + sourceCellBoundsTolerance ||
          rowCells.some(cell => cell.rowSpan !== 1 || !merged && cell.colSpan !== 1 || cell.isHeader || cell.textDirection ||
            cell.diagonalSlash || cell.diagonalBackSlash ||
            !boxes.some(box => box.cellIdx === cell.index && Math.abs(box.y - first.y) <= .1 && Math.abs(box.h - first.h) <= .1))) continue;
      for (const box of boxes) {
        const cell = rowCells.find(cell => cell.index === box.cellIdx);
        if (cell?.verticalAlign === 1 && (merged ? cell.colSpan > 1 : !!hwpxFontSpace)) expandableCells.set(box.cellIdx, box);
      }
    }
  }
  const completeExpandedCells = new Map<number, typeof pageBoxes[number]>();
  if (declaredCellBreak && tableProperties.repeatHeader && !tableProperties.hasCaption &&
      tableProperties.restrictInPage && !tableProperties.allowOverlap && !tableProperties.cellSpacing &&
      dims.colCount >= 2 && dims.colCount <= 6) {
    for (const [row, rowCells] of cellsByRow) {
      const boxes = boxesByRow.get(row), first = boxes?.[0];
      // A horizontal merge in a peer still covers the same source row.
      const ordered = [...rowCells].sort((a, b) => a.col - b.col);
      if (!first || boxes.length !== rowCells.length || mergesByRow.has(row) ||
          ordered.some((cell, i) => cell.col !== (i ? ordered[i - 1].col + ordered[i - 1].colSpan : 0) || cell.colSpan < 1) ||
          ordered.at(-1)!.col + ordered.at(-1)!.colSpan !== dims.colCount ||
          rowCells.some(cell => cell.rowSpan !== 1 || cell.isHeader || cell.textDirection ||
            cell.diagonalSlash || cell.diagonalBackSlash || !boxes.some(box => box.cellIdx === cell.index))) continue;
      const body = sourceBody(first.pageIndex);
      if (body.columns !== 1 || first.y < body.top - sourceCellBoundsTolerance ||
          first.y + first.h > body.bottom + sourceCellBoundsTolerance ||
          first.h <= Math.max(...rowCells.map(cell => cell.height / 75)) + sourceCellBoundsTolerance ||
          boxes.some(box => box.pageIndex !== first.pageIndex || Math.abs(box.y - first.y) > .1 ||
            Math.abs(box.h - first.h) > .1 || cellPages.get(box.cellIdx)?.size !== 1)) continue;
      for (const box of boxes)
        if (rowCells.find(cell => cell.index === box.cellIdx)?.verticalAlign === 1) completeExpandedCells.set(box.cellIdx, box);
    }
  }
  const automaticRows = new Set<number>();
  if (tableProperties.treatAsChar && !tableProperties.hasCaption && dims.colCount === 1 && dims.cellCount === dims.rowCount) {
    for (const cell of cells) {
      const boxes = boxesByRow.get(cell.row);
      if (cell.height !== 0 || cell.isHeader || cell.rowSpan !== 1 || cell.colSpan !== 1 ||
          cell.textDirection || cell.diagonalSlash || cell.diagonalBackSlash || boxes?.length !== 1) continue;
      const [box] = boxes, paper = sourceBody(box.pageIndex);
      if (box.cellIdx !== cell.index || paper.columns !== 1 || !(box.y >= paper.top - sourceCellBoundsTolerance &&
          box.y + box.h <= paper.bottom + sourceCellBoundsTolerance && rows[cell.row] - box.h > sourceCellBoundsTolerance)) continue;
      const width = box.w - (cell.paddingLeft + cell.paddingRight) / 75;
      const height = box.h - (cell.paddingTop + cell.paddingBottom) / 75;
      if (sourceBlankAutoCellFits(doc, [section, para, control, cell.index], width, height)) automaticRows.add(cell.row);
    }
  }
  // The source can finish a vertically merged pair at the page edge with a
  // smaller terminal minimum than the unpaginated grid. Require the complete
  // painted pair, its ordinary neighbour and the repeated header on the
  // following page before carrying this native minimum into the editable row.
  if (declaredCellBreak && tableProperties.repeatHeader && !tableProperties.hasCaption &&
      tableProperties.cellSpacing === 0 && tableProperties.textWrap === 'TopAndBottom' &&
      tableProperties.vertRelTo === 'Para' && tableProperties.vertAlign === 'Top' && !tableProperties.vertOffset &&
      // A Word margin anchor maps to the one native column. HWPX
      // drops the binary restrictInPage bit. Require the same painted
      // owner, aligned next header and complete ink for either origin.
      (tableProperties.horzRelTo === 'Para' && tableProperties.restrictInPage ||
        tableProperties.horzRelTo === 'Column' && tableProperties.horzAlign === 'Left' &&
        (tableProperties.restrictInPage || doc.getSourceFormat?.() === 'hwpx')) && !tableProperties.allowOverlap &&
      dims.colCount === 2 && cellsByRow.get(0)?.length === 2 && cellsByRow.get(0)?.every(cell => cell.isHeader)) {
    const close = (a: number, b: number, tolerance = sourceCellBoundsTolerance) => Math.abs(a - b) <= tolerance;
    for (const leaf of cells) {
      const row = leaf.row, top = cellsByRow.get(row - 1), next = cellsByRow.get(row + 1);
      if (row < 2 || leaf.rowSpan !== 1 || leaf.colSpan !== 1 || cellsByRow.get(row)?.length !== 1 ||
        top?.length !== 2 || next?.length !== 2 || next.some(cell => cell.rowSpan !== 1 || cell.colSpan !== 1)) continue;
      const owner = top.find(cell => cell.rowSpan === 2 && cell.col !== leaf.col);
      const pair = top.find(cell => cell.rowSpan === 1 && cell.col === leaf.col);
      if (!owner || !pair || [owner, pair, leaf].some(cell => cell.isHeader || cell.colSpan !== 1 ||
        cell.verticalAlign !== 1 || cell.textDirection || cell.diagonalSlash || cell.diagonalBackSlash ||
        cellPages.get(cell.index)?.size !== 1)) continue;
      const fragments = [owner, pair, leaf].map(cell => boxesByRow.get(cell.row)?.filter(box => box.cellIdx === cell.index));
      if (fragments.some(boxes => boxes?.length !== 1)) continue;
      const [span, head, tail] = fragments.map(boxes => boxes![0]);
      if (head.pageIndex !== tail.pageIndex || span.pageIndex !== tail.pageIndex ||
        !close(span.y, head.y) || !close(head.y + head.h, tail.y) || !close(span.y + span.h, tail.y + tail.h) ||
        !close(px(pair.height), head.h, .2) || !(tail.h > 0 && px(leaf.height) - tail.h > .5 &&
          px(leaf.height) - tail.h < tail.h * .2 && px(owner.height) - span.h > .5 && rows[row] > tail.h + .5)) continue;
      const repeat = boxesByRow.get(0)?.filter(box => box.pageIndex === tail.pageIndex + 1);
      const nextBoxes = boxesByRow.get(row + 1)?.filter(box => box.pageIndex === tail.pageIndex + 1);
      if (repeat?.length !== 2 || nextBoxes?.length !== 2 || !repeat.every(box =>
        nextBoxes.every(nextBox => close(box.y + box.h, nextBox.y)))) continue;
      const body = sourceBody(tail.pageIndex), following = sourceBody(tail.pageIndex + 1);
      const exit = body.bottom - tail.y - tail.h;
      if (body.columns !== 1 || following.columns !== 1 || span.y < body.top - sourceCellBoundsTolerance ||
        !(exit >= -sourceCellBoundsTolerance && exit <= 5)) continue;
      const complete = [owner, pair, leaf].every((cell, index) => {
        const { pageIndex, y, h } = [span, head, tail][index];
        const count = doc.getCellParagraphCount(section, para, control, cell.index);
        if (!count) return false;
        return Array.from({ length: count }, (_, p) => p).every(p => {
          const address = JSON.stringify([{ controlIndex: control, cellIndex: cell.index, cellParaIndex: p }]);
          const metrics = JSON.parse(doc.getParagraphLineMetrics(section, para, address));
          const ink = splitCellLines.get(`${section}:${para}:${control}:${cell.index}:${p}`);
          return metrics.stored && !metrics.tables?.length && ink?.length === metrics.lines?.length &&
            !!ink?.length && ink.every(line => line.page === pageIndex && line.y >= y - sourceCellBoundsTolerance &&
              line.y + line.h <= y + h + sourceCellBoundsTolerance);
        });
      });
      if (complete) rows[row] = Math.round(tail.h * 100) / 100;
    }
  }
  // A control can have a total authored cell height longer than the two
  // fragments the source actually painted before the following explicit break.
  let observedContainerHeight: number | undefined;
  const owner = cells[0];
  if (nextPageBreak && declaredCellBreak && !tableProperties.hasCaption && dims.rowCount === 1 && dims.colCount === 1 &&
      cells.length === 1 && owner.rowSpan === 1 && owner.colSpan === 1 && !owner.isHeader && owner.verticalAlign === 0 &&
      !owner.textDirection && !owner.diagonalSlash && !owner.diagonalBackSlash &&
      tableProperties.vertRelTo === 'Para' && tableProperties.vertAlign === 'Top' && !tableProperties.vertOffset &&
      tableProperties.horzRelTo === 'Column' && tableProperties.textWrap === 'TopAndBottom' &&
      pageBoxes.length > 1 && rows[0] <= 2000 && /<table\b[^>]*>[\s\S]*<table\b/i.test(html)) {
    const fragments = [...pageBoxes].sort((a, b) => a.pageIndex - b.pageIndex);
    const first = fragments[0], last = fragments.at(-1)!;
    const tolerance = sourceCellBoundsTolerance;
    if (pitches.get(`page:${section}:${para + 1}`) === last.pageIndex + 1 &&
        fragments.every((box, index) => {
          const body = sourceBody(box.pageIndex);
          return box.cellIdx === owner.index && box.pageIndex === first.pageIndex + index &&
            box.h > 0 && Math.abs(box.w - first.w) <= tolerance && body.columns === 1 &&
            box.y >= body.top - tolerance && box.y + box.h <= body.bottom + tolerance;
        }) && last.y + last.h < sourceBody(last.pageIndex).bottom - tolerance) {
      const used = Math.round(fragments.reduce((sum, box) => sum + box.h, 0) * 100) / 100;
      if (used > 0 && rows[0] - used > tolerance) observedContainerHeight = used;
    }
  }
  const inlineStrokeHeight = dims.rowCount === 1 && dims.colCount === 1 && cells.length === 1 &&
    owner.rowSpan === 1 && owner.colSpan === 1 && !owner.isHeader && !owner.textDirection &&
    !owner.diagonalSlash && !owner.diagonalBackSlash && owner.borderTop?.type === 1 && owner.borderBottom?.type === 1 &&
    rows[0] > 0 && rows[0] <= 2000 && /<table\b[^>]*>[\s\S]*<table\b/i.test(html)
    ? sourceInlineStrokeHeight(doc, section, para, control) : undefined;
  let centerBorders: HwpCenteredBorderMode = sourceCentersTableBorders(doc, section, para, control, tableProperties, cells, pageBoxes,
    page => sourceBody(page).columns === 1, splitCellLines);
  const intactContinuationGrid = !centerBorders && sourceCentersMultilineRowBorders(doc, section, para, control,
    tableProperties, cells, pageBoxes, page => sourceBody(page).columns === 1, splitCellLines);
  if (intactContinuationGrid) centerBorders = 'continuation';
  const firstTableFragment = declaredCellBreak && tableProperties.repeatHeader && !tableProperties.hasCaption &&
    tableProperties.horzRelTo === 'Column' && tableProperties.vertRelTo === 'Para' &&
    tableProperties.vertAlign === 'Top' && tableProperties.textWrap === 'TopAndBottom' &&
    dims.colCount >= 2 && dims.colCount <= 6
    ? sourceTableContinuation(doc, section, para, control, dims.rowCount, cells, pageBoxes) : undefined;
  // HWPX may not return the binary restrictInPage bit. Still require
  // the painted first cut, both partial cell heads and a single owner.
  const firstTableOverhang = !firstTableFragment && declaredCellBreak && tableProperties.repeatHeader &&
    (tableProperties.restrictInPage || doc.getSourceFormat?.() === 'hwpx') && !tableProperties.allowOverlap && !tableProperties.hasCaption &&
    tableProperties.textWrap === 'TopAndBottom' && tableProperties.vertRelTo === 'Para' &&
    tableProperties.vertAlign === 'Top' && tableProperties.horzRelTo === 'Column' && tableProperties.horzAlign === 'Left' &&
    dims.colCount >= 2 && dims.colCount <= 6
    ? sourceFirstTableOverhang(doc, section, para, control, dims.rowCount, cells, pageBoxes) : undefined;
  const interiorOverhang = !firstTableFragment && !firstTableOverhang && declaredCellBreak && tableProperties.repeatHeader &&
    (!tableProperties.restrictInPage || tableProperties.horzRelTo === 'Column') && !tableProperties.allowOverlap && !tableProperties.cellSpacing && !tableProperties.hasCaption &&
    tableProperties.textWrap === 'TopAndBottom' && tableProperties.vertRelTo === 'Para' && tableProperties.vertAlign === 'Top' &&
    // Word's margin-relative table returns as column-relative. The
    // interior split proof checks one column and both physical fragments.
    (tableProperties.horzRelTo === 'Para' || tableProperties.horzRelTo === 'Column') &&
    tableProperties.horzAlign === 'Left' && dims.colCount >= 3 && dims.colCount <= 6
    ? sourceMergedOverhang(doc, section, para, control, dims.rowCount, dims.colCount, cells, pageBoxes, sourceBody) : undefined;
  // A measured continuation already accounts for the physical row
  // edges. Subtracting the fallback inset again also invalidates the
  // saved split-row minimum when the DOCX is opened.
  const compactContinuation = continuedGrid && !firstTableFragment && !firstTableOverhang;
  const compactInset = compactForm || compactContinuation || narrowGrid || windowsMetrics && singlePageGrid;
  // When text wraps around the grid, a complete heading may be
  // painted again on several sheets above a split cell. The native
  // boxes include the shared strokes. Retain their centre lines by
  // charging half of each thin collapsed border to each neighbour.
  const squareGrid = declaredCellBreak && tableProperties.textWrap === 'Square' &&
    tableProperties.repeatHeader && !tableProperties.allowOverlap && !tableProperties.cellSpacing &&
    !tableProperties.hasCaption && !mergesByRow.size && cells.some(c => !c.isHeader && (cellPages.get(c.index)?.size ?? 0) > 1) &&
    sourceAlignedHeaderEnds(cells, boxesByRow.get(0) ?? [], sourceBody).size >= 2;
  const verticalInset = (value: number, edge: { type: number; width: number } | undefined) => {
    // Repeated grids whose rows break only between cells already
    // subtract the shared border in the centred-border layout.
    if (centeredColumns) return px(value);
    const stroke = squareGrid && edge?.type === 1 && edge.width === 1 ? .5 : 0;
    return Math.max(0, px(value) -
      (paddedGrid ? Math.min(4, px(value) / 3) : columnLabel ? 2 : compactInset ? 1 : stroke));
  };
  let repeatTop: number | undefined;
  if (declaredCellBreak && tableProperties.repeatHeader && !tableProperties.hasCaption &&
    tableProperties.textWrap === 'TopAndBottom' && tableProperties.vertRelTo === 'Para' &&
    tableProperties.vertAlign === 'Top' && Number(tableProperties.vertOffset) < 0) {
    const firstCell = cells.find(cell => cell.row === 0 && cell.col === 0 && cell.isHeader);
    const headerBoxes = pageBoxes.filter(box => box.cellIdx === firstCell?.index);
    const pages = new Set(pageBoxes.map(box => box.pageIndex));
    if (pages.size > 1 && headerBoxes.length === pages.size && new Set(headerBoxes.map(box => box.pageIndex)).size === pages.size) {
      const sourcePages = new Map(headerBoxes.map(box => [box.pageIndex, sourceBody(box.pageIndex)]));
      if ([...sourcePages.values()].every(page => page.columns === 1)) {
        // Repeat the outer clearance if it is present above every native header.
        const outerTop = hwpTableTopGap(px(Number(tableProperties.outerTop)));
        if (outerTop && headerBoxes.every(box => Math.abs(box.y - sourcePages.get(box.pageIndex)!.top - outerTop) <= .1))
          repeatTop = outerTop;
        // A shorter first cell can pin the shared edge in the grid solver.
        // Keep the larger authored minimum where every ordinary cell occupies
        // that same intact native row within the body. Split and merged rows
        // keep the grid calculation.
        for (const [row, own] of cellsByRow) {
          if (own.length < 2 || mergesByRow.has(row) || own.some(cell => !(cell.height > 0) || cell.isHeader)) continue;
          const height = Math.max(...own.map(cell => px(cell.height)));
          if (height <= rows[row] + .1) continue;
          const boxes = boxesByRow.get(row);
          if (!boxes || boxes.length !== own.length) continue;
          const first = boxes[0], paper = sourcePages.get(first.pageIndex);
          if (!paper || !(first.y >= paper.top - .1 && first.y + first.h <= paper.bottom + .1)) continue;
          const byCell = new Map(boxes.map(box => [box.cellIdx, box]));
          if (own.every(cell => {
            const box = byCell.get(cell.index);
            return box && box.pageIndex === first.pageIndex &&
              Math.abs(box.y - first.y) <= .1 && Math.abs(box.h - height) <= .1;
          })) rows[row] = height;
        }
      }
    }
  }
  // Remember an intact centered row placed immediately after a native page
  // break inside this table. CELL still permits splitting after an edit.
  const anchoredOuterTop = hwpTableTopGap(px(Number(tableProperties.outerTop)));
  const wholeRowStarts = anchoredOuterTop && declaredCellBreak && tableProperties.repeatHeader && !tableProperties.hasCaption &&
    tableProperties.textWrap === 'TopAndBottom' && tableProperties.horzRelTo === 'Para' && tableProperties.horzAlign === 'Left' &&
    tableProperties.vertRelTo === 'Para' && tableProperties.vertAlign === 'Top' && tableProperties.vertOffset === 0 &&
    tableProperties.restrictInPage && !tableProperties.allowOverlap && tableProperties.cellSpacing === 0
    ? sourceUnsplitHeaderStarts(cells, boxesByRow, dims.colCount, anchoredOuterTop, sourceBody) : undefined;
  if (wholeRowStarts) repeatTop = anchoredOuterTop;
  const intactCenteredRows = new Set<number>(wholeRowStarts);
  const headerBoxes = boxesByRow.get(0);
  if (declaredCellBreak && tableProperties.repeatHeader && !tableProperties.hasCaption &&
    cellsByRow.get(0)?.some(cell => cell.isHeader) && headerBoxes) {
    for (const [row, own] of cellsByRow) {
      if (row < 2 || mergesByRow.has(row) || own.length < 2 || own.some(cell =>
        cell.isHeader || cell.colSpan !== 1 || cell.verticalAlign !== 1 || cell.textDirection ||
        cell.diagonalSlash || cell.diagonalBackSlash)) continue;
      const boxes = boxesByRow.get(row), preceding = boxesByRow.get(row - 1);
      if (boxes?.length !== own.length || !preceding?.length) continue;
      const first = boxes[0], page = sourceBody(first.pageIndex);
      const previousPage = Math.max(...preceding.map(box => box.pageIndex));
      if (first.pageIndex !== previousPage + 1 || !preceding.some(box => box.pageIndex < previousPage) ||
        page.columns !== 1 || first.y + first.h > page.bottom + .1 ||
        Math.abs(first.h - Math.max(...own.map(cell => px(cell.height)))) > .1) continue;
      const header = headerBoxes.find(box => box.pageIndex === first.pageIndex);
      if (!header || header.y < page.top - .1 || Math.abs(first.y - header.y - header.h) > .15) continue;
      const ids = new Set(boxes.map(box => box.cellIdx));
      if (own.every(cell => ids.has(cell.index)) && boxes.every(box =>
        box.pageIndex === first.pageIndex && Math.abs(box.y - first.y) <= .1 && Math.abs(box.h - first.h) <= .1))
        intactCenteredRows.add(row);
    }
  }
  // A short vertical merge may start directly below a repeated header
  // even when a font substitution now leaves room for some of its rows.
  // Keep the group together on overflow, without forcing a page break.
  if (firstTableFragment && headerBoxes && !tableProperties.cellSpacing && !tableProperties.allowOverlap) {
    const row = firstTableFragment.row + 1, owner = cellsByRow.get(row)?.[0];
    const prior = boxesByRow.get(row - 1);
    if (owner?.rowSpan && owner.rowSpan > 1 && owner.verticalAlign === 1 && prior?.length &&
        prior.every(b => b.pageIndex === prior[0].pageIndex)) {
      const page = prior[0].pageIndex + 1;
      const start = sourceAlignedHeaderEnds(cells, headerBoxes, sourceBody).get(page);
      const span = sourceMergeAfterHeader(cellsByRow, boxesByRow, row, page, sourceBody(page), start);
      if (span) for (let i = row; i < row + span; i++) intactCenteredRows.add(i);
    }
  }
  const intactTopRows = new Map<number, HwpIntactRow>();
  // Some anchored grids name no header cells. Respect an actual fresh
  // page start only when both adjacent rows are present in full. A text
  // edit, a resize or a real cell continuation invalidates the proof.
  if (declaredCellBreak && !tableProperties.hasCaption && !tableProperties.cellSpacing &&
      tableProperties.restrictInPage && !tableProperties.allowOverlap &&
      tableProperties.textWrap === 'TopAndBottom' && tableProperties.vertRelTo === 'Para' &&
      tableProperties.vertAlign === 'Top' && dims.colCount >= 2 && dims.colCount <= 6 &&
      !cells.some(cell => cell.isHeader) && !repeatEntireRow) {
    for (const [row, own] of cellsByRow) {
      const boxes = boxesByRow.get(row), prior = boxesByRow.get(row - 1), first = boxes?.[0];
      if (row < 1 || !boxes || !first || !prior || first.pageIndex < 1 ||
          own.length !== dims.colCount || prior.length !== dims.colCount ||
          mergesByRow.has(row) || mergesByRow.has(row - 1) || observedSplitRows.has(row) ||
          prior.some(box => box.pageIndex !== first.pageIndex - 1 ||
            Math.abs(box.y - prior[0].y) > .1 || Math.abs(box.h - prior[0].h) > .1)) continue;
      const page = sourceBody(first.pageIndex), previous = sourceBody(first.pageIndex - 1);
      const room = previous.bottom - prior[0].y - prior[0].h;
      if (previous.columns !== 1 || Math.abs(first.y - page.top) > sourceCellBoundsTolerance ||
          room < -sourceCellBoundsTolerance || room >= first.h - sourceCellBoundsTolerance) continue;
      const proof = sourceIntactTopRow(doc, section, para, control, own, boxes, rows[row], splitCellLines, page, true);
      if (proof) {
        intactTopRows.set(row, { ...proof, paintedBoundary: true });
        paintedRows.set(row, proof.height);
      }
    }
  }
  const measuredRepeat = !firstTableFragment && declaredCellBreak && tableProperties.repeatHeader &&
    !tableProperties.hasCaption && tableProperties.textWrap === 'TopAndBottom' &&
    tableProperties.horzRelTo === 'Column' && tableProperties.vertRelTo === 'Para' && tableProperties.vertAlign === 'Top' &&
    dims.colCount >= 2 && dims.colCount <= 6 && cellsByRow.get(0)?.length === dims.colCount &&
    cellsByRow.get(0)?.every(cell => cell.isHeader && cell.rowSpan === 1 && cell.colSpan === 1);
  // A stored minimum may omit paragraph spacing. Over many splits
  // the short last row can migrate to the preceding sheet.
  const lastRow = rows.length - 1;
  const standaloneTail = measuredRepeat && dims.colCount === 2 && tableProperties.restrictInPage &&
    !tableProperties.allowOverlap && !tableProperties.cellSpacing && !mergesByRow.has(lastRow)
    ? sourceStandaloneTail(cells, pageBoxes, lastRow, rows[lastRow], sourceBody) : undefined;
  if (standaloneTail) paintedRows.set(lastRow, standaloneTail);
  const repeatedBand = firstTableFragment && dims.colCount === 2 && tableProperties.restrictInPage &&
    !tableProperties.allowOverlap && !tableProperties.cellSpacing
    ? sourceRepeatedBandEnds(cells, pageBoxes, sourceBody) : undefined;
  // An HWPX writer can omit restrictInPage. In this case only trust an
  // intact continuation that directly touches a repeated native header,
  // with the complete ordinary row on the preceding sheet.
  const headerEnds = firstTableFragment && !tableProperties.restrictInPage && !mergesByRow.size &&
    tableProperties.vertOffset === 0 && !tableProperties.outerTop && !tableProperties.outerBottom
    ? sourceAlignedHeaderEnds(cells, boxesByRow.get(0) ?? [], sourceBody) : undefined;
  if ((firstTableFragment || measuredRepeat) && (tableProperties.restrictInPage || headerEnds?.size) &&
      !tableProperties.allowOverlap && tableProperties.cellSpacing === 0) {
    const firstPage = pageBoxes[0]?.pageIndex;
    const leading = new Map<number, number>();
    let headerRows = 0;
    if (measuredRepeat) {
      // A repeated header can include a second, deliberately empty row.
      for (; headerRows < dims.rowCount; headerRows++) {
        const cells = cellsByRow.get(headerRows) ?? [];
        if (cells.length !== dims.colCount ||
            !cells.every(cell => cell.isHeader && cell.rowSpan === 1 && cell.colSpan === 1)) break;
      }
      for (const box of pageBoxes) if (box.row >= headerRows)
        leading.set(box.pageIndex, Math.min(box.y, leading.get(box.pageIndex) ?? Infinity));
    }
    const repeatedBoxes = measuredRepeat ? pageBoxes.filter(box => box.row < headerRows) : [];

    for (const [row, own] of cellsByRow) {
      const boxes = boxesByRow.get(row);
      if (row <= (firstTableFragment?.row ?? 2) || own.length !== dims.colCount || mergesByRow.has(row) ||
          !boxes?.length || boxes[0].pageIndex === firstPage) continue;
      const first = boxes[0], page = sourceBody(first.pageIndex);
      if (headerEnds) {
        const y = headerEnds.get(first.pageIndex), preceding = boxesByRow.get(row - 1);
        if (y === undefined || Math.abs(y - first.y) > sourceCellBoundsTolerance ||
            !preceding?.length || preceding.length !== dims.colCount || preceding.some(b => b.pageIndex !== first.pageIndex - 1 ||
              Math.abs(b.y - preceding[0].y) > .1 || Math.abs(b.h - preceding[0].h) > .1 ||
              b.y + b.h + first.h <= sourceBody(b.pageIndex).bottom + sourceCellBoundsTolerance)) continue;
      }
      if (measuredRepeat) {
        const previousPage = first.pageIndex - 1;
        const prior = boxesByRow.get(row - 1), earlier = boxesByRow.get(row - 2);
        if (first.y !== leading.get(first.pageIndex) || !prior || prior.length !== dims.colCount ||
            mergesByRow.has(row - 1) || !earlier?.some(box => box.pageIndex < previousPage) ||
            !earlier.some(box => box.pageIndex === previousPage) ||
            prior.some(box => box.pageIndex !== previousPage || Math.abs(box.y - prior[0].y) > .1 ||
              Math.abs(box.h - prior[0].h) > .1)) continue;
        const preceding = sourceBody(previousPage), precedingStart = leading.get(previousPage);
        if (preceding.columns !== 1 || precedingStart === undefined ||
            Math.abs(first.y - page.top - (precedingStart - preceding.top)) > sourceCellBoundsTolerance) continue;

        // The prior page carried the tail of another row and stopped after
        // an intact row. The same repeated header immediately leads the
        // candidate, and the earlier sheet cannot house its first ink line.
        const headers = repeatedBoxes.filter(box => box.pageIndex === first.pageIndex);
        const oldHeaders = repeatedBoxes.filter(box => box.pageIndex === previousPage);
        const headerCells = headerRows * dims.colCount;
        if (headers.length !== headerCells || oldHeaders.length !== headerCells ||
            !headers.every(box => oldHeaders.some(old => old.cellIdx === box.cellIdx &&
              Math.abs(box.y - page.top - (old.y - preceding.top)) <= sourceCellBoundsTolerance &&
              Math.abs(box.h - old.h) <= .1 && Math.abs(box.w - old.w) <= .1 && box.y + box.h <= first.y + .1))) continue;
        let firstInkEnd = Infinity;
        for (const cell of own) {
          const count = doc.getCellParagraphCount(section, para, control, cell.index);
          for (let p = 0; p < Math.min(16, count); p++) {
            const bands = splitCellLines.get(`${section}:${para}:${control}:${cell.index}:${p}`);
            for (const band of bands ?? []) if (band.page === first.pageIndex)
              firstInkEnd = Math.min(firstInkEnd, band.y + band.h - first.y);
          }
        }
        const available = preceding.bottom - prior[0].y - prior[0].h;
        if (!Number.isFinite(firstInkEnd) || available < -sourceCellBoundsTolerance ||
            available >= firstInkEnd - sourceCellBoundsTolerance) continue;
      }
      const proof = sourceIntactTopRow(doc, section, para, control, own, boxes, rows[row], splitCellLines, page);
      if (proof) intactTopRows.set(row, proof);
    }
  }
  // Some writers leave out stored line segments and restrictInPage. A
  // complete row starting just below a repeated header is still observable.
  // Preserve that cut only when the previous full row leaves less room than
  // this minimum, never for a row spanning two sheets or after a text edit.
  if (measuredRepeat && !tableProperties.allowOverlap && !tableProperties.cellSpacing &&
      !mergesByRow.size && !tableProperties.outerTop && !tableProperties.vertOffset) {
    const ends=sourceAlignedHeaderEnds(cells,boxesByRow.get(0)??[],sourceBody);
    for(const [row,own] of cellsByRow){
      const boxes=boxesByRow.get(row),first=boxes?.[0];
      if(!first || !boxes || row<2 || intactTopRows.has(row) || first.pageIndex<1 ||
        own.length!==dims.colCount || Math.abs(first.y-(ends.get(first.pageIndex)??Infinity))>sourceCellBoundsTolerance)continue;
      const prior=boxesByRow.get(row-1),previous=sourceBody(first.pageIndex-1);
      if(previous.columns!==1 || prior?.length!==own.length || prior.some(box=>box.pageIndex!==first.pageIndex-1 ||
        Math.abs(box.y-prior[0].y)>.1 || Math.abs(box.h-prior[0].h)>.1))continue;
      const room=previous.bottom-prior[0].y-prior[0].h;
      if(room< -sourceCellBoundsTolerance || room>=first.h-sourceCellBoundsTolerance)continue;
      const proof=sourceIntactTopRow(doc,section,para,control,own,boxes,rows[row],splitCellLines,
        sourceBody(first.pageIndex),own.every(cell => cell.verticalAlign === 1),false,true);
      if(proof)intactTopRows.set(row,{...proof,paintedBoundary:true});
    }
  }
  const compactFaceCells = new Map<number, { box: typeof pageBoxes[number]; position: CompactCellFacePosition }>();
  if (!tableProperties.treatAsChar && tableProperties.pageBreak === 1 && tableProperties.repeatHeader &&
      tableProperties.restrictInPage && !tableProperties.allowOverlap && !tableProperties.hasCaption &&
      !tableProperties.cellSpacing && tableProperties.textWrap === 'TopAndBottom' &&
      tableProperties.vertRelTo === 'Para' && tableProperties.vertAlign === 'Top' && !tableProperties.vertOffset &&
      dims.colCount >= 2 && dims.colCount <= 12) {
    const cellsById = new Map(cells.map(cell => [cell.index, cell]));
    const pages = new Map<number, typeof pageBoxes>();
    for (const box of pageBoxes) {
      const list = pages.get(box.pageIndex) ?? []; list.push(box); pages.set(box.pageIndex, list);
    }
    const firstPage = Math.min(...pages.keys());
    for (const [page, boxes] of pages) {
      if (page === firstPage || !boxes.some(box => box.row === 0 && cellsById.get(box.cellIdx)?.isHeader)) continue;
      const body = sourceBody(page);
      const own = boxes.filter(box => box.row > 0 && !cellsById.get(box.cellIdx)?.isHeader);
      if (!own.length || body.columns !== 1) continue;
      const header = boxes.filter(box => box.row === 0);
      if (page === firstPage + 1 && pages.size >= 3 && header.length === dims.colCount &&
          Math.abs(header[0].h - Math.max(...header.map(box => cellsById.get(box.cellIdx)!.height / 75))) <= sourceCellBoundsTolerance &&
          header.every(box => {
            const cell = cellsById.get(box.cellIdx)!;
            return cell.isHeader && cell.rowSpan === 1 && cell.colSpan === 1 &&
              cellPages.get(box.cellIdx)?.size === pages.size &&
              Math.abs(box.y - body.top) <= sourceCellBoundsTolerance &&
              Math.abs(box.h - header[0].h) <= sourceCellBoundsTolerance &&
              pageBoxes.filter(part => part.cellIdx === box.cellIdx).every(part =>
                Math.abs(part.w - box.w) <= sourceCellBoundsTolerance && Math.abs(part.h - box.h) <= sourceCellBoundsTolerance);
          })) {
        for (const box of header) {
          const cell = cellsById.get(box.cellIdx)!;
          if (cell.verticalAlign === 1 && !cell.textDirection && !cell.diagonalSlash && !cell.diagonalBackSlash)
            compactFaceCells.set(box.cellIdx, { box, position: 'header' });
        }
      }
      const ids = own.map(box => box.row);
      const firstRow = Math.min(...ids), lastRow = Math.max(...ids);
      for (const row of new Set(ids)) {
        const onPage = own.filter(box => box.row === row), first = onPage[0];
        if (onPage.length !== dims.colCount || mergesByRow.has(row) || first.y < body.top - sourceCellBoundsTolerance ||
            first.y + first.h > body.bottom + sourceCellBoundsTolerance || onPage.some(box => {
              const cell = cellsById.get(box.cellIdx);
              return !cell || cell.rowSpan !== 1 || cell.colSpan !== 1 || cellPages.get(box.cellIdx)?.size !== 1 ||
                Math.abs(box.y - first.y) > sourceCellBoundsTolerance || Math.abs(box.h - first.h) > sourceCellBoundsTolerance ||
                Math.abs(cell.height / 75 - box.h) > sourceCellBoundsTolerance;
            })) continue;
        for (const box of onPage) {
          const cell = cellsById.get(box.cellIdx)!;
          if (cell.verticalAlign === 1 && !cell.textDirection && !cell.diagonalSlash && !cell.diagonalBackSlash)
            compactFaceCells.set(box.cellIdx, { box, position: row === firstRow || row === lastRow ? 'edge' : 'interior' });
        }
      }
    }
  }
  const beforeByCell = new Map<number, number[]>();
  const splitRowSpacing = new Map<number, number[][]>();
  const measuredMergePredecessors = new Map<number, typeof pageBoxes[number]>();
  if (declaredCellBreak && tableProperties.repeatHeader && !tableProperties.hasCaption && tableProperties.restrictInPage &&
      !tableProperties.allowOverlap && !tableProperties.cellSpacing && tableProperties.textWrap === 'TopAndBottom') {
    for (const owner of cells.filter(cell => cell.rowSpan > 1 && cell.row > 0 && !cell.isHeader)) {
      const next = boxesByRow.get(owner.row)?.filter(box => box.cellIdx === owner.index);
      if (next?.length !== 1) continue;
      const group = next[0], row = owner.row - 1, band = boxesByRow.get(row), previous = cellsByRow.get(row);
      if (!band?.length || band.length !== previous?.length || mergesByRow.has(row) ||
          previous.some(cell => cell.isHeader || cell.rowSpan !== 1)) continue;
      const first = band[0], body = sourceBody(first.pageIndex);
      if (body.columns !== 1 || group.pageIndex !== first.pageIndex + 1 ||
          band.some(box => box.pageIndex !== first.pageIndex || Math.abs(box.y-first.y) > .15 || Math.abs(box.h-first.h) > .15) ||
          first.y + first.h > body.bottom + .15 || first.y + first.h + group.h <= body.bottom + .15 ||
          first.h <= Math.max(...previous.map(cell => px(cell.height))) + .15) continue;
      for (const cell of previous) {
        const box = band.find(b => b.cellIdx === cell.index);
        if (!box || cell.textDirection || cell.diagonalSlash || cell.diagonalBackSlash) continue;
        const gaps = sourceCellAfterGaps(doc, [section,para,control,cell.index], box, px(cell.paddingTop), px(cell.paddingBottom), splitCellLines);
        // The native row already includes this clearance. A font that wraps the
        // same text to an extra line must be free to exceed it without also
        // adding the source gaps on top of its larger content height.
        if (gaps) {
          rows[row] = Math.max(rows[row], first.h);
          if (cell.colSpan === 1) measuredMergePredecessors.set(cell.index, box);
          break;
        }
      }
    }
  }
  const flowOwnerCells = new Set<number>();
  const terminalFlowOwnerCells = new Set<number>();
  if (declaredCellBreak && !tableProperties.hasCaption) for (const [row, own] of cellsByRow) {
    if (own.length < 2 || mergesByRow.has(row) || own.some(cell => !(cell.height > 0) || cell.colSpan !== 1 || cell.isHeader)) continue;
    const boxes = boxesByRow.get(row);
    if (!boxes) continue;
    if (own.length === 2 && boxes.length > 2 && own.every(cell =>
      cell.verticalAlign === 0 && !cell.textDirection && !cell.diagonalSlash && !cell.diagonalBackSlash)) {
      const tolerance = sourceCellBoundsTolerance;
      const firstCell = boxes.filter(box => box.cellIdx === own[0].index).sort((a, b) => a.pageIndex - b.pageIndex);
      const otherCell = boxes.filter(box => box.cellIdx === own[1].index).sort((a, b) => a.pageIndex - b.pageIndex);
      const usedHeight = firstCell.reduce((sum, box) => sum + box.h, 0);
      const storedHeight = Math.max(...own.map(cell => px(cell.height)));
      // Some cells store continuous line positions across two source sheets.
      // Confirm both repeated headers and each painted line before using the
      // original spacing when the two native fragments are below the minimum.
      const repeatedFragments = measuredRepeat && firstCell.length <= 3 &&
        firstCell.every(fragment => headerBoxes?.filter(box => box.pageIndex === fragment.pageIndex).length === dims.colCount);
      const repeatedPair = repeatedFragments && firstCell.length === 2;
      const measuredRepeatedFragments = repeatedFragments && usedHeight < storedHeight - tolerance;
      const measuredTwoFragments = repeatedPair && usedHeight < storedHeight - tolerance;
      const measuredStablePair = repeatedPair && Math.abs(usedHeight - storedHeight) <= tolerance;
      const alignedWithin = (allowFirstOverhang: boolean) => firstCell.length >= 2 && otherCell.length === firstCell.length &&
        firstCell.every((fragment, index) => {
          const other = otherCell[index], page = sourceBody(fragment.pageIndex);
          const overhang = allowFirstOverhang && firstTableOverhang?.row === row && index === 0
            ? firstTableOverhang.overhang : undefined;
          const bottom = overhang && overhang.page === fragment.pageIndex + 1 ? page.top + overhang.end : page.bottom;
          return other.pageIndex === fragment.pageIndex && fragment.h > 0 &&
            (!index || fragment.pageIndex === firstCell[index - 1].pageIndex + 1) &&
            Math.abs(other.y - fragment.y) <= tolerance && Math.abs(other.h - fragment.h) <= tolerance &&
            page.columns === 1 && fragment.y >= page.top - tolerance && fragment.y + fragment.h <= bottom + tolerance;
        });
      const alignedFragments = alignedWithin(false);
      // A grid that already has a continuation after the first page
      // can have later cuts at whole paragraphs. Check both painted
      // stories and all repeated bands instead of extrapolating a gap
      // from one cell to the other or from the first page alone.
      if (alignedFragments && repeatedBand && own.length === dims.colCount &&
          (firstCell.length === 3 || firstCell.length === 2 && Math.abs(usedHeight - storedHeight) <= tolerance) &&
          firstCell.slice(1).every(part => Math.abs((repeatedBand.get(part.pageIndex) ?? Infinity) - part.y) <= tolerance)) {
        const profiles = own.map((cell, index) => sourcePaintedCellBefore(doc, [section, para, control, cell.index],
          splitCellLines, pitches, index ? otherCell : firstCell, px(cell.paddingTop), px(cell.paddingBottom), true));
        const gap = profiles[0]?.before[0];
        const full = profiles.find(p => p?.fillsRow && p.cuts.length === firstCell.length - 1);
        if (full && profiles.every(p => p && !p.terminalBlank &&
            p.before.every(value => value === gap) && p.cuts.every(cut => !cut.continuedLine))) {
          // A single last paragraph contributes only its painted band.
          // Retaining the unsplit minimum here would add its leading
          // again and displace the first ordinary row on the third sheet.
          if (firstCell.length === 3 && full.cuts[1].paragraph === full.before.length - 1 &&
              usedHeight < storedHeight && usedHeight >= storedHeight * .85 && usedHeight <= 2000)
            paintedRows.set(row, Math.round(usedHeight * 100) / 100);
          own.forEach((cell, index) => beforeByCell.set(cell.index, profiles[index]!.before));
          continue;
        }
      }
      const startsAtBand = firstCell.length === 2 && repeatedBand &&
        firstCell[0].y > (repeatedBand.get(firstCell[0].pageIndex) ?? Infinity) + tolerance &&
        Math.abs((repeatedBand.get(firstCell[1].pageIndex) ?? Infinity) - firstCell[1].y) <= tolerance;
      if (alignedFragments && (standaloneTail && repeatedPair || startsAtBand) &&
          [firstCell, otherCell].every(parts => Math.abs(parts[1].w - parts[0].w) <= tolerance) &&
          own[1].paddingTop === own[0].paddingTop && own[1].paddingBottom === own[0].paddingBottom) {
        // Each physical fragment has its own insets. An editable
        // unsplit minimum includes only one pair of vertical insets.
        const minimum = usedHeight - px(own[0].paddingTop + own[0].paddingBottom);
        if (minimum > storedHeight + tolerance && minimum <= 2000) paintedRows.set(row, Math.round(minimum * 100) / 100);
      }
      if (alignedFragments && repeatedFragments && own.length === dims.colCount) {
        const spacing = sourceSplitCellSpacing(doc, [section, para, control], own,
          [firstCell, otherCell], splitCellLines, pitches);
        if (spacing) splitRowSpacing.set(row, spacing);
      }
      if (tableProperties.repeatHeader && firstCell.length === 2 && own.length === dims.colCount &&
          (alignedFragments || firstTableOverhang?.row === row && alignedWithin(true))) {
        // Both stories carry their first paragraph across the break. The
        // stored line starts and the Reader's painted positions independently
        // verify each paragraph's spacing, even when consecutive gaps differ.
        const fragments = [firstCell, otherCell];
        const profiles = own.map((cell, index) => sourcePaintedCellBefore(doc, [section, para, control, cell.index],
          splitCellLines, pitches, fragments[index], px(cell.paddingTop), px(cell.paddingBottom), true));
        const coversFirstFragment = own.every((cell, index) => {
          const profile = profiles[index], first = fragments[index][0];
          if (!profile || profile.terminalBlank || profile.cuts.length !== 1 ||
              profile.cuts[0].paragraph !== 0 || !profile.cuts[0].continuedLine) return false;
          const lines = splitCellLines.get(`${section}:${para}:${control}:${cell.index}:0`);
          const last = lines?.filter(line => line.page === first.pageIndex).at(-1);
          return last && Math.abs(first.y + first.h - px(cell.paddingBottom) - last.y - last.h) <= tolerance;
        });
        if (coversFirstFragment && profiles.some(profile => profile?.fillsRow) &&
            profiles.some(profile => profile?.before.some(value => value !== profile.before[0]))) {
          // The first paragraph already straddles the source cut. Its
          // initial spacing cannot be added until the splitter admits the
          // same first line; the remaining paragraphs all start after it.
          own.forEach((cell, index) => {
            const gaps = profiles[index]!.before;
            beforeByCell.set(cell.index, [0, ...gaps.slice(1)]);
          });
          continue;
        }
      }
      // This table already has a first-fragment plan. Later whole-paragraph
      // boundaries still need their own repeated headers and painted evidence.
      if (alignedFragments && firstTableFragment && row > firstTableFragment.row && firstCell.length <= 3 &&
          usedHeight < storedHeight - tolerance && own.length === dims.colCount && firstCell.every(fragment => {
            const headers = headerBoxes?.filter(box => box.pageIndex === fragment.pageIndex) ?? [];
            const top = sourceBody(fragment.pageIndex).top + firstTableFragment.tableTop;
            return headers.length === dims.colCount && headers.every(header =>
              header.h > 0 && Math.abs(header.y - top) <= tolerance && header.y + header.h <= fragment.y);
          })) {
        const profiles = own.map((cell, index) => sourcePaintedCellBefore(doc, [section, para, control, cell.index],
          splitCellLines, pitches, index ? otherCell : firstCell, px(cell.paddingTop), px(cell.paddingBottom)));
        const gap = profiles[0]?.before[0];
        if (gap && profiles.every(profile => profile?.before.every(value => value === gap))) {
          const filled = firstCell.map(fragment => own.map((cell, index) => {
            let lastInk = -Infinity;
            for (const [paragraph] of profiles[index]!.before.entries()) {
              const lines = splitCellLines.get(`${section}:${para}:${control}:${cell.index}:${paragraph}`) ?? [];
              for (const line of lines) if (line.page === fragment.pageIndex) lastInk = Math.max(lastInk, line.y + line.h);
            }
            return Math.abs(fragment.y + fragment.h - px(cell.paddingBottom) - lastInk) <= tolerance;
          }));
          if (sourceWholeParagraphPeerRow(profiles, filled)) {
            own.forEach((cell, index) => beforeByCell.set(cell.index, profiles[index]!.before));
            continue;
          }
        }
      }
      if (alignedFragments && (usedHeight > storedHeight + tolerance || measuredRepeatedFragments || measuredStablePair)) {
        if (measuredStablePair) {
          // The source row can keep all of its authored height even when its
          // longer story starts a new paragraph at the repeated header.
          const measured = own.map((cell, index) => sourcePaintedCellBefore(doc, [section, para, control, cell.index],
            splitCellLines, pitches, index ? otherCell : firstCell, px(cell.paddingTop), px(cell.paddingBottom)));
          const [longer, shorter] = [...measured].sort((a, b) => (b?.before.length ?? 0) - (a?.before.length ?? 0));
          if (longer?.fillsRow && shorter?.before.length === 1 && !shorter.cuts.length &&
              !longer.terminalBlank && !shorter.terminalBlank && longer.cuts.length === 1 &&
              !longer.cuts[0].continuedLine && longer.cuts[0].paragraph >= 2 &&
              longer.before.length - longer.cuts[0].paragraph >= 2 &&
              longer.before.every(gap => gap === shorter.before[0]))
            own.forEach((cell, index) => beforeByCell.set(cell.index, measured[index]!.before));
          continue;
        }
        const margins = own.map((cell, index) => measuredRepeatedFragments && !measuredTwoFragments ? undefined
          : sourceSplitCellBefore(doc, [section, para, control, cell.index],
            splitCellLines, index ? otherCell : firstCell, px(cell.paddingTop), px(cell.paddingBottom), measuredTwoFragments));
        const [first, tail] = firstCell;
        const observed = (cell: number, index: number) => splitCellLines.get(
          `${section}:${para}:${control}:${cell}:${index}`,
        ) ?? [];
        if (measuredTwoFragments) {
          // Here the actual line starts, rather than cached vertical offsets,
          // prove missing paragraph gaps. Keep the ordinary split policy.
          margins.forEach((profile, index) => {
            if (!profile?.fillsFragments) return;
            const cell = own[index].index, peer = own[1 - index].index;
            const main = profile.before.map((_, p) => observed(cell, p));
            if (!main.some(lines => lines[0]?.page === first.pageIndex && lines.at(-1)?.page === tail.pageIndex) ||
                main.filter(lines => lines[0]?.page === tail.pageIndex).length < 2) return;
            const count = doc.getCellParagraphCount(section, para, control, peer);
            const peerLines = Array.from({ length: count }, (_, p) => observed(peer, p)).flat();
            if (count < 2 || !peerLines.length || peerLines.some(line => line.page !== first.pageIndex)) return;
            const path = JSON.stringify([{ controlIndex: control, cellIndex: peer, cellParaIndex: count - 1 }]);
            const blank = JSON.parse(doc.getParagraphLineMetrics(section, para, path));
            if (!blank.stored || blank.controlCount || blank.lines?.length !== 1 ||
                doc.getTextInCellByPath(section, para, path, 0, 0xffffffff) !== '') return;
            beforeByCell.set(cell, profile.before);
          });
        } else if (margins.some(profile => profile?.fillsFragments)) {
          margins.forEach((profile, index) => {
            if (profile) beforeByCell.set(own[index].index, profile.before);
            if (profile?.fillsFragments) flowOwnerCells.add(own[index].index);
          });
        } else if (firstCell.length === 2) {
          // A final paragraph can be the only story crossing the boundary.
          // Confirm the peer is intact and the measured final lines fill both
          // sheets before giving back the gaps. The normal splitter stays in use.
          if (repeatedPair && own.some((cell, index) => {
            const peerGaps = margins[1 - index]?.before, peer = own[1 - index].index;
            if (!peerGaps || peerGaps.length < 2 || peerGaps.some((_, p) => {
              const lines = observed(peer, p);
              return !lines.length || lines.some(line => line.page !== first.pageIndex);
            })) return false;
            const path: [number, number, number, number] = [section, para, control, cell.index];
            const profile = sourceSplitCellBefore(doc, path, splitCellLines, index ? otherCell : firstCell,
              px(cell.paddingTop), px(cell.paddingBottom), true);
            if (!profile?.fillsFragments || profile.before.length < 3 ||
                ![...profile.before, ...peerGaps].every(gap => gap === profile.before[0])) return false;
            const last = profile.before.length - 1, lines = observed(cell.index, last);
            if (profile.before.slice(0, last).some((_, p) =>
                observed(cell.index, p).some(line => line.page !== first.pageIndex)) ||
                lines.filter(line => line.page === first.pageIndex).length < 2 ||
                lines.filter(line => line.page === tail.pageIndex).length < 2) return false;
            beforeByCell.set(cell.index, profile.before);
            return true;
          })) continue;
          // One cell may establish the first fragment and the other may end
          // with an intact inline table that occupies the continuation.
          const fragments = [firstCell, otherCell];
          own.forEach((cell, index) => {
            const peer = own[1 - index], [first, tail] = fragments[index];
            const top = px(cell.paddingTop), bottom = px(cell.paddingBottom);
            const [peerFirst] = fragments[1 - index];
            const leading = sourceIntactCellBefore(doc, [section, para, control, peer.index], pitches,
              peerFirst.pageIndex, peerFirst.h - px(peer.paddingTop + peer.paddingBottom));
            if (!leading) return;
            const before = sourceBeforeNestedCellTail(doc, [section, para, control, cell.index],
              pitches, first, tail, top, bottom);
            if (before) {
              beforeByCell.set(peer.index, leading);
              beforeByCell.set(cell.index, before);
            }
          });
        }
        if (repeatedFragments && own.length === dims.colCount && !own.some(cell => beforeByCell.has(cell.index))) {
          const measured = own.map((cell, index) => sourcePaintedCellBefore(doc, [section, para, control, cell.index],
            splitCellLines, pitches, index ? otherCell : firstCell, px(cell.paddingTop), px(cell.paddingBottom)));
          const gap = measured[0]?.before[0];
          // When one cell fills the first sheet through its line spacing and
          // the other fills the continuation through its final glyph, only
          // that last paragraph determines the end of the row.
          const terminalOwner = repeatedPair && usedHeight > storedHeight + tolerance
            ? measured.findIndex((profile, index) => {
              const peer = measured[1 - index];
              return profile?.fillsRow && !profile.fillsFirstLineAdvance && peer?.fillsFirstLineAdvance &&
                !peer.fillsRow && !profile.terminalBlank && !peer.terminalBlank &&
                [profile, peer].every(story => story.cuts.length === 1 &&
                  !story.cuts[0].continuedLine && story.cuts[0].paragraph === 1);
            }) : -1;
          const reducedGap = repeatedPair && usedHeight > storedHeight + tolerance && sourceReducedContinuationGap(measured);
          if (reducedGap || gap && measured.every(profile => profile?.before.every(value => value === gap)) &&
              (terminalOwner >= 0 || measured.some((profile, index) => {
                const peer = measured[1 - index];
                if (!profile?.fillsRow || !peer) return false;
                if (measuredRepeatedFragments && firstCell.length === 3)
                  return !profile.cuts[0].continuedLine && profile.cuts[1].continuedLine &&
                    peer.cuts.length === 1 && peer.cuts[0].continuedLine && peer.terminalBlank;
                if (firstCell.length !== 2 || !profile.cuts[0].continuedLine) return false;
                const continuationHasAnotherParagraph = profile.cuts[0].paragraph + 1 < profile.before.length;
                const grows = usedHeight > storedHeight + tolerance;
                // The shorter story either ends before the original break
                // or starts a fresh paragraph on the continuation.
                if (peer.cuts.length === 0)
                  return grows && peer.before.length === 1 && profile.before.length === 2 ||
                    measuredTwoFragments && peer.terminalBlank && continuationHasAnotherParagraph;
                if (!peer.cuts[0].continuedLine) return profile.cuts[0].paragraph === 0;
                // When both cells continue text, they begin the continuation
                // from different paragraph roles and each has further gaps
                // before a new paragraph on the second sheet.
                return grows && continuationHasAnotherParagraph && peer.cuts[0].paragraph + 1 < peer.before.length &&
                  profile.cuts[0].paragraph + peer.cuts[0].paragraph === 1;
              }))) {
            own.forEach((cell, index) => beforeByCell.set(cell.index, measured[index]!.before));
            if (terminalOwner >= 0) terminalFlowOwnerCells.add(own[terminalOwner].index);
          }
        }
        if (repeatedPair && usedHeight > storedHeight + tolerance && own.length === dims.colCount &&
            !own.some(cell => beforeByCell.has(cell.index))) {
          // Restore the intact story's own spacing when the other cell alone
          // fills the continuation with the final line of its last paragraph.
          const fragments = [firstCell, otherCell];
          own.some((cell, index) => {
            const continuing = sourcePaintedCellBefore(doc, [section, para, control, cell.index],
              splitCellLines, pitches, fragments[index], px(cell.paddingTop), px(cell.paddingBottom), true);
            const cut = continuing?.cuts[0];
            if (!continuing?.fillsRow || continuing.terminalBlank || continuing.cuts.length !== 1 ||
                !cut?.continuedLine || cut.paragraph < 2 || cut.paragraph !== continuing.before.length - 1) return false;
            const final = observed(cell.index, cut.paragraph);
            if (final.filter(line => line.page === tail.pageIndex).length !== 1 ||
                final.filter(line => line.page === first.pageIndex).length < 2) return false;
            const peer = own[1 - index];
            const intact = sourcePaintedCellBefore(doc, [section, para, control, peer.index],
              splitCellLines, pitches, fragments[1 - index], px(peer.paddingTop), px(peer.paddingBottom));
            const gap = continuing.before[0];
            if (!intact || intact.terminalBlank || intact.cuts.length || intact.before.length < 2 ||
                ![...continuing.before, ...intact.before].every(value => value === gap)) return false;
            beforeByCell.set(peer.index, intact.before);
            return true;
          });
        }
        if (repeatedPair && usedHeight > storedHeight + tolerance && own.length === dims.colCount &&
            !own.some(cell => beforeByCell.has(cell.index))) {
          const fragments = [firstCell, otherCell];
          own.some((peer, index) => {
            const short = sourcePaintedCellBefore(doc, [section, para, control, peer.index],
              splitCellLines, pitches, fragments[index], px(peer.paddingTop), px(peer.paddingBottom));
            if (short?.before.length !== 1 || short.cuts.length || short.terminalBlank) return false;
            const lines = observed(peer.index, 0), last = lines.at(-1);
            if (lines.length < 2 || !last || last.page !== first.pageIndex ||
                Math.abs(first.y + first.h - px(peer.paddingBottom) - last.y - last.h) > tolerance) return false;
            const main = own[1 - index];
            const continued = sourcePaintedCellBefore(doc, [section, para, control, main.index],
              splitCellLines, pitches, fragments[1 - index], px(main.paddingTop), px(main.paddingBottom), false, true);
            const cut = continued?.cuts[0];
            if (!continued?.fillsRow || continued.terminalBlank || continued.cuts.length !== 1 ||
                cut?.continuedLine !== false || cut.paragraph !== 1 || continued.before.length < 3 ||
                continued.before.some(gap => gap !== short.before[0])) return false;
            beforeByCell.set(peer.index, short.before);
            beforeByCell.set(main.index, continued.before);
            return true;
          });
        }
        if (measuredRepeatedFragments && firstCell.length === 3 && own.length === dims.colCount &&
            !own.some(cell => beforeByCell.has(cell.index))) {
          const fragments = [firstCell, otherCell];
          own.some((cell, index) => {
            const profile = sourcePaintedCellBefore(doc, [section, para, control, cell.index],
              splitCellLines, pitches, fragments[index], px(cell.paddingTop), px(cell.paddingBottom), true);
            if (!profile?.fillsRow || profile.terminalBlank || profile.cuts.length !== 2 ||
                profile.cuts.some(cut => cut.continuedLine) || profile.before.some(gap => gap !== profile.before[0])) return false;
            const [first, second] = profile.cuts.map(cut => cut.paragraph);
            if (Math.min(first, second - first, profile.before.length - second) < 2 ||
                !sourceInlinePeerInMiddleFragment(doc, [section, para, control, own[1 - index].index], fragments[1 - index][1])) return false;
            beforeByCell.set(cell.index, profile.before);
            return true;
          });
        }
      }
    }
    if (boxes.length !== own.length) continue;
    const first = boxes[0];
    // When the measured row grows beyond every stored cell minimum, its
    // height can independently confirm which text cells supplied that growth.
    if (!(first.h > Math.max(...own.map(cell => px(cell.height))) + .1)) continue;
    const paper = sourceBody(first.pageIndex);
    if (paper.columns !== 1 || !(first.y >= paper.top - .1 && first.y + first.h <= paper.bottom + .1)) continue;
    const byCell = new Map(boxes.map(box => [box.cellIdx, box]));
    if (!own.every(cell => {
      const box = byCell.get(cell.index);
      return box && box.pageIndex === first.pageIndex && Math.abs(box.y - first.y) <= .1 && Math.abs(box.h - first.h) <= .1;
    })) continue;
    for (const cell of own) {
      if (cell.textDirection || cell.diagonalSlash || cell.diagonalBackSlash) continue;
      const padding = (Number(cell.paddingTop) + Number(cell.paddingBottom)) / 75;
      const before = sourceIntactCellBefore(doc, [section, para, control, cell.index], pitches, first.pageIndex, first.h - padding);
      if (before) beforeByCell.set(cell.index, before);
    }
  }
  for (const [row, spacing] of splitRowSpacing) {
    const own = cellsByRow.get(row)!;
    if (own.every(cell => !beforeByCell.has(cell.index)))
      own.forEach((cell, i) => beforeByCell.set(cell.index, spacing[i]));
  }
  const sourceMinimum = (row: number, recordParts = false) => sourceSplitRowMinimum(doc, section, para, control,
    cellsByRow.get(row) ?? [], boxesByRow.get(row) ?? [], paintedRows.get(row) ?? rows[row], fixedSpaces, recordParts);
  let followMinimum: ReturnType<typeof sourceMinimum>;
  const followRow = firstTableOverhang && firstTableOverhang.row + 1;
  if (followRow !== undefined && !mergesByRow.has(followRow) && !tableProperties.cellSpacing) {
    const follow = sourceOverhangFollowRow(doc, [section, para, control], firstTableOverhang, followRow,
      cellsByRow.get(followRow) ?? [], boxesByRow, sourceBody, splitCellLines, pitches);
    if (follow && !beforeByCell.has(follow.cell)) {
      const minimum = sourceMinimum(followRow);
      if (minimum && !('nested' in minimum) && follow.fragment < minimum.fragment) {
        followMinimum = { ...minimum, fragment: follow.fragment };
        beforeByCell.set(follow.cell, follow.before);
      }
    }
  }
  let alignedHeaderEnds: Map<number, number> | undefined;
  let headerEdge: Map<number, number> | undefined;
  if (!centerBorders && [1, 2].includes(Number(tableProperties.pageBreak)) && !tableProperties.treatAsChar && tableProperties.repeatHeader && !tableProperties.hasCaption &&
      !tableProperties.allowOverlap && !tableProperties.cellSpacing && tableProperties.textWrap === 'TopAndBottom' &&
      tableProperties.vertRelTo === 'Para' && tableProperties.vertAlign === 'Top' &&
      ['Para', 'Column'].includes(tableProperties.horzRelTo) && tableProperties.horzAlign === 'Left' &&
      tableProperties.vertOffset >= 0 && tableProperties.outerTop > 0 && tableProperties.outerTop === tableProperties.outerBottom) {
    const pages = [...new Set(pageBoxes.map(box => box.pageIndex))].sort((a, b) => a - b);
    const header = boxesByRow.get(0) ?? [];
    if (pages.length >= 3 && pages.every((page, i) => page === pages[0] + i && sourceBody(page).columns === 1)) {
      // Both conventions occur in the same file. The copies of the header
      // identify whether the original outside margin belongs on a fresh sheet.
      for (const inset of [0, px(tableProperties.outerTop)]) {
        const ends = sourceAlignedHeaderEnds(cells, header, page => {
          const body = sourceBody(page);
          return { ...body, top: body.top + inset };
        });
        if (!pages.slice(1).every(page => ends.has(page))) continue;
        if (sourceCentersContinuedBorders(doc, section, para, control, cells, pageBoxes, splitCellLines)) {
          headerEdge = ends;
          centerBorders = 'continuation';
          repeatTop = inset || undefined;
        }
        break;
      }
    }
  }
  if (declaredCellBreak && tableProperties.repeatHeader && !tableProperties.hasCaption &&
      !tableProperties.allowOverlap && tableProperties.cellSpacing === 0 && tableProperties.textWrap === 'TopAndBottom') {
    for (const owner of cells) {
      const count = cellPages.get(owner.index)?.size ?? 0;
      if (owner.rowSpan < 3 || count < 3) continue;
      // This extended flow places the copied header at the body edge.
      // Tables that reserve an authored outside inset need their own plan.
      if (count > 3 && !headerEdge && (tableProperties.outerTop !== 0 || tableProperties.outerBottom !== 0)) continue;
      const group = Array.from({ length: owner.rowSpan }, (_, i) => owner.row + i);
      if (group.some(row => mergesByRow.get(row)?.length !== 1)) continue;
      const neighbours = group.map(row => (cellsByRow.get(row) ?? []).filter(cell => cell !== owner));
      const boxes = group.flatMap(row => boxesByRow.get(row) ?? []);
      const cuts = sourceEmptyMergeCuts(doc, [section, para, control], owner, neighbours, boxes, sourceBody, splitCellLines);
      if (count > 3) {
        if (cuts.length < 2 || centerBorders && centerBorders !== 'continuation') continue;
        const headerEnds = headerEdge ?? (alignedHeaderEnds ??= sourceAlignedHeaderEnds(cells, boxesByRow.get(0) ?? [], sourceBody));
        const pages = [...new Set(pageBoxes.map(box => box.pageIndex))];
        const first = Math.min(...pages);
        if (sourceBody(first).columns !== 1 || pages.some(page => page !== first && !headerEnds.has(page)) ||
            !centerBorders && !sourceCentersContinuedBorders(doc, section, para, control, cells, pageBoxes, splitCellLines)) continue;
        centerBorders = 'continuation';
      }
      for (const row of cuts)
        observedSplitRows.add(row);
    }
  }
  // An unshifted paragraph grid with matching native row edges or
  // verified repeated headers already accounts for collapsed borders.
  // Taking another pixel from each row moves the next sheet upwards.
  const storedRepeatMinimum = compactContinuation && !tableProperties.allowOverlap &&
    (!tableProperties.restrictInPage && tableProperties.horzRelTo === 'Para' || !!interiorOverhang?.overhang?.merged) &&
    tableProperties.vertRelTo === 'Para' && tableProperties.vertAlign === 'Top' &&
    tableProperties.horzAlign === 'Left' && tableProperties.horzOffset === 0 && tableProperties.vertOffset === 0 &&
    tableProperties.outerTop > 0 && tableProperties.outerTop === tableProperties.outerBottom &&
    (declaredCellBreak ? !!headerEdge : Number(tableProperties.pageBreak) === 1 && sourceMatchesRowHeights(cells, pageBoxes, rows));
  // These measurements come from the HWP grid, independently of
  // the local renderer. Keep intact minima only where the column
  // grid and its repeated header match the native boxes.
  // Binary HWP sets restrictInPage even for the same column grid.
  // Trust the measured centred rows and repeated heading, so a format
  // change alone cannot subtract an extra pixel from every cell inset.
  const centeredColumns = compactContinuation && !!centerBorders &&
    (!tableProperties.restrictInPage || centerBorders === true || !!headerEdge) &&
    !tableProperties.allowOverlap && Number(tableProperties.pageBreak) === 1 &&
    tableProperties.horzRelTo === 'Column' && tableProperties.horzOffset === 0;
  if (centeredColumns && headerEdge) {
    for (const [row, own] of cellsByRow)
      if (!paintedRows.has(row) && !automaticRows.has(row) && sourceMatchesIntactRow(own, boxesByRow.get(row) ?? [], rows[row]))
        paintedRows.set(row, rows[row]);
  }
  if (compactContinuation && headerEdge && declaredCellBreak && tableProperties.restrictInPage &&
      tableProperties.horzRelTo === 'Para') {
    const lead = sourceExpandedFirstRows(cellsByRow, boxesByRow, rows, sourceBody, headerEdge);
    if (lead) {
      lead.heights.forEach((height, row) => paintedRows.set(row, height));
      for (const [row, own] of cellsByRow) {
        if (row <= lead.heights.length || mergesByRow.has(row) || paintedRows.has(row) || automaticRows.has(row)) continue;
        const height = sourceSplitGridHeight(own, boxesByRow.get(row) ?? [], rows[row], sourceBody, headerEdge);
        if (height) paintedRows.set(row, height);
      }
      for (let i = 0; i < lead.span; i++) intactCenteredRows.add(lead.heights.length + i);
    }
  }
  const mergeTailHeights = new Map<number, number>();
  if (headerEdge && declaredCellBreak) for (const owner of cells) {
    const last = owner.row + owner.rowSpan - 1;
    if (owner.rowSpan <= 1 || mergesByRow.get(last)?.length !== 1 || automaticRows.has(last)) continue;
    const peers = cellsByRow.get(last), boxes = boxesByRow.get(last);
    const fragments = boxesByRow.get(owner.row)?.filter(box => box.cellIdx === owner.index);
    const tail = fragments?.sort((a, b) => a.pageIndex - b.pageIndex).at(-1);
    if (!peers || !boxes || !tail) continue;
    const height = sourceMergedTailHeight(doc, [section, para, control], owner, peers, tail, boxes, rows[last], splitCellLines);
    if (height !== undefined) mergeTailHeights.set(last, height);
  }
  for (const c of cells) if ((!c.isHeader || !tableProperties.repeatHeader) && c.rowSpan === 1) {
    const pages = cellPages.get(c.index), merges = mergesByRow.get(c.row);
    if (declaredCellBreak || (pages?.size ?? 0) > 1) continuationRows.add(c.row);
    // The shared render split projects one cut into the continuous editable
    // grid. A spanning cell covering additional sheets needs a different
    // continuation plan, even if its neighbouring cell only crosses once.
    if (pages?.size === 2 && merges?.length &&
      pitches.has(`continues:${section}:${para}:${control}:${c.index}`) && merges.every(index => {
        const mergedPages = cellPages.get(index);
        return mergedPages?.size === 2 && [...pages].every(page => mergedPages.has(page));
      }))
      observedSplitRows.add(c.row);
    if (!pages || pages.size < 3 || merges?.length !== 1 || dims.colCount !== 2 || c.colSpan !== 1 || c.verticalAlign !== 0 ||
      !declaredCellBreak || tableProperties.repeatHeader || tableProperties.hasCaption ||
      tableProperties.textWrap !== 'TopAndBottom' || tableProperties.vertRelTo !== 'Para' || Number(tableProperties.vertOffset) !== 0) continue;
    const owner = cells.find(cell => cell.index === merges[0]);
    const ownerPages = cellPages.get(merges[0]);
    const sheetNumbers = [...pages].sort((a, b) => a - b);
    if (!owner || owner.rowSpan !== 2 || owner.row + 1 !== c.row || owner.colSpan !== 1 || owner.verticalAlign !== 0 ||
      ownerPages?.size !== pages.size || !sheetNumbers.every((page, index) => page === sheetNumbers[0] + index && ownerPages.has(page))) continue;
    const segments = pageBoxes.filter(box => box.cellIdx === c.index);
    const ownerSegments = pageBoxes.filter(box => box.cellIdx === owner.index);
    if (segments.length !== pages.size || ownerSegments.length !== pages.size || segments.some(box => {
      const body = sourceBody(box.pageIndex);
      if (body.columns !== 1 || !(box.y >= body.top - .1 && box.y + box.h <= body.bottom + .1)) return true;
      const ownerBox = ownerSegments.find(item => item.pageIndex === box.pageIndex);
      return !(box.h > 0) || !ownerBox || Math.abs(box.y + box.h - ownerBox.y - ownerBox.h) > .2;
    })) continue;
    const measured = Math.round(segments.reduce((sum, box) => sum + box.h, 0) * 100) / 100;
    if (!(measured > 0 && measured < rows[c.row] - .5 && rows[c.row] <= 2000)) continue;
    // A tall merged box can be empty on one of its pages. Require painted
    // text in the ordinary cell before using the sum as a render-only minimum.
    const painted = sheetNumbers.every(page => (JSON.parse(doc.getPageTextLayout(page)).runs ?? []).some((run: any) => {
      const step = run.cellPath?.[0];
      return run.secIdx === section && run.parentParaIdx === para && (run.cellPath?.length ?? 0) <= 1 &&
        (step?.controlIndex ?? run.controlIdx) === control && (step?.cellIndex ?? run.cellIdx) === c.index && run.text?.trim();
    }));
    if (painted) rowReserves.set(c.row, measured);
  }
  const continuedReserves = new Map<number, NonNullable<ReturnType<typeof sourceContinuedRowReserve>>>();
  // A short unpadded peer can fit at the foot of a sheet by itself. Check
  // the reader's complete row and the available space on the preceding sheet
  // before preferring a fresh page to breaking up a centered label.
  const observedHeaderEnds = headerEdge ?? alignedHeaderEnds;
  if (declaredCellBreak && observedHeaderEnds && centerBorders === 'continuation' && tableProperties.repeatHeader && !tableProperties.hasCaption &&
      (tableProperties.restrictInPage || headerEdge) && !tableProperties.allowOverlap && !tableProperties.cellSpacing &&
      tableProperties.horzRelTo === 'Para' && tableProperties.vertOffset === 0 && dims.colCount >= 2 && dims.colCount <= 6) {
    const headerEnds = observedHeaderEnds;
    for (const [row, own] of cellsByRow) {
      const boxes = boxesByRow.get(row), first = boxes?.[0], previous = boxesByRow.get(row - 1);
      if (!first || !boxes || !previous?.length || mergesByRow.has(row) || !headerEnds.has(first.pageIndex - 1) ||
          !own.some(cell => cell.colSpan > 1) || own.reduce((total, cell) => total + cell.colSpan, 0) !== dims.colCount ||
          !own.some(cell => cell.paddingTop === 0 && cell.paddingBottom === 0) ||
          !own.some(cell => cell.paddingTop > 0 && cell.paddingBottom > 0) ||
          Math.abs(first.y - (headerEnds.get(first.pageIndex) ?? Infinity)) > sourceCellBoundsTolerance ||
          previous.some(box => box.pageIndex !== first.pageIndex - 1)) continue;
      const remaining = sourceBody(first.pageIndex - 1).bottom - Math.max(...previous.map(box => box.y + box.h));
      if (remaining < -sourceCellBoundsTolerance || remaining >= first.h - sourceCellBoundsTolerance) continue;
      const proof = sourceIntactTopRow(doc, section, para, control, own, boxes, rows[row], splitCellLines,
        sourceBody(first.pageIndex), true, !!headerEdge && rows[row] < first.h - .1);
      if (proof) intactTopRows.set(row, proof);
    }
  }
  if (centerBorders === 'continuation' && alignedHeaderEnds) {
    const headerEnds = alignedHeaderEnds;
    for (const row of observedSplitRows) {
      if (mergesByRow.get(row)?.length !== 1 || rowReserves.has(row)) continue;
      const reserve = sourceContinuedRowReserve(cellsByRow.get(row) ?? [], boxesByRow.get(row) ?? [], rows[row],
        sourceBody, page => headerEnds.get(page));
      if (reserve) continuedReserves.set(row, reserve);
    }
  }
  const centeredLabels = new Map<number, string>();
  const sourceScaledCells = new Map<number, 2 | 3>();
  if (declaredCellBreak && tableProperties.repeatHeader && !tableProperties.hasCaption &&
      tableProperties.cellSpacing === 0 && tableProperties.restrictInPage && !tableProperties.allowOverlap) {
    for (const [row, own] of cellsByRow) {
      const boxes = boxesByRow.get(row);
      const merged = mergesByRow.get(row);
      if (own.length < 2 || own.some(cell => cell.isHeader || cell.colSpan !== 1) ||
          !boxes || boxes.length <= own.length || merged && (merged.length !== 1 || !observedSplitRows.has(row))) continue;
      const firstPage = Math.min(...boxes.map(box => box.pageIndex));
      const head = boxes.filter(box => box.pageIndex === firstPage), body = sourceBody(firstPage);
      if (head.length !== own.length || body.columns !== 1 || head.some(box => !(box.h > 0) ||
          Math.abs(box.y - head[0].y) > .1 || Math.abs(box.h - head[0].h) > .1)) continue;
      if (!own.some(cell => pitches.has(`continues:${section}:${para}:${control}:${cell.index}`))) continue;
      if (merged) {
        // Match the same cut of the already witnessed vertical merge. Only
        // the ordinary cells that are fully present on both sheets qualify.
        const owner = cells.find(cell => cell.index === merged[0]);
        const ownerBoxes = pageBoxes.filter(box => box.cellIdx === owner?.index);
        const firstMerge = ownerBoxes.find(box => box.pageIndex === firstPage);
        const nextMerge = ownerBoxes.find(box => box.pageIndex === firstPage + 1);
        if (owner?.row === row && owner.col === 0 && owner.colSpan === 1 && own.length === dims.colCount &&
            own.length >= 4 && ownerBoxes.length === 4 && firstMerge && nextMerge &&
            ownerBoxes.every((box, index) => box.pageIndex === firstPage + index &&
              Math.abs(box.w - firstMerge.w) <= sourceCellBoundsTolerance && sourceBody(box.pageIndex).columns === 1)) {
          // A vertical merge begins in this row, and the other cells have
          // three complete fragment boxes inside that merge. If their short
          // labels were painted in the first box, retain that one line there.
          const ordinary = own.filter(cell => cell !== owner);
          const physical = ordinary.map(cell => boxes.filter(box => box.cellIdx === cell.index)
            .sort((a, b) => a.pageIndex - b.pageIndex));
          const close = (a: number, b: number) => Math.abs(a - b) <= sourceCellBoundsTolerance;
          if (physical.every(parts => parts.length === 3 && parts.every((box, index) => {
            const peer = physical[0][index], mergeBox = ownerBoxes[index];
            return box.pageIndex === firstPage + index && box.h > 0 && close(box.y, peer.y) &&
              close(box.h, peer.h) && close(box.w, parts[0].w) && close(box.y, mergeBox.y) &&
              box.y + box.h <= mergeBox.y + mergeBox.h + sourceCellBoundsTolerance;
          }))) {
            const labels = ordinary.flatMap((cell, index) => {
              if (cell.rowSpan !== 1 || cell.verticalAlign !== 1 || cell.textDirection ||
                  cell.diagonalSlash || cell.diagonalBackSlash ||
                  doc.getCellParagraphCount(section, para, control, cell.index) !== 1) return [];
              const proof = sourceCenteredCellLabels(doc, section, para, control, cell.index, physical[index][0], splitCellLines);
              return proof ? [[cell.index, proof + ' first'] as const] : [];
            });
            const continued = ordinary.filter(cell => !labels.some(([index]) => index === cell.index) &&
              pitches.has(`continues:${section}:${para}:${control}:${cell.index}`));
            if (labels.length >= 2 && continued.length) {
              for (const [cell, proof] of labels) centeredLabels.set(cell, proof);
              for (const cell of continued) sourceScaledCells.set(cell.index, 3);
            }
          }
          continue;
        }
        const tail = boxes.filter(box => box.pageIndex === firstPage + 1);
        if (!owner || owner.colSpan !== 1 || owner.row >= row || !firstMerge || !nextMerge || ownerBoxes.length !== 2 ||
            Math.abs(firstMerge.w - nextMerge.w) > .1 || tail.length !== own.length ||
            boxes.length !== head.length + tail.length || sourceBody(firstPage + 1).columns !== 1 ||
            head[0].y < firstMerge.y - .1 || head[0].y + head[0].h > firstMerge.y + firstMerge.h + .1 ||
            tail.some(box => {
              const start = head.find(first => first.cellIdx === box.cellIdx);
              return !start || Math.abs(start.w - box.w) > .1 || Math.abs(box.y - nextMerge.y) > .1 ||
                !(box.h > 0) || Math.abs(box.h - tail[0].h) > .1 || box.y + box.h > nextMerge.y + nextMerge.h + .1;
            })) continue;
      }
      for (const cell of own) {
        const first = head.find(box => box.cellIdx === cell.index);
        if (!first || !Number.isFinite(authoredCellWidths.get(cell.index)) || (cellPages.get(cell.index)?.size ?? 0) < 2 ||
            cell.verticalAlign !== 1 || cell.textDirection || cell.diagonalSlash || cell.diagonalBackSlash) continue;
        const proof = sourceCenteredCellLabels(doc, section, para, control, cell.index, first, splitCellLines, merged !== undefined);
        if (!proof) continue;
        const peer = own.length === 2 && merged && own.find(item => item.index !== cell.index);
        const headPeer = peer && head.find(box => box.cellIdx === peer.index);
        const tailPeer = peer && boxes.find(box => box.cellIdx === peer.index && box.pageIndex === firstPage + 1);
        const compact = headPeer && tailPeer && first.h < rows[row] - sourceCellBoundsTolerance &&
          sourceCompactContinuedCell(doc, section, para, control, headPeer, tailPeer);
        centeredLabels.set(cell.index, compact ? proof + ' first ' + compact : proof);
      }
    }
  }
  const style = (tag: string, css: string) => /\sstyle="/.test(tag) ? tag.replace(/(?<=\s)style="([^"]*)"/, (_, old) => `style="${old}${css}"`) : tag.replace(/>$/, ` style="${css}">`);
  if (centerBorders === 'continuation' && declaredCellBreak && tableProperties.repeatHeader &&
      !tableProperties.hasCaption && !tableProperties.cellSpacing && tableProperties.restrictInPage && !tableProperties.allowOverlap) {
    for (const [row, cellsInRow] of cellsByRow) {
      const boxes = boxesByRow.get(row), first = boxes?.[0];
      if (!first || cellsInRow.length < 3 || boxes.length !== cellsInRow.length || mergesByRow.has(row) ||
          cellsInRow.every(cell => cell.colSpan === 1) || cellsInRow.some(cell => cell.isHeader || cell.rowSpan !== 1 ||
            cell.textDirection || cell.diagonalSlash || cell.diagonalBackSlash) ||
          cellsInRow.reduce((sum, cell) => sum + cell.colSpan, 0) !== dims.colCount ||
          first.h <= Math.max(...cellsInRow.map(cell => cell.height / 75)) + sourceCellBoundsTolerance ||
          boxes.some(box => box.pageIndex !== first.pageIndex || Math.abs(box.y - first.y) > .1 ||
            Math.abs(box.h - first.h) > .1 || cellPages.get(box.cellIdx)?.size !== 1)) continue;
      const body = sourceBody(first.pageIndex);
      if (body.columns !== 1 || first.y < body.top - .16 || first.y + first.h > body.bottom + .16) continue;
      const rowWidth = boxes.reduce((sum, box) => sum + box.w, 0);
      for (const cell of cellsInRow) {
        const box = boxes.find(box => box.cellIdx === cell.index);
        if (!box || box.w <= rowWidth - box.w || cell.colSpan !== 1 || cell.verticalAlign !== 1 ||
            doc.getCellParagraphCount(section, para, control, cell.index) !== 3) continue;
        const hasThreeIntactParagraphs = [0, 1, 2].every(cellParaIndex => {
          const key = JSON.stringify([{ controlIndex: control, cellIndex: cell.index, cellParaIndex }]);
          const metric = JSON.parse(doc.getParagraphLineMetrics(section, para, key));
          const ink = splitCellLines.get(`${section}:${para}:${control}:${cell.index}:${cellParaIndex}`);
          return metric.stored && !metric.controlCount && metric.lines?.length === 2 && ink?.length === 2 &&
            ink.every(line => line.page === first.pageIndex && line.y >= box.y - .16 && line.y + line.h <= box.y + box.h + .16);
        });
        if (hasThreeIntactParagraphs) sourceScaledCells.set(cell.index, 2);
      }
    }
  }
  let depth = 0, cellIndex = 0, row = 0, cellParagraph = 0, cellStart = 0, header = false, paragraphStyle = '', paragraphProperties: Record<string, any> = {};
  const paintedPages = new Map<number, NativeCellInkRun[]>();
  const readCellPaint = (page: number) => {
    if (!paintedPages.has(page)) paintedPages.set(page, JSON.parse(doc.getPageTextLayout(page)).runs ?? []);
    return paintedPages.get(page)!;
  };
  if (storedRepeatMinimum && headerEdge && interiorOverhang?.overhang?.merged) {
    // The visible-run map omits empty paragraphs. Keep their recorded line
    // boxes too, as the insets around a blank cell still set the row height.
    const lines = new Map<number, HwpPaintedLine[]>();
    for (const page of new Set(pageBoxes.map(box => box.pageIndex))) {
      for (const run of readCellPaint(page)) {
        const site = run.cellPath?.[0];
        if (run.secIdx !== section || run.parentParaIdx !== para || run.cellPath?.length !== 1 ||
            site?.controlIndex !== control) continue;
        const group = lines.get(site.cellIndex) ?? [], last = group.at(-1);
        if (!last || last.page !== page || Math.abs(run.y - last.y) > sourceCellBoundsTolerance)
          group.push({ page, y: run.y, h: run.h });
        else last.h = Math.max(last.h, run.h);
        lines.set(site.cellIndex, group);
      }
    }
    for (const [row, own] of cellsByRow) {
      if (paintedRows.has(row) || automaticRows.has(row) ||
          own.some(c => c.textDirection || c.diagonalSlash || c.diagonalBackSlash)) continue;
      const height = sourceCenteredRowMinimum(own, boxesByRow.get(row) ?? [], rows[row], sourceBody, cell => lines.get(cell) ?? []);
      if (height) paintedRows.set(row, height);
    }
  }
  const measuredRepeatedGrid = tableProperties.repeatHeader && !tableProperties.treatAsChar &&
    !tableProperties.hasCaption && !tableProperties.allowOverlap && !tableProperties.cellSpacing &&
    tableProperties.textWrap === 'TopAndBottom' && new Set(pageBoxes.map(box => box.pageIndex)).size >= 3;
  const cellPaintByPage = new Map<number, Map<string, NativeCellInkRun[]>>();
  function paragraphPaint(page: number, cell: number, index: number) {
    let byParagraph = cellPaintByPage.get(page);
    if (!byParagraph) {
      byParagraph = new Map();
      for (const run of readCellPaint(page)) {
        const site = run.cellPath?.[0];
        if (run.secIdx !== section || run.parentParaIdx !== para || run.cellPath?.length !== 1 || site?.controlIndex !== control || !run.text) continue;
        const key = site.cellIndex + ':' + site.cellParaIndex;
        const parts = byParagraph.get(key);
        if (parts) parts.push(run);
        else byParagraph.set(key,[run]);
      }
      cellPaintByPage.set(page,byParagraph);
    }
    return byParagraph.get(cell + ':' + index) ?? [];
  }
  const pairedWidthProofs = new Map<number, HwpSourceWrap[] | undefined>();
  const mixedIndentProofs = new Map<number, ReturnType<typeof sourceMixedIndentCellLines>>();
  const pairedWidths = (c: typeof cells[number], box: typeof pageBoxes[number]) => {
    if (pairedWidthProofs.has(c.index)) return pairedWidthProofs.get(c.index);
    pairedWidthProofs.set(c.index, undefined);
    const own = cellsByRow.get(c.row), boxes = boxesByRow.get(c.row);
    if (!own || !boxes || own.length !== boxes.length || c.colSpan !== 1 ||
        doc.getCellParagraphCount(section, para, control, c.index) !== 2 ||
        boxes.some(part => part.pageIndex !== box.pageIndex || Math.abs(part.y - box.y) > sourceCellBoundsTolerance ||
          Math.abs(part.h - box.h) > sourceCellBoundsTolerance)) return;
    const [first, second] = [0, 1].map(p => splitCellLines.get(`${section}:${para}:${control}:${c.index}:${p}`));
    if (!first?.length || !second?.length || Math.max(first.length, second.length) <= 2 ||
        first.at(-1)!.y >= second[0].y || [...first, ...second].some(line => line.page !== box.pageIndex)) return;
    const proofs = [0, 1].map(index => sourceHwpCompactCellFace(doc, { section, paragraph: para, control, cell: c.index, index },
      box, 2, JSON.parse(doc.getCellParaPropertiesAt(section, para, control, c.index, index)),
      { intactColumns: c.colSpan, paragraphs: 2 }, () => readCellPaint(box.pageIndex)));
    if (!proofs.every(proof => proof !== undefined)) return;
    pairedWidthProofs.set(c.index, proofs);
    return proofs;
  };
  const hasOnlyTableLine = (content: string) => {
    const cell = cells[cellIndex - 1];
    if (!cell || cell.rowSpan !== 1 || !/^<table\b/.test(content)) return false;
    const [table, extra] = elementRanges(content, 'table');
    if (!table || extra || table.start !== 0 || table.end !== content.length) return false;
    try {
      if (doc.getCellParagraphCount(section, para, control, cell.index) !== 1) return false;
      const path = JSON.stringify([{ controlIndex: control, cellIndex: cell.index, cellParaIndex: 0 }]);
      if (doc.getTextInCellByPath(section, para, path, 0, 0xffffffff) !== '') return false;
      const metrics = JSON.parse(doc.getParagraphLineMetrics(section, para, path));
      if (metrics.controlCount !== 1 || metrics.tables.length !== 1) return false;
      // A nested floating title can split a zero-advance line into two
      // horizontal intervals. Both belong to the same control. Appending
      // a blank paragraph would add a full line on each return to HWP.
      const [a, b] = metrics.lines;
      if (metrics.tables[0].inline === false)
        return metrics.stored === true && metrics.lines.length === 2 &&
          a.textStart === 0 && b.textStart === 9 && a.verticalPosition === 0 && b.verticalPosition === 0 &&
          a.height > 0 && b.height === a.height && a.spacing === -a.height && b.spacing === -b.height &&
          a.width > 0 && b.width > 0 && !metrics.tables[0].outerTop && !metrics.tables[0].outerBottom;
      // The serialized HWPX may omit the inline control's cached line.
      return metrics.tables[0].inline === true && (metrics.stored === true && metrics.lines.length === 1 ||
        metrics.stored === false && metrics.lines.length === 0);
    } catch { return false; }
  };
  const diagonalAttributes = hwpCellDiagonals(doc, pageBoxes);
  const runRepairs: string[] = [];
  const nativeGrid = tableProperties.treatAsChar && hwpNativeGrid(tableProperties.tableWidth, columns, cells);
  const physicalColumns = !tableProperties.cellSpacing && measuredHwpColumns(cells, dims.colCount, tableProperties.tableWidth, pageBoxes);
  // A fractional column correction can move a word across an existing
  // soft wrap even when the new cell edge exactly matches the source.
  // In overlapping merged grids, admit a soft wrap only when native
  // advances place its next character outside both proposed widths.
  const simpleStories = physicalColumns && cells.every(cell => {
    try {
      const count = doc.getCellParagraphCount(section, para, control, cell.index);
      for (let index = 0; index < count; index++) {
        const path = JSON.stringify([{ controlIndex: control, cellIndex: cell.index, cellParaIndex: index }]);
        const metrics = JSON.parse(doc.getParagraphLineMetrics(section, para, path));
        if (metrics.controlCount !== 0 || !metrics.lines?.length) return false;
        if (metrics.lines.length > 1) {
          if (!nativeGrid || !metrics.stored || cell.textDirection || cellPages.get(cell.index)?.size !== 1) return false;
          const props = JSON.parse(doc.getCellParaPropertiesAt(section, para, control, cell.index, index));
          if (props.marginLeft || props.marginRight || props.indent || props.headType !== 'None' ||
              props.tabStops?.length || !['left','center','right'].includes(props.alignment)) return false;
          const page = cellPages.get(cell.index)!.values().next().value!;
          const runs = readCellPaint(page).filter(run => run.secIdx === section && run.parentParaIdx === para &&
            run.cellPath?.length === 1 && run.cellPath[0].controlIndex === control &&
            run.cellPath[0].cellIndex === cell.index && run.cellPath[0].cellParaIndex === index);
          const padding = (cell.paddingLeft + cell.paddingRight) / 75;
          const oldWidth = columns.slice(cell.col, cell.col + cell.colSpan).reduce((n, w) => n + Math.max(1, Math.round(w)), 0);
          const newWidth = physicalColumns.slice(cell.col, cell.col + cell.colSpan).reduce((n, w) => n + w, 0);
          if (!widthsPreserveSoftWrap(doc.getTextInCellByPath(section, para, path, 0, 0xffffffff),
              metrics.lines, runs, oldWidth - padding, newWidth - padding, sourceCellBoundsTolerance)) return false;
          continue;
        }
        const lines = splitCellLines.get([section, para, control, cell.index, index].join(':'));
        if (lines?.length === 1) continue;
        if (lines?.length || doc.getTextInCellByPath(section, para, path, 0, 0xffffffff).trim()) return false;
      }
      return count > 0;
    } catch {
      return false;
    }
  });
  // A one-column form can contain several nested tables. The outer
  // column is still fully determined by the aligned cell edges. If it
  // extends into the margin, let DOCX retain that measured overhang
  // instead of shrinking every inner table to the body on the next open.
  // A single wrapper cell around a child table needs the same width
  // proof. Rounding it down to the body also narrows every nested row.
  const formColumn = physicalColumns && columns.length === 1 && tableProperties.treatAsChar &&
    !tableProperties.hasCaption && cells.length > 0 && pageBoxes.length === cells.length &&
    cells.every(c => c.rowSpan === 1 && !c.textDirection) &&
    pageBoxes.every(b => b.pageIndex === pageBoxes[0].pageIndex) &&
    /<table\b[\s\S]*<table\b/i.test(html);
  const repeatedWidth = physicalColumns && !tableProperties.treatAsChar && !tableProperties.hasCaption &&
    tableProperties.pageBreak === 1 && tableProperties.repeatHeader && !tableProperties.allowOverlap &&
    tableProperties.textWrap === 'TopAndBottom' && tableProperties.vertRelTo === 'Para' &&
    repeatedGridBodyWidth(doc, pageBoxes, cells, tableProperties.tableWidth / 75);
  const gridPage = simpleStories || formColumn ? JSON.parse(doc.getPageInfo(pageBoxes[0].pageIndex)) : undefined;
  const bodyWidth = gridPage?.columns?.length === 1 ? Number(gridPage.columns[0].width) : 0;
  let measured = physicalColumns && bodyWidth > 0 && (simpleStories || physicalColumns[0] > bodyWidth) &&
    pageBoxes.every(b => b.x >= 0 && b.x + b.w <= gridPage.width + .1)
    ? Math.round(tableProperties.tableWidth / 5) + ' ' + Math.round(bodyWidth * 15) : undefined;
  if (repeatedWidth) measured = Math.round(tableProperties.tableWidth / 5) + ' ' + Math.round(repeatedWidth * 15);
  if (measured && nativeGrid && pageBoxes.every(box => box.pageIndex === pageBoxes[0].pageIndex) &&
      doc.getTextRange(section, para, 0, 0xffffffff) === '') {
    const metrics = JSON.parse(doc.getParagraphLineMetrics(section, para, '[]'));
    const cursor = JSON.parse(doc.getCursorRect(section, para, 0));
    const firstIndex = cells.find(cell => cell.row === 0 && cell.col === 0)?.index;
    const first = pageBoxes.find(box => box.cellIdx === firstIndex);
    const origin = Math.round((cursor.x - gridPage.bodyLeft) * 15);
    const onlyTable = paragraphControls.every(c => c.controlIndex === control || c.ctrlId === 'secd' || c.ctrlId === 'cold');
    if (onlyTable && metrics.stored && metrics.lines?.length === 1 && metrics.controlCount === paragraphControls.length &&
        metrics.tables?.length === 1 && metrics.tables[0].index === control && metrics.tables[0].inline &&
        first && cursor.pageIndex === first.pageIndex && Math.abs(cursor.x - first.x) <= sourceCellBoundsTolerance &&
        origin >= 0 && origin <= Math.round(bodyWidth * 15)) measured += ' ' + origin;
  }
  // The Word writer scales an oversized unmeasured grid. Preserve the
  // same rounded columns that the editor already used if only a border
  // or the right-hand padding crosses the body edge. The recorded width
  // must still match both the grid and section at save/reopen time.
  let fixedMeasure: string | undefined, fixedText: boolean | undefined;
  function fixedGridFits() {
    if (measured || !pageBoxes.length) return true;
    const page = JSON.parse(doc.getPageInfo(pageBoxes[0].pageIndex));
    const available = page.columns?.length === 1 && Number(page.columns[0].width);
    const total = columns.reduce((sum, width) => sum + Math.max(1, Math.round(width)), 0);
    if (!available || total < available - 1) return true;
    // An unmeasured grid spanning pages may be scaled down by the
    // DOCX writer. Never use one page's padding to justify the others.
    if (pageBoxes.some(box => box.pageIndex !== pageBoxes[0].pageIndex)) return total <= available;
    const overhang = px(tableProperties.tableWidth) - available;
    const padded = cells.every(c => c.col + c.colSpan !== columns.length || px(c.paddingRight) >= overhang);
    if (physicalColumns && tableProperties.treatAsChar && !tableProperties.hasCaption &&
        (overhang <= 1 || padded) && total <= page.width - page.bodyLeft &&
        pageBoxes.every(box => box.x >= 0 && box.x + box.w <= page.width + .1)) {
      fixedMeasure = Math.round(total * 15) + ' ' + Math.round(available * 15);
      return true;
    }
    return total <= available;
  }
  const illustratedRow = dims.rowCount === 1 && dims.colCount > 1 && dims.colCount === cells.length &&
    !tableProperties.cellSpacing && !tableProperties.hasCaption && pageBoxes.length === cells.length &&
    cells.every(c=>c.rowSpan===1 && c.colSpan===1 && !c.textDirection && c.verticalAlign===0) &&
    /<img\b/i.test(html) && pageBoxes.every(b=>b.pageIndex===pageBoxes[0].pageIndex);
  let result = html.replace(/<\/?(?:table|tr|td|p)\b[^>]*>/g, (tag, offset: number) => {
    if (/^<table\b/.test(tag)) {
      if (++depth !== 1) return tag;
      if (measured) tag = tag.replace(/>$/, ` ${measuredGridAttribute}="${measured}">`);
      if (splitTitle) tag = tag.replace(/>$/, ' data-hwp-blank-title="true">');
      const firstPlacement = firstTableFragment ?? firstTableOverhang ?? interiorOverhang;
      if (firstPlacement)
        tag = tag.replace(/>$/, ` data-hwp-table-continuation="${escape(JSON.stringify(firstPlacement))}">`);
      if (nestedLayout) tag = tag.replace(/>$/, ` ${hwpNestedTableLayoutAttribute}="${escape(nestedLayout)}">`);
      if (headerEdge) tag = tag.replace(/>$/, ' data-hwp-header-edge="true">');
      if (repeatTop) tag = tag.replace(/>$/, ` data-hwp-table-top-gap="${repeatTop}">`);
      if (centerBorders) tag = tag.replace(/>$/, ` data-hwp-centered-borders="${centerBorders}">`);
      return style(tag, `width:${columns.reduce((sum, n) => sum + n, 0)}px;margin-bottom:${px(Math.max(0, Number(tableProperties.outerBottom) || 0))}px;`);
    }
    if (tag === '</table>') { depth--; return tag; }
    if (depth !== 1) return tag;
    if (/^<p\b/.test(tag)) {
      try {
        const sourceIndex = tag.match(/\bdata-hwp-cell-paragraph="(\d+)"/)?.[1];
        if (sourceIndex !== undefined) cellParagraph = Number(sourceIndex);
        const c = cells[cellIndex - 1], index = c.index;
        const properties = JSON.parse(doc.getCellParaPropertiesAt(section, para, control, index, cellParagraph));
        const char = JSON.parse(doc.getCellCharPropertiesAt(section, para, control, index, cellParagraph, 0));
        const key = `${section}:${para}:${control}:${index}:${cellParagraph}`;
        const pitch = pitches.get(key);
        if (properties.lineSpacingType === 'Percent' && Number(properties.lineSpacing) === 0 &&
          cellParagraph + 1 < doc.getCellParagraphCount(section, para, control, index)) {
          const next = cellParagraph + 1, nextKey = `${section}:${para}:${control}:${index}:${next}`;
          const firstY = pitches.get(`top:${key}`), nextY = pitches.get(`top:${nextKey}`), height = pitches.get(`height:${key}`);
          if (height && firstY !== undefined && nextY !== undefined && Math.abs(firstY - nextY) < .5 &&
            pitches.get(`page:${key}`) === pitches.get(`page:${nextKey}`) &&
            JSON.parse(doc.getLineInfoInCell(section, para, control, index, cellParagraph, 0)).lineCount === 1 &&
            JSON.parse(doc.getLineInfoInCell(section, para, control, index, next, 0)).lineCount === 1) {
            const following = fragment(doc.exportSelectionInCellHtml(section, para, control, index, next, 0, next, 0xffffffff));
            const reserve = physicalLineHeight(JSON.parse(doc.getCellParaPropertiesAt(section, para, control, index, next)),
              JSON.parse(doc.getCellCharPropertiesAt(section, para, control, index, next, 0)));
            if (!following.replace(/<[^>]*>/g, '').trim() && !/<(?:img|table|br)\b|<!--\s*rhwp:/i.test(following) && reserve >= height)
              tag = tag.replace(/>$/, ` data-hwp-zero-line="${height},${Math.round((reserve - height) * 100) / 100}">`);
          }
        }
        cellParagraph++;
        // A one-line source cell can be shorter than CSS's em * percentage.
        // Preserve its measured content pitch, without enforcing a fixed row.
        let cap: number | undefined;
        if (c.rowSpan === 1 && doc.getCellParagraphCount(section, para, control, index) === 1 &&
          JSON.parse(doc.getLineInfoInCell(section, para, control, index, 0, 0)).lineCount === 1)
          cap = px(c.height - c.paddingTop - c.paddingBottom);
        const text = html.slice(offset + tag.length, html.indexOf('</p>', offset));
        const final = cellParagraph === doc.getCellParagraphCount(section, para, control, index);
        if (tableProperties.treatAsChar && !tableProperties.hasCaption && dims.cellCount === 1 &&
            pageBoxes.length === 1 && sourceBody(pageBoxes[0].pageIndex).columns === 2 &&
            cellParagraph === 1 && final && !c.paddingTop && !c.paddingBottom &&
            !properties.spacingBefore && !properties.spacingAfter) {
          const images = text.match(/<img\b[^>]*>/g) ?? [];
          if (images.length === 1 && !/data-image-floating|<br\b|data-(?:note-reference|page-number|docx-tab)/i.test(text) &&
              !entities(text.replace(/<[^>]*>/g, '')).trim()) {
            const height = Number(images[0].match(/\bheight="([\d.]+)"/)?.[1]);
            if (height > 0 && Math.abs(pageBoxes[0].h - height) <= 1) {
              const path = JSON.stringify([{ controlIndex: control, cellIndex: index, cellParaIndex: 0 }]);
              const metrics = JSON.parse(doc.getParagraphLineMetrics(section, para, path));
              // The stored object line and physical cell both match the
              // picture. Its source height already includes the descent.
              if (metrics.stored && metrics.controlCount === 1 && metrics.lines?.length === 1 &&
                  Math.abs(metrics.lines[0].height - height) <= 1 && doc.getTextInCellByPath(section, para, path, 0, 0xffffffff) === '')
                tag = tag.replace(/>$/, ' data-word-text-alignment="top">');
            }
          }
        }
        const terminalBox = terminalBoxes?.get(index);
        const terminalInk = terminalBox && splitCellLines.get(key);
        const centeredTerminal = c.verticalAlign === 1 && !mergesByRow.has(c.row) && tableProperties.outerTop > 0 &&
          terminalBox && terminalInk?.length === 1 &&
          Math.abs(terminalInk[0].y + terminalInk[0].h / 2 - terminalBox.y - terminalBox.h / 2) <= sourceCellBoundsTolerance;
        const authoredTerminal = terminalBox && terminalInk && cellParagraph === 1 && final && !header &&
          c.rowSpan === 1 && (c.verticalAlign === 0 || centeredTerminal) && !c.textDirection && !c.diagonalSlash && !c.diagonalBackSlash &&
          !properties.spacingBefore && !properties.spacingAfter && !properties.indent && !properties.marginLeft &&
          !properties.marginRight && !/<(?:a|br|img|svg|table|sup|sub)\b|\bdata-(?:docx-tab|note-reference|document-field)/i.test(text)
          ? sourceCellTerminal(doc, section, para, control, index, c, terminalBox, terminalInk, !!centeredTerminal) : undefined;
        // Empty native lines have a physical run and a stored line, but do not
        // participate in the list of visible lines used for text wrapping.
        const terminalAddress = JSON.stringify([{ controlIndex: control, cellIndex: index, cellParaIndex: 0 }]);
        const top = pitches.get(`top:${key}`);
        const height = pitches.get(`height:${key}`);
        const emptyLine = terminalBox && !terminalInk && top !== undefined && height !== undefined &&
          pitches.get(`page:${key}`) === terminalBox.pageIndex && final && cellParagraph === 1 &&
          doc.getTextInCellByPath(section, para, terminalAddress, 0, 0xffffffff) === ''
          ? [{ y: top, h: height, page: terminalBox.pageIndex }] : undefined;
        const intactLine = terminalInk ?? emptyLine;
        const exactInkHeight = terminalBox && intactLine && final && cellParagraph === 1 && c.rowSpan === 1 &&
          !properties.spacingBefore && !properties.spacingAfter && !c.textDirection &&
          !/<(?:img|table|br)\b|<!--\s*rhwp:/i.test(text)
          ? sourceIntactCellInkHeight(() => doc.getParagraphLineMetrics(section, para, terminalAddress),
            c, Number(char.fontSize), terminalBox, intactLine)
          : undefined;
        if (cellParagraph === 2 && !beforeByCell.has(index) && !header && c.rowSpan === 1 &&
            c.verticalAlign === 1 && !c.textDirection && !c.diagonalSlash && !c.diagonalBackSlash &&
            properties.spacingBefore > 0 && properties.lineSpacingType === 'Percent' && properties.lineSpacing < 100) {
          const fragments = boxesByRow.get(c.row)?.filter(b => b.cellIdx === index);
          if (fragments?.length === 1) {
            const gaps = sourceCompactLabelGaps(doc, [section, para, control, index], pitches,
              fragments[0], px(c.paddingTop), px(c.paddingBottom));
            if (gaps) beforeByCell.set(index, gaps);
          }
        }
        let before = beforeByCell.get(index)?.[cellParagraph - 1];
        if (illustratedRow && before === undefined && top !== undefined && !header &&
            properties.spacingBefore>0 && !properties.spacingAfter && !properties.indent) {
          // A tall graphic can leave the row height unchanged even when
          // the peer's paragraph gaps are lost. Check the actual painted
          // start against the cell edge or the preceding stored line.
          const box = pageBoxes.find(b=>b.cellIdx===index);
          const previous = section+':'+para+':'+control+':'+index+':'+(cellParagraph-2);
          const prior = pitches.get('top:'+previous);
          if (box && (cellParagraph === 1 || prior !== undefined)) {
            const prev = cellParagraph === 1 ? box.y + px(c.paddingTop) :
              prior! + (pitches.get(previous) ?? physicalLineHeight(properties,char));
            const gap = properties.spacingBefore/2;
            if (Math.abs(top-prev-gap)<.2 && top+(height ?? 0)<=box.y+box.h+.2) before=gap;
          }
        }
        const cellLineOptions = { pitch, cap, authoredTerminal,
          before,
          inkHeight: exactInkHeight ?? pitches.get(`height:${key}`),
          final,
          lines: JSON.parse(doc.getLineInfoInCell(section, para, control, index, cellParagraph - 1, 0)).lineCount,
          // A page visibility switch paints no inline content. Other controls
          // may still require the full final-line advance.
          simple: !/<(?:img|table)\b|<!--\s*rhwp:(?!\s*셀 안 PageHide\b)/i.test(text),
        };
        // Honor a manual break after a space even if the native line
        // API lacks stored segments and says this is a one-line cell.
        // Do not bake the extra empty paint run into the line spacing.
        const firstAdvance = pitches.get('break-pitch:' + key);
        if (firstAdvance && cellLineOptions.simple && cellLineOptions.lines === 1 && !c.textDirection &&
            /<br\b/i.test(text) && properties.lineSpacingType === 'Percent' &&
            Math.abs(firstAdvance - physicalLineHeight(properties, char)) <= sourceCellBoundsTolerance) {
          cellLineOptions.pitch = physicalLineHeight(properties, char);
          cellLineOptions.lines = pitches.get('lines:' + key) ?? 2;
        }
        // A tall inline image can set the first baseline advance. It does
        // not set the leading for the remaining text-only lines.
        if (pitch && cellLineOptions.lines > 1 && !c.textDirection && /<img\b/i.test(text) &&
            !text.includes('data-image-floating') && properties.lineSpacingType === 'Percent' &&
            pitch > physicalLineHeight(properties, char) * 1.25) {
          const address = [{ controlIndex: control, cellIndex: index, cellParaIndex: cellParagraph - 1 }];
          const metrics = JSON.parse(doc.getParagraphLineMetrics(section, para, JSON.stringify(address)));
          const advance = physicalLineHeight(properties, char);
          if (metrics.stored && metrics.controlCount === 1 && metrics.lines?.length === cellLineOptions.lines &&
              Math.abs(metrics.lines[0].height + metrics.lines[0].spacing - pitch) < .15 &&
              metrics.lines.slice(1).every((l: any) => Math.abs(l.height + l.spacing - advance) < .15))
            cellLineOptions.pitch = advance;
        }
        let paragraphCssValue = cellParagraphCss(properties, char, cellLineOptions);
        if (text.includes('\t') && !tag.includes('data-tab-stops')) {
          let stops = tabs?.(index, cellParagraph - 1) ?? '';
          // The source's default tab interval differs from Word's. A
          // single painted line can supply explicit stops in a form.
          const lines = splitCellLines.get(key);
          const ends = lines?.length === 1 && lines[0].charStart === 0 && lines[0].tabEnds;
          const left = pitches.get('ink-left:' + key), width = authoredCellWidths.get(index);
          if (!stops && ends && ends.length === text.split('\t').length - 1 &&
              !c.textDirection && (properties.alignment === 'left' || properties.alignment === 'justify') &&
              width && left !== undefined && cellPages.get(index)?.size === 1 &&
              !/<(?:img|table|br|sup|sub|a)\b/.test(text)) {
            const origin = left - properties.marginLeft - Math.max(0, properties.indent);
            stops = hwpTabAttribute(paintedCellTabStops(ends, origin, width, properties, c,
              () => paragraphPaint(lines[0].page, index, cellParagraph - 1).at(-1)));
          }
          if (stops) tag = tag.replace(/>$/, `${stops}>`);
        }
        const tableSpaces = tag.includes('data-hwp-inline-table-spaces="true"');
        const mixed = !final && !tableSpaces && dims.cellCount === 1 && tableProperties.treatAsChar
          ? sourceMixedCellLeading(doc, section, para, [{ controlIndex: control, cellIndex: index, cellParaIndex: cellParagraph - 1 }],
            properties, pitch ?? physicalLineHeight(properties, char), text)
          : '';
        let columnMeasure: number | undefined;
        if (!tag.includes(hwpSourceWrapAttribute) && !tag.includes(hwpSourceSpacesAttribute) && text.includes('ColumnDef') &&
            !header && properties.indent < 0 && char.fontFamily === '돋움체' && properties.koreanBreakUnit === 1 &&
            properties.alignment === 'left' && dims.colCount === 1 && c.colSpan === 1 && c.rowSpan === 1 && !c.textDirection &&
            tableProperties.treatAsChar && !tableProperties.cellSpacing && !text.includes(characterScaleProperty)) {
          const grid = px(c.width);
          const available = grid - px(c.paddingLeft + c.paddingRight) - properties.marginLeft - properties.marginRight;
          const address = JSON.stringify([{ controlIndex: control, cellIndex: index, cellParaIndex: cellParagraph - 1 }]);
          const proof = grid <= 10000 && available + properties.indent > 12 &&
            columnDefinitionWrap(doc, section, para, address, splitCellLines.get(key), text, entities(text.replace(/<[^>]*>/g, '')), available);
          if (proof) {
            columnMeasure = grid;
            tag = tag.replace(/>$/, ` ${hwpSourceSpacesAttribute}="true" ${hwpSourceWrapAttribute}="${escape(proof)}">`);
          }
        }
        const wrap = new RegExp(` ${hwpSourceWrapAttribute}="([^"]*)"`).exec(tag);
        const reference = wrap ? parseHwpSourceWrap(entities(wrap[1])) : undefined;
        const outer = columnMeasure ?? authoredCellWidths.get(index);
        const paintedCount = pitches.get(`lines:${key}`);
        // Hangul can end a line inside authored padding spaces. In pre-wrap
        // these hang outside the cell and the next word loses its indent.
        if (reference && outer && paintedCount === 2 && / {12}/.test(text) && !c.textDirection) {
          const ink = splitCellLines.get(key);
          const start = ink?.[1]?.charStart;
          if (start && ink?.[0].charStart === 0 && ink[0].page === ink[1].page) {
            const address = JSON.stringify([{ controlIndex: control, cellIndex: index, cellParaIndex: cellParagraph - 1 }]);
            const literal = Array.from(doc.getTextInCellByPath(section, para, address, 0, 0xffffffff));
            const available = outer - px(c.paddingLeft + c.paddingRight) - properties.marginLeft - properties.marginRight;
            if (available > 8 && start >= 3 && literal.slice(start - 3, start + 6).join('') === ' '.repeat(9))
              tag = tag.replace(/>$/, ` data-hwp-space-break="${start} ${available}">`);
          }
        }
        // In older files with no stored line segments, the point query
        // reports one line even for a painted hanging paragraph.
        const fitCount = paddedGrid && properties.indent < 0 && cellLineOptions.lines === 1 &&
          paintedCount && paintedCount > 1 && paintedCount <= 6 && !pitches.has(`cross-page:${key}`) &&
          !JSON.parse(doc.getParagraphLineMetrics(section, para, JSON.stringify([
            { controlIndex: control, cellIndex: index, cellParaIndex: cellParagraph - 1 }]))).stored
          ? paintedCount : cellLineOptions.lines;
        // Even on an unbroken sheet, DirectWrite can push the last glyph
        // of a centred column label to a second line. Reuse the measured
        // fit only when the HWP cell and its painted text agree on one line.
        const shortLabel = windowsMetrics && outer && outer <= 128 && fitCount === 1 && paintedCount === 1 &&
          c.rowSpan === 1 && c.colSpan === 1 && !properties.indent && !pitches.has('cross-page:' + key) &&
          /text-align:\s*center/.test(tag) && /letter-spacing:\s*-/.test(text);
        // A one-line floating Word grid can return as autofit. Its
        // collapsed outline still consumes space even on a single sheet.
        const measuredLabel = measured && outer && fitCount === 1 && paintedCount === 1 &&
          !properties.indent && c.rowSpan === 1 && c.colSpan === 1 && !pitches.has('cross-page:' + key) &&
          /\p{Script=Latin}{2}/u.test(text.replace(/<[^>]+>/g, ''));
        if (outer && paintedCount === 1 && !c.textDirection && text.includes('data-image-floating') &&
            !/<(?:br|svg|table)\b/i.test(text) && !pitches.has(`cross-page:${key}`)) {
          const available = outer - px(c.paddingLeft + c.paddingRight) - properties.marginLeft - properties.marginRight;
          const ink = (pitches.get('ink-right:' + key) ?? 0) - (pitches.get('ink-left:' + key) ?? 0);
          if (ink > 0 && ink <= available)
            tag = tag.replace(/>$/, ` data-hwp-fit-line="${available} 1 ${ink}">`);
        } else if (compactForm && outer && c.rowSpan === 1 && !c.textDirection &&
            pitches.get(`lines:${key}`) === 1 && (c.colSpan > 1 && text.includes(characterScaleProperty) ||
              tableProperties.treatAsChar && !text.includes(characterScaleProperty)) &&
            !properties.indent && !/<(?:br|img|svg|table)\b/i.test(text)) {
          const available = outer - px(c.paddingLeft + c.paddingRight) - properties.marginLeft - properties.marginRight;
          if (available > 0) tag = tag.replace(/>$/, ` data-hwp-fit-line="${available}">`);
        } else if (outer && !c.textDirection && (!header || compactForm || singlePageGrid) && !tableSpaces && cellPages.get(index)?.size === 1 &&
            !/<(?:img|svg|table|br|sup|sub|a)\b|\t|<!--/i.test(text) &&
            (compactForm || paddedGrid || continuedGrid || singlePageGrid || measuredLabel || shortLabel || outer < 60 || dims.rowCount <= 4 ||
              c.colSpan > 1 && paintedCount === 1 && !properties.indent) &&
            fitCount >= 1 && fitCount <= 10 && paintedCount === fitCount) {
          const available = outer - px(c.paddingLeft + c.paddingRight) - properties.marginLeft -
            properties.marginRight + Math.min(0, properties.indent);
          if (available > 8 && available <= outer) {
            let blankFields = '';
            if (windowsMetrics && fitCount === 1 && paintedCount === 1 && !properties.indent &&
                / {6}/.test(text) &&
                !pitches.has('cross-page:' + key)) {
              const start = pitches.get('leading-x:' + key) ?? pitches.get('ink-left:' + key);
              const end = pitches.get('ink-right:' + key);
              const ink = start !== undefined && end !== undefined ? end - start : 0;
              if (ink > available * .5 && ink <= available - 5) blankFields = ' fields ' + ink;
            }
            tag = tag.replace(/>$/, ` data-hwp-fit-line="${available} ${fitCount}${blankFields}">`);
          }
        }
        // A repeated control/cell index in another section can contaminate
        // the painted box query. Recover the measure only when the complete
        // fixed, single-column grid and every stored line agree independently.
        let wrapOuter = outer;
        const recoverFit = windowsMetrics && !tag.includes('data-hwp-fit-line') && char.fontFamily === '돋움체' &&
          !header && properties.indent < 0 && fitCount >= 1 && fitCount <= 10 && !text.includes(characterScaleProperty) &&
          !/<(?:img|svg|table|br|sup|sub|a)\b|\t|<!--/i.test(text);
        if ((wrap && reference || recoverFit) && dims.colCount === 1 && c.colSpan === 1 && c.rowSpan === 1 &&
            tableProperties.treatAsChar && !tableProperties.cellSpacing && !c.textDirection &&
            c.width > 0 && (!outer || Math.abs(outer - px(c.width)) > .1)) {
          const gridWidth = px(c.width);
          const available = gridWidth - px(c.paddingLeft + c.paddingRight) - properties.marginLeft - properties.marginRight;
          try {
            const address = JSON.stringify([{ controlIndex: control, cellIndex: index, cellParaIndex: cellParagraph - 1 }]);
            const recorded = JSON.parse(doc.getParagraphLineMetrics(section, para, address));
            if (recorded.stored && recorded.controlCount === 0 && recorded.lines?.length &&
                recorded.lines.every((line: { width: number }) => Math.abs(line.width - available) < .1)) {
              if (recorded.lines.length === reference?.ends.length) wrapOuter = gridWidth;
              // Windows can add a line even to a one-line hanging entry
              // with no wrap metadata. Fit before reducing row leading.
              const body = available + properties.indent;
              if (recoverFit && recorded.lines.length === fitCount && body > 8 && body <= gridWidth &&
                  (!reference || reference.ends.length === fitCount))
                tag = tag.replace(/>$/, ` data-hwp-fit-line="${body} ${fitCount}">`);
            }
          } catch { /* Without line evidence, keep the previous layout. */ }
        }
        if (wrap && reference && wrapOuter && ((cellPages.get(index)?.size ?? 0) > 0 || wrapOuter !== outer)) {
          const text = wrapOuter - px(c.paddingLeft + c.paddingRight) - properties.marginLeft - properties.marginRight + Math.min(0, properties.indent);
          if (text > 0 && text <= wrapOuter && wrapOuter <= 10000) {
            reference.cellWidth = { outer: wrapOuter, text: Math.round(text * 1000) / 1000 };
            const ink = splitCellLines.get(key);
            if (intactColumnCell && ink && pitch && !header && !c.verticalAlign && !c.textDirection &&
                !c.diagonalSlash && !c.diagonalBackSlash && tableProperties.treatAsChar && tableProperties.pageBreak === 0 &&
                cellParagraph === 1 && final && properties.lineSpacingType === 'Percent' &&
                !properties.spacingBefore && !properties.spacingAfter && !properties.indent && !properties.marginLeft && !properties.marginRight) {
              const literal = doc.getTextInCellByPath(section, para, terminalAddress, 0, 0xffffffff);
              const metrics = JSON.parse(doc.getParagraphLineMetrics(section, para, terminalAddress));
              const proof = witnessHwpCellTopLeading(reference, literal, intactColumnCell, ink, metrics,
                px(c.paddingTop), px(c.paddingBottom), rows[c.row], pitch);
              if (proof) reference.cellTopLeading = proof;
            }
            const endsRow = final && terminalFlowOwnerCells.has(index);
            if ((flowOwnerCells.has(index) || endsRow) && reference.ends.length > 1 && !reference.origin && !reference.nestedHanging) {
              reference.splitCell = true;
              if (endsRow) reference.splitRowEnd = true;
            }
            tag = tag.replace(wrap[0], ` ${hwpSourceWrapAttribute}="${escape(JSON.stringify(reference))}"`);
          }
        }
        const expanded = expandableCells.get(index);
        // HWP can already carry a literal-space wrap on a merged cell.
        // Reuse it only when both the stored lines and the painted row
        // prove the same text, width and breaks as the editable paragraph.
        const mergeTail = c.colSpan > 1 && reference && final && reference.cellWidth &&
          Object.keys(reference).every(k => ['fingerprint', 'ends', 'cellWidth'].includes(k));
        if ((!wrap || mergeTail) && expanded && pitch && !tableSpaces && !header && !properties.spacingBefore && !properties.spacingAfter &&
            !/<(?:a|br|img|svg|table|sup|sub)\b|\bdata-(?:docx-tab|note-reference|document-field)/i.test(text)) {
          const p = cellParagraph - 1;
          const path = JSON.stringify([{ controlIndex: control, cellIndex: index, cellParaIndex: p }]);
          const literal = doc.getTextInCellByPath(section, para, path, 0, 0xffffffff);
          const ink = splitCellLines.get(key);
          if (literal.length <= 2000 && ink && ink.length >= 2 &&
              ink.every(line => line.page === expanded.pageIndex && line.y >= expanded.y - sourceCellBoundsTolerance &&
                line.y + line.h <= expanded.y + expanded.h + sourceCellBoundsTolerance)) {
            const readLines = () => doc.getParagraphLineMetrics(section, para, path);
            const html = '<p>' + text + '</p>';
            const source = c.colSpan > 1 ? preserveHwpColumnLineEnds(html, literal, readLines) :
              preserveHwpSourceSpaces(html, literal, sourceFontRuns(
                doc.getCharShapeRunsInCellByPath(section, para, path, 0, [...literal].length), 0, literal,
                at => JSON.parse(doc.getCellCharPropertiesAtByPath(section, para, path, at))), hwpxFontSpace, readLines);
            const marked = source.match(new RegExp(` ${hwpSourceWrapAttribute}="([^"]*)"`));
            const proof = marked && parseHwpSourceWrap(entities(marked[1]));
            const width = expanded.w - px(c.paddingLeft + c.paddingRight) - properties.marginLeft -
              properties.marginRight + Math.min(0, properties.indent);
            if (proof && (c.colSpan === 1 || proof.columnWidth !== undefined &&
                Math.abs(proof.columnWidth - (width - Math.min(0, properties.indent))) <= sourceCellBoundsTolerance) && width > 0 && width <= expanded.w && expanded.w <= 10000 &&
                proof.ends.length === ink.length &&
                ink.slice(1).every((line, i) => line.charStart !== undefined &&
                  normalizeHwpWrapText(literal.slice(0, line.charStart)).length === proof.ends[i])) {
              const value: HwpSourceWrap = {
                fingerprint: proof.fingerprint, ends: proof.ends, expandedRowHeight: expanded.h,
                cellWidth: { outer: expanded.w, text: Math.round(width * 1000) / 1000 },
                ...(c.colSpan > 1 && { expandedMergedSpan: c.colSpan }),
              };
              if (c.colSpan > 1 && final && cellParagraph <= 256) {
                const stored = JSON.parse(readLines()), last = stored.lines?.at(-1), painted = ink.at(-1)!;
                const remaining = expanded.y + expanded.h - px(c.paddingBottom) - painted.y - painted.h;
                if (stored.stored && !stored.controlCount && last?.spacing > 0 && last.spacing <= 100 &&
                    Math.abs(last.height - painted.h) <= .12 && Math.abs(remaining) <= .12) {
                  const story = Array.from({ length: cellParagraph }, (_, cellParaIndex) => doc.getTextInCellByPath(
                    section, para, JSON.stringify([{ controlIndex: control, cellIndex: index, cellParaIndex }]), 0, 0xffffffff));
                  value.expandedMergedTail = { leading: last.spacing, story: hwpWrapFingerprint(JSON.stringify(story)) };
                }
              }
              const attribute = ` ${hwpSourceWrapAttribute}="${escape(JSON.stringify(value))}"`;
              if (!wrap) tag = tag.replace(/>$/, attribute + '>');
              else if (reference && value.expandedMergedTail && reference.fingerprint === value.fingerprint &&
                  reference.ends.join() === value.ends.join() && reference.cellWidth?.outer === value.cellWidth?.outer &&
                  reference.cellWidth?.text === value.cellWidth?.text)
                tag = tag.replace(new RegExp(` ${hwpSourceWrapAttribute}="[^"]*"`), attribute);
            }
          }
        }
        let compactFaceCell = compactFaceCells.get(index);
        if (!compactFaceCell && centerBorders === 'continuation' && declaredCellBreak && tableProperties.repeatHeader &&
            !header && c.colSpan === 1 && c.rowSpan === 1 && !c.textDirection && !c.diagonalSlash && !c.diagonalBackSlash &&
            properties.indent < 0 && splitCellLines.get(key)?.length) {
          const page = pitches.get(`page:${key}`);
          const box = pageBoxes.find(part => part.pageIndex === page && part.cellIdx === index);
          if (box && sourceBody(box.pageIndex).columns === 1)
            compactFaceCell = { box, position: 'continued' };
        }
        if (compactFaceCell && !tableSpaces &&
            (wrap ? compactFaceCell.position === 'continued' : !tag.includes(hwpSourceWrapAttribute)) &&
            !/<(?:a|img|svg|table|sup|sub)\b|\bdata-(?:docx-tab|note-reference|document-field)/i.test(text)) {
          const proof = sourceHwpCompactCellFace(doc, { section, paragraph: para, control, cell: index, index: cellParagraph - 1 },
            compactFaceCell.box, doc.getCellParagraphCount(section, para, control, index), properties, compactFaceCell.position, () => {
              const page = compactFaceCell.box.pageIndex;
              if (!paintedPages.has(page)) paintedPages.set(page, JSON.parse(doc.getPageTextLayout(page)).runs ?? []);
              return paintedPages.get(page)!;
            }, sourceScaledCells.get(index));
          if (proof && !wrap) tag = tag.replace(/>$/, ` ${hwpSourceWrapAttribute}="${escape(JSON.stringify(proof))}">`);
          else if (proof && wrap && reference) {
            // Keep a richer reference, including a split-cell policy added above.
            if (Object.keys(reference).every(key => ['fingerprint', 'ends', 'cellWidth'].includes(key)) &&
                reference.fingerprint === proof.fingerprint && reference.ends.length === proof.ends.length &&
                reference.ends.every((value, i) => value === proof.ends[i]))
              tag = tag.replace(new RegExp(` ${hwpSourceWrapAttribute}="[^"]*"`),
                ` ${hwpSourceWrapAttribute}="${escape(JSON.stringify(proof))}"`);
          }
        }
        const completeRow = completeExpandedCells.get(index);
        const hanging = -properties.indent;
        if (completeRow && !tableSpaces && !header && pitch && hanging > 0 && properties.alignment === 'justify' &&
            !properties.spacingBefore && !properties.spacingAfter && !properties.marginLeft && !properties.marginRight &&
            tag.includes('&quot;authoredCellFace&quot;') &&
            !/<(?:a|br|img|svg|table|sup|sub)\b|\bdata-(?:docx-tab|note-reference|document-field)/i.test(text)) {
          const path = JSON.stringify([{ controlIndex: control, cellIndex: index, cellParaIndex: cellParagraph - 1 }]);
          const ink = splitCellLines.get(key);
          const width = completeRow.w - px(c.paddingLeft + c.paddingRight);
          if (ink?.length === 2 && ink.every(line => line.page === completeRow.pageIndex &&
              line.y >= completeRow.y - sourceCellBoundsTolerance && line.y + line.h <= completeRow.y + completeRow.h + sourceCellBoundsTolerance) &&
              Math.abs(ink[1].y - ink[0].y - pitch) <= sourceCellBoundsTolerance && hanging < width / 4) {
            const literal = doc.getTextInCellByPath(section, para, path, 0, 0xffffffff);
            const metrics = doc.getParagraphLineMetrics(section, para, path);
            const source = preserveHwpColumnLineEnds('<p>' + text + '</p>', literal, () => metrics);
            const marked = source.match(new RegExp(` ${hwpSourceWrapAttribute}="([^"]*)"`));
            const proof = marked && parseHwpSourceWrap(entities(marked[1]));
            const runs = sourceFontRuns(doc.getCharShapeRunsInCellByPath(section, para, path, 0, [...literal].length), 0,
              literal, at => JSON.parse(doc.getCellCharPropertiesAtByPath(section, para, path, at)));
            const authoredScale = runs[0]?.widths?.[0];
            const previous = tag.match(new RegExp(` ${hwpSourceWrapAttribute}="([^"]*)"`));
            const prior = previous && parseHwpSourceWrap(entities(previous[1]));
            if (previous && prior?.authoredCellFace?.continued && proof?.columnWidth && proof.fingerprint === prior.fingerprint &&
                prior.ends.length === 2 && prior.ends.every((end, i) => end === proof.ends[i]) &&
                Math.abs(prior.authoredCellFace.rowHeight - completeRow.h) <= .1 &&
                Math.abs(prior.authoredCellFace.hanging! - hanging) <= .1 && ink[1].charStart !== undefined &&
                proof.ends.length === 2 && proof.ends[0] === normalizeHwpWrapText(literal.slice(0, ink[1].charStart)).length &&
                proof.ends[0] >= 20 && proof.ends[1] - proof.ends[0] <= 3 &&
                authoredScale && authoredScale >= 90 && authoredScale < 100 &&
                runs.every(run => run.widths?.length === 7 && run.widths.every(scale => scale === authoredScale)) &&
                Math.abs(width - proof.columnWidth) <= sourceCellBoundsTolerance) {
              const value = { ...prior,
                expandedRowHeight: completeRow.h, expandedRowLine: { hanging, pitch, scale: authoredScale } };
              const attribute = ` ${hwpSourceWrapAttribute}="${escape(JSON.stringify(value))}"`;
              tag = tag.replace(previous[0], attribute);
            }
          }
        }
        // The whole-row witness also verifies merged columns within the row.
        const intactWidthRow = intactContinuationGrid && !mergesByRow.has(c.row);
        if (centerBorders === 'continuation' && (declaredCellBreak || intactWidthRow) && tableProperties.repeatHeader &&
            !tableSpaces && !header && (c.colSpan === 1 || intactWidthRow) && c.rowSpan === 1 && c.verticalAlign === 1 &&
            !c.textDirection && !c.diagonalSlash && !c.diagonalBackSlash && properties.indent <= 0 &&
            text.includes(characterScaleProperty) &&
            !/<(?:a|img|svg|table|sup|sub)\b|\bdata-(?:docx-tab|note-reference|document-field)/i.test(text)) {
          const lines = splitCellLines.get(key), page = lines?.[0]?.page;
          const box = page === undefined || !lines?.every(line => line.page === page) ? undefined :
            pageBoxes.find(part => part.pageIndex === page && part.cellIdx === index);
          if (box && sourceBody(box.pageIndex).columns === 1) {
            const pair = intactWidthRow ? pairedWidths(c, box) : undefined;
            const proof = pair?.[cellParagraph - 1] ?? sourceHwpCompactCellFace(doc,
              { section, paragraph: para, control, cell: index, index: cellParagraph - 1 },
              box, doc.getCellParagraphCount(section,para,control,index), properties,
              intactWidthRow ? { intactColumns: c.colSpan } : 'scaledContinuation', () => readCellPaint(box.pageIndex));
            const marked = tag.match(new RegExp(` ${hwpSourceWrapAttribute}="([^"]*)"`));
            const prior = marked && parseHwpSourceWrap(entities(marked[1]));
            if (proof && (!marked || prior?.fingerprint === proof.fingerprint &&
                prior.ends.length === proof.ends.length && prior.ends.every((end,i) => end === proof.ends[i]))) {
              const fallback = proof.cellWidthFallback;
              const expanded = completeExpandedCells.get(index);
              // For an intact two-line paragraph, the stored pitch, last em
              // and authored cell margins independently account for the painted height.
              const growsNaturally = expanded && fallback && !fallback.intactRow && !fallback.hardBreak &&
                fallback.hanging > 0 && proof.ends.length === 2 && proof.cellWidth && c.colSpan === 1 &&
                doc.getCellParagraphCount(section, para, control, index) === 1 &&
                Math.abs(expanded.h - px(c.paddingTop + c.paddingBottom) - fallback.pitch - fallback.size) <= sourceCellBoundsTolerance &&
                Math.abs(expanded.w - px(c.paddingLeft + c.paddingRight) - proof.cellWidth.text) <= sourceCellBoundsTolerance;
              const value = { ...proof, ...prior, cellWidthFallback: growsNaturally ? { ...fallback,
                intactRow: { height: expanded.h, columns: c.colSpan, textWidth: proof.cellWidth!.text } } : fallback };
              const serialized = JSON.stringify(value);
              if (parseHwpSourceWrap(serialized)) {
                const attribute = ` ${hwpSourceWrapAttribute}="${escape(serialized)}"`;
                tag = marked ? tag.replace(marked[0],attribute) : tag.replace(/>$/,attribute + '>');
              }
            }
          }
        }
        if (!tag.includes(hwpSourceWrapAttribute) && !header && declaredCellBreak && tableProperties.repeatHeader &&
            !tableProperties.allowOverlap && !tableProperties.cellSpacing && !tableProperties.hasCaption &&
            c.colSpan === 1 && c.rowSpan === 1 && !c.textDirection && !c.diagonalSlash && !c.diagonalBackSlash &&
            cellPages.get(index)?.size === 1 && properties.alignment === 'justify' && text.includes(characterScaleProperty)) {
          if (!mixedIndentProofs.has(index)) {
            const count = doc.getCellParagraphCount(section, para, control, index);
            const box = boxesByRow.get(c.row)?.find(part => part.cellIdx === index);
            const proof = count >= 2 && count <= 12 && box && sourceBody(box.pageIndex).columns === 1 &&
              Math.abs(box.h - px(c.height)) <= sourceCellBoundsTolerance &&
              Math.abs(box.w - px(c.width)) <= sourceCellBoundsTolerance
              ? sourceMixedIndentCellLines(doc, section, para, control, index, box,
                { left: px(c.paddingLeft), right: px(c.paddingRight), top: px(c.paddingTop), bottom: px(c.paddingBottom) },
                count, readCellPaint(box.pageIndex)) : undefined;
            mixedIndentProofs.set(index, proof);
          }
          const proof = mixedIndentProofs.get(index)?.[cellParagraph - 1];
          if (proof) tag = tag.replace(/>$/, ` ${hwpSourceWrapAttribute}="${escape(JSON.stringify(proof))}">`);
        }
        const alignedLeft = properties.alignment === 'left' && !properties.indent &&
          !c.borderLeft?.type && !c.borderRight?.type && !c.borderTop?.type && !c.borderBottom?.type &&
          cellPages.get(index)?.size === 1 && tableProperties.pageBreak === 1 && !tableProperties.hasCaption &&
          tableProperties.textWrap === 'TopAndBottom' && c.paddingLeft === c.paddingRight && c.paddingLeft > 0;
        // Match the complete line to its own fragment or to an authored
        // one-line row beside an empty vertical merge.
        if (!tag.includes(hwpSourceWrapAttribute) && !header && tableProperties.repeatHeader &&
            !tableProperties.treatAsChar && !tableProperties.allowOverlap && !tableProperties.cellSpacing &&
            (alignedLeft || (cellPages.get(index)?.size ?? 0) > 1 || centeredLinesBesideMerge.has(c.row)) &&
            c.rowSpan === 1 && c.colSpan === 1 && !c.textDirection && !c.diagonalSlash && !c.diagonalBackSlash &&
            (alignedLeft || properties.alignment === 'justify') && (properties.indent ?? 0) <= 0 && !properties.marginLeft && !properties.marginRight &&
            properties.headType === 'None' && !properties.tabStops?.length && text.includes(characterScaleProperty)) {
          const lines = splitCellLines.get(key), page = lines?.length === 1 ? lines[0].page : undefined;
          const box = page !== undefined && sourceBody(page).columns === 1
            ? boxesByRow.get(c.row)?.find(part => part.cellIdx === index && part.pageIndex === page) : undefined;
          if (box) {
            const proof = sourceJustifiedCellRuns(doc, [section, para, control, index, cellParagraph - 1],
              box, px(c.paddingLeft), px(c.paddingRight), readCellPaint(box.pageIndex), properties.indent, alignedLeft);
            if (proof) tag = tag.replace(/>$/, ` ${hwpSourceWrapAttribute}="${escape(JSON.stringify(proof))}">`);
          }
        }
        if (!wrap && !header && intactColumnCell && intactColumnCell.cellIdx === index &&
            !c.textDirection && !c.diagonalSlash && !c.diagonalBackSlash && properties.alignment === 'justify' &&
            !/<(?:a|br|img|svg|table|sup|sub)\b|\bdata-(?:docx-tab|note-reference|document-field)/i.test(text)) {
          const path = [{ controlIndex: control, cellIndex: index, cellParaIndex: cellParagraph - 1 }];
          const visible = splitCellLines.get(key);
          const stories = doc.getCellParagraphCount(section, para, control, index);
          const singleStory = cellParagraph === 1 && final && stories === 1;
          let observedStories = singleStory ? 1 : 0;
          let tracked: ReturnType<typeof restoreUniformLatinMetrics>;
          const indentedLead = cellParagraph === 1 && stories === 2 && properties.indent > 0;
          if (visible && visible.length > 2 && (singleStory || stories >= 2 && stories <= 8 && !final) &&
              tableProperties.treatAsChar && (!properties.indent || indentedLead) && !properties.marginLeft && !properties.marginRight &&
              !properties.spacingBefore && !/<\/?(?!span\b)[a-z]/i.test(text)) {
            const address = JSON.stringify(path);
            const literal = doc.getTextInCellByPath(section, para, address, 0, 0xffffffff);
            if (literal.length <= 1024 && /^[ -~\u00a0\u2007\u2010-\u201f\u2026]+$/.test(literal)) {
              const runs = sourceFontRuns(doc.getCharShapeRunsInCellByPath(section, para, address, 0, literal.length),
                0, literal, at => JSON.parse(doc.getCellCharPropertiesAtByPath(section, para, address, at)), undefined, true);
              if (runs.length === 1) {
                tracked = restoreUniformLatinMetrics('<p>' + text + '</p>', literal, runs[0]);
                if (tracked) observedStories = stories;
              }
            }
          }
          const reference = sourceColumnCellWrap(doc, section, para, path, visible, intactColumnCell, observedStories);
          if (reference) {
            if (!indentedLead)
              tag = tag.replace(/>$/, ' ' + hwpSourceWrapAttribute + '="' + escape(JSON.stringify(reference)) + '">');
            if (tracked) {
              tag = tag.replace(/>$/, ' data-hwp-run-repair="' + (runRepairs.push(tracked.html.slice(3, -4)) - 1) + '">');
              // The complete source story verifies the physical advance
              // at the authored font. Future edits can still rescale it.
              if (singleStory && reference.columnCellPitch)
                paragraphCssValue = cellParagraphCss(properties, char, {
                  ...cellLineOptions, pitch: reference.columnCellPitch, linePolicyFont: tracked.size * 4 / 3,
                });
              // A verified gap in the same intact cell is the distance
              // beyond the last line's advance, before its short sibling.
              const last = visible?.at(-1), advance = reference.columnCellPitch;
              if (indentedLead && last && advance && properties.spacingAfter > 0) {
                const next = splitCellLines.get([section, para, control, index, 1].join(':'));
                const sibling = JSON.parse(doc.getCellParaPropertiesAt(section, para, control, index, 1));
                const authored = properties.spacingAfter / 2;
                const observed = next?.[0] && next[0].y - last.y - advance;
                if (next?.length === 1 && next[0].page === last.page && !sibling.spacingBefore &&
                    authored <= advance && observed !== undefined && Math.abs(observed - authored) <= sourceCellBoundsTolerance)
                  paragraphCssValue += 'margin-bottom:' + Math.round(authored * 15) / 15 + 'px;';
              }
            }
          }
        }
        // A fallback can widen punctuation in a short centred label. Keep
        // one-line evidence only if the stored and painted line agree.
        if (char.fontFamily === '맑은 고딕' && outer && outer <= 240 && c.rowSpan === 1 && c.colSpan === 1 &&
            final && !tag.includes(hwpSourceWrapAttribute) && !c.textDirection &&
            properties.alignment === 'center' && !properties.indent && !properties.marginLeft && !properties.marginRight &&
            paintedCount === 1 && fitCount === 1 && !pitches.has('cross-page:' + key) &&
            text.includes('·') && !/<(?:a|img|svg|br|sup|sub|table)\b/i.test(text)) {
          const label = hwpRunText(text), available = outer - px(c.paddingLeft + c.paddingRight);
          if (available > 8 && available <= outer && /^[가-힣\d· ()]{3,36}$/u.test(label) && /[가-힣]/.test(label)) {
            const address = JSON.stringify([{ controlIndex: control, cellIndex: index, cellParaIndex: cellParagraph - 1 }]);
            const original = JSON.parse(doc.getParagraphLineMetrics(section, para, address));
            const ink = splitCellLines.get(key);
            if (original.stored && !original.controlCount && original.lines?.length === 1 && ink?.length === 1 &&
                Math.abs(original.lines[0].width - available) < sourceCellBoundsTolerance) {
              const shape = { fingerprint: hwpWrapFingerprint(label), ends: [normalizeHwpWrapText(label).length],
                cellWidth: { outer, text: Math.round(available * 1000) / 1000 } };
              tag = tag.replace(/>$/, ' ' + hwpSourceWrapAttribute + '="' + escape(JSON.stringify(shape)) + '">');
            }
          }
        }
        // A small centred label can have an unscaled separator between
        // two compressed runs. Preserve the witness for just this line.
        if (outer && outer <= 256 && c.rowSpan === 1 && c.colSpan === 1 && cellParagraph === 1 && final &&
            fitCount === 1 && paintedCount === 1 && !pitches.has('cross-page:' + key) &&
            !tag.includes(hwpSourceWrapAttribute) && !c.textDirection && properties.alignment === 'center' &&
            !properties.indent && !properties.marginLeft && !properties.marginRight && text.includes(characterScaleProperty)) {
          const label = hwpRunText(text);
          const width = outer - px(c.paddingLeft + c.paddingRight);
          if (width > 8 && label.length <= 24 && /^[가-힣]+[·ㆍ][가-힣]+$/u.test(label)) {
            const shape = { fingerprint: hwpWrapFingerprint(label), ends: [normalizeHwpWrapText(label).length],
              cellWidth: { outer, text: Math.round(width * 1000) / 1000 } };
            tag = tag.replace(/>$/, ` ${hwpSourceWrapAttribute}="${escape(JSON.stringify(shape))}">`);
          }
        }
        const expression = c.rowSpan === 2 && properties.alignment === 'center' && paintedCount === 1 &&
          !properties.spacingAfter && !properties.spacingBefore && !/<(?:img|svg|table|br|sup|sub|a)\b/i.test(text) &&
          hwpShortCellExpression(hwpRunText(text));
        if (!wrap && outer && !header && tableProperties.treatAsChar && tableProperties.pageBreak === 0 &&
          !tableProperties.hasCaption && (c.rowSpan === 1 || expression) && c.colSpan === 1 && cellParagraph === 1 && final &&
          !c.textDirection && !c.diagonalSlash && !c.diagonalBackSlash && !properties.indent &&
          !properties.marginLeft && !properties.marginRight && cellPages.get(index)?.size === 1) {
          const ink = splitCellLines.get(key);
          const width = outer - px(c.paddingLeft + c.paddingRight);
          if (ink?.length === 1 && ink[0].shortLabelInk && width >= ink[0].shortLabelInk - .05 &&
              width - ink[0].shortLabelInk <= (expression ? 2 : 1)) {
            const address = JSON.stringify([{ controlIndex: control, cellIndex: index, cellParaIndex: 0 }]);
            const lines = JSON.parse(doc.getParagraphLineMetrics(section, para, address));
            const word = doc.getTextInCellByPath(section, para, address, 0, 0xffffffff);
            if (lines.stored && !lines.controlCount && lines.lines?.length === 1 &&
                (expression ? hwpShortCellExpression(word) && word === hwpRunText(text) : hwpShortCellLabel(word)) &&
                Math.abs(lines.lines[0].width - width) <= .12) {
              const shape = { fingerprint: hwpWrapFingerprint(word), ends: [word.length],
                cellWidth: { outer, text: Math.round(width * 1000) / 1000 } };
              tag = tag.replace(/>$/, ` ${hwpSourceWrapAttribute}="${escape(JSON.stringify(shape))}">`);
            }
          }
        }
        if (!tag.includes(hwpSourceWrapAttribute) && header && c.isHeader && c.row === 0 && tableProperties.repeatHeader &&
            tableProperties.pageBreak === 1 && !tableProperties.treatAsChar && !tableProperties.allowOverlap &&
            tableProperties.textWrap === 'TopAndBottom' &&
            !tableProperties.cellSpacing && !tableProperties.hasCaption && c.verticalAlign === 1 &&
            c.rowSpan === 1 && c.colSpan === 1 && !c.textDirection && !c.diagonalSlash && !c.diagonalBackSlash &&
            cellParagraph === 1 && final && properties.alignment === 'center' &&
            !properties.indent && !properties.marginLeft && !properties.marginRight) {
          const boxes = pageBoxes.filter(box => box.cellIdx === index), first = boxes[0];
          if (boxes.length > 1 && boxes.every(box => Math.abs(box.w - first.w) <= sourceCellBoundsTolerance &&
              Math.abs(box.h - first.h) <= sourceCellBoundsTolerance)) {
            let proof: HwpSourceWrap | undefined;
            const sameHeader = boxes.every(box => {
              const body = sourceBody(box.pageIndex);
              if (body.columns !== 1 || box.y < body.top - .1 || box.y + box.h > body.bottom + .1) return false;
              if (!paintedPages.has(box.pageIndex)) paintedPages.set(box.pageIndex, JSON.parse(doc.getPageTextLayout(box.pageIndex)).runs ?? []);
              const line = sourceCellCaptionLine(doc,section,para,control,index,box,px(c.paddingLeft),px(c.paddingRight),
                paintedPages.get(box.pageIndex)!,true);
              if (!line || proof && proof.fingerprint !== line.fingerprint) return false;
              proof ??= line;
              return true;
            });
            if (sameHeader && proof) tag = tag.replace(/>$/, ` ${hwpSourceWrapAttribute}="${escape(JSON.stringify(proof))}">`);
          }
        }
        if (!tag.includes(hwpSourceWrapAttribute) && outer && !header && tableProperties.treatAsChar &&
            tableProperties.pageBreak === 0 && !tableProperties.hasCaption && !tableProperties.allowOverlap &&
            c.rowSpan === 1 && c.colSpan === 1 && !c.textDirection && !c.diagonalSlash && !c.diagonalBackSlash &&
            cellParagraph === 2 && final && !properties.indent && !properties.marginLeft && !properties.marginRight &&
            cellPages.get(index)?.size === 1) {
          try {
            const box = pageBoxes.find(box => box.cellIdx === index);
            const ink = splitCellLines.get(key);
            if (box && ink?.length === 1 && ink[0].page === box.pageIndex) {
              const page = box.pageIndex;
              if (!paintedPages.has(page)) paintedPages.set(page, JSON.parse(doc.getPageTextLayout(page)).runs ?? []);
              const proof = sourceCellCaptionLine(doc, section, para, control, index, box,
                px(c.paddingLeft), px(c.paddingRight), paintedPages.get(page)!);
              if (proof) tag = tag.replace(/>$/, ` ${hwpSourceWrapAttribute}="${escape(JSON.stringify(proof))}">`);
            }
          } catch { /* Invalid optional ink evidence keeps the normal cell layout. */ }
        }
        if (!tag.includes(hwpSourceWrapAttribute) && text.includes(characterScaleProperty) && outer && !header &&
          tableProperties.treatAsChar && !tableProperties.hasCaption && c.rowSpan === 1 && c.colSpan === 1 &&
          cellParagraph === 1 && final && !c.textDirection && !c.diagonalSlash && !c.diagonalBackSlash &&
          properties.indent <= 0 && !properties.marginLeft && !properties.marginRight && cellPages.get(index)?.size === 1) {
          const line = splitCellLines.get(key);
          if (line?.length === 1) {
            const page = line[0].page;
            if (!paintedPages.has(page)) paintedPages.set(page, JSON.parse(doc.getPageTextLayout(page)).runs ?? []);
            const reference = sourceScaledCellRun(doc, section, para, control, index, outer,
              outer - px(c.paddingLeft + c.paddingRight), line[0], paintedPages.get(page)!);
            if (reference) tag = tag.replace(/>$/, ` ${hwpSourceWrapAttribute}="${escape(JSON.stringify(reference))}">`);
          }
        }
        if (outer && !header && cellPages.get(index)?.size === 1 && c.rowSpan === 1 && c.colSpan === 1 &&
            !c.textDirection && !c.diagonalSlash && !c.diagonalBackSlash && properties.alignment === 'left' &&
            !properties.marginLeft && !properties.marginRight && properties.indent < 0 && text.includes(characterScaleProperty) &&
            doc.getCellParagraphCount(section, para, control, index) > 1) {
          const box = pageBoxes.find(b => b.cellIdx === index);
          const existing = tag.match(new RegExp(` ${hwpSourceWrapAttribute}="([^"]*)"`));
          const base = existing && parseHwpSourceWrap(entities(existing[1]));
          if (box && Math.abs(box.h - px(c.height)) <= sourceCellBoundsTolerance &&
              (!existing || base && Object.keys(base).every(k => ['fingerprint', 'ends', 'cellWidth'].includes(k)))) {
            const proof = sourcePaintedHangingLines(doc, section, para, control, index, cellParagraph - 1, box,
              px(c.paddingLeft), px(c.paddingRight), -properties.indent, readCellPaint(box.pageIndex));
            if (proof && (!base || base.fingerprint === proof.fingerprint && base.ends.length === proof.ends.length &&
                base.ends.every((end, i) => end === proof.ends[i]))) {
              const attribute = ` ${hwpSourceWrapAttribute}="${escape(JSON.stringify(proof))}"`;
              tag = existing ? tag.replace(existing[0], attribute) : tag.replace(/>$/, attribute + '>');
            }
          }
        }
        if (!tag.includes(hwpSourceWrapAttribute) && !header && tableProperties.repeatHeader && !tableProperties.cellSpacing &&
            c.colSpan === 1 && !c.textDirection && !c.diagonalSlash && !c.diagonalBackSlash && cellParagraph === 1 && final &&
            (properties.alignment === 'left' || properties.alignment === 'justify') && properties.indent < 0 &&
            !properties.marginLeft && !properties.marginRight && !properties.tabStops?.length &&
            text.includes(characterScaleProperty) && /<br\b/i.test(text) && cellPages.get(index)?.size === 1) {
          const box = boxesByRow.get(c.row)?.find(part => part.cellIdx === index);
          if (box) {
            const proof = sourcePaintedHangingLines(doc, section, para, control, index, 0, box, px(c.paddingLeft),
              px(c.paddingRight), -properties.indent, readCellPaint(box.pageIndex), true);
            if (proof) tag = tag.replace(/>$/, ` ${hwpSourceWrapAttribute}="${escape(JSON.stringify(proof))}">`);
          }
        }
        const predecessor = measuredMergePredecessors.get(index);
        // Binary imports may already have a width-only hint. Upgrade
        // only if the painted runs prove the same characters and breaks.
        if (measuredRepeatedGrid && !header && (!tag.includes(hwpSourceWrapAttribute) || interiorOverhang?.overhang?.merged) &&
            c.rowSpan === 1 && !c.textDirection && !c.diagonalSlash && !c.diagonalBackSlash &&
            c.paddingLeft === c.paddingRight && properties.alignment === 'justify' && (properties.indent ?? 0) <= 0 &&
            !properties.marginLeft && !properties.marginRight && !properties.tabStops?.length && properties.headType === 'None' &&
            text.includes(characterScaleProperty) && !/<(?:a|br|img|svg|table|sup|sub)\b/i.test(text)) {
          const visible = splitCellLines.get(key);
          const boxes = boxesByRow.get(c.row)?.filter(box => box.cellIdx === index);
          if (boxes?.length && visible?.length && boxes.every(box => sourceBody(box.pageIndex).columns === 1)) {
            const story = cellParagraph - 1;
            const nextPage = splitCellLines.get(`${section}:${para}:${control}:${index}:${story + 1}`)?.[0]?.page;
            const proof = sourceCellInk(doc,[section,para,control,index,story],boxes,visible,px(c.paddingLeft),
              properties.indent ?? 0,page => paragraphPaint(page,index,story),
              nextPage !== undefined && pitch ? { nextPage, pitch, bottomPadding: px(c.paddingBottom) } : undefined);
            if (proof) {
              const existing = tag.match(new RegExp(` ${hwpSourceWrapAttribute}="([^"]*)"`));
              const base = existing && parseHwpSourceWrap(entities(existing[1]));
              const attribute = ` ${hwpSourceWrapAttribute}="${escape(JSON.stringify(proof))}"`;
              if (!existing) tag = tag.replace(/>$/, attribute + '>');
              else if (base && base.cellWidth && Object.keys(base).every(k => ['fingerprint', 'ends', 'cellWidth'].includes(k)) &&
                base.fingerprint === proof.fingerprint && base.ends.length === proof.ends.length &&
                base.ends.every((end, i) => end === proof.ends[i])) tag = tag.replace(existing[0], attribute);
            }
          }
        }
        if (predecessor && !tag.includes(hwpSourceWrapAttribute) && properties.alignment === 'left' &&
            properties.indent < 0 && !properties.marginLeft && !properties.marginRight && text.includes(characterScaleProperty)) {
          const proof = sourceHangingCellLine(doc, section, para, control, index, cellParagraph - 1, predecessor,
            px(c.paddingLeft), px(c.paddingRight), -properties.indent, readCellPaint(predecessor.pageIndex));
          if (proof) tag = tag.replace(/>$/, ` ${hwpSourceWrapAttribute}="${escape(JSON.stringify(proof))}">`);
        }
        if (!tag.includes(hwpSourceWrapAttribute) && outer && !header && char.fontFamily === hwpScaledCellFace &&
            text.includes(characterScaleProperty) && dims.rowCount === 1 && dims.cellCount === dims.colCount &&
            tableProperties.treatAsChar && !tableProperties.hasCaption && !tableProperties.allowOverlap && !tableProperties.cellSpacing &&
            c.rowSpan === 1 && c.colSpan === 1 && cellParagraph === 1 && final && !c.textDirection &&
            !c.diagonalSlash && !c.diagonalBackSlash && !properties.indent &&
            !properties.marginLeft && !properties.marginRight && cellPages.get(index)?.size === 1) {
          try {
            const box = pageBoxes.find(box => box.cellIdx === index);
            if (box) {
              const page = box.pageIndex;
              if (!paintedPages.has(page)) paintedPages.set(page, JSON.parse(doc.getPageTextLayout(page)).runs ?? []);
              const proof = sourceScaledCellLine(doc, section, para, control, index, box,
                px(c.paddingLeft), px(c.paddingRight), px(c.height), paintedPages.get(page)!);
              if (proof) tag = tag.replace(/>$/, ` ${hwpSourceWrapAttribute}="${escape(JSON.stringify(proof))}">`);
            }
          } catch { /* Invalid optional ink evidence keeps the normal cell layout. */ }
        }
        if (!tag.includes(hwpSourceWrapAttribute) && outer && !header && !tableSpaces &&
            !c.textDirection && c.rowSpan === 1 && c.colSpan === 1 && !c.diagonalSlash && !c.diagonalBackSlash &&
            !tableProperties.cellSpacing && cellPages.get(index)?.size === 1 && !pitches.has('cross-page:' + key) &&
            (properties.alignment === 'left' || properties.alignment === 'justify') &&
            !/<(?:br|img|svg|table|a|sub|sup)\b|\t|<!--/i.test(text)) {
          try {
            const path = JSON.stringify([{ controlIndex: control, cellIndex: index, cellParaIndex: cellParagraph - 1 }]);
            const proof = fixedHwpCellWrap(JSON.parse(doc.getParagraphLineMetrics(section, para, path)),
              () => doc.getTextInCellByPath(section, para, path, 0, 0xffffffff), outer);
            if (proof && (fixedText ??= fixedGridFits()))
              tag = tag.replace(/>$/, ' ' + hwpSourceWrapAttribute + '="' + escape(proof) + '">');
          } catch { /* Optional line evidence must not alter normal cell formatting. */ }
        }
        const margins = nestedParagraphMargins && sourceIndex !== undefined && nestedParagraphMargins.get(Number(sourceIndex));
        if (margins && !tableSpaces) {
          if (margins.before && margins.before === Number(properties.spacingBefore) / 2) paragraphCssValue += `margin-top:${margins.before}px;`;
          if (margins.after && margins.after === Number(properties.spacingAfter) / 2) paragraphCssValue += `margin-bottom:${margins.after}px;`;
        }
        const gap = final && !header && !tableSpaces && !mixed && !properties.spacingBefore && !properties.spacingAfter &&
          !c.textDirection && cellParagraph >= 2 && !entities(text.replace(/<[^>]*>/g, '')).trim()
          ? finalGridGap(doc, section, para, control, index, cellParagraph - 1, px(c.width)) : undefined;
        const leading = gap ? 'margin-top:' + gap + 'px;' : '';
        const formatted = paragraphAutoSpace(cssStyle(tag, paragraphCssValue + leading + (tableSpaces ? 'line-height:0.1pt;' : mixed)), properties);
        // The fixed advance is between baselines. A merged cell's only
        // line can be shorter than that advance, and the measured row
        // can be too shallow to carry an extra strut. At this point the
        // terminal policy is still CSS, before the HTML reader lifts it.
        if (properties.lineSpacingType === 'Fixed' && formatted.includes('--hwp-cell-line:') &&
            final && cellParagraph === 1 && !c.textDirection && c.colSpan > 1 && c.rowSpan === 1 &&
            !properties.spacingBefore && !properties.spacingAfter && cellPages.get(index)?.size === 1) {
          const box = pageBoxes.find(b => b.cellIdx === index);
          if (box && box.h + .2 < properties.lineSpacing + px(c.paddingTop + c.paddingBottom)) return formatted;
        }
        return absoluteLine(formatted, properties, readShape);
      } catch { return tag; }
    }
    if (tag === '</td>') {
      // The nested table already occupies the sole native cell line. Its own
      // leading is on the table; DOCX supplies the required terminal carrier.
      // An actual empty source paragraph is handled by the paragraph path.
      const occupied = cellParagraph || hasOnlyTableLine(html.slice(cellStart, offset).trim());
      return `${occupied ? '' : absoluteLine(paragraphAutoSpace(`<p style="${paragraphStyle}">`, paragraphProperties), paragraphProperties, readShape) + '</p>'}</${header ? 'th' : 'td'}>`;
    }
    if (/^<tr\b/.test(tag)) {
      if (continuationRows.has(row)) tag = tag.replace(/>$/, ' data-row-split="allow">');
      if (declaredCellBreak && tableProperties.repeatHeader && !tableProperties.hasCaption &&
          !tableProperties.allowOverlap && !tableProperties.cellSpacing && !mergesByRow.has(row) &&
          !automaticRows.has(row) && tableProperties.textWrap === 'TopAndBottom') {
        const split = (row === followRow && followMinimum) || sourceMinimum(row, !!(firstTableFragment || firstTableOverhang));
        if (split) tag = tag.replace(/>$/, ` data-hwp-split-row-minimum="${escape(JSON.stringify(split))}">`);
      }
      if (observedSplitRows.has(row)) tag = tag.replace(/>$/, ' data-hwp-row-continued="true">');
      if (intactCenteredRows.has(row)) tag = tag.replace(/>$/, ' data-hwp-row-intact="true">');
      const intactTop = intactTopRows.get(row);
      if (intactTop) tag = tag.replace(/>$/, ` ${hwpIntactRowAttribute}="${escape(JSON.stringify(intactTop))}">`);
      const reserve = rowReserves.get(row);
      if (reserve !== undefined) tag = tag.replace(/>$/, ` data-hwp-row-reserve="1 ${rows[row]} ${reserve}">`);
      const tailHeight = mergeTailHeights.get(row);
      if (tailHeight !== undefined && reserve === undefined)
        tag = tag.replace(/>$/, ` data-hwp-row-reserve="5 ${rows[row]} ${tailHeight}">`);
      const continued = continuedReserves.get(row);
      if (continued) tag = tag.replace(/>$/, ` data-hwp-row-reserve="4 ${rows[row]} ${continued.observed} ${continued.headHeight}">`);
      if (row === 0 && observedContainerHeight !== undefined)
        tag = tag.replace(/>$/, ` data-hwp-row-reserve="2 ${rows[row]} ${observedContainerHeight}">`);
      else if (row === 0 && inlineStrokeHeight !== undefined)
        tag = tag.replace(/>$/, ` data-hwp-row-reserve="3 ${rows[row]} ${inlineStrokeHeight}">`);
      tag = tag.replace(/>$/, ' data-hwp-grid-row="true">');
      const minimum = paintedRows.get(row) ?? rows[row] ?? 1;
      const height = automaticRows.has(row) ? 'auto' : `${compactContinuation && !storedRepeatMinimum && !paintedRows.has(row) ? Math.max(1, minimum - 1) : minimum}px`;
      row++;
      return style(tag, `height:${height};`);
    }
    if (!/^<td\b/.test(tag)) return tag;
    const c = cells[cellIndex++]; if (!c) return tag;
    cellParagraph = 0; cellStart = offset + tag.length; header = !!c.isHeader && !!tableProperties.repeatHeader || repeatEntireRow && c.row === 0;
    // CELL permits a continuing vertical merge after preceding edits move
    // a formerly single-page cell to a new boundary. Other policies need
    // observed source continuation before crossing that merged boundary.
    if (!header && c.rowSpan > 1 && (declaredCellBreak || (cellPages.get(c.index)?.size ?? 0) > 1))
      tag = tag.replace(/>$/, ' data-cell-split="allow">');
    try { paragraphProperties = JSON.parse(doc.getCellParaPropertiesAt(section, para, control, c.index, 0)); paragraphStyle = paragraphCss(paragraphProperties, JSON.parse(doc.getCellCharPropertiesAt(section, para, control, c.index, 0, 0)),
      c.rowSpan === 1 ? px(c.height - c.paddingTop - c.paddingBottom) : undefined, false); }
    catch { paragraphStyle = 'line-height:100%;font-size:10pt;'; paragraphProperties = {}; }
    const centered = centeredLabels.get(c.index);
    if (centered) tag = tag.replace(/>$/, ` ${hwpCenteredCellLabelsAttribute}="${centered}">`);
    const picture = cellRasterFills.get(c.index);
    if (picture) tag = tag.replace(/>$/, ` ${hwpCellRasterFillAttribute}="${picture}">`);
    const width = measured && physicalColumns ? physicalColumns.slice(c.col, c.col + c.colSpan)
      : columns.slice(c.col, c.col + c.colSpan).map(n => Math.max(1, Math.round(n)));
    const borders = hwpCellBorders(c);
    const keep = !!keepCells?.has(c.index);
    if (keep) tag=tag.replace(/>$/, ' data-word-no-wrap-dxa="' + Math.round(c.width / 5) + '">');
    let noWrap = false;
    if (doc.getCellParagraphCount(section, para, control, c.index) === 1) {
      const text = doc.exportSelectionInCellHtml(section, para, control, c.index, 0, 0, 0, 0xffffffff).replace(/<[^>]*>|<!--.*?-->/g, '').trim();
      noWrap = /^\d+[.)]?$/.test(text);
    }
    // TH has app defaults, but resetting them must not overwrite a fill or
    // text style already supplied by the HWP cell. Put defaults first.
    if (header) tag = tag.includes('style="')
      ? tag.replace('style="', 'style="background-color:transparent;color:#000;font-weight:normal;')
      : style(tag, 'background-color:transparent;color:#000;font-weight:normal;');
    const padding = [
      verticalInset(c.paddingTop, header ? undefined : c.borderTop), horizontalInset(c.paddingRight, c.width),
      verticalInset(c.paddingBottom, header ? undefined : c.borderBottom), horizontalInset(c.paddingLeft, c.width),
    ];
    // Column-line replay owns the vertical allowance of a short label.
    // It does not restore horizontal margins inside narrow columns.
    const insets = pageBoxes.length && sourceBody(pageBoxes[0].pageIndex).columns === 1
      ? projectedHwpInsets(c, padding)
      : narrowGrid ? projectedHwpInsets({ paddingLeft: c.paddingLeft, paddingRight: c.paddingRight }, padding)
      : undefined;
    if (insets) tag = tag.replace(/>$/, ` ${hwpCellInsetsAttribute}="${insets}">`);
    return style(tag.replace(/^<td/, header ? '<th' : '<td').replace(/>$/, `${diagonalAttributes(c)}${hwpCompoundBorderAttributes(c)} colwidth="${width.join(',')}">`), `width:${px(c.width)}px;height:${px(c.height)}px;padding:${padding.join('px ')}px;vertical-align:${['top', 'middle', 'bottom'][c.verticalAlign] ?? 'top'};${keep || noWrap ? 'white-space:nowrap;' : ''}${hwpExplicitWhiteFill(c, whiteFills)}${borders}`);
  });
  // A compact form uses the rounded editor grid on its first save.
  // Native export can keep the geometry but lose the stored soft lines.
  // Verify every painted edge again before retaining that same width,
  // without requiring a long cell paragraph to have a single line.
  if (!measured && !fixedMeasure && compactForm && singlePageGrid && measureFlow) {
    const page = JSON.parse(doc.getPageInfo(pageBoxes[0].pageIndex));
    const available = Number(page.columns?.[0]?.width);
    const total = columns.reduce((sum, width) => sum + Math.max(1, Math.round(width)), 0);
    const left = pageBoxes.reduce((x, b) => Math.min(x, b.x), Infinity);
    if (available > 0 && total > available && total <= page.width - page.bodyLeft &&
        left >= 0 && left + total <= page.width && pageBoxes.every(b => b.x + b.w <= page.width + .1) &&
        measuredHwpColumns(cells, dims.colCount, tableProperties.tableWidth, pageBoxes, true))
      fixedMeasure = Math.round(total * 15) + ' ' + Math.round(available * 15);
  }
  if (!measured && !fixedMeasure && physicalColumns && tableProperties.treatAsChar && !tableProperties.hasCaption)
    fixedMeasure = measuredVerticalOverhang(doc, section, para, control, columns, cells, pageBoxes);
  if (fixedMeasure) result = result.replace(/^<table\b/, '<table ' + measuredGridAttribute + '="' + fixedMeasure + '"');
  if (measureFlow && singlePageGrid && !compactInset && !paddedGrid && !columnLabel)
    result = result.replace(/^<table\b/, '<table data-hwp-grid-inset="true"');
  if (nativeGrid) result = result.replace(/^<table\b/, `<table ${hwpNativeGridAttribute}="${nativeGrid}"`);
  return runRepairs.length ? result.replace(/(<p\b[^>]*?) data-hwp-run-repair="(\d+)"([^>]*>)[\s\S]*?(<\/p>)/g,
    (_match, start, index, tail, end) => start + tail + runRepairs[Number(index)] + end) : result;
}

function pageSettings(doc: HwpDocument, section: number, warnings: Set<string>): PageSettings {
  const p: PageDef = JSON.parse(doc.getPageDef(section));
  const letter = Math.abs(p.width - 61200) < 150 && Math.abs(p.height - 79200) < 150;
  const custom = !letter && (Math.abs(p.width - 59528) > 150 || Math.abs(p.height - 84188) > 150);
  const column = JSON.parse(doc.getColumnDef(section));
  const hideEmptyLines = JSON.parse(doc.getSectionDef(section)).hideEmptyLine === true;
  if (hideEmptyLines) warnings.add(emptyLineCompatibilityWarning);
  const page: PageSettings = { size: custom ? 'Custom' : letter ? 'Letter' : 'A4', ...(custom ? { width: mm(p.width), height: mm(p.height) } : {}), orientation: p.landscape ? 'landscape' : 'portrait',
    ...(hideEmptyLines ? { hideEmptyLines: true } : {}),
    ...(column.columnCount > 1 ? { columns: { count: column.columnCount, space: px(column.spacing), balance: column.columnType === 1 } } : {}),
    margin: mm(p.marginLeft), margins: { top: mm(p.marginTop + p.marginHeader), right: mm(p.marginRight), bottom: mm(p.marginBottom + p.marginFooter), left: mm(p.marginLeft) },
    header: '', footer: '', pageNumbers: false, headerDistance: mm(p.marginTop), footerDistance: mm(p.marginBottom), gutter: mm(p.marginGutter) };
  const originalMargins = parseHwpHorizontalMargins([p.marginLeft, p.marginRight]);
  // A value such as 1984 survives the UI's 7.00 mm conversion but not
  // DOCX's 397 twips. Keep it until the user edits the corresponding side.
  if (originalMargins?.some(value => value !== null && (value % 5 !== 0 || hu(mm(value)) !== value))) page.hwpHorizontalMargins = originalMargins;
  for (const isHeader of [true, false]) {
    const hf = JSON.parse(doc.getHeaderFooter(section, isHeader, 0));
    if (hf.exists) {
      page[isHeader ? 'header' : 'footer'] = hf.text ?? '';
    }
  }
  return page;
}

/** The engine's selection HTML intentionally omits controls. Interleave their
 * HTML at the raw paragraph offsets instead of losing tables and pictures. */
// Small, empty nested cells in a floating legend are inline swatches.
// Keep their offsets only when native text on both sides proves the gap.
function legendGaps(doc: HwpDocument, page: number, section: number, para: number, control: number) {
  const info = JSON.parse(doc.getPageInfo(page));
  const runs = JSON.parse(doc.getPageTextLayout(page)).runs.filter((r: any) =>
    r.secIdx === section && r.parentParaIdx === para && r.controlIdx === control && r.cellIdx === 0 &&
    r.cellParaIdx === 0 && r.cellPath?.length === 1);
  if (runs.length < 2 || runs.length > 32 || runs.some((r: any) =>
    typeof r.text !== 'string' || Math.abs(r.y - runs[0].y) > 1)) return '';
  const gaps = [];
  let offset = 0;
  for (let i = 1; i < runs.length; i++) {
    const prior = runs[i - 1];
    offset += prior.text.length;
    const width = runs[i].x - prior.x - prior.w;
    if (width >= 8 && width <= 90) gaps.push(offset, Number(width.toFixed(2)));
  }
  const last = runs[runs.length - 1];
  const right = info.bodyRight - last.x - last.w;
  if (gaps.length && right >= 0 && right < (info.bodyRight - info.bodyLeft) * .1)
    return ` data-hwp-legend="${[Number(right.toFixed(2)), ...gaps].join(' ')}"`;
  return '';
}

export function editableHwp(doc: HwpDocument, onProgress?: HwpProgressReporter, metadata?: HwpLayoutMetadata, noteStory = false, captionDepth = 0, measureFlow = false, windowsMetrics = false): EditableHwp {
  if (metadata?.conversionBlock) throw new Error(metadata.conversionBlock);
  onProgress?.({ label: '문서의 표·그림 구조를 확인하는 중…' });
  const warnings = new Set<string>(metadata?.warnings);
  const styledParagraph = paragraphStyleReader(doc);
  const controls: Control[] = JSON.parse(doc.getControls());
  const splitCellLines = new Map<string, HwpPaintedLine[]>();
  const bodyLines = new Map<string, HwpPaintedLine[]>();
  const pitches = sourceLinePitches(doc, splitCellLines, bodyLines);
  const papers = new Map<number, { top: number; width: number; bottom: number }>();
  function guide(page: number, y: number, height: number, width: number, lines: number) {
    if (!papers.has(page)) {
      const info = JSON.parse(doc.getPageInfo(page));
      papers.set(page, { top: info.marginTop + info.marginHeader, width: info.bodyRight - info.bodyLeft, bottom: info.footerArea?.y });
    }
    const sheet = papers.get(page)!;
    const bottom = lines >= 0 && lines <= 10 && sheet.bottom > sheet.top ? ` data-hwp-body-bottom="${sheet.bottom}"` : '';
    return ` data-hwp-guide="${[page, y, height, width, lines, sheet.top, sheet.width].join(' ')}"` + bottom;
  }
  const columnRunWidths = sourceColumnRuns(doc);
  const joinedColumnMetrics = sourceJoinedColumnMetrics(doc);
  let equations: ReturnType<typeof cellContents> | undefined;
  let parts: ReturnType<typeof serializedParts> | undefined;
  const serialized = () => {
    if (parts) return parts;
    try { return parts = serializedParts(doc); }
    catch { warnings.add('일부 개체의 보조 서식 정보를 읽지 못했습니다. 원본 보기와 비교하세요.'); return parts = {}; }
  };
  const equationMetadata = () => {
    if (!equations) {
      equations = cellContents(doc, serialized());
      if ([...equations.values()].some(value => value.controls.some(c => c.kind === 'fieldBegin' && c.fieldType === 'BOOKMARK')))
        warnings.add('범위 책갈피는 시작 위치의 책갈피로 가져옵니다.');
    }
    return equations;
  };
  const whiteFills = opaqueWhiteCellFills(serialized()['Contents/header.xml']);
  const captionDefinitions = tableCaptionDefinitions(serialized());
  if (captionDefinitions.length && captionDepth >= 8) throw Error('표 캡션이 너무 깊게 중첩되어 안전하게 변환하지 못했습니다.');
  const captionKeys = new Set(captionDefinitions.map(c => c.key));
  const noteStories = noteStory ? { notes: [], warnings: [] } : importHwpNotes(doc, serialized(), noteDoc => editableHwp(noteDoc, undefined, undefined, true));
  for (const warning of noteStories.warnings) warnings.add(warning);
  const noteReference = (control: { noteId?: string }) => {
    const note = noteStories.notes.find(n => n.id === control.noteId);
    if (!note) return;
    const mark = parseHwpFootnoteLayout(note.layout)?.mark;
    return `<span data-note-reference="${note.id}" data-note-kind="${note.kind}" data-note-label="${escape(note.label)}"${mark ? ` ${hwpFootnoteMarkAttribute}="${mark}"` : ''}>${escape(mark ?? note.label)}</span>`;
  };
  const equationHtml = (equation: { script: string; fontSize: number; color: number; width: number; height: number }) => {
    const svg = doc.renderEquationPreview(equation.script, equation.fontSize || 1200, equation.color || 0);
    const width = equation.width > 0 ? px(equation.width) : Number(svg.match(/\bwidth="([\d.]+)"/)?.[1]);
    const height = equation.height > 0 ? px(equation.height) : Number(svg.match(/\bheight="([\d.]+)"/)?.[1]);
    if (!(width > 0 && height > 0)) throw new Error('Empty equation preview');
    warnings.add('수식은 원래 모양의 그림으로 가져옵니다. 수식 명령어는 그림 설명에 보존하지만 수식 자체는 편집할 수 없습니다.');
    return `<img data-inline-image="true" data-hwp-svg="${escape(svg)}" src="data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVQIHWP4z8DwHwAFgAI/ScLbtAAAAABJRU5ErkJggg==" width="${width}" height="${height}" alt="${escape('수식: ' + equation.script)}" />`;
  };
  let controlPositions: Map<string, any> | undefined;
  const ambiguousCellControls = new Set<string>();
  const positionKey = (section: number, para: number, control: number, path: CellPath = []) => `${section}:${para}:${control}:${JSON.stringify(path)}`;
  const bodyShapes = new Map<string, any>();
  const bodyTables = new Map<string, { page: number; type: string; x: number; y: number; h: number; w: number }>();
  const scanSheets = new Map<string, number[]>();
  const controlPosition = (section: number, para: number, control: number, path: CellPath = []) => {
    if (!controlPositions) {
      controlPositions = new Map();
      for (let page = 0; page < doc.pageCount(); page++) {
        const controls = JSON.parse(doc.getPageControlLayout(page)).controls ?? [];
        if (measureFlow && controls.length === 2) {
          const t = controls.find((c: any) => c.type === 'table' && c.stableIndex?.length === 3);
          const pic = controls.find((c: any) => c.type === 'image' && c.cellPath?.length === 1);
          if (t && pic && !pic.headerFooter && !t.headerFooter && pic.parentParaIdx === t.paraIdx &&
              pic.outerTableControlIdx === t.controlIdx && pic.secIdx === t.secIdx &&
              t.cells?.length === 1 && t.rowCount > 1 && t.cells[0].row === t.rowCount - 1 &&
              t.cells[0].colSpan === t.colCount && pic.wrap === 'topAndBottom' &&
              pic.w >= t.w * .9 && pic.h >= 100 && Math.abs(t.h - pic.h) < 16 &&
              !JSON.parse(doc.getPageTextLayout(page)).runs?.some((r: any) => !r.headerFooter && Number.isInteger(r.paraIdx) && r.paraIdx !== 0xffffffff && r.text?.trim())) {
            const key = positionKey(t.secIdx, t.paraIdx, t.controlIdx);
            const sheet = [page, pic.w, pic.h, pic.y];
            // A short boxed title can start an earlier continuation of this
            // same merged cell. Record its actual sheet and dimensions.
            const start = bodyTables.get(key)?.page ?? page;
            for (let i = page - 1; i > start; --i) {
              const parts = JSON.parse(doc.getPageControlLayout(i)).controls ?? [];
              const [grid, ...others] = parts.filter((c: any) => c.type === 'table' && !c.headerFooter);
              if (grid?.stableIndex?.length !== 3 || positionKey(grid.secIdx, grid.paraIdx, grid.controlIdx) !== key ||
                  grid.cells?.length !== 1 || grid.cells[0].row !== t.rowCount - 1 || grid.cells[0].colSpan !== t.colCount) break;
              const labels = others.filter((c: any) => c.rowCount === 1 && c.colCount === 1 &&
                c.y >= grid.y && c.y < grid.y + 8 && c.w < grid.w * .8 && c.h < 60);
              if (labels.length === 1) {
                const label = labels[0];
                sheet.push(i, label.w, label.h);
                if (i === page - 2 && others[0] === label) {
                  const following = JSON.parse(doc.getPageControlLayout(i + 1)).controls ?? [];
                  const [outer, first] = following.filter((c: any) => c.type === 'table' && !c.headerFooter);
                  const body = JSON.parse(doc.getPageTextLayout(i)).runs?.find((r: any) =>
                    r.cellPath?.length === 1 && r.parentParaIdx === t.paraIdx && r.text?.trim());
                  if (outer && first && body && positionKey(outer.secIdx, outer.paraIdx, outer.controlIdx) === key &&
                      first.w > grid.w * .85 && Math.abs(label.x + label.w / 2 - grid.x - grid.w / 2) < 2)
                    sheet.push(others.length, first.w, first.h, body.y - label.y - label.h);
                }
                break;
              }
            }
            scanSheets.set(key, sheet);
          }
        }
        for (const c of controls) {
          // Header/footer paragraph indexes are local to their own story. They
          // can equal body indexes and must never replace the body's anchor.
          if (c.headerFooter || (c.parentParaIdx !== undefined && !c.cellPath?.length)) continue;
          const key = positionKey(c.secIdx, c.paraIdx, c.controlIdx, c.cellPath ?? []);
          // A nested grid can reuse the same paragraph and control indices.
          // Only the three-component identity describes a body table.
          if (measureFlow && c.type === 'table' && c.stableIndex?.length === 3 && !bodyTables.has(key))
            bodyTables.set(key, { ...c, page });
          // Some nested tables reuse a body drawing's indices. Keep a unique
          // drawing candidate without changing table lookup or guessing ties.
          if (c.type === 'shape' && !c.cellPath?.length) bodyShapes.set(key, bodyShapes.has(key) ? null : { ...c, page });
          if (!controlPositions.has(key)) controlPositions.set(key, { ...c, page });
          else if (c.cellPath?.length) ambiguousCellControls.add(key);
        }
      }
    }
    return controlPositions.get(positionKey(section, para, control, path));
  };
  // A top-aligned, close-fitting single-cell wrapper can be omitted from
  // the reader's paint tree while it remains in the editable table tree.
  // Recover an abbreviated path only for a *unique* ancestor image that
  // agrees with both the authored paper coordinates and the full extent.
  const nestedPicturePosition = (section: number, para: number, index: number, path: CellPath, props: any) => {
    const exact = controlPosition(section, para, index, path);
    if (exact?.type === 'image') return exact;
    if (path.length < 2 || props.vertRelTo !== 'Paper' || props.horzRelTo !== 'Paper' ||
        props.vertAlign !== 'Top' || props.horzAlign !== 'Left' || props.rotationAngle) return;
    const x = (props.horzOffset + props.outerMarginLeft) / 75;
    const y = (props.vertOffset + props.outerMarginTop) / 75;
    let hit;
    for (let depth = path.length - 1; depth > 0; depth--) {
      const key = positionKey(section, para, index, path.slice(0, depth));
      const box = controlPositions?.get(key);
      if (!box || box.type !== 'image' || !(Math.abs(box.x - x) < .08 && Math.abs(box.y - y) < .08 &&
          Math.abs(box.w - props.width / 75) < .08 && Math.abs(box.h - props.height / 75) < .08)) continue;
      if (hit || ambiguousCellControls.has(key)) return;
      hit = box;
    }
    return hit;
  };
  const floatingGeometry = (position: any, props: any) => ({
    horizontalPosition: { relative: 'page', offset: Math.round(position.x * 9525) },
    verticalPosition: { relative: 'page', offset: Math.round(position.y * 9525) },
    wrap: { type: ['BehindText', 'InFrontOfText'].includes(props.textWrap) ? 0 : props.textWrap === 'TopAndBottom' ? 3 : 1 },
    // The native layout API already resolved these coordinates against the
    // physical paper. Word's layoutInCell=true would add the cell origin again.
    behindDocument: props.textWrap === 'BehindText', allowOverlap: props.allowOverlap, layoutInCell: false,
    margins: Object.fromEntries(['left', 'right', 'top', 'bottom'].map(side => [side, Math.round((props['outerMargin' + side[0].toUpperCase() + side.slice(1)] || 0) * 127)])),
  });
  // A picture-only cell owns its exclusion area. Reusing a page-relative
  // Square/TopAndBottom wrap here pushes text out of neighbouring cells
  // when the table moves. Keep the paper fallback for crossing artwork.
  const emptyPictureCell = (section: number, para: number, path: CellPath) => {
    const address = JSON.stringify(path);
    const count = doc.getCellParagraphCountByPath(section, para, address);
    if (count < 2 || count > 8) return false;
    for (let i = 0; i < count; i++) {
      const other = JSON.stringify([...path.slice(0, -1), { ...path.at(-1)!, cellParaIndex: i }]);
      if (doc.getTextInCellByPath(section, para, other, 0, 0xffffffff).trim()) return false;
      if (i !== path.at(-1)!.cellParaIndex && JSON.parse(doc.getParagraphLineMetrics(section, para, other)).controlCount) return false;
    }
    return true;
  };
  const cellPictureGeometry = (section: number, para: number, path: CellPath, position: any, props: any) => {
    const paper = floatingGeometry(position, props);
    if (!path.length || !paper.wrap.type || props.vertRelTo !== 'Para' ||
        !['Column', 'Para'].includes(props.horzRelTo) || props.horzAlign !== 'Left' ||
        props.vertAlign !== 'Top') return paper;
    try {
      const address = JSON.stringify(path), { cellIndex } = path.at(-1)!;
      if (doc.getTextInCellByPath(section, para, address, 0, 0xffffffff).trim()) return paper;
      const count = JSON.parse(doc.getParagraphLineMetrics(section, para, address)).controlCount;
      // A column definition is metadata, not a second visible object.
      if (count !== 1 && !(count === 2 && /^<!--\s*rhwp:\s*셀 안 ColumnDef\b/.test(
          fragment(doc.exportControlHtml(section, para, address, 0))))) return paper;
      const boxes = JSON.parse(doc.getTableCellBboxesByPath(section, para, address))
        .filter((b: any) => b.cellIdx === cellIndex);
      const b = boxes[0];
      if (boxes.length !== 1 || b.pageIndex !== position.page || position.y < b.y - .15 ||
          position.x + position.w > b.x + b.w + .15 || position.y + position.h > b.y + b.h + .15) return paper;
      if (JSON.parse(doc.getPageInfo(position.page)).columns?.length !== 1) return paper;
      if (position.x < b.x - .15) {
        // A full-height scan can bleed into the outer left margin of
        // a single-cell frame. Its wrapped area belongs to that frame.
        if (path.length !== 1 || props.vertOffset || props.horzOffset >= 0 ||
            Math.abs(position.h - b.h) > .15 || Math.abs(position.x - b.x - px(props.horzOffset)) > .15 ||
            doc.getCellParagraphCountByPath(section, para, address) !== 1) return paper;
        const control = path[0].controlIndex;
        const frame = JSON.parse(doc.getTableProperties(section, para, control));
        if (JSON.parse(doc.getTableDimensions(section, para, control)).cellCount !== 1 ||
            frame.outerLeft < -props.horzOffset || Math.abs(px(frame.tableHeight) - b.h) > .15) return paper;
        return { ...paper, layoutInCell: true,
          horizontalPosition: { relative: 'column', offset: Math.round(props.horzOffset * 127) },
          verticalPosition: { relative: 'paragraph', offset: 0 } };
      }
      if (doc.getCellParagraphCountByPath(section, para, address) !== 1) {
        if (position.h > b.h * .85 && position.w > b.w * .85 && emptyPictureCell(section, para, path))
          return { ...paper, layoutInCell: true, wrap: { type: 0 },
            horizontalPosition: { relative: 'column', offset: Math.round(props.horzOffset * 127) },
            verticalPosition: { relative: 'paragraph', offset: Math.round(props.vertOffset * 127) } };
        // The native cell can deliberately layer a picture across an
        // inline picture. Keep that overlap inside the original cell.
        const peers = JSON.parse(doc.getPageControlLayout(position.page)).controls.filter((other: any) =>
          other.type === 'image' && other.paraIdx === para && other.secIdx === section &&
          other.cellPath?.length === path.length && path.every((part, i) =>
            part.controlIndex === other.cellPath[i].controlIndex && part.cellIndex === other.cellPath[i].cellIndex) &&
          other.cellPath.at(-1).cellParaIndex !== path.at(-1)!.cellParaIndex &&
          other.x < position.x + position.w && other.x + other.w > position.x &&
          other.y < position.y + position.h && other.y + other.h > position.y &&
          JSON.parse(doc.getCellPicturePropertiesByPath(section, para, JSON.stringify(other.cellPath), other.controlIdx)).treatAsChar);
        return peers.length === 1 ? { ...paper, wrap: { type: 0 } } : paper;
      }
      // An offset can reach into the padding without crossing the cell.
      // Keep the exclusion local and measure from the anchor paragraph.
      if (props.vertOffset < 0) return paper;
      if (props.horzOffset < 0)
        return { ...paper, layoutInCell: true, verticalPosition: { relative: 'paragraph',
          offset: Math.round(props.vertOffset * 127) },
          horizontalPosition: { relative: 'column', offset: Math.round(props.horzOffset * 127) } };
      return { ...paper, layoutInCell: true,
        horizontalPosition: { relative: 'column', offset: Math.round(props.horzOffset * 127) },
        verticalPosition: { relative: 'page', offset: Math.round(props.vertOffset * 127) } };
    } catch { return paper; }
  };
  const overlays = new Map<number, any[]>();
  const metafilePreviews = new Map<string, string>();
  const croppedPicture = (html: string, props: any) => {
    html = metafilePreview(html, doc, metafilePreviews);
    const crop = pictureCrop(props, metadata?.hwpxPictureCrops);
    if (crop.every(n => Number.isFinite(n) && n >= 0 && n < 1) && crop.some(n => n > 0) && crop[0] + crop[2] < 1 && crop[1] + crop[3] < 1)
      return html.replace(/<img\b/, `<img data-hwp-image-crop="${crop.join(',')}"`);
    return html;
  };
  const clearanceAfterPicture = new Map<string, number>();
  const pictureHtml = (section: number, para: number, control: Control, controls: Control[]): string | undefined => {
    let props: any;
    try { props = JSON.parse(doc.getPictureProperties(section, para, control.controlIndex)); } catch { return; }
    if (props.treatAsChar) {
      let raw = fragment(doc.exportControlHtml(section, para, '[]', control.controlIndex));
      const position=sourcePicturePosition(doc,section,para,props.height/75,
        ()=>controlPosition(section,para,control.controlIndex));
      if (position) raw=raw.replace(/<img\b[^>]*>/, tag => {
        const h=Number(tag.match(/\sheight="([\d.]+)"/)?.[1]);
        if (Math.abs(h-props.height/75)<1) tag=tag.replace(/\sheight="[\d.]+"/,' height="'+props.height/75+'"');
        return tag.replace(/^<img\b/,'<img '+inlinePositionAttribute+'="'+position+'"');
      });
      return croppedPicture(!props.description ? raw : raw.replace(/<img\b[^>]*>/, tag =>
        tag.replace(/\salt="[^"]*"/g, '').replace(/^<img\b/, () => '<img alt="' + escape(props.description) + '"')), props);
    }
    const position = controlPosition(section, para, control.controlIndex);
    if (!position) return;
    let images = overlays.get(position.page);
    if (!images) {
      const page = JSON.parse(doc.getPageOverlayImages(position.page));
      images = [...page.behind ?? [], ...page.front ?? []]; overlays.set(position.page, images);
    }
    const image = images.find(i => Math.abs(i.bbox.x - position.x) < 1 && Math.abs(i.bbox.y - position.y) < 1 && Math.abs(i.bbox.width - position.w) < 1);
    let proof: ReturnType<typeof sourceBodyPictureFlow>;
    if (props.textWrap === 'Square' && props.vertRelTo === 'Para' && !props.outerMarginTop && !props.outerMarginBottom &&
        !props.outerMarginLeft && !props.outerMarginRight) {
      try { proof = sourceBodyPictureFlow(doc, section, para, position, pitches); }
      catch { /* Missing source metrics must not suppress the picture. */ }
    }
    let paperDrawing: { width: number; height: number } | undefined;
    if (['BehindText', 'InFrontOfText'].includes(props.textWrap) && props.horzRelTo === 'Paper' && props.vertRelTo === 'Paper' &&
        position.x === 0 && position.y === 0 && !props.outerMarginTop && !props.outerMarginBottom &&
        !props.outerMarginLeft && !props.outerMarginRight) {
      try {
        const paper = JSON.parse(doc.getPageInfo(position.page));
        const text = doc.getTextRange(section, para, 0, 0xffffffff);
        if (Math.abs(position.w - paper.width) <= .16 && Math.abs(position.h - paper.height) <= .16 &&
            !text.replace(/[\s\p{Cc}\ufffc]/gu, ''))
          paperDrawing = { width: position.w, height: position.h };
      } catch { /* Optional paper geometry must not suppress a valid image. */ }
    }
    const geometry = { ...floatingGeometry(position, props), ...(proof ? { hwpBodyFlow: proof } : {}),
      ...(paperDrawing ? { hwpPaperDrawing: paperDrawing } : {}) };
    if (props.textWrap === 'Square') {
      // The native picture API only reports the wrap mode. Recover the
      // permitted side from the matching picture, excluding shapes and groups.
      const pics = equationMetadata().get(section + ':' + para)?.controls.filter(c => c.kind === 'pic') ?? [];
      if (pics.some(p => p.textFlow && p.textFlow !== 'BOTH_SIDES')) {
        const native = controls.filter(c => {
          if (c.ctrlId !== 'gso') return false;
          if (c === control) return true;
          try { return !!JSON.parse(doc.getPictureProperties(section, para, c.controlIndex)); } catch { return false; }
        });
        const flow = native.length === pics.length && pics[native.indexOf(control)]?.textFlow;
        const side = flow === 'RIGHT_ONLY' ? 'right' : flow === 'LEFT_ONLY' ? 'left' : flow === 'LARGEST_ONLY' ? 'largest' : undefined;
        if (side) Object.assign(geometry.wrap, { side });
      }
    }
    // A rounded paper coordinate can touch the last fraction of the
    // heading's leading. Keep Square wrapping, but clear its CSS line box.
    if (props.textWrap === 'Square' && props.vertRelTo === 'Paper' && props.horzRelTo === 'Paper' &&
        !props.outerMarginTop && !props.outerMarginBottom && doc.getTextRange(section, para, 0, 0xffffffff).trim()) {
      try {
        const page = JSON.parse(doc.getPageInfo(position.page));
        const metrics = JSON.parse(doc.getParagraphLineMetrics(section, para, '[]'));
        const line = metrics.lines?.[0];
        const top = page.marginTop + page.marginHeader;
        const next = top + line?.height + line?.spacing;
        if (metrics.stored && metrics.controlCount === 1 && metrics.lines.length === 1 &&
            line.verticalPosition === 0 && line.spacing > 0 && page.columns?.length === 1 &&
            position.w > (page.bodyRight - page.bodyLeft) / 2 && position.y < next && next - position.y < 1 &&
            Math.ceil(next) + position.h <= page.footerArea.y)
          geometry.verticalPosition.offset = Math.ceil(next) * 9525;
        // The last illustration may legitimately extend into an empty
        // footer. Clamping its bottom to the body would cover its own title.
        if (props.allowOverlap && page.columns?.length === 1 && para + 1 === doc.getParagraphCount(section) &&
            metrics.stored && metrics.controlCount === 1 && metrics.lines.length === 1 &&
            position.y + position.h > page.footerArea.y && position.y + position.h <= page.height &&
            position.y >= top + line.verticalPosition + line.height &&
            JSON.parse(doc.getPageTextLayout(position.page)).runs.every((r: any) =>
              !r.text?.trim() || r.y + r.h <= position.y || r.y >= position.y + position.h))
          geometry.wrap = { type: 0 };
      } catch { /* Preserve the original paper coordinate. */ }
    }
    // A paper-relative foreground scan can overlap an inline illustration
    // on a text-free sheet. Square wrapping would manufacture a second
    // page by pushing the entire underlying illustration below the scan.
    if (props.textWrap === 'Square' && props.allowOverlap && props.vertRelTo === 'Paper' &&
        props.horzRelTo === 'Paper' && !doc.getTextRange(section, para, 0, 0xffffffff).trim()) {
      try {
        const page = JSON.parse(doc.getPageInfo(position.page));
        // A form scan and its grid can share an empty anchor. The native
        // page already places the whole grid inside the artwork. Reflowing
        // the scan below the table creates an extra, image-only sheet.
        const sheet = JSON.parse(doc.getPageControlLayout(position.page)).controls
          .filter((c: any) => !c.headerFooter && !c.cellPath?.length);
        const grid = sheet.find((c: any) => c.type === 'table' && c.secIdx === section && c.paraIdx === para);
        if (grid && sheet.length === 2 && grid.x >= position.x && grid.y >= position.y &&
            grid.x + grid.w <= position.x + position.w && grid.y + grid.h <= position.y + position.h &&
            grid.h > (page.footerArea.y - page.marginTop - page.marginHeader) * .75 &&
            !JSON.parse(doc.getPageTextLayout(position.page)).runs.some((r: any) =>
              !r.headerFooter && r.parentParaIdx === undefined && r.text?.trim())) {
          geometry.wrap = { type: 0 };
          geometry.behindDocument = true;
        }
        // A floating-only anchor has zero height in Studio. When the
        // following blank lines leave the first text inside a wide picture,
        // restore only the missing space up to its painted text position.
        if (page.columns?.length === 1 && !props.outerMarginBottom && position.w > (page.bodyRight - page.bodyLeft) / 2) {
          const runs = JSON.parse(doc.getPageTextLayout(position.page)).runs;
          const next = runs.find((r: any) => !r.headerFooter && r.secIdx === section && r.paraIdx > para && r.text?.trim());
          const gap = next?.y - position.y - position.h;
          if (gap >= 0 && gap < next.h && next.paraIdx > para + 1 && next.paraIdx - para <= 64) {
            const key = `${section}:${next.paraIdx}`;
            const metrics = JSON.parse(doc.getParagraphLineMetrics(section, para, '[]'));
            const line = metrics.lines?.[0];
            const pitch = line?.height + line?.spacing;
            const start = page.marginTop + page.marginHeader + line?.verticalPosition;
            const missing = next.y - start - (next.paraIdx - para - 1) * pitch;
            if (metrics.stored && metrics.controlCount === 1 && missing > gap && missing < pitch &&
                Math.abs(position.y - start) < pitch && pitches.get(`lines:${key}`) === 1 &&
                pitches.get(`page:${key}`) === position.page && Math.abs((pitches.get(`top:${key}`) ?? -1) - next.y) < .15 &&
                Array.from({ length: next.paraIdx - para - 1 }, (_, i) => para + i + 1).every(p => {
                  const blank = JSON.parse(doc.getParagraphLineMetrics(section, p, '[]'));
                  const row = blank.lines?.[0];
                  return blank.stored && !blank.controlCount && row && !doc.getParagraphLength(section, p) &&
                    blank.lines.every((l: any) => l.verticalPosition === row.verticalPosition &&
                      Math.abs(l.height + l.spacing - pitch) < .15);
                })) clearanceAfterPicture.set(`${section}:${next.paraIdx - 1}`, missing);
          }
        }
        const other = JSON.parse(doc.getPageControlLayout(position.page)).controls
          .filter((c: any) => !c.headerFooter && !c.cellPath?.length && c.type === 'image' &&
            c.secIdx === section && c.paraIdx === para + 1 && !c.wrap);
        const base = other[0];
        if (other.length === 1 && position.zOrder > base.zOrder && position.x >= base.x && position.y >= base.y &&
            position.x + position.w <= base.x + base.w && position.y + position.h <= base.y + base.h &&
            base.h > (page.footerArea.y - page.marginTop - page.marginHeader) * .7 &&
            JSON.parse(doc.getPictureProperties(section, para + 1, base.controlIdx)).treatAsChar &&
            !JSON.parse(doc.getPageTextLayout(position.page)).runs.some((run: any) => !run.headerFooter && run.text?.trim()))
          geometry.wrap = { type: 0 };
      } catch { /* Keep the declared wrap when page geometry is unavailable. */ }
    }
    if (!proof && !paperDrawing && [1, 3].includes(geometry.wrap.type)) {
      try {
        const sheet = JSON.parse(doc.getPageInfo(position.page));
        Object.assign(geometry, wordPicturePosition(props, position, sheet,
          () => JSON.parse(doc.getParagraphLineMetrics(section, para, '[]')),
          props.textWrap !== 'Square' ? undefined : () => {
            const first = JSON.parse(doc.getPageTextLayout(position.page)).runs.find((r:any) =>
              !r.cellPath && !r.headerFooter && r.secIdx===section && r.paraIdx===para && r.charStart===0 && r.text.trim());
            if (first) return { top:first.y, before:JSON.parse(doc.getParaPropertiesAt(section,para)).spacingBefore/2 };
          }));
      } catch { /* Keep resolved paper coordinates for unsupported layout metadata. */ }
    }
    if (image && /^image\/(png|jpeg|bmp|gif|webp)$/.test(image.mime))
      return `<img data-inline-image="true" data-image-floating="${escape(JSON.stringify(geometry))}" src="data:${image.mime};base64,${image.base64}" width="${position.w}" height="${position.h}" alt="${escape(props.description || '그림')}" />`;
    // Square/top-and-bottom pictures are part of text flow, not overlay
    // planes. Their asset is still available from the individual control.
    const raw = fragment(doc.exportControlHtml(section, para, '[]', control.controlIndex)).match(/<img\b[^>]*>/)?.[0];
    if (!raw) return;
    return croppedPicture(raw.replace(/\s(?:width|height|alt|data-inline-image)="[^"]*"/g, '').replace(/\s*\/?>$/, () => ` data-inline-image="true" data-image-floating="${escape(JSON.stringify(geometry))}" width="${position.w}" height="${position.h}" alt="${escape(props.description || '그림')}" />`), props);
  };
  let layerPage = -1, layerRoot: any;
  const pageLayer = (page: number) => {
    if (layerPage !== page) {
      const tree = JSON.parse(doc.getPageLayerTreeWithProfile(page, 'print', true, true));
      if (tree.schemaVersion !== 1 || tree.unit !== 'px' || tree.coordinateSystem !== 'page-top-left-y-down') return;
      layerPage = page; layerRoot = tree.root;
    }
    return layerRoot;
  };
  const cellShapePosition = (section: number, para: number, path: CellPath, index: number, props: any) => {
    const position = controlPosition(section, para, index, path);
    if (position) return position;
    const anchored = ['BehindText', 'Square'].includes(props.textWrap) &&
      props.horzRelTo === 'Column' && props.vertRelTo === 'Para' &&
      props.horzAlign === 'Left' && props.vertAlign === 'Top';
    if (!props.treatAsChar && !anchored &&
        !(path.length > 1 && ['BehindText', 'InFrontOfText'].includes(props.textWrap))) return;
    // The control-layout API omits inline shapes in nested tables. A unique
    // own-size subtree enclosed by the addressed source cell is unambiguous;
    // never crop the cell or take a similarly sized object elsewhere.
    const boxes = JSON.parse(doc.getTableCellBboxesByPath(section, para, JSON.stringify(path)));
    const own = boxes.filter((b: any) => b.cellIdx === path.at(-1)!.cellIndex);
    if (anchored && !props.treatAsChar && own.length !== 1) return;
    for (const box of own) {
      const matches: any[] = [];
      const find = (node: any, depth = 0) => {
        if (!node || depth > 40) return;
        const b = node.bounds;
        if (b && Math.abs(b.width - px(props.width)) < 1 && Math.abs(b.height - px(props.height)) < 1 &&
          b.x >= box.x - 1 && b.y >= box.y - 1 && b.x + b.width <= box.x + box.w + 1 && b.y + b.height <= box.y + box.h + 1) { matches.push(node); return; }
        node.children?.forEach((n: any) => find(n, depth + 1)); if (node.child) find(node.child, depth + 1);
      };
      find(pageLayer(box.pageIndex));
      if (matches.length === 1) {
        const b = matches[0].bounds;
        const fillsEmptyCell = anchored && !props.treatAsChar && b.width > box.w * .85 &&
          b.height > box.h * .85 && emptyPictureCell(section, para, path);
        return { type: 'shape', page: box.pageIndex, x: b.x, y: b.y, w: b.width, h: b.height, fillsEmptyCell };
      }
    }
  };
  let originalObjectImageSize: ReturnType<typeof objectImageSizes> | undefined;
  let watermarkPage: { page: number; lookup: ReturnType<typeof watermarkOpacities> } | undefined;
  const objectImageBytes = new Map<string, Uint8Array>();
  let cachedObjectImageBytes = 0;
  // Some body text boxes appear in the print tree as an unlayered
  // rectangle and its clipped text. Match that whole object, never a page,
  // text line, table or a group containing unrelated page content.
  const rectangularBox = (node: any) => node.kind === 'group' && node.groupKind?.kind === 'generic' &&
    node.children?.length === 2 && node.children[0].kind === 'leaf' &&
    node.children[0].ops?.length === 1 && node.children[0].ops[0].type === 'rectangle' &&
    node.children[1].kind === 'clipRect' && node.children[1].child?.groupKind?.kind === 'textBox';
  const objectLayer = (position: any, cell: boolean, subtree?: any, paragraphBox = false, isolatedRoot?: any, bodyBox = false) => {
    if (!position || !['shape', 'line', 'ellipse', 'polygon', 'group'].includes(position.type)) return;
    // Select one object subtree, never crop a page: a crop would also copy
    // unrelated text and background pictures underneath the shape.
    const matches: any[] = subtree ? [subtree] : [];
    const find = (node: any, depth = 0) => {
      if (!node || depth > 40) return;
      const b = node.bounds;
      const unlayeredBox = paragraphBox && position.type === 'shape' && !position.wrap && position.zOrder === 0 &&
        !node.layer && node.kind === 'group' && node.children?.length;
      // A paragraph rule in the normal text plane has no overlay
      // layer. Match both endpoints as well as its bounding box. Never
      // take a border stroke from a neighboring table or a compound group.
      const rule = paragraphBox && position.type === 'line' && !cell && !position.cellPath?.length &&
        !position.headerFooter && !node.layer && node.kind === 'leaf' && node.ops?.length === 1 &&
        node.ops[0].type === 'line' && ['x1', 'y1', 'x2', 'y2'].every(key =>
          Math.abs(node.ops[0][key] - position[key]) < .15);
      const bodyDrawing = bodyBox && !node.layer && !position.wrap && position.zOrder === 0 &&
        position.stableIndex?.length === 3 && !position.headerFooter && !position.cellPath?.length &&
        (position.type === 'shape' && rectangularBox(node) ||
          position.type === 'group' && node.groupKind?.kind === 'group' && node.children?.length &&
            node.children.every(rectangularBox));
      if ((cell || node.layer?.zOrder === position.zOrder || unlayeredBox || bodyDrawing || rule) && b &&
        [b.x - position.x, b.y - position.y, b.width - position.w, b.height - position.h].every(n => Math.abs(n) < 1)) {
        matches.push(node); return;
      }
      node.children?.forEach((child: any) => find(child, depth + 1));
      if (node.child) find(node.child, depth + 1);
    };
    if (!subtree) {
      const root = isolatedRoot ?? pageLayer(position.page);
      if (!root) return;
      find(root);
    }
    return matches.length === 1 ? matches[0] : undefined;
  };
  const objectHtml = (position: any, props: any, label: string, cell = false, subtree?: any): string | undefined => {
    try {
      const layer = objectLayer(position, cell, subtree, props.textWrap === 'TopAndBottom' &&
        props.vertRelTo === 'Para' && props.horzRelTo === 'Para' && !props.treatAsChar, undefined,
        !cell && !props.treatAsChar && props.vertRelTo === 'Para' &&
          (props.textWrap === 'InFrontOfText' || props.textWrap === 'Square'));
      if (!layer) return;
      const node = structuredClone(layer), text: string[] = [];
      let count = 0, stroke = 0, needsBleed = false;
      let sharedPng: { bytes: Uint8Array; url: string } | undefined;
      let sharedBytes = 0;
      const supported = (node: any, depth = 0): boolean => {
        if (++count > 10000 || depth > 40) return false;
        if (node.kind === 'group') {
          if (!Array.isArray(node.children) || !node.children.every((child: any) => supported(child, depth + 1))) return false;
          // The layer tree lists floating pictures after the text. Keep
          // background pictures inside their own clipped text box.
          if (node.groupKind?.kind === 'textBox') {
            const behind = (child: any) => child.kind === 'leaf' && child.ops.length === 1 &&
              child.ops[0].type === 'image' && child.ops[0].wrap === 'behindText';
            if (node.children.some(behind)) node.children.sort((a: any, b: any) => Number(behind(b)) - Number(behind(a)));
          }
          return true;
        }
        if (node.kind === 'clipRect') return supported(node.child, depth + 1);
        if (node.kind !== 'leaf' || !Array.isArray(node.ops)) return false;
        // The preview paints simple underlines as part of the text run.
        // Some print layers also carry a duplicate stroke for that run.
        node.ops = node.ops.filter((op: any, i: number, ops: any[]) => {
          if (op.type !== 'textDecoration') return true;
          const run = ops[i - 1], line = op.decoration;
          return !(run?.type === 'textRun' && run.paintStyle?.underline === 'bottom' &&
            line?.kind === 'underline' && line.underline === 'bottom' && line.shape === 0 &&
            !line.rotation && !line.isVertical && Number.isSafeInteger(run.source?.id) &&
            run.source.id === op.source?.id && ['x', 'y', 'width', 'height'].every(k => run.bbox[k] === op.bbox[k]));
        });
        return node.ops.every((op: any) => {
          if (++count > 10000) return false;
          stroke = Math.max(stroke, Number(op.style?.strokeWidth ?? op.style?.width) || 0);
          if (op.type === 'textRun') {
            const value = op.displayText ?? op.text ?? ''; text.push(value);
            if (value.trim()) needsBleed = true;
          } else if (!['rectangle', 'image'].includes(op.type)) needsBleed = true;
          if (op.transform?.rotation) needsBleed = true;
          if (op.type === 'image') {
            if (!/^image\/(?:png|jpeg|gif|webp|bmp)$/.test(op.mime) || op.effect && op.effect !== 'realPic' ||
                ![op.brightness ?? 0, op.contrast ?? 0].every(v => Number.isInteger(v) && Math.abs(v) <= 100)) return false;
            let bytes: Uint8Array;
            if (typeof op.base64 === 'string') {
              if (op.base64.length > 4 * 1024 * 1024 || !/^[A-Za-z0-9+/]+=*$/.test(op.base64)) return false;
              bytes = Uint8Array.from(atob(op.base64), ch => ch.charCodeAt(0));
            } else if (typeof op.sourceImageKey === 'string') {
              bytes = objectImageBytes.get(op.sourceImageKey) ?? doc.getSourceImageBytes(op.sourceImageKey);
              // Several crops of the same scan share a single bounded
              // image source. Keep large binary data out of the layer JSON.
              const shared = bytes.length > 3 * 1024 * 1024;
              if (shared) {
                if (op.mime !== 'image/png' || op.brightness || op.contrast || bytes.length > 6 * 1024 * 1024 ||
                    (sharedBytes += bytes.length) > 16 * 1024 * 1024) return false;
                // HWP can assign distinct binary IDs to identical scans.
                const prior = sharedPng?.bytes;
                if (prior && (prior.length !== bytes.length || !prior.every((b, i) => bytes[i] === b))) return false;
              }
              if (!objectImageBytes.has(op.sourceImageKey) && cachedObjectImageBytes + bytes.length <= 4 * 1024 * 1024) {
                objectImageBytes.set(op.sourceImageKey, bytes); cachedObjectImageBytes += bytes.length;
              }
              if (!shared || !sharedPng) {
                let binary = '';
                for (let i = 0; i < bytes.length; i += 8192) binary += String.fromCharCode(...bytes.subarray(i, i + 8192));
                if (shared) sharedPng = { bytes, url: 'data:image/png;base64,' + btoa(binary) };
                else op.base64 = btoa(binary);
              }
              if (shared) op.sharedPng = true;
            } else return false;
            if (op.crop && !op.originalSizeHu) {
              originalObjectImageSize ??= objectImageSizes(doc);
              op.originalSizeHu = originalObjectImageSize(bytes);
              if (!op.originalSizeHu) return false;
            }
            if (op.watermark && !op.sharedPng && op.style?.opacity == null) {
              if (!watermarkPage || watermarkPage.page !== position.page) {
                watermarkPage = { page: position.page, lookup: watermarkOpacities(doc.renderPageSvgWithProfile(position.page, 'print')) };
              }
              const opacity = watermarkPage.lookup(op.bbox, op.mime, op.base64);
              if (opacity !== undefined) op.style = { ...op.style, opacity };
            }
            delete op.imageBytesOmitted;
            return true;
          }
          if (op.type === 'tabLeader') return op.leadersComplete === true && !op.rotation && !op.isVertical &&
            Array.isArray(op.leaders) && op.leaders.length <= 1000 && op.leaders.every((leader: any) => leader.fillType === 3);
          return ['rectangle', 'ellipse', 'line', 'polygon', 'path', 'textRun'].includes(op.type);
        });
      };
      if (!supported(node)) return;
      if (!cell && !props.treatAsChar && props.vertRelTo === 'Para' &&
          props.textWrap === 'InFrontOfText' && !props.allowOverlap) {
        for (let step = 1; step <= 8; step++) {
          const key = `${position.secIdx}:${position.paraIdx + step}`;
          if ((pitches.get('lines:' + key) ?? 0) < 1) continue;
          if (pitches.get('page:' + key) === position.page)
            restoreTextFrame(node, px(props.tbMarginTop), px(props.tbMarginBottom), pitches.get('top:' + key) ?? -1);
          break;
        }
      }
      // Inline image-only groups have no ink beyond their declared bounds.
      // Inflating them by the generic preview padding can create a logo-only
      // page even though the original object fits its remaining line budget.
      const inside = cell && props.treatAsChar && (!needsBleed && stroke === 0 ||
        clippedShadowGroup(node, props.width / 75, props.height / 75));
      const padding = inside ? 0 : Math.max(2, Math.ceil(stroke / 2 + 1));
      if (!Number.isFinite(padding) || padding > 1000) return;
      const payload = JSON.stringify({ ...node, previewPadding: padding });
      if (payload.length > 4 * 1024 * 1024) return;
      const b = node.bounds;
      const paperDrawing = !cell && !props.treatAsChar && props.horzRelTo === 'Paper' &&
        props.vertRelTo === 'Paper' && props.textWrap === 'TopAndBottom'
        ? { width: b.width + padding * 2, height: b.height + padding * 2 } : undefined;
      const geometry = cell ? { ...floatingGeometry(position, props), layoutInCell: true,
        ...(position.fillsEmptyCell ? { wrap: { type: 0 } } : {}),
        horizontalPosition: { relative: 'column', offset: Math.round((px(props.horzOffset || 0) - padding) * 9525) },
        verticalPosition: { relative: 'paragraph', offset: Math.round((px(props.vertOffset || 0) - padding) * 9525) } }
        : { ...floatingGeometry({ x: b.x - padding, y: b.y - padding }, props),
          // A small opaque label may mask part of a later frame. The
          // paragraph order and the drawing layer are independent. Word's
          // writer reserves zero for its automatic stacking order.
          ...(props.textWrap === 'InFrontOfText' && props.allowOverlap && Number.isInteger(props.zOrder) &&
            props.zOrder >= 0 && props.zOrder < 0x7fffffff ? { zIndex: props.zOrder + 1 } : {}),
          ...(paperDrawing ? { hwpPaperDrawing: paperDrawing } : {}) };
      warnings.add('도형·글상자는 원래 위치와 모양의 그림으로 가져옵니다. 글상자 내용은 그림 설명에 보존하지만 개체 내부는 편집할 수 없습니다.');
      const src = sharedPng?.url ?? 'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVQIHWP4z8DwHwAFgAI/ScLbtAAAAABJRU5ErkJggg==';
      return `<img data-inline-image="true" data-hwp-object="${escape(payload)}"${cell && props.treatAsChar ? '' : ` data-image-floating="${escape(JSON.stringify(geometry))}"`} src="${src}" width="${b.width + padding * 2}" height="${b.height + padding * 2}" alt="${escape([label || '도형', text.join('')].filter(Boolean).join(': '))}" />`;
    } catch { return; }
  };
  const paperHeadingGaps = new Map<string, number>();
  // A following table can suppress the entire inline heading in native
  // layout. Relayout a disposable copy without that sibling, then extract
  // only the heading's own drawing. Never mutate the open document.
  let headingAttempts = 0;
  const isolatedHeading = (para: number, props: any, label: string) => {
    if (++headingAttempts > 4 || doc.getSectionCount() !== 1 || doc.pageCount() > 100 ||
        doc.getTextRange(0, para, 0, 0xffffffff).trim()) return;
    const siblings = byParagraph.get(para);
    if (siblings?.length !== 2 || siblings[1].ctrlId !== 'tbl' || siblings[1].controlIndex !== 1) return;
    const bytes = doc.exportHwpx();
    if (bytes.length > 16 * 1024 * 1024) return;
    const copy = new (doc.constructor as typeof HwpDocument)(bytes);
    try {
      const controls: Control[] = JSON.parse(copy.getControls());
      const pair = controls.filter(c => c.list === 0 && c.para === para);
      if (pair.length !== 2 || pair.some((c, i) => c.controlIndex !== i || c.ctrlId !== siblings[i].ctrlId) ||
          copy.getControlTextPositions(0, para) !== doc.getControlTextPositions(0, para) ||
          !JSON.parse(copy.deleteControlAt(0, para, 1)).ok || copy.pageCount() > 100) return;
      let match;
      for (let page = 0; page < copy.pageCount(); page++) {
        for (const c of JSON.parse(copy.getPageControlLayout(page)).controls ?? []) {
          if (c.type !== 'shape' || c.headerFooter || c.cellPath?.length || c.parentParaIdx !== undefined ||
              c.secIdx !== 0 || c.paraIdx !== para || c.controlIdx !== 0 || c.wrap !== 'inFrontOfText' ||
              Math.abs(c.w - px(props.width)) > .15 || c.h < px(props.height) - .15 || c.h > px(props.height) * 1.5) continue;
          if (match) return;
          match = { ...c, page };
        }
      }
      if (!match) return;
      const tree = JSON.parse(copy.getPageLayerTreeWithProfile(match.page, 'print', true, true));
      if (tree.schemaVersion !== 1 || tree.unit !== 'px' || tree.coordinateSystem !== 'page-top-left-y-down' || !tree.root) return;
      const layer = objectLayer(match, false, undefined, false, tree.root);
      // Image keys belong to the temporary document. Only take self-contained text drawings.
      const data = layer && JSON.stringify(layer);
      if (!data || !data.includes('"textRun"') || data.includes('"sourceImageKey"')) return;
      return objectHtml(match, props, label, true, layer);
    } finally { copy.free(); }
  };
  const shapeHtml = (section: number, para: number, control: Control, allowEditable?: 'both' | 'nested'): string | undefined => {
    try {
      const props = JSON.parse(doc.getShapeProperties(section, para, control.controlIndex));
      let position = controlPosition(section, para, control.controlIndex);
      if (!position && section === 0 && control.controlIndex === 0 && props.treatAsChar &&
          props.textWrap === 'InFrontOfText' && props.allowOverlap && props.vertRelTo === 'Paper' && props.horzRelTo === 'Paper') {
        return isolatedHeading(para, props, control.userDesc);
      }
      if (position?.type === 'table') {
        const shape = bodyShapes.get(positionKey(section, para, control.controlIndex, []));
        if (shape && Math.abs(shape.w - px(props.width)) < .15 &&
            (Math.abs(shape.h - px(props.height)) < .15 || (props.treatAsChar && shape.h > px(props.height)))) position = shape;
      }
      if (allowEditable && position?.type === 'shape' && (!props.treatAsChar || allowEditable === 'both')) {
        try {
          const layer = objectLayer(position, !!props.treatAsChar);
          const convert = props.treatAsChar ? sourceInlineTextBox :
            props.textWrap === 'Square' ? sourceSquareTextBox : sourceFloatingNestedTextBox;
          const editable = layer && convert(doc, section, para, control.controlIndex, position.page, layer, props);
          if (editable) return editable;
        } catch { /* The original raster remains the fallback for an unsupported text box. */ }
      }
      // Some full-width heading drawings retain an inline flag even
      // though the page layer paints them in front of the text. Use the
      // physical anchor and preserve the next baseline independently.
      if (props.treatAsChar && position?.type === 'shape' && position.wrap === 'inFrontOfText' &&
          props.allowOverlap && props.vertRelTo === 'Paper' && props.horzRelTo === 'Paper' &&
          !doc.getTextRange(section, para, 0, 0xffffffff).trim()) {
        const page = JSON.parse(doc.getPageInfo(position.page));
        const key = `${section}:${para + 1}`;
        const gap = (pitches.get(`top:${key}`) ?? -1) - position.y;
        if (page.columns?.length === 1 && Math.abs(page.bodyLeft - position.x) < .15 &&
            Math.abs(page.bodyRight - position.x - position.w) < .15 &&
            Math.abs(page.marginTop + page.marginHeader - position.y) < .15 &&
            pitches.get(`page:${key}`) === position.page && gap > 0 && gap < position.h) {
          const image = objectHtml(position, props, control.userDesc, false);
          if (image) { paperHeadingGaps.set(key, gap); return image; }
        }
      }
      return objectHtml(position, props, control.userDesc, !!props.treatAsChar);
    } catch { return; }
  };
  const storyChanges = new Map<string, Partial<PageSettings>>(), restoredHeaders = new Set<string>();
  const restoredFooters = new Set<string>(), failedFooters = new Set<string>();
  const restarts = noteStory ? new Map<string, number>() : sourcePageNumberRestarts(doc, controls, serialized(), metadata);
  const definitions = headerDefinitions(serialized());
  const editableStories = editableHeaderStories(doc, definitions, isolated => editableHwp(isolated, undefined, undefined, true).html);
  // The raw selection exporter omits rich header stories. Reuse the isolated
  // header layer (never a page crop), with PAGE controls kept as live fields.
  for (const definition of definitions) {
    const key = `${definition.section}:${definition.para}`, page = pageSettings(doc, definition.section, warnings);
    const names = definition.apply === 0 ? [definition.kind, definition.kind === 'header' ? 'evenHeader' : 'evenFooter']
      : [definition.apply === 1 ? definition.kind === 'header' ? 'evenHeader' : 'evenFooter' : definition.kind];
    const text = [...definition.xml.matchAll(/<hp:t>([^<]*)<\/hp:t>/g)].map(m => m[1]).join('');
    const rich = editableStories.has(definition) || /<hp:(?:rect|line|pic|ellipse|polygon|container|tbl|equation|ole|autoNum)\b/.test(definition.xml);
    let html = editableStories.get(definition) ?? (text ? `<p>${text}</p>` : ''), preserved = editableStories.has(definition) || !rich;
    if (rich && !preserved) {
      const index = headerPreviewPage(doc, definition);
      const original = index === undefined ? undefined : headerLayer(pageLayer(index), definition.kind);
      if (original) {
        const layer = JSON.parse(JSON.stringify(original)), fields: any[] = [];
        const fieldCount = [...definition.xml.matchAll(/<hp:autoNum\b[^>]*numType="PAGE"/g)].length;
        const visit = (node: any) => {
          for (const op of node.ops ?? []) if (op.type === 'textRun' && op.displayText && op.displayText !== op.text) {
            const original = Array.from(op.text as string), display = Array.from(op.displayText as string);
            let from = 0, suffix = 0;
            while (from < Math.min(original.length, display.length) && original[from] === display[from]) from++;
            while (suffix < Math.min(original.length, display.length) - from && original.at(-suffix - 1) === display.at(-suffix - 1)) suffix++;
            const end = display.length - suffix, positions = op.displayPositions ?? op.positions;
            if (!original.slice(from, original.length - suffix).join('').trim() && /^\d+$/.test(display.slice(from, end).join('')) && positions?.length === display.length + 1) {
              fields.push({ op, from, end, bbox: { ...op.bbox, x: op.bbox.x + positions[from], width: positions[end] - positions[from] } });
            }
          }
          node.children?.forEach(visit); if (node.child) visit(node.child);
        };
        visit(layer);
        // Require an exact count; symbol projections must not be mistaken for
        // page fields in a story with unrelated special characters.
        if (fields.length === fieldCount) {
          const imageCarrierHeight = 1;
          const footerPaper = definition.kind === 'footer' && index !== undefined && fields.length === 1
            ? JSON.parse(doc.getPageInfo(index)) : undefined;
          const dynamic = fields.map(field => {
            const op = field.op, s = op.paintStyle ?? op.style, b = field.bbox;
            const left = b.x - (page.margins?.left ?? page.margin) * 96 / 25.4;
            const top = b.y - (page.headerDistance ?? 0) * 96 / 25.4;
            const footerBottom = footerPaper ? footerPaper.height - (page.footerDistance ?? 0) * 96 / 25.4 : 0;
            const below = footerBottom - b.y - b.height - imageCarrierHeight;
            // A footer is anchored from the paper's bottom. A single field
            // confirmed inside that story can keep its position with the
            // remaining space below it, including the following image carrier.
            const position = footerPaper && b.y >= footerPaper.footerArea?.y && below >= 0
              ? `margin-top:0;margin-bottom:${below}px` : `margin-top:${top}px;margin-bottom:0`;
            // This paragraph contains only the live field. Its paragraph
            // default also supplies the field's font after DOCX reimport.
            return `<p style="margin-left:${left}px;${position};line-height:${b.height}px;font-size:${s.fontSize}px;font-family:${escape(JSON.stringify(s.fontFamily))};color:${s.color};${s.bold ? 'font-weight:bold;' : ''}"><span data-page-number="PAGE">1</span></p>`;
          }).join('');
          for (const field of fields) {
            const glyphs = Array.from(field.op.displayText as string);
            glyphs.fill(' ', field.from, field.end); field.op.displayText = glyphs.join('');
          }
          const b = layer.bounds;
          const image = objectHtml({ type: 'group', page: index, x: b.x, y: b.y, w: b.width, h: b.height }, { textWrap: 'InFrontOfText' }, definition.kind === 'header' ? '머리말' : '꼬리말', false, layer);
          if (image) { html = dynamic + `<p style="line-height:${imageCarrierHeight}px;margin:0;font-size:${imageCarrierHeight}px">${image}</p>`; preserved = true; }
        }
      }
    }
    if (!preserved) {
      if (definition.kind === 'footer') failedFooters.add(key);
      warnings.add('일부 머리말·꼬리말의 개체를 복원하지 못했습니다. 원본 보기와 비교하세요.');
      continue;
    }
    // HWP starts the footer at the bottom of the text area. A final
    // empty line below a page number can extend into the bottom margin.
    // Word instead lays the footer upwards from its bottom edge.
    if (definition.kind === 'footer' && html.includes('data-page-number') && page.margins &&
        (page.margins.bottom - (page.footerDistance ?? 0)) * 96 / 25.4 < 20) {
      html = fitPageNumberFooter(html, definition.xml, (page.margins.bottom - (page.footerDistance ?? 0)) * 96 / 25.4);
    }
    const patch = storyChanges.get(key) ?? { differentFirstPage: false };
    if (definition.apply) patch.differentOddEven = true;
    for (const name of names) { (patch as any)[name] = entities(text); (patch as any)[name + 'Html'] = rich ? html : undefined; }
    storyChanges.set(key, patch);
    (definition.kind === 'header' ? restoredHeaders : restoredFooters).add(key);
  }
  for (const hidden of hiddenStories(serialized())) {
    let key = `${hidden.section}:${hidden.para}`;
    // First-page visibility applies to the sheet, including the text
    // preceding the control. A new section mid-column would repeat the
    // first column's title space above all subsequent columns.
    if (hidden.section === 0 && hidden.para > 0 && doc.pageCount() === 1 &&
        !storyChanges.has(key) && !restarts.has(key) && JSON.parse(doc.getPageInfo(0)).columns?.length > 1)
      key = '0:0';
    const patch: Partial<PageSettings> = { ...storyChanges.get(key), differentFirstPage: true };
    if (hidden.header) { patch.firstHeader = ''; patch.firstHeaderHtml = ''; }
    if (hidden.footer) { patch.firstFooter = ''; patch.firstFooterHtml = ''; patch.firstPageNumbers = false; }
    storyChanges.set(key, patch);
  }
  if (!noteStory && !captionDepth) {
    try { importMasterTables(doc, serialized(), storyChanges, isolated => editableHwp(isolated, undefined, undefined, true).html, warnings); }
    catch { warnings.add('일부 바탕쪽 표를 가져오지 못했습니다. 원본 보기와 비교하세요.'); }
  }
  const layout = !noteStory && !captionDepth ? layoutSource(doc) : undefined;
  const flowGrids = layout && readFlowGrids(doc,layout);
  const singleGrids = !!layout && doc.pageCount()>1 && doc.pageCount()<=512;
  const flowLines = layout && readFlowLines(doc,layout);
  const columnLines = !noteStory && !captionDepth ? readColumnLines(doc) : undefined;
  const byParagraph = new Map<number, Control[]>();
  for (const c of controls) {
    if (c.list === 0) { const list = byParagraph.get(c.para) ?? []; list.push(c); byParagraph.set(c.para, list); }
  }
  const pieces: string[] = [];
  let globalPara = 0, size = 0;
  const append = (value: string, before?: number) => {
    size += hwpHtmlBytes(value) + (pieces.length ? 1 : 0); checkHwpHtmlSize(size);
    if (before === undefined) pieces.push(value); else pieces.splice(before, 0, value);
  };
  const firstPage = pageSettings(doc, 0, warnings);
  Object.assign(firstPage, storyChanges.get('0:0'));
  const firstFooter = definitions.find(definition => definition.section === 0 && definition.kind === 'footer');
  if (firstFooter && !firstFooter.apply && firstFooter.para > 0 && !firstPage.footerHtml) {
    const initial = storyChanges.get('0:' + firstFooter.para);
    const text = firstPage.footer.replace(/\s/g, '');
    const footerRuns = (page: number) => {
      const top = JSON.parse(doc.getPageInfo(page)).footerArea?.y;
      return JSON.parse(doc.getPageTextLayout(page)).runs.filter((run: any) =>
        run.paraIdx === 0xffffffff && run.y >= top - 1);
    };
    if (initial?.footerHtml?.includes('data-page-number') && initial.footer?.replace(/\s/g, '') === text) {
      const host = pitches.get('page:0:' + firstFooter.para);
      const matches = (run: any) => run.text?.replace(/\s/g, '') === text;
      const first = text && host !== 0 ? footerRuns(0) : [];
      if (host === 0 || first.some(matches)) {
        firstPage.footer = initial.footer;
        firstPage.footerHtml = initial.footerHtml;
      } else if (text && !first.length && host === 1 && footerRuns(host).some(matches)) {
        // getHeaderFooter returns section-wide plain text without the
        // PAGE field, even when the first footer starts on sheet two.
        firstPage.footer = '';
      }
    }
  }
  if (restarts.has('0:0')) firstPage.pageNumberStart = restarts.get('0:0');
  const initialLayout = metadata?.paragraphs['0:0'];
  const pageNumberStory = !noteStory && initialLayout && !initialLayout.hideFirstPageNumber
    ? initialPageNumberStory(doc, controls, serialized(), () => headerLayer(pageLayer(0), 'footer')) : undefined;
  const restorePageNumber = (page: PageSettings) => {
    if (!pageNumberStory) return;
    page.pageNumbers = true; page.footerHtml = pageNumberStory;
    if (page.differentFirstPage) { page.firstPageNumbers = true; page.firstFooterHtml = pageNumberStory; }
    if (page.differentOddEven) { page.evenPageNumbers = true; page.evenFooterHtml = pageNumberStory; }
  };
  restorePageNumber(firstPage);
  if (!noteStory && !pageNumberStory && initialLayout && !firstPage.footerHtml &&
      !firstPage.footer.trim() && !firstPage.header.trim() && !firstPage.headerHtml &&
      !firstPage.differentFirstPage && !firstPage.differentOddEven) {
    const footer = pageNumberAfterCover(doc, controls);
    if (footer) Object.assign(firstPage, {
      pageNumberStart: 0, pageNumbers: true, footerHtml: footer, differentFirstPage: true,
      firstPageNumbers: false, firstFooter: '', firstFooterHtml: '',
    });
  }
  if (firstPage.headerHtml === undefined && firstPage.header.trim() && firstPage.header.startsWith('\n')) {
    const headers = definitions.filter(d => d.section === 0 && d.kind === 'header');
    const later = headers.length === 1 && headers[0].apply === 0 && headers[0].para > 0 &&
      storyChanges.get('0:' + headers[0].para)?.header?.trim() === firstPage.header.trim();
    if (later) {
      const layer = headerLayer(pageLayer(0), 'header');
      const empty = (node: any): boolean => (node.ops ?? []).every((op: any) =>
        op.type === 'textRun' && !(op.displayText || op.text || '').trim()) &&
        (node.children ?? []).every(empty) && (!node.child || empty(node.child));
      if (layer && empty(layer)) firstPage.header = '';
    }
  }
  if (firstPage.headerHtml === undefined) {
    const blankHeader = initialBlankHeaderStory(doc, definitions, editableStories, firstPage.header, () => !!headerLayer(pageLayer(0), 'header'));
    if (blankHeader) { firstPage.header = ''; firstPage.headerHtml = blankHeader; }
  }
  const total = Array.from({ length: doc.getSectionCount() }, (_, section) => doc.getParagraphCount(section)).reduce((sum, count) => sum + count, 0);
  const fontRuns = new Map<number, HwpScriptTypography>();
  onProgress?.({ label: '본문·표·그림을 변환하는 중…', completed: 0, total, unit: '문단' });
  for (let section = 0; section < doc.getSectionCount(); section++) {
    let currentPage = section ? { ...pageSettings(doc, section, warnings), ...storyChanges.get(`${section}:0`) } : firstPage;
    if (section && restarts.has(`${section}:0`)) currentPage.pageNumberStart = restarts.get(`${section}:0`);
    if (section) append(`<div data-section-page="${escape(JSON.stringify(currentPage))}"></div>`);
    const column = JSON.parse(doc.getColumnDef(section));
    let columnCount = column.columnCount ?? column.count ?? 1, columnSpace = px(column.spacing ?? 0), columnBalance = column.columnType === 1;
    const hasColumns = columnCount > 1 || Object.entries(metadata?.paragraphs ?? {}).some(([key, p]) => key.startsWith(section + ':') && (p.columns?.count ?? 1) > 1);
    let columnOpen = false;
    const openColumns = () => { if (hasColumns && !columnOpen) { append(`<div data-column-count="${columnCount}" data-column-space="${columnSpace}" data-column-balance="${columnBalance}">`); columnOpen = true; } };
    const closeColumns = () => { if (columnOpen) { append('</div>'); columnOpen = false; } };
    openColumns();
    let lastTopParagraph = -2, blankAfterFloatingTable = -1;
    const paragraphCount = doc.getParagraphCount(section), firstGlobal = globalPara;
    let borderGroup = { end: -1, attribute: '' };
    const continuesBorder = (index: number) => {
      const key = `${section}:${index}`, flow = metadata?.paragraphs[key];
      return !storyChanges.has(key) && !flow?.pageBreak && !flow?.columnBreak && !flow?.columns;
    };
    const supportsBorder = (index: number) => !byParagraph.has(firstGlobal + index) &&
      !!doc.getTextRange(section, index, 0, 0xffffffff).trim();
    // A direct break can be serialized as pageBreakBefore in a paragraph
    // style after a native save. Both place the next paragraph on a fresh
    // sheet. Read one owner ahead so its predecessor keeps the same leading.
    let nextProperties = paragraphCount ? JSON.parse(doc.getParaPropertiesAt(section, 0)) : undefined;
    for (let para = 0; para < paragraphCount; para++, globalPara++) {
      const properties = nextProperties;
      nextProperties = para + 1 < paragraphCount ? JSON.parse(doc.getParaPropertiesAt(section, para + 1)) : undefined;
      const breakAfter = !!(metadata?.paragraphs[`${section}:${para + 1}`]?.pageBreak || nextProperties?.pageBreakBefore);
      const structure = metadata?.paragraphs[`${section}:${para}`];
      // An isolated paragraph can occupy a sheet between the end of a
      // table and an explicit page break. A small row-height difference
      // otherwise pulls that paragraph onto the preceding sheet.
      const isolatedAfterGrid = !noteStory && columnCount === 1 && para > 0 && !structure?.columnBreak &&
        metadata?.paragraphs[`${section}:${para + 1}`]?.pageBreak && (() => {
          const previous = byParagraph.get(globalPara - 1);
          const page = pitches.get(`page:${section}:${para}`);
          if (!page || previous?.length !== 1 || previous[0].ctrlId !== 'tbl' ||
              byParagraph.get(globalPara)?.length || !doc.getParagraphLength(section, para)) return false;
          const boxes = JSON.parse(doc.getTableCellBboxes(section, para - 1, previous[0].controlIndex));
          const paper = JSON.parse(doc.getPageInfo(page));
          return boxes.length && boxes.every((b: any) => b.pageIndex === page - 1) &&
            Math.abs((pitches.get(`top:${section}:${para}`) ?? -1) - paper.marginTop - paper.marginHeader) < .15;
        })();
      // Keep a whole-sheet floating grid on its own sheet if moving only
      // its opening rows would fill a short preceding page. Require both
      // surrounding native page transitions and a single intact grid.
      const ownSheet = !hasColumns && !noteStory && para > 0 && para + 1 < paragraphCount &&
        !structure?.pageBreak && !structure?.columnBreak && (() => {
          const current = byParagraph.get(globalPara);
          if (current?.length !== 1 || current[0].ctrlId !== 'tbl') return false;
          const pos = controlPosition(section, para, current[0].controlIndex);
          if (!pos?.page || pitches.get(`page:${section}:${para - 1}`) !== pos.page - 1 ||
              pitches.get(`page:${section}:${para + 1}`) !== pos.page + 1 ||
              doc.getParagraphLength(section, para) && doc.getTextRange(section, para, 0, 0xffffffff).trim()) return false;
          const page = JSON.parse(doc.getPageInfo(pos.page));
          const top = page.marginTop + page.marginHeader, height = page.footerArea?.y - top;
          const prior = pitches.get(`top:${section}:${para - 1}`);
          if (!prior || prior > top + height / 3 || pos.y < top - .15 || pos.h < .9 * height ||
              pos.y + pos.h > page.footerArea.y + .15) return false;
          const props = JSON.parse(doc.getTableProperties(section, para, current[0].controlIndex));
          if (props.treatAsChar || props.textWrap !== 'TopAndBottom' || props.hasCaption) return false;
          const boxes = JSON.parse(doc.getTableCellBboxes(section, para, current[0].controlIndex));
          return boxes.length > 0 && boxes.every((b: any) => b.pageIndex === pos.page);
        })();
      const pageStart = properties.pageBreakBefore || structure?.pageBreak || isolatedAfterGrid || ownSheet;
      const startsNewFlow = pageStart || structure?.columnBreak || structure?.columns;
      if (structure?.columns) { closeColumns(); columnCount = structure.columns.count; columnSpace = structure.columns.space; columnBalance = !!structure.columns.balance; openColumns(); }
      const restart = restarts.get(`${section}:${para}`);
      if (pageStart && restart === undefined) { closeColumns(); append('<div data-page-break="true"></div>'); openColumns(); }
      else if (structure?.columnBreak) append('<div data-column-break="true"></div>');
      const stories = storyChanges.get(`${section}:${para}`);
      if (para && (stories || restart !== undefined)) {
        closeColumns();
        // The new DOCX section must only hide its first header/footer when
        // the HWP source has a hiding control at this boundary.
        currentPage = { ...currentPage, ...(restart === undefined ? {} : { differentFirstPage: false }),
          ...stories, pageNumberStart: restart, breakType: restart === undefined ? 'continuous' : 'nextPage' };
        restorePageNumber(currentPage);
        append(`<div data-section-page="${escape(JSON.stringify(currentPage))}"></div>`); openColumns();
      }
      // Some forms are editable text tables over a paper/background picture
      // in the same anchor paragraph. Stacking both blocks doubles their
      // height. Preserve an unambiguous one-cell overlay as a local backdrop.
      const tableBackgrounds = new Map<number, { html: string; original: string }>(), backgroundControls = new Set<number>();
      const paragraphControls = byParagraph.get(globalPara) ?? [];
      let relatedTableLayout: string | undefined;
      let sideBySideAnchor: ReturnType<typeof hwpSideBySideTableAnchor>;
      const pair = paragraphControls.filter(c => c.ctrlId !== 'secd' && c.ctrlId !== 'cold');
      if (para > 0 && !noteStory && !hasColumns && !stories &&
        (!startsNewFlow || (pageStart && !structure?.columns && !structure?.columnBreak)) &&
        paragraphControls.length === 2 && paragraphControls.every(c => c.ctrlId === 'tbl') &&
        !doc.getTextRange(section, para, 0, 0xffffffff).trim()) {
        const previous = byParagraph.get(globalPara - 1);
        const [left, right] = paragraphControls.map(c => controlPosition(section, para, c.controlIndex));
        if (!startsNewFlow && previous?.length === 1 && previous[0].ctrlId === 'tbl' && left && right &&
          !doc.getTextRange(section, para - 1, 0, 0xffffffff).trim()) {
          relatedTableLayout = sourceRelatedTableLayout(doc, section, para, previous[0].controlIndex,
            [paragraphControls[0].controlIndex, paragraphControls[1].controlIndex], [left, right], splitCellLines);
        }
        if (!relatedTableLayout && left && right && /^ *$/.test(doc.getTextRange(section, para, 0, 0xffffffff)))
          sideBySideAnchor = hwpSideBySideTableAnchor(doc, section, para,
            [paragraphControls[0].controlIndex, paragraphControls[1].controlIndex], [left, right]);
      }
      if (para === 0 && !noteStory && !hasColumns && !stories && pair.length === 2 &&
          pair.every(c => c.ctrlId === 'tbl') && /^ *$/.test(doc.getTextRange(section, para, 0, 0xffffffff))) {
        const [left, right] = pair.map(c => controlPosition(section, para, c.controlIndex));
        if (left && right) sideBySideAnchor = hwpSideBySideTableAnchor(doc, section, para,
          [pair[0].controlIndex, pair[1].controlIndex], [left, right]);
      }
      for (const table of paragraphControls.filter(c => c.ctrlId === 'tbl')) {
        try {
          const props = JSON.parse(doc.getTableProperties(section, para, table.controlIndex));
          const dims = JSON.parse(doc.getTableDimensions(section, para, table.controlIndex));
          if (props.treatAsChar || props.textWrap !== 'InFrontOfText' || dims.cellCount !== 1) continue;
          const cell = JSON.parse(doc.getCellProperties(section, para, table.controlIndex, 0));
          const position = controlPosition(section, para, table.controlIndex); if (!position) continue;
          const paragraph = JSON.parse(doc.getCellParaPropertiesAt(section, para, table.controlIndex, 0, 0));
          // A paragraph-relative picture follows the text, not the cell edge.
          // Middle/bottom alignment is safe only when the source text already
          // fills the cell: otherwise its alignment reserve moves the backdrop.
          if (cell.verticalAlign !== 0) {
            const key = `${section}:${para}:${table.controlIndex}:0:0`;
            const top = pitches.get(`top:${key}`), ink = pitches.get(`height:${key}`);
            const char = JSON.parse(doc.getCellCharPropertiesAt(section, para, table.controlIndex, 0, 0, 0));
            const line = pitches.get(key) ?? physicalLineHeight(paragraph, char);
            const reserve = top === undefined || ink === undefined ? NaN
              : top - position.y - px(cell.paddingTop) - (paragraph.spacingBefore || 0) / 2 - Math.max(0, line - ink) / 2;
            if (!Number.isFinite(reserve) || Math.abs(reserve) > 2 || pitches.get(`page:${key}`) !== position.page) continue;
          }
          const candidates = paragraphControls.filter(c => c.ctrlId === 'gso' && !backgroundControls.has(c.controlIndex)).flatMap(c => {
            try {
              const picture = JSON.parse(doc.getPictureProperties(section, para, c.controlIndex)), box = controlPosition(section, para, c.controlIndex);
              if (!picture.treatAsChar || !box || box.page !== position.page || box.type !== 'image') return [];
              const overlap = Math.max(0, Math.min(box.x + box.w, position.x + position.w) - Math.max(box.x, position.x)) *
                Math.max(0, Math.min(box.y + box.h, position.y + position.h) - Math.max(box.y, position.y));
              if (overlap < Math.max(box.w * box.h, position.w * position.h) * .9) return [];
              const image = fragment(doc.exportControlHtml(section, para, '[]', c.controlIndex)).match(/<img\b[^>]*>/)?.[0];
              return image ? [{ c, box, image }] : [];
            } catch { return []; }
          });
          if (candidates.length !== 1) continue;
          const { c, box, image } = candidates[0];
          const geometry = { horizontalPosition: { relative: 'column', offset: Math.round((box.x - position.x - px(cell.paddingLeft)) * 9525) },
            verticalPosition: { relative: 'paragraph', offset: Math.round((box.y - position.y - px(cell.paddingTop) - (paragraph.spacingBefore || 0) / 2) * 9525) },
            wrap: { type: 0 }, behindDocument: true, layoutInCell: true, allowOverlap: true };
          tableBackgrounds.set(table.controlIndex, { original: image, html: image.replace(/\s(?:width|height|data-inline-image|data-image-floating)="[^"]*"/g, '').replace(/\s*\/?>$/, ` data-inline-image="true" data-image-floating="${escape(JSON.stringify(geometry))}" width="${box.w}" height="${box.h}" />`) });
          backgroundControls.add(c.controlIndex);
        } catch { /* Ambiguous overlays keep both original controls. */ }
      }
      const positions: number[] = JSON.parse(doc.getControlTextPositions(section, para));
      const textLength = doc.getParagraphLength(section, para);
      const wrapKey = `${section}:${para}`;
      const wrapPage = pitches.get(`page:${wrapKey}`), wrapX = pitches.get(`x:${wrapKey}`), wrapY = pitches.get(`top:${wrapKey}`);
      const wrapOrigin = columnCount === 1 && properties.indent < 0 && !pitches.has(`cross-page:${wrapKey}`) &&
        wrapPage !== undefined && wrapX !== undefined && wrapY !== undefined && wrapX >= 0 && wrapY >= 0
        ? { page: wrapPage + 1, x: wrapX, y: wrapY } : undefined;
      const recordBodyWidth = columnCount === 1 && properties.alignment === 'justify' && properties.indent <= 0 &&
        !pitches.has(`cross-page:${wrapKey}`);
      const following = para + 1 < paragraphCount ? byParagraph.get(globalPara + 1) : undefined;
      const next = following?.length === 1 ? following[0] : undefined;
      // A stored heading immediately before an inline table can keep that
      // table on the authored sheet, where an extra fallback line cannot.
      const singleBodyLine = !noteStory && !paragraphControls.length && !startsNewFlow && recordBodyWidth && wrapOrigin &&
        pitches.get(`lines:${wrapKey}`) === 1 && next?.ctrlId === 'tbl' && (() => {
          try {
            const table = JSON.parse(doc.getTableProperties(section, para + 1, next.controlIndex));
            const grid = JSON.parse(doc.getTableDimensions(section, para + 1, next.controlIndex));
            const box = controlPosition(section, para + 1, next.controlIndex);
            return table.treatAsChar && !table.hasCaption && grid.cellCount === 1 && box &&
              box.page + 1 === wrapOrigin.page && box.y > wrapOrigin.y;
          } catch { return false; }
        })();
      const range = (start: number, end: number) => {
        const html = fragment(doc.exportSelectionHtml(section, para, start, para, end));
        // Control positions can extend past a control-only paragraph's text.
        // getTextRange takes a count, whereas selection HTML takes an end.
        if (start >= textLength || end <= start) return html;
        const text = doc.getTextRange(section, para, start, Math.min(end, textLength) - start);
        const withBreaks = restoreHardLineBreaks(html, [...text.matchAll(/\n/g)].map(m => m.index!));
        const runs = sourceFontRuns(doc.getCharShapeRuns(section, para, start, Math.min(end, textLength)), start, text,
          offset => JSON.parse(doc.getCharPropertiesAt(section, para, offset)), fontRuns, true);
        const joined = !noteStory && !paragraphControls.length && !positions.length && start === 0 && end >= textLength &&
          columnCount === 2 && properties.alignment === 'justify' && !properties.marginLeft && !properties.marginRight &&
          wrapPage !== undefined && !pitches.has(`cross-page:${wrapKey}`) && !/<(?:sup|sub)\b/i.test(withBreaks)
          ? joinedColumnMetrics(wrapPage, section, para, properties.indent, text, runs, metadata?.fontSpace, () => pageLayer(wrapPage)) : undefined;
        const scripts = restoreScriptFonts(withBreaks, text, runs, columnCount > 1, metadata?.latinFaces, joined?.fields, joined?.latin);
        const formatted = start === 0 && end >= textLength && positions.length === 0
          ? preserveHwpSourceSpaces(scripts, text, runs, metadata?.fontSpace,
            () => doc.getParagraphLineMetrics(section, para, '[]'), wrapOrigin, recordBodyWidth, !!singleBodyLine) : scripts;
        let result = formatted;
        if (text.includes('\u2007')) {
          const prefix = start ? doc.getTextRange(section, para, 0, start).length : 0;
          const fixed = (equationMetadata().get(`${section}:${para}`)?.fixedSpaces ?? [])
            .filter(offset => offset >= prefix && offset < prefix + text.length).map(offset => offset - prefix);
          result = restoreHwpFixedSpaces(formatted, text, fixed);
        }
        return columnCount === 2 && properties.alignment === 'justify' && start === 0 && end >= textLength &&
            positions.length === 0 && !pitches.has(`cross-page:${wrapKey}`)
          ? preserveHwpColumnLineEnds(result, text, () => doc.getParagraphLineMetrics(section, para, '[]'),
            properties.indent < 0 && properties.lineSpacingType === 'Percent' ? bodyLines.get(wrapKey) : undefined) : result;
      };
      const whole = range(0, 0xffffffff);
      let open = whole.match(/^<p\b[^>]*>/)?.[0] ?? '<p style="">';
      if (columnCount > 1 && columnLines && !columnBalance) {
        const lines=columnLines(section,para,columnCount,columnSpace);
        if (lines) open=open.replace(/^<p\b/,'<p'+lines);
      }
      const painted = bodyLines.get(wrapKey), bodyX = wrapX ?? pitches.get(`leading-x:${wrapKey}`);
      if (columnCount === 2 && !noteStory && !positions.length && wrapPage !== undefined && painted?.length === 1 &&
          !pitches.has(`cross-page:${wrapKey}`) && properties.alignment === 'justify' && properties.indent < 0 &&
          !properties.marginRight && properties.headType === 'None' && !open.includes(hwpSourceWrapAttribute)) {
        const proof = columnRunWidths(wrapPage, section, para, doc.getTextRange(section, para, 0, textLength), properties.indent);
        if (proof) open = open.replace(/>$/, ` ${hwpSourceWrapAttribute}="${escape(JSON.stringify(proof))}">`);
      }
      const tailRightMargin = (() => {
        if (!recordBodyWidth || !properties.marginRight || properties.marginLeft || painted?.length !== 2 ||
            wrapPage === undefined || pitches.get(`page:${section}:${para + 1}`) !== wrapPage + 1 ||
            para + 1 >= paragraphCount || positions.length || properties.lineSpacingType !== 'Percent') return;
        const last = painted[1], paper = JSON.parse(doc.getPageInfo(wrapPage));
        const clearance = paper.footerArea?.y - last.y - last.h;
        const leading = properties.lineSpacing * last.h / 100 - last.h;
        if (Number.isFinite(clearance) && clearance >= 0 && clearance <= leading + .15) return Number(properties.marginRight);
      })();
      // A soft cut can reset the stored line position to zero. Confirm
      // the same text area on both sheets and the first continuation line
      // at the top of the following body before accepting that reset.
      const pageCut = (() => {
        if (columnCount !== 1 || noteStory || positions.length || properties.alignment !== 'justify' ||
            properties.indent >= 0 || properties.marginLeft || properties.marginRight || properties.widowOrphan ||
            !pitches.has('cross-page:' + wrapKey) || wrapPage === undefined || !painted || painted.length < 2 ||
            painted.length > 10 || painted[0].page !== wrapPage || painted[0].charStart !== 0) return;
        const cut = painted.findIndex(line => line.page !== wrapPage);
        const offset = painted[cut]?.charStart;
        if (cut < 1 || painted.slice(cut).some(line => line.page !== wrapPage + 1) ||
            !(offset && offset < textLength)) return;
        const first = JSON.parse(doc.getPageInfo(wrapPage)), next = JSON.parse(doc.getPageInfo(wrapPage + 1));
        if (first.sectionIndex === next.sectionIndex && first.columns?.length === 1 && next.columns?.length === 1 &&
            first.columns[0].x === next.columns[0].x && first.columns[0].width === next.columns[0].width &&
            Math.abs(painted[cut].y - next.marginTop - next.marginHeader) <= .16) return cut;
      })();
      const continuedBody = pageCut !== undefined;
      // Ragged-right hanging items have the same physical line markers
      // as justified body text. Require a uniform one-em hanging indent.
      const hangingList = !noteStory && columnCount === 1 && properties.alignment === 'left' &&
        painted && painted.length >= 2 && painted.length <= 4 && !properties.marginRight &&
        Math.abs(properties.indent + painted[0].h) < .1 && !pitches.has(`cross-page:${wrapKey}`);
      if ((recordBodyWidth || continuedBody || hangingList) && positions.length === 0 && properties.indent < 0 && painted?.length &&
          wrapPage !== undefined && bodyX !== undefined && wrapY !== undefined && bodyX >= 0 && wrapY >= 0 &&
          (continuedBody || painted.every(line => line.page === wrapPage)) && !properties.marginLeft && (!properties.marginRight || tailRightMargin) &&
          !properties.keepWithNext && !properties.keepLines && !properties.pageBreakBefore &&
          properties.lineSpacingType === 'Percent' && !properties.fontLineHeight) {
        const text = doc.getTextRange(section, para, 0, textLength);
        const nativeSingle = painted.length === 1 && properties.alignment === 'justify' &&
          text.length >= 12 && text.length <= 160 && /^[ \u00a0]/.test(text)
          ? nativeLineTypography(doc, section, para, textLength) : undefined;
        if (painted.length >= 2 || nativeSingle) {
          const terminalBodyBottom = !continuedBody && !hangingList && painted.length >= 2 && !properties.marginRight && columnCount === 1 &&
            !noteStory && para + 1 < paragraphCount && (pitches.get(`page:${section}:${para + 1}`) === wrapPage + 1 ||
              painted.length === 2 && text.includes('\n') && next?.ctrlId === 'tbl' &&
              controlPosition(section, para + 1, next.controlIndex)?.page === wrapPage + 1)
            ? JSON.parse(doc.getPageInfo(wrapPage)).footerArea?.y : undefined;
          const witnessed = preserveHwpBodyLineEnds(whole, text, () => doc.getParagraphLineMetrics(section, para, '[]'), {
            origin: { page: wrapPage + 1, x: bodyX, y: wrapY }, hanging: -properties.indent, painted, tailRightMargin, nativeSingle, terminalBodyBottom, continuedBody, pageCut,
            ...(hangingList && { alignment: 'left' as const }),
          });
          // Keep the print witness separate from the original fixed-space input.
          open = witnessed.match(/^<p\b[^>]*>/)?.[0] ?? open;
        }
      }
      const afterSpacer = `${section}:${para + 2}`, nextHeadY = pitches.get(`top:${afterSpacer}`);
      if (wrapPage !== undefined && wrapPage > 0 && wrapY !== undefined && nextHeadY !== undefined &&
          para > 0 && para + 2 < paragraphCount && columnCount === 1 && !startsNewFlow && !positions.length &&
          textLength >= 8 && textLength <= 120 && !properties.indent && !properties.marginLeft && !properties.marginRight &&
          pitches.get(`lines:${wrapKey}`) === 1 && pitches.get(`page:${section}:${para - 1}`) === wrapPage - 1 &&
          pitches.get(`page:${afterSpacer}`) === wrapPage && !open.includes(hwpSourceWrapAttribute) &&
          !metadata?.paragraphs[`${section}:${para + 1}`]?.pageBreak && !metadata?.paragraphs[afterSpacer]?.pageBreak) {
        const proof = sourceHwpPageHead(doc, section, para, wrapPage, wrapY, nextHeadY,
          doc.getTextRange(section, para, 0, textLength));
        if (proof) open = open.replace(/>$/, ` ${hwpSourceWrapAttribute}="${escape(JSON.stringify(proof))}">`);
      }
      if (columnCount === 1 && flowLines && ((!paragraphControls.length && !positions.length) ||
          (textLength > 0 && paragraphControls.length && paragraphControls.every(item => item.ctrlId === 'fn' || item.ctrlId === 'head' ||
            item.ctrlId === 'foot' || item.ctrlId === 'bokm' || !item.ctrlId || (!para && ['secd','cold','nwno','pghd'].includes(item.ctrlId)))))) {
        const lines=flowLines(section,para);
        if (lines) open=open.replace(/^<p\b/,'<p'+lines);
      }
      const blank = !textLength && !paragraphControls.length;
      if (whole.includes('\t')) open = open.replace(/>$/, `${hwpTabAttribute(equationMetadata().get(`${section}:${para}`)?.tabStops)}>`);
      else if (blank && properties.tabStops?.length)
        open = open.replace(/>$/, `${hwpTabAttribute(hwpExplicitTabStops(properties.tabStops))}>`);
      const paragraphChar = JSON.parse(doc.getCharPropertiesAt(section, para, 0));
      open = paragraphAutoSpace(cssStyle(open, paragraphCss(properties, paragraphChar)), properties);
      if (blank && /^#[0-9a-f]{6}$/i.test(paragraphChar.textColor))
        open = cssStyle(open, `color:${paragraphChar.textColor};`);
      if (blankAfterFloatingTable === para && !textLength && !paragraphControls.length && !startsNewFlow && !stories)
        open = cssStyle(open, 'margin-top:0px;');
      if (para > borderGroup.end) borderGroup = connectedHwpBorderGroup(doc, section, para, paragraphCount, properties, continuesBorder, supportsBorder);
      if (borderGroup.attribute) open = open.replace(/>$/, borderGroup.attribute + '>');
      const pitch = pitches.get(`${section}:${para}`);
      if (pitch) open = cssStyle(open, `line-height:${pitch}px;`);
      const sizes = [...whole.matchAll(/font-size:\s*([\d.]+)(pt|px)/gi)].map(m => Number(m[1]) * (m[2].toLowerCase() === 'pt' ? 4 / 3 : 1));
      const largest = sizes.reduce((maximum, size) => Math.max(maximum, size), 0);
      const smallest = sizes.reduce((minimum, size) => Math.min(minimum, size), Infinity);
      const base = pitch ?? physicalLineHeight(properties, paragraphChar);
      const percent = Number(properties.lineSpacing), font = Number(paragraphChar.fontSize) / 75;
      if (properties.lineSpacingType === 'Percent' && !properties.fontLineHeight && percent > 0 &&
          Number.isFinite(base) && base > 0 && font > 0 && sizes.length) {
        const sourceTextLine = percent > 100 && base > font && paragraphControls.length === 0 &&
          Math.abs(largest - font) < .06 && !/(?:\t|<(?:br|img|svg|u|s|del|sub|sup|mark)\b)/i.test(whole);
        const columnField = columnCount === 2 && properties.indent < 0 && paragraphControls.length === 1 &&
          !paragraphControls[0].ctrlId && !/<(?:img|svg|br|table)\b|\t/i.test(whole) &&
          Math.abs(largest - font) < .06 && base > font;
        // The reader reports the width inside the column's left inset.
        // A hanging label and its text (sometimes a third punctuation run)
        // can fit one native line while the Windows fallback adds a second.
        const insetColumn = windowsMetrics && columnCount === 2 && sourceTextLine &&
          properties.indent < 0 && properties.marginLeft > 0 && painted?.length === 1 &&
          !open.includes(hwpSourceWrapAttribute) && properties.alignment === 'justify';
        if ((sourceTextLine || columnField) && (!properties.indent || columnCount === 2 && properties.indent < 0) &&
            (!properties.marginLeft || insetColumn) && !properties.marginRight && !pitches.has(`cross-page:${wrapKey}`) &&
            painted?.length && (font >= 20 || painted.length === 1 || columnCount === 2) &&
            textLength >= 10 && painted.length <= 6 && painted.length === pitches.get(`lines:${wrapKey}`)) {
          const metrics = JSON.parse(doc.getParagraphLineMetrics(section, para, '[]'));
          const width = metrics.lines?.[0]?.width;
          if (metrics.stored && metrics.lines?.length === painted.length && width > 0 &&
              metrics.lines.every((l: any) => l.width === width) && textLength * font > width * .85)
            open = open.replace(/>$/, ` data-hwp-fit-line="${width + Math.min(0, properties.indent)} ${painted.length}">`);
        }
        // A final space after a tabbed field hangs outside the printed
        // column in HWP. Only measure an intact, unbroken source line.
        if (windowsMetrics && columnCount === 2 && !noteStory && !stories && !paragraphControls.length &&
            painted?.length === 1 && !pitches.has('cross-page:' + wrapKey) &&
            properties.indent < 0 && properties.marginLeft > 0 && !properties.marginRight &&
            properties.alignment === 'justify' && whole.includes('\t') && /\S $/.test(hwpRunText(whole)) &&
            !/<(?:img|svg|br|table|sup|sub|a|u|s)\b/i.test(whole) && !open.includes('data-hwp-fit-line')) {
          const native = JSON.parse(doc.getParagraphLineMetrics(section, para, '[]'));
          if (native.stored && native.controlCount === 0 && native.lines?.length === 1 &&
              native.lines[0].textStart === 0 && native.lines[0].width > 0)
            open = open.replace(/>$/, ` data-hwp-fit-line="${native.lines[0].width + properties.indent} 1 tab">`);
        }
        const continuation = !startsNewFlow && !stories && lastTopParagraph === para - 1;
        const atTop = sourceTextLine && columnCount === 1 && hwpBodyTextAtLineTop(doc, section, para, font, base,
          continuation ? 'continued' : 'body');
        if (atTop && textLength > 0 && entities(whole.replace(/<[^>]*>/g, '')).trim()) lastTopParagraph = para;
        const terminalPage = sourceTextLine && !startsNewFlow && !stories && !noteStory && columnCount === 1 &&
          properties.alignment === 'center' && !properties.indent && !properties.marginLeft && !properties.marginRight &&
          !properties.spacingBefore && !properties.spacingAfter && largest - smallest <= .1 &&
          breakAfter && wrapPage !== undefined && wrapY !== undefined
          ? sourceCenteredTerminalLine(doc, section, para, wrapPage, wrapY, font, base) : undefined;
        const largestScriptFont = () => Math.max(font, Math.round(largest * 1.5) / 1.5,
          ...Array.from(whole.matchAll(/data-hwp-script-size="([\d.]+)pt"/g), m => Number(m[1]) * 4 / 3));
        const terminalColumn = columnCount === 2 && !startsNewFlow && !stories && !noteStory &&
          metadata?.paragraphs[`${section}:${para + 1}`]?.columnBreak && properties.alignment === 'justify' &&
          !properties.marginRight && !properties.spacingBefore && !properties.spacingAfter &&
          !properties.keepLines && !properties.keepWithNext && !paragraphControls.length &&
          smallest >= font - .06 && largestScriptFont() < base && whole.includes('\t') &&
          !/<(?:br|img|svg|u|s|del|sub|sup|mark)\b/i.test(whole)
          ? sourceTabbedColumnTail(doc, section, para, font, base, properties.marginLeft, -properties.indent,
              equationMetadata().get(wrapKey)?.tabStops) : undefined;
        const questionPair = columnCount === 2 && !stories && !noteStory && !paragraphControls.length &&
          properties.alignment === 'justify' && properties.indent < 0 && properties.spacingAfter > 0 &&
          open.includes('columnPitches') && largest - smallest > .1
          ? sourceHwpQuestionPair(doc, section, para, metadata, hwpRunText(whole), base) : undefined;
        if (questionPair) {
          open = cssStyle(open, `--hwp-body-line:${encodeHwpBodyLine({ percent, font: Math.max(largest, font), base, questionPair })};`);
        } else if (terminalColumn) {
          open = cssStyle(open, `--hwp-body-line:${encodeHwpBodyLine({ percent, font, base, maxFont: largestScriptFont(), terminalColumn })};`);
        } else if (terminalPage) {
          open = cssStyle(open, `--hwp-body-line:${encodeHwpBodyLine({ percent, font, base, terminalPage })};`);
        } else if (largest - smallest > .1) {
          const witnessed = sourceTextLine && !atTop && columnCount === 1 && !startsNewFlow && !stories;
          const storedSingleLine = witnessed && sourceStoredMixedLine(doc, section, para, pitches, font, base);
          const mixedLinePair = witnessed && !storedSingleLine && !properties.spacingBefore && !properties.spacingAfter && whole.includes(hwpSourceWrapAttribute)
            ? sourceMixedBodyLinePair(doc, section, para, pitches, font, base, percent) : undefined;
          const bodyEndFit = sourceTextLine && atTop && !startsNewFlow && !stories && !properties.spacingBefore &&
            !properties.spacingAfter && sourceTerminalTextAtLineTop(doc, section, para, pitches, font, base)
            ? sourceHwpBodyEndFit(doc, section, para, pitches, pageLayer) : undefined;
          const storedUniformPair = atTop && !startsNewFlow && !stories && whole.includes(hwpSourceWrapAttribute) &&
            sourceUniformMixedLinePair(doc, section, para, pitches, font, base, properties);
          const maxFont = Math.max(largest, font);
          const columnWidth = columnCount === 2 && sourceTextLine && !stories && !noteStory &&
            properties.alignment === 'justify' && properties.indent < 0 && !properties.marginLeft && !properties.marginRight &&
            !properties.spacingBefore && textLength >= 8 && textLength <= 200
            ? sourceHwpMixedColumnPitch(doc, section, para, pitches, font, base, Number(properties.spacingAfter || 0) / 2) : undefined;
          const literal = columnWidth ? hwpRunText(whole) : '';
          const columnSingle = columnWidth && literal.trim() &&
            normalizeHwpWrapText(literal) === normalizeHwpWrapText(doc.getTextRange(section, para, 0, textLength))
            ? { width: columnWidth, fingerprint: hwpWrapFingerprint(literal) } : undefined;
          open = cssStyle(open, `--hwp-body-line:${encodeHwpBodyLine({ percent, font: maxFont, base,
            ...(storedSingleLine ? { storedSingleLine: true } : { align: atTop ? 'mixed-top' : undefined, mixedLinePair, columnSingle }),
            ...(bodyEndFit ? { bodyEndFit, maxFont } : {}), ...(storedUniformPair ? { storedUniformPair: true } : {}) })};`);
        } else if (atTop || sourceTextLine && columnCount === 1 && !startsNewFlow && !stories &&
          !Number(properties.spacingBefore) && !Number(properties.spacingAfter) &&
          (continuesBorder(para + 1) && sourceTerminalTextAtLineTop(doc, section, para, pitches, font, base) ||
            !properties.keepLines && !properties.keepWithNext && !properties.indent && !properties.marginLeft && !properties.marginRight &&
            sourceTextAfterInlineTableFits(doc, section, para, pitches, font, base))) {
          // A witnessed sheet end already positions the ink at the top.
          // Keep its full advance for Word even after the native writer
          // has materialized the next automatic break as a hard break.
          if (breakAfter) lastTopParagraph = para;
          open = cssStyle(open, `--hwp-body-line:${encodeHwpBodyLine({ percent, font, base, align: 'top' })};`);
        } else if (sourceTextLine && columnCount > 1) {
          const next = metadata?.paragraphs[`${section}:${para + 1}`];
          if ((next?.pageBreak || next?.columnBreak) && hwpBodyTextAtLineTop(doc, section, para, font, base, 'column-end')) {
            // The source em defines the line origin. Script-relative sizes
            // belong to the original text and are not a later resize.
            const maxFont = largestScriptFont();
            const columnFit = columnCount === 2 ? sourceHwpColumnEndFit(doc, section, para, pitches, pageLayer) : undefined;
            open = cssStyle(open, `--hwp-body-line:${encodeHwpBodyLine({ percent, font, base, maxFont, align: 'column-end', columnFit })};`);
          } else if (columnCount === 2 && pitch !== undefined && sourcePreciseColumnPitch(doc, section, para, pitches, font, base, percent)) {
            open = cssStyle(open, `--hwp-body-line:${encodeHwpBodyLine({ percent, font, base, precisePitch: true })};`);
          }
        }
      }
      if (!startsNewFlow && !stories && !noteStory && columnCount === 1 && !positions.length &&
          metadata?.paragraphs[`${section}:${para + 1}`]?.pageBreak && !open.includes(hwpSourceWrapAttribute) &&
          !/(?:\t|<(?:a|br|img|svg|u|s|del|sub|sup|mark)\b)/i.test(whole)) {
        const source = sourceHwpForcedBodyEnd(doc, section, para, pitches, pageLayer);
        if (source) open = open.replace(/>$/, ` ${hwpSourceWrapAttribute}="${escape(JSON.stringify(source))}">`);
      }
      if (!startsNewFlow && !stories && !noteStory && columnCount === 1 && positions.length === 2 &&
          paragraphControls.length === 2 && paragraphControls.every(control => control.ctrlId === 'fn') &&
          !open.includes(hwpSourceWrapAttribute) && !borderGroup.attribute &&
          !/(?:\t|<(?:a|br|img|svg|u|s|del|sub|sup|mark)\b)/i.test(whole)) {
        const noteControls = equationMetadata().get(wrapKey)?.controls.filter(control => control.kind === 'footNote') ?? [];
        const terminalNotes = noteControls.flatMap(control => {
          const note = noteStories.notes.find(n => n.id === control.noteId);
          const layout = parseHwpFootnoteLayout(note?.layout);
          const literal = note?.html && normalizeHwpWrapText(entities(note.html.replace(/<[^>]*>/g, '')));
          return layout && literal ? [{ mark: layout.mark, fingerprint: hwpWrapFingerprint(literal) }] : [];
        });
        if (terminalNotes.length === 2) {
          const source = sourceFootnoteTerminal(doc, section, para, pitches, positions, [terminalNotes[0], terminalNotes[1]]);
          if (source) open = open.replace(/>$/, ` ${hwpSourceWrapAttribute}="${escape(JSON.stringify(source))}">`);
        }
      }
      const inline = (html: string) => html.replace(/^<p\b[^>]*>\s*/, '').replace(/<\/p>\s*$/, '');
      const onlyFloating = (html: string) => html.includes('data-image-floating') && !html.replace(/<[^>]*>/g, '').trim() &&
        [...html.matchAll(/<img\b[^>]*>/g)].every(m => m[0].includes('data-image-floating'));
      const onlyWhitespace = (html: string) => !/<(?:br|img|table|svg)\b|data-(?:note-reference|page-number|symbol-font)/i.test(html) &&
        !entities(html.replace(/<[^>]*>/g, '')).trim();
      let cursor = 0, content = '', contentBytes = 0, lastInlineTable = false, firstBodyControl = true;
      let tableSpacesShareSourceLine = false;
      let tableFollowingHost: number | undefined;
      let hostOnPriorPage: ReturnType<typeof sourceHostOnPriorPage>;
      let inlineTail: { piece: number; line: number; width: number; left: number; available: number; wrapping: boolean; right: number; top?: number; bottom: number } | undefined;
      let replacedTextBox = false;
      const appendInline = (value: string) => { contentBytes += hwpHtmlBytes(value); checkHwpHtmlSize(size + contentBytes); content += value; };
      for (const c of byParagraph.get(globalPara) ?? []) {
        if (backgroundControls.has(c.controlIndex)) continue;
        if (['secd', 'cold', 'head', 'foot', 'pgnp', 'pgct', 'pghd', 'nwno'].includes(c.ctrlId)) continue;
        const startsWithControl = firstBodyControl;
        firstBodyControl = false;
        const pos = Math.max(cursor, positions[c.controlIndex] ?? cursor);
        appendInline(inline(range(cursor, pos))); cursor = pos;
        // Field starts have no native ctrlId. Resolve only an exact source
        // type/position/count match; an unknown drawing stays explicit.
        if (!c.ctrlId) {
          const unknown = paragraphControls.filter(control => !control.ctrlId && positions[control.controlIndex] === pos);
          const fields = equationMetadata().get(`${section}:${para}`)?.controls.filter(control => control.kind === 'fieldBegin' && control.offset === pos) ?? [];
          const field = unknown.length === fields.length ? fields[unknown.indexOf(c)] : undefined;
          const bookmark = field?.fieldType === 'BOOKMARK' ? hwpBookmark(field.bookmarkName) : undefined;
          if (bookmark) { appendInline(bookmark); continue; }
          if (field?.fieldId) {
            const entries = equationMetadata().get(wrapKey)!.controls;
            const end = entries[entries.indexOf(field) + 1];
            if(field.fieldType === 'CROSSREF' && field.referenceCode && end?.kind==='fieldEnd' && end.fieldId===field.fieldId && end.offset>pos && end.offset<=textLength){
              const display=doc.getTextRange(section,para,pos,end.offset-pos);
              const reference=parseReference(field.referenceCode);
              if(reference && /^\d{1,8}$/.test(display)){
                appendInline('<span data-word-reference="'+escape(reference.code)+'">'+display+'</span>');
                cursor=end.offset;
                continue;
              }
            }
            if (field.fieldType === 'HYPERLINK' && end?.kind === 'fieldEnd' && end.fieldId === field.fieldId && end.offset > pos && end.offset <= textLength) {
              const url = doc.getTextRange(section, para, pos, end.offset - pos);
              const label = inline(range(pos, end.offset));
              const target = hancomLinkTarget(url, field.fieldArgument);
              if (target && !/<(?:a|img|br|svg)\b/i.test(label) &&
                  entities(label.replace(/<[^>]*>/g, '')) === url) {
                appendInline(field.referenceCode && url.length <= 8000 ?
                  '<span data-word-reference="' + escape(field.referenceCode) + '">' + label + '</span>' :
                  `<a href="${escape(target)}">${label}</a>`);
                cursor = end.offset;
                continue;
              }
            }
            if (field.fieldType === 'CLICK_HERE' && paragraphControls.length === 1 && entries.length === 1 && pos < textLength) {
              const next = equationMetadata().get(`${section}:${para + 1}`)?.controls;
              if (next?.length === 1 && next[0].kind === 'fieldEnd' && next[0].fieldId === field.fieldId &&
                  next[0].offset > 0 && next[0].offset <= doc.getParagraphLength(section, para + 1) &&
                  doc.getTextRange(section, para, pos, textLength - pos).trim() &&
                  doc.getTextRange(section, para + 1, 0, next[0].offset).trim()) {
                warnings.add('누름틀은 표시된 텍스트로 가져옵니다. 누름틀 기능은 유지되지 않습니다.');
                continue;
              }
            }
          }
        }
        if (c.ctrlId === 'bokm') {
          const ordinal = paragraphControls.filter(c => c.ctrlId === 'bokm').indexOf(c);
          const name = equationMetadata().get(`${section}:${para}`)?.controls.filter(c => c.kind === 'bookmark')[ordinal]?.bookmarkName;
          const bookmark = hwpBookmark(name);
          if (bookmark) appendInline(bookmark);
          else warnings.add('일부 책갈피 이름을 가져오지 못했습니다. 본문 내용은 유지합니다.');
          continue;
        }
        onProgress?.({ label: c.ctrlId === 'tbl' ? '표를 변환하는 중…' : c.ctrlId === 'gso' ? '그림·도형을 변환하는 중…' : '문서 개체를 변환하는 중…' });
        let controlHtml = fragment(doc.exportControlHtml(section, para, '[]', c.controlIndex));
        if (!c.ctrlId && /^<!--\s*rhwp:\s*셀 안 CharOverlap\b/.test(controlHtml)) {
          const entries = equationMetadata().get(wrapKey)?.controls;
          const source = entries?.length === positions.length ? entries[c.controlIndex] : undefined;
          if (source?.offset === pos && (source.boxedDigit || source.circledNumber)) {
            const char = JSON.parse(doc.getCharPropertiesAt(section, para, pos));
            controlHtml = source.circledNumber ? circledCompositionHtml(source.circledNumber, char.fontSize)
              : boxedDigitHtml(source.boxedDigit, char.fontSize) ?? controlHtml;
          }
        }
        if (c.ctrlId === 'fn' || c.ctrlId === 'en') {
          const kind = c.ctrlId === 'fn' ? 'footNote' : 'endNote';
          const ordinal = paragraphControls.filter(x => x.ctrlId === c.ctrlId).indexOf(c);
          const note = equationMetadata().get(`${section}:${para}`)?.controls.filter(x => x.kind === kind)[ordinal];
          if (note) controlHtml = noteReference(note) ?? controlHtml;
        }
        if (c.ctrlId === 'atno') {
          const ordinal = paragraphControls.filter(c => c.ctrlId === 'atno').indexOf(c);
          const numeral=equationMetadata().get(wrapKey)?.controls.filter(c=>c.kind==='autoNum')[ordinal];
          const type=numeral?.numberType;
          const sequence = type==='PICTURE'?'그림':type==='TABLE'?'표':type==='EQUATION'?'수식':undefined;
          if(sequence && numeral?.number && Number.isInteger(numeral.number) && numeral.number>0)
            controlHtml='<span data-word-reference="SEQ '+sequence+' \\* ARABIC">'+numeral.number+'</span>';
          if (type === 'PAGE' || type === 'TOTAL_PAGE') controlHtml = `<span data-page-number="${type === 'PAGE' ? 'PAGE' : 'NUMPAGES'}">1</span>`;
        }
        if (c.ctrlId === 'gso') {
          const editableBox = !hasColumns && !stories && !properties.spacingBefore && !properties.spacingAfter &&
            paragraphControls.length <= 3 && paragraphControls.every(control => control.ctrlId === 'gso') &&
            (!content.trim() || onlyFloating(content)) && !doc.getTextRange(section, para, 0, 0xffffffff);
          const shapeMode = editableBox ? paragraphControls.length === 1 && !content.trim() ? 'both' : 'nested' : undefined;
          controlHtml = pictureHtml(section, para, c, paragraphControls) ?? shapeHtml(section, para, c, shapeMode) ?? controlHtml;
          if (editableBox && paragraphControls.length === 1 && controlHtml.startsWith('<img ') &&
              controlHtml.includes(' data-hwp-object=') && !controlHtml.includes(' data-image-floating=')) {
            const position = controlPosition(section, para, c.controlIndex);
            if (position?.type === 'group') {
              const height = Number(/\sheight="([\d.]+)"/.exec(controlHtml)?.[1]);
              const reserve = sourceInlineGroupReserve(doc, section, para, c.controlIndex, position, height);
              if (reserve !== undefined) open = cssStyle(open, `margin-top:${reserve}px;`);
            }
          }
          if (controlHtml.startsWith('<div data-document-textbox=')) {
            append(controlHtml);
            replacedTextBox = true;
            continue;
          }
          if (c.userDesc === 'OLE' && c.props.TreatAsChar) {
            const ordinal = paragraphControls.filter(c => c.userDesc === 'OLE').indexOf(c);
            const info = equationMetadata().get(`${section}:${para}`)?.controls.filter(c => c.kind === 'ole')[ordinal];
            const bytes = info?.binaryItem && serialized()[`BinData/${info.binaryItem}.OLE`];
            const preview = bytes ? olePreview(bytes, wmf => renderMetafile(doc, wmf, 'wmf')) : undefined;
            const width = px((c.props as any).Width), height = px((c.props as any).Height);
            if (preview && width > 0 && height > 0 && width <= 10000 && height <= 10000) {
              if (preview.svg !== undefined) {
                controlHtml = `<img data-inline-image="true" data-hwp-metafile="true" data-hwp-svg="${escape(preview.svg)}" src="data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVQIHWP4z8DwHwAFgAI/ScLbtAAAAABJRU5ErkJggg==" width="${width}" height="${height}" alt="OLE 미리보기" />`;
              } else {
                let binary = ''; for (let i = 0; i < preview.bytes.length; i += 8192) binary += String.fromCharCode(...preview.bytes.subarray(i, i + 8192));
                controlHtml = `<img data-inline-image="true" src="data:image/bmp;base64,${btoa(binary)}" width="${width}" height="${height}" alt="${escape('OLE 미리보기' + (preview.description ? ': ' + preview.description : ''))}" />`;
              }
              warnings.add('OLE 개체는 파일에 저장된 미리보기 그림으로 가져옵니다. 원본 OLE 데이터는 원본 한글 파일에 남아 있으며 편집본에서는 개체 내부를 편집할 수 없습니다.');
            }
          }
        }
        if (c.ctrlId === 'tbl') {
          const ordinal = (byParagraph.get(globalPara) ?? []).filter(c => c.ctrlId === 'tbl').indexOf(c);
          controlHtml = restoreCellContent(doc, section, para, c.controlIndex, ordinal, controlHtml, equationHtml, (path, index) => {
            try {
              const props = JSON.parse(doc.getCellShapePropertiesByPath(section, para, JSON.stringify(path), index));
              return objectHtml(cellShapePosition(section, para, path, index, props), props, props.description || '도형', true);
            } catch { return; }
          }, warnings, equationMetadata, restoredHeaders.has(`${section}:${para}`), (path, index, html) => {
            try {
              const props = JSON.parse(doc.getCellPicturePropertiesByPath(section, para, JSON.stringify(path), index));
              let picture = html.replace(/\s(?:alt|data-image-floating)="[^"]*"/g, '')
                .replace(/\s*\/?>$/, ` alt="${escape(props.description || '')}" />`);
              if (!props.treatAsChar) {
                const position = nestedPicturePosition(section, para, index, path, props);
                if (position) picture = picture.replace(/<img\b/, `<img data-image-floating="${escape(JSON.stringify(cellPictureGeometry(section, para, path, position, props)))}"`);
                else warnings.add('셀 안의 떠 있는 그림 위치를 확인하지 못해 일반 그림으로 가져왔습니다. 원본 배치를 확인하세요.');
              }
              return croppedPicture(picture, props);
            }
            catch { return html; }
          }, noteReference, (path, html, policy) => nestedTableGeometry(doc, section, para, path, html, pitches, whiteFills, policy, windowsMetrics),
            (key, html) => captionKeys.has(key) ? html.replace(/^<table\b/, `<table data-hwp-caption-key="${key}"`) : html,
            metadata?.fontSpace, metadata?.latinFaces,
            restoredFooters.has(wrapKey) && !failedFooters.has(wrapKey));
          const hasNextPageBreak = breakAfter && !hasColumns && paragraphControls.length === 1 &&
            !doc.getTextRange(section, para, 0, 0xffffffff).trim();
          controlHtml = tableGeometry(doc, section, para, c.controlIndex, paragraphControls, controlHtml, pitches, splitCellLines, hasNextPageBreak, whiteFills,
            (cell, p) => hwpTabAttribute(equationMetadata().get(`${section}:${para}/t${ordinal}/c${cell}/p${p}`)?.tabStops), metadata?.hwpxCellFontSpace, metadata?.hwpxCellRasterFills,
            (cell, p) => equationMetadata().get(`${section}:${para}/t${ordinal}/c${cell}/p${p}`)?.fixedSpaces, !!sideBySideAnchor, windowsMetrics, measureFlow && !hasColumns && !noteStory,
            id => layout?.(section, para)?.definitions.get(id), equationMetadata().get(wrapKey)?.tablePolicies?.[ordinal]?.noWrap);
          if (relatedTableLayout && c === paragraphControls[0])
            controlHtml = controlHtml.replace(/^<table\b/, `<table ${hwpRelatedTableLayoutAttribute}="${escape(relatedTableLayout)}"`);
          if (sideBySideAnchor && c === pair[0])
            controlHtml = controlHtml.replace(/^<table\b/, `<table data-table-anchor="${escape(JSON.stringify(sideBySideAnchor))}"`);
          const background = tableBackgrounds.get(c.controlIndex);
          if (background) {
            const target = /(<t[dh]\b[^>]*>\s*<p\b[^>]*>)/;
            if (target.test(controlHtml)) {
              controlHtml = controlHtml.replace(target, '$1' + background.html);
              warnings.add('겹친 표와 배경 그림은 편집 가능한 표와 셀 배경 그림으로 함께 가져옵니다.');
            } else {
              controlHtml = `<p>${background.original}</p>` + controlHtml;
              warnings.add('겹친 표의 배경 그림을 별도 그림으로 보존합니다. 원본 배치를 확인하세요.');
            }
          }
        }
        if (c.ctrlId === 'eqed') {
          const equation = JSON.parse(doc.getEquationProperties(section, para, c.controlIndex, -1, -1));
          const script = equation.script || '';
          try {
            controlHtml = equationHtml({ ...equation, script });
          } catch { controlHtml = ''; }
        }
        if (!controlHtml || /^<!--/.test(controlHtml)) {
          let detail = '';
          if (c.ctrlId === 'eqed') detail = JSON.parse(doc.getEquationProperties(section, para, c.controlIndex, -1, -1)).script ?? '';
          controlHtml = `<span>[${escape(c.userDesc || c.ctrlId)}${detail ? ': ' + escape(detail) : ' — 원본 보기에서 확인'}]</span>`;
          if (c.ctrlId === 'gso') {
            try {
              const count = doc.getCellParagraphCount(section, para, c.controlIndex, 0);
              if (count) controlHtml = fragment(doc.exportSelectionInCellHtml(section, para, c.controlIndex, 0, 0, 0, count - 1, 0xffffffff));
            } catch { /* Non-textbox shapes retain a visible placeholder. */ }
          }
          warnings.add(`${c.userDesc || c.ctrlId} 개체는 편집 가능한 원본 개체로 변환하지 못해 위치에 텍스트 표시를 남깁니다.`);
        }
        if (/^<(?:table|p)\b/.test(controlHtml)) {
          const inlineProperties = c.ctrlId === 'tbl' ? JSON.parse(doc.getTableProperties(section, para, c.controlIndex)) : undefined;
          const inlineTable = !!inlineProperties?.treatAsChar;
          const fixedFlowTable = singleGrids && columnCount === 1 && !inlineTable &&
            (inlineProperties?.pageBreak === 0 || inlineProperties?.pageBreak === 1) &&
            inlineProperties.textWrap === 'TopAndBottom' && inlineProperties.horzRelTo === 'Para' &&
            inlineProperties.vertRelTo === 'Para' && !inlineProperties.horzOffset && !inlineProperties.vertOffset;
          if (inlineTable && inlineProperties.pageBreak === 1 && !hasColumns && !startsNewFlow && paragraphControls.length === 1) {
            const previous = byParagraph.get(globalPara - 1), earlier = byParagraph.get(globalPara - 2);
            const blank = metadata?.paragraphs[`${section}:${para - 1}`];
            const distance = previous?.length === 1 && previous[0].ctrlId === 'tbl' ? 1
              : !previous?.length && para >= 2 && earlier?.length === 1 && earlier[0].ctrlId === 'tbl' &&
                !blank?.pageBreak && !blank?.columnBreak ? 2 : undefined;
            const nativePage = distance && sourceKeptInlineTable(doc, section, para, c.controlIndex, distance, pitches);
            if (nativePage) controlHtml = controlHtml.replace(/^<table\b/, '<table data-hwp-kept-table-page="' + nativePage + '"');
          }
          const precedingBlank = metadata?.paragraphs[`${section}:${para - 1}`];
          if (inlineTable && inlineProperties.pageBreak === 2 && !hasColumns && !startsNewFlow && paragraphControls.length === 1 &&
              !precedingBlank?.pageBreak && !precedingBlank?.columnBreak) {
            const nativePage = sourceKeptInlineTableAfterBody(doc, section, para, c.controlIndex);
            if (nativePage) controlHtml = controlHtml.replace(/^<table\b/, '<table data-hwp-kept-table-page="' + nativePage + '"');
          }
          if (inlineTable && !doc.getTextRange(section, para, 0, 0xffffffff).trim()) {
            const lineIndex = JSON.parse(doc.getLineInfo(section, para, pos)).lineIndex;
            const char = JSON.parse(doc.getCharPropertiesAt(section, para, pos));
            const leading = structure?.lineSpacings?.[lineIndex] ??
              (['Percent', 'SpaceOnly'].includes(properties.lineSpacingType) ? physicalLineHeight(properties, char) - Number(char.fontSize) / 75 : 0);
            // An inline table occupies the line's object height, followed by
            // the source line's extra leading. Removing the placeholder text
            // line must not also remove that independent gap.
            if (Number.isFinite(leading) && leading > 0) {
              const props = JSON.parse(doc.getTableProperties(section, para, c.controlIndex));
              controlHtml = controlHtml.replace(/^<table\b[^>]*>/, tag => cssStyle(tag, `margin-bottom:${Math.round((px(Math.max(0, Number(props.outerBottom) || 0)) + leading) * 100) / 100}px;`));
            }
          }
          // Spaces before an inline table share the table's line. Keep their
          // text, but do not turn them into an additional full-height line.
          // A positive subpixel pitch also survives DOCX exact-line spacing.
          const spacesOnObjectLine = !!content.trim() && inlineTable && paragraphControls.length === 1 && onlyWhitespace(content) &&
            /^ +$/.test(entities(content.replace(/<[^>]*>/g, ''))) &&
            JSON.parse(doc.getLineInfo(section, para, pos)).lineCount === 1;
          if (content.trim()) {
            const host = spacesOnObjectLine ? cssStyle(open, 'line-height:0.1pt;margin-bottom:0px;')
              .replace(/>$/, ' data-hwp-inline-table-spaces="true">')
              : inlineTable && onlyWhitespace(content) ? cssStyle(open, 'line-height:0.1px;margin-bottom:0px;')
              : onlyFloating(content) ? cssStyle(open, 'line-height:1px;margin-top:0;margin-bottom:0;') : open;
            append(host + content + '</p>');
          }
          const tableWidth = Number(controlHtml.match(/^<table[^>]*style="[^"]*width:([\d.]+)px/)?.[1]);
          const pd: PageDef = JSON.parse(doc.getPageDef(section));
          if (c.ctrlId === 'tbl' && !inlineTable) {
            const props = JSON.parse(doc.getTableProperties(section, para, c.controlIndex));
            if (columnCount === 2 && !noteStory && !stories && !content && !pos && c.pos === 0 && textLength &&
                paragraphControls.length === 1 && wrapPage !== undefined && wrapY !== undefined &&
                !pitches.has('cross-page:' + wrapKey) && props.textWrap === 'Square' &&
                !controlHtml.includes('data-table-anchor=') && !/<(?:img|svg)\b/.test(controlHtml) &&
                controlHtml.match(/<table\b/g)?.length === 1) {
              const position = controlPosition(section, para, c.controlIndex);
              const label = position && hwpColumnLabel(doc, section, para, c.controlIndex, props, position,
                { page: wrapPage, y: wrapY, left: properties.marginLeft, right: properties.marginRight, indent: properties.indent });
              if (label && label.rows.length === controlHtml.match(/<tr\b/g)?.length) {
                let row = 0;
                controlHtml = controlHtml.replace(/^<table\b/, `<table data-table-anchor="${escape(JSON.stringify(label.anchor))}"`)
                  .replace(/<tr\b[^>]*>/g, tag => cssStyle(tag, `height:${label.rows[row++]}px;`));
              }
            }
            if (columnCount > 1 && props.textWrap === 'TopAndBottom' && props.vertAlign === 'Bottom' &&
                (props.vertRelTo === 'Page' || props.vertRelTo === 'Paper' && props.horzAlign === 'Center')) {
              const position = controlPosition(section, para, c.controlIndex);
              const anchor = position && hwpBottomColumnTableAnchor(doc, props, section, para, c.controlIndex, position);
              if (anchor) {
                controlHtml = controlHtml.replace(/^<table\b/, `<table data-table-anchor="${escape(JSON.stringify(anchor))}"`);
                const gaps = bottomTableParagraphGaps(doc, section, para, c.controlIndex);
                if (gaps && gaps.length === controlHtml.match(/<p\b/g)?.length) {
                  let paragraph = 0;
                  controlHtml = controlHtml.replace(/<p\b[^>]*>/g, tag => {
                    const gap = gaps[paragraph++];
                    return gap ? cssStyle(tag, `margin-top:${gap}px;`) : tag;
                  });
                }
              }
            }
            if (props.textWrap === 'InFrontOfText' && props.vertRelTo === 'Para' && props.vertAlign === 'Top' &&
                !props.hasCaption && !hasColumns && !noteStory && !content.trim() && !textLength &&
                paragraphControls.length === 1 && doc.pageCount() === 1) {
              const pos = controlPosition(section, para, c.controlIndex);
              const page = JSON.parse(doc.getPageInfo(0));
              const runs = JSON.parse(doc.getPageTextLayout(0)).runs.filter((r: any) =>
                !r.headerFooter && r.parentParaIdx === undefined && r.secIdx === section);
              if (pos && pos.x >= page.bodyLeft && pos.x + pos.w <= page.bodyRight + .15 &&
                  pos.y >= page.marginTop + page.marginHeader && pos.y + pos.h <= page.footerArea.y &&
                  Math.abs(pos.h - px(props.tableHeight)) < .15 &&
                  runs.some((r: any) => !r.text?.trim() && r.paraIdx > para && r.y > pos.y && r.y < pos.y + pos.h) &&
                  runs.every((r: any) => !r.text?.trim() || r.y + r.h <= pos.y || r.y >= pos.y + pos.h)) {
                const anchor = { x: pos.x, y: page.footerArea.y - pos.y - pos.h, bottom: 0, overlay: 'page-bottom', avoidText: true };
                controlHtml = controlHtml.replace(/^<table\b/, `<table data-table-anchor="${escape(JSON.stringify(anchor))}"`);
              }
            }
            if (props.textWrap === 'InFrontOfText' && ['Page', 'Paper'].includes(props.vertRelTo) && props.vertAlign === 'Bottom' && !props.hasCaption) {
              const position = controlPosition(section, para, c.controlIndex);
              const pages = new Set(JSON.parse(doc.getTableCellBboxes(section, para, c.controlIndex)).map((b: any) => b.pageIndex));
              const height = px(pd.landscape ? pd.width : pd.height);
              const edge = height - (props.vertRelTo === 'Page' ? px(pd.marginBottom + pd.marginFooter) : 0);
              const gap = position && edge - position.y - position.h;
              if (position && pages.size === 1 && position.x >= 0 && Number.isFinite(gap) && gap >= -.5 && gap <= 1000)
                controlHtml = controlHtml.replace(/^<table\b/, `<table data-table-anchor="${escape(JSON.stringify({ x: position.x, y: Math.max(0, gap), bottom: 0,
                  overlay: props.vertRelTo === 'Page' ? 'page-bottom' : 'paper-bottom' }))}"`);
            }
          }
          if (inlineProperties && !inlineTable && !inlineProperties.hasCaption && !inlineProperties.allowOverlap && !inlineProperties.outerLeft &&
              inlineProperties.horzRelTo === 'Column' && inlineProperties.vertRelTo === 'Para' && inlineProperties.horzAlign === 'Left' &&
              inlineProperties.textWrap === 'TopAndBottom' && inlineProperties.horzOffset > 0 && inlineProperties.horzOffset <= 32767 &&
              !controlHtml.includes('data-table-anchor=')) {
            const inset = Math.round(px(inlineProperties.horzOffset) * 100) / 100;
            controlHtml = controlHtml.replace(/^<table\b[^>]*>/, tag => cssStyle(tag, 'margin-left:' + inset + 'px;'));
          }
          if (inlineTable && columnCount === 1) {
            const position = controlPosition(section, para, c.controlIndex);
            const gap = c === pair[1] ? sideBySideAnchor?.right : undefined;
            const left = gap !== undefined && controlPosition(section, para, pair[0].controlIndex);
            let x = left && position && position.x < left.x + left.w ? left.x + left.w + gap : position?.x;
            // A nested grid can make an inline cell wider than its declared
            // grid. The reader keeps the far edge and expands to the left.
            // Reusing the expanded edge as a new indent on every save would
            // move the table another pixel left on each round trip.
            if (gap === undefined && position && paragraphControls.length === 1 && inlineProperties.outerLeft >= 0 &&
                !properties.marginLeft && !properties.indent && !inlineProperties.horzOffset && controlHtml.indexOf('<table', 1) >= 0) {
              const inset = px(pd.marginLeft + inlineProperties.outerLeft);
              const width = px(inlineProperties.tableWidth);
              if (position.w > width && position.w - width < 4 &&
                  Math.abs(position.x + position.w - inset - width) <= .12 &&
                  !doc.getTextRange(section, para, 0, 0xffffffff)) x = inset;
            }
            if (x !== undefined) controlHtml = controlHtml.replace(/^<table\b[^>]*>/, tag => cssStyle(tag, `margin-left:${Math.round((x - px(pd.marginLeft)) * 100) / 100}px;`));
          } else if (inlineTable && columnCount === 2 && paragraphControls.length === 1 && properties.marginLeft > 0 &&
              !properties.marginRight && !content.trim() && !doc.getTextRange(section, para, 0, 0xffffffff) &&
              inlineProperties.horzRelTo === 'Para' && inlineProperties.horzAlign === 'Left' &&
              inlineProperties.textWrap === 'TopAndBottom' && !inlineProperties.horzOffset && !inlineProperties.outerLeft &&
              !inlineProperties.hasCaption && inlineProperties.restrictInPage && !inlineProperties.allowOverlap) {
            const dimensions = JSON.parse(doc.getTableDimensions(section, para, c.controlIndex));
            if (dimensions.cellCount === 1 && dimensions.rowCount === 1 && dimensions.colCount === 1) {
              const position = controlPosition(section, para, c.controlIndex);
              const indent = position && sourceInlineColumnTableIndent(doc, section, para, c.controlIndex, position, properties.marginLeft);
              if (indent) controlHtml = controlHtml.replace(/^<table\b[^>]*>/, tag => cssStyle(tag, `margin-left:${indent}px;`));
            }
          }
          const fullWidth = columnCount > 1 && tableWidth > px((pd.landscape ? pd.height : pd.width) - pd.marginLeft - pd.marginRight) / columnCount * 1.35;
          // Native paste can put the paper background on an independent
          // line before a page-wide column title. It is still on sheet one.
          const afterBackground = para === 1 && fullWidth && !noteStory && !section &&
            !doc.getTextRange(section,0,0,0xffffffff).trim() &&
            byParagraph.get(firstGlobal)?.some(ctrl=>ctrl.ctrlId==='gso' && ctrl.props?.TreatAsChar===0) &&
            byParagraph.get(firstGlobal)?.every(ctrl=>['secd','cold','head','foot','pgnp','pghd'].includes(ctrl.ctrlId) ||
              ctrl.ctrlId==='gso' && ctrl.props?.TreatAsChar===0);
          // Pasting page labels can also create a separate paragraph
          // before a paper-relative form. Require the full form checks
          // for a later host; otherwise normal text must keep flowing.
          const formHost = para > 0 && !hasColumns && !stories && !noteStory &&
            inlineProperties?.textWrap === 'TopAndBottom' && inlineProperties.vertRelTo === 'Paper' &&
            inlineProperties.horzRelTo === 'Paper' && !inlineProperties.treatAsChar;
          if ((para === 0 || afterBackground || formHost) && /^<table\b/.test(controlHtml) && tableWidth >= px((pd.landscape ? pd.height : pd.width) - pd.marginLeft - pd.marginRight) * .8) {
            const props = JSON.parse(doc.getTableProperties(section, para, c.controlIndex)), position = controlPosition(section, para, c.controlIndex);
            const pages = new Set(JSON.parse(doc.getTableCellBboxes(section, para, c.controlIndex)).map((b: any) => b.pageIndex));
            if (position && pages.size === 1 && (!afterBackground ||
                !props.treatAsChar && props.textWrap === 'TopAndBottom' && props.vertRelTo === 'Paper' &&
                props.horzRelTo === 'Paper' && position.page === 0 && position.y < px(pd.marginTop + pd.marginHeader))) {
              const anchor = formHost ? hwpPaperFormAnchor(doc, props, position)
                : !props.treatAsChar && props.textWrap === 'TopAndBottom' && props.vertRelTo === 'Paper' && props.horzRelTo === 'Paper'
                ? { x: position.x, y: position.y, bottom: px(props.outerBottom || 0) }
                : !hasColumns && !stories && !noteStory && props.textWrap === 'InFrontOfText'
                  ? hwpPaperFormAnchor(doc, props, position)
                  : startsWithControl && onlyWhitespace(content) ? hwpMarginCenteredTableAnchor(doc, props, position) : undefined;
              if (anchor) controlHtml = controlHtml.replace(/^<table\b/, `<table data-table-anchor="${escape(JSON.stringify(anchor))}"`);
            }
          }
          // A standalone empty host paragraph is the table's live flow
          // anchor, not an extra text line. Preserve its nonnegative offset
          // instead of pinning to cached page y. The native renderer applies
          // outerTop only for some relocated hosts; retain that distance only
          // when the source line and actual table independently confirm it.
          // Visible host text, negative offsets, captions and columns need
          // their own exclusion layout and retain the explicit fallback.
          if (!inlineTable && !hasColumns && /^<table\b/.test(controlHtml) && !/^<table\b[^>]*\bdata-table-anchor=/.test(controlHtml) &&
            paragraphControls.length === 1 && !doc.getTextRange(section, para, 0, 0xffffffff).trim() &&
            tableWidth >= px((pd.landscape ? pd.height : pd.width) - pd.marginLeft - pd.marginRight) * .8) {
            const props = JSON.parse(doc.getTableProperties(section, para, c.controlIndex)), position = controlPosition(section, para, c.controlIndex);
            const offset = px(Number(props.vertOffset)), outerTop = px(Number(props.outerTop));
            const firstLine = JSON.parse(doc.getParagraphLineMetrics(section, para, '[]')).lines?.[0];
            const sourceDistance = position && firstLine ? position.y - px(pd.marginTop + pd.marginHeader) - Number(firstLine.verticalPosition) - offset : NaN;
            const y = offset + (outerTop > 0 && Math.abs(sourceDistance - outerTop) <= .5 ? outerTop : 0);
            const x = position && (props.horzRelTo === 'Paper' ? position.x : position.x - px(pd.marginLeft));
            if (props.textWrap === 'TopAndBottom' && props.vertRelTo === 'Para' && props.vertAlign === 'Top' && !props.hasCaption &&
              ['Column', 'Para', 'Paper'].includes(props.horzRelTo) && Number(props.vertOffset) >= 0 && y >= 0 && x !== undefined && x >= 0) {
              const nativeFirstFragment = position && sourceNativeTableFragment(doc, section, para, c.controlIndex, position, props);
              const anchor = { x, y, bottom: px(props.outerBottom || 0), reference: 'paragraph',
                ...(props.horzRelTo !== 'Paper' ? { horizontal: 'margin' } : {}), ...(nativeFirstFragment ? { nativeFirstFragment } : {}) };
              controlHtml = controlHtml.replace(/^<table\b/, `<table data-table-anchor="${escape(JSON.stringify(anchor))}"`);
            }
          }
          if (c.ctrlId === 'tbl' && !inlineTable && !/^<table\b[^>]*\bdata-table-anchor=/.test(controlHtml))
            warnings.add('일부 떠 있는 표는 본문 흐름 안으로 옮깁니다. 음수 위치·호스트 본문·단·겹침·캡션은 원본과 다를 수 있습니다.');
          if (section === 0 && para === 0 && inlineTable && !hasColumns && !content.trim() &&
            paragraphControls.length > 1 && paragraphControls.at(-1) === c &&
            paragraphControls.slice(0, -1).every(control => ['secd', 'cold', 'pgnp'].includes(control.ctrlId) && control.pos < c.pos) &&
            !doc.getTextRange(section, para, 0, 0xffffffff) && !properties.pageBreakBefore && !structure?.pageBreak && !structure?.columnBreak &&
            !properties.spacingBefore && !properties.spacingAfter && properties.lineSpacingType === 'Percent' && !properties.fontLineHeight) {
            const props = JSON.parse(doc.getTableProperties(section, para, c.controlIndex));
            const position = controlPosition(section, para, c.controlIndex);
            const boxes = JSON.parse(doc.getTableCellBboxes(section, para, c.controlIndex));
            const lead = !props.hasCaption && Number(props.vertOffset) === 0 && position?.page === 0 && boxes.length &&
              boxes.every((box: any) => box.pageIndex === 0) && sourceInitialTableLead(doc,
                { index: c.controlIndex, textStart: c.pos, y: position.y, height: position.h }, font, percent, (pd.marginTop + pd.marginHeader) / 75);
            // The object remains inline. An ordinary exact-height paragraph
            // represents the source control line, with the table's outer top
            // reserved as following space in both Studio and standard DOCX.
            if (lead) append(`<p style="font-size:${font}px;line-height:${lead.advance}px;margin:0 0 ${lead.outerTop}px 0" data-word-line-rule="exact"></p>`);
          }
          if (fullWidth) { closeColumns(); append('<div data-column-count="1" data-column-space="0">'); }
          const tablePiece = pieces.length;
          if (c.ctrlId === 'tbl' && !inlineTable && columnCount === 2 && !pos && c.pos === 0 &&
              paragraphControls.length === 1 && !content && textLength && wrapPage !== undefined && wrapY !== undefined) {
            const position = controlPosition(section, para, c.controlIndex);
            const props = JSON.parse(doc.getTableProperties(section, para, c.controlIndex));
            const native = JSON.parse(doc.getParagraphLineMetrics(section, para, '[]'));
            if (position?.page === wrapPage && props.vertRelTo === 'Para' && props.textWrap === 'TopAndBottom' &&
                !props.hasCaption && native.stored && native.lines?.length === 1 && px(props.vertOffset) >= native.lines[0].height &&
                Math.abs(position.y - wrapY - px(props.vertOffset + props.outerTop)) < .2)
              tableFollowingHost = tablePiece;
          }
          // Section and column definitions precede the first table in
          // the HWP stream but occupy no space in its visible host line.
          const definitions = para === 0 && pair.length === 1 && pair[0] === c && paragraphControls.at(-1) === c &&
            paragraphControls.every((item, index) => item.pos === index * 8) ? paragraphControls.length - 1 : 0;
          if (c.ctrlId === 'tbl' && !inlineTable && !hasColumns && startsWithControl && !pos && c.pos === definitions * 8 &&
            paragraphControls.length === definitions + 1 && !content && textLength &&
            tableWidth >= px((pd.landscape ? pd.height : pd.width) - pd.marginLeft - pd.marginRight) * .8) {
            if (!definitions && !/^<table\b[^>]*\bdata-table-anchor=/.test(controlHtml))
              hostOnPriorPage = sourceHostOnPriorPage(doc, section, para, c.controlIndex, pitches);
            if (hostOnPriorPage || sourceHostBeforeFloatingTable(doc, section, para, c.controlIndex, pitches, definitions)) tableFollowingHost = tablePiece;
          }
          if (inlineTable && !hasColumns && !inlineProperties.hasCaption &&
              paragraphControls.every(control => control === c || ['secd','cold','pgnp','head','foot'].includes(control.ctrlId) ||
                (control.ctrlId === 'gso' && control.props?.TreatAsChar === 0)) &&
              !doc.getTextRange(section, para, 0, 0xffffffff).trim() && !/^<table\b[^>]*\bdata-table-anchor=/.test(controlHtml)) {
            const top = hwpInlineTableTop(inlineProperties.outerTop);
            if (top !== undefined)
              controlHtml = controlHtml.replace(/^<table\b/, `<table ${hwpInlineTableTopAttribute}="${top}"`);
            const bottom = hwpInlineTableBottom(inlineProperties.outerBottom);
            // Preserve the non-default native outer spacing independently
            // of a paragraph's line leading or its remaining page clearance.
            // Repeated HWPX saves may legitimately omit cached line segments.
            if (bottom !== undefined)
              controlHtml = controlHtml.replace(/^<table\b/, `<table ${hwpInlineTableBottomAttribute}="${bottom}"`);
          }
          if (measureFlow && !hasColumns && !noteStory && controlHtml.startsWith('<table')) {
            const candidate = controlPosition(section, para, c.controlIndex);
            const pos = bodyTables.get(positionKey(section, para, c.controlIndex)) ?? candidate;
            if (pos?.type === 'table') {
              const legend = pos.wrap === 'behindText' && pos.rowCount === 1 && pos.colCount === 1 &&
                pos.h <= 42 && pos.w < 360 && controlHtml.includes('<table', 6)
                ? legendGaps(doc, pos.page, section, para, c.controlIndex) : '';
              let illustrated = '';
              if (pos.rowCount >= 3 && pos.colCount === 1 && pos.rowCount <= 100 && controlHtml.includes('<table', 6) &&
                  controlHtml.includes('<img') && !controlHtml.includes('data-table-anchor=')) {
                const boxes: { pageIndex: number; row: number; y: number; h: number }[] =
                  JSON.parse(doc.getTableCellBboxes(section, para, c.controlIndex));
                if (boxes.length >= pos.rowCount && boxes.length <= pos.rowCount * 2 &&
                    boxes[0].pageIndex === pos.page && boxes.at(-1)!.pageIndex > pos.page) {
                  illustrated = ' data-hwp-illustrated="' + boxes.map(b => [b.pageIndex, b.row, b.y, b.h].join(' ')).join(';') + '"';
                }
              }
              const label = pair.length === 2 && pair[0].ctrlId === 'gso' && pair[1] === c &&
                wrapPage === 0 && pitches.get('lines:' + wrapKey) === 1 ? pair[0].controlIndex : undefined;
              const cover = !controlHtml.includes('data-table-anchor=') ? formCoverGuide(doc, section, para,
                c.controlIndex, pos, label, label === undefined ? undefined : controlPosition(section, para, label), wrapY) : '';
              controlHtml = controlHtml.replace(/^<table\b/, '<table' + guide(pos.page, pos.y, pos.h, pos.w, 0) + legend + illustrated + cover);
            }
            const sheet = scanSheets.get(positionKey(section, para, c.controlIndex));
            if (sheet && pos && sheet[0] > pos.page)
              controlHtml = controlHtml.replace(/^<table\b/, `<table data-hwp-scan-sheet="${sheet.join(' ')}"`);
          }
          // A paragraph-relative grid can continue across pages without
          // a Word-specific first-fragment hint. Let the source cell boxes
          // prove whether it actually spans more than one sheet.
          const anchoredFlow = singleGrids && columnCount === 1 && !inlineTable &&
            (inlineProperties?.pageBreak === 2 || inlineProperties?.pageBreak === 1) &&
            inlineProperties.textWrap === 'TopAndBottom' && inlineProperties.vertRelTo === 'Para' &&
            !inlineProperties.allowOverlap && !inlineProperties.cellSpacing && !inlineProperties.hasCaption &&
            (controlHtml.includes('data-table-anchor=') ||
              (inlineProperties.vertOffset > 0 && inlineProperties.horzRelTo === 'Column' &&
                !!doc.getTextRange(section, para, 0, 0xffffffff).trim()));
          // With a full-width square grid the Word projection has no
          // text beside it. Preserve its wrapping mode for the shared
          // border insets and repeated heading on the return trip.
          const squareFlow = singleGrids && columnCount === 1 && !inlineTable &&
            inlineProperties?.pageBreak === 2 && inlineProperties.repeatHeader &&
            inlineProperties.textWrap === 'Square' && !inlineProperties.allowOverlap &&
            !inlineProperties.cellSpacing && !inlineProperties.hasCaption &&
            inlineProperties.horzRelTo === 'Column' && inlineProperties.vertRelTo === 'Para' &&
            !inlineProperties.horzOffset && inlineProperties.vertOffset >= -750 && inlineProperties.vertOffset <= 0 &&
            !doc.getTextRange(section, para, 0, 0xffffffff).trim();
          if (c.ctrlId === 'tbl' && flowGrids && (anchoredFlow || squareFlow || columnCount === 1 && controlHtml.includes('data-hwp-table-continuation=') ||
              fixedFlowTable || inlineTable && (singleGrids && columnCount===1 || (c.props.Height ?? 0) >= 15000 && !fullWidth))) {
            const ordinal = paragraphControls.filter(item=>item.ctrlId==='tbl').indexOf(c);
            const flow = flowGrids(section,para,c.controlIndex,inlineTable || fixedFlowTable ? ordinal : undefined,singleGrids && columnCount===1);
            if (flow) controlHtml=controlHtml.replace(/^<table\b/, '<table data-hwp-flow-grid="'+flow+'"');
          }
          if (c.ctrlId === 'tbl' && columnCount > 1 && columnLines && !columnBalance && !fullWidth &&
              !controlHtml.startsWith('<table data-table-anchor=')) {
            const ordinal = paragraphControls.filter(item=>item.ctrlId==='tbl').indexOf(c);
            const lines = columnLines(section,para,columnCount,columnSpace,ordinal);
            if (lines) controlHtml=controlHtml.replace(/^<table\b/, '<table'+lines);
          }
          append(controlHtml);
          inlineTail = undefined;
          if (inlineTable && !fullWidth && columnCount === 1 && tableWidth > 0) {
            const position = controlPosition(section, para, c.controlIndex);
            const pages = new Set(JSON.parse(doc.getTableCellBboxes(section, para, c.controlIndex)).map((b: any) => b.pageIndex));
            const left = position ? position.x - px(pd.marginLeft) : 0;
            const available = px((pd.landscape ? pd.height : pd.width) - pd.marginLeft - pd.marginRight) - left;
            if (pages.size === 1 && available - tableWidth >= 1) {
              const props = JSON.parse(doc.getTableProperties(section, para, c.controlIndex));
              inlineTail = { piece: tablePiece, line: JSON.parse(doc.getLineInfo(section, para, pos)).lineIndex, width: tableWidth, left, available,
                wrapping: pos === 0 && paragraphControls.length === 1 && !props.hasCaption && !Number(properties.spacingBefore) && left >= 0 && tableWidth <= available * .65,
                right: px(Math.max(0, Number(props.outerRight) || 0)), top: hwpInlineTableTop(props.outerTop),
                bottom: px(Math.max(0, Number(props.outerBottom) || 0)) };
            }
          }
          if (fullWidth) { append('</div>'); openColumns(); }
          content = ''; contentBytes = 0;
          lastInlineTable = inlineTable;
          tableSpacesShareSourceLine = inlineTable && paragraphControls.length === 1 &&
            pos === 0 && /^ {1,256}$/.test(doc.getTextRange(section, para, 0, 0xffffffff)) &&
            JSON.parse(doc.getLineInfo(section, para, 0)).lineCount === 1;
        } else {
          appendInline(controlHtml.replace(/<img /g, '<img data-inline-image="true" '));
          lastInlineTable = false;
          tableSpacesShareSourceLine = false;
        }
      }
      appendInline(inline(range(cursor, 0xffffffff)));
      // A control offset can report line zero even though the stored
      // paragraph starts its text below a nearly full-width inline grid.
      if (inlineTail && inlineTail.available - inlineTail.width < font && textLength > 1 &&
          paragraphControls.length === 1 && !onlyWhitespace(content)) {
        const metrics = JSON.parse(doc.getParagraphLineMetrics(section, para, '[]'));
        if (metrics.stored && metrics.tables?.[0]?.inline && metrics.lines?.length > 1 &&
            metrics.lines[1].textStart === 8 && metrics.lines[0].height > font) inlineTail = undefined;
      }
      if (inlineTail && !onlyWhitespace(content) && !onlyFloating(content) &&
        !/<(?:br|table)\b/.test(content) && JSON.parse(doc.getLineInfo(section, para, cursor)).lineIndex === inlineTail.line &&
        JSON.parse(doc.getLineInfo(section, para, 0)).lineCount === inlineTail.line + 1) {
        // Inline tables and following text can share the same source line.
        // A borderless layout row preserves this editable relationship in
        // standard DOCX too, instead of inventing a paragraph below the table.
        // Restrict this to a source table on one page and its final text line.
        const { piece, width, left, available } = inlineTail;
        const table = pieces[piece];
        const gap = [...(table.match(/^<table\b[^>]*>/)?.[0] ?? '').matchAll(/margin-bottom:([\d.]+)px/g)].at(-1)?.[1] ?? '0';
        const inner = table.replace(/^<table\b[^>]*>/, tag => cssStyle(tag, 'margin-left:0;margin-right:0;margin-bottom:0;'));
        const cell = 'padding:0;border:none;vertical-align:bottom;';
        const tailWidth = Math.max(1, available - width);
        const tail = cssStyle(open, 'margin:0;text-indent:0;text-align:left;') + content + '</p>';
        // The wrapper stands in for this authored inline object's line.
        // Keep both measured short insets when native paste would add its own.
        const { top } = inlineTail;
        const bottom = hwpInlineTableBottom(Math.round(inlineTail.bottom * 75));
        const leading = top !== undefined && top < 283 ? ` ${hwpInlineTableTopAttribute}="${top}"` : '';
        const trailing = bottom === undefined ? '' : ` ${hwpInlineTableBottomAttribute}="${bottom}"`;
        const wrapped = `<table${leading}${trailing} style="width:${available}px;margin-left:${left}px;margin-bottom:${gap}px;border:none;"><tr><td colwidth="${Math.round(width)}" style="${cell}width:${width}px;">${inner}</td><td colwidth="${Math.round(tailWidth)}" style="${cell}width:${tailWidth}px;">${tail}</td></tr></table>`;
        size += hwpHtmlBytes(wrapped) - hwpHtmlBytes(table); checkHwpHtmlSize(size);
        pieces[piece] = wrapped; content = ''; contentBytes = 0;
      } else if (inlineTail?.wrapping && inlineTail.line === 0 && !onlyWhitespace(content) &&
        !/<(?:br|table|img|svg)\b|data-(?:note-reference|page-number|symbol-font)/.test(content) &&
        JSON.parse(doc.getLineInfo(section, para, 0)).lineCount > 1 && properties.lineSpacingType === 'Percent' && !properties.fontLineHeight) {
        // A leading inline label is an object on the first line, not a block
        // followed by a second paragraph. A paragraph-relative wrapping table
        // lets later text regain the full line width, including after edits.
        const { piece, left, right, bottom } = inlineTail;
        const anchor = { x: left, y: 0, bottom, reference: 'paragraph', horizontal: 'margin', wrap: 'right', right };
        const previous = pieces[piece];
        pieces[piece] = previous.replace(/^<table\b/, `<table data-table-anchor="${escape(JSON.stringify(anchor))}"`);
        size += hwpHtmlBytes(pieces[piece]) - hwpHtmlBytes(previous); checkHwpHtmlSize(size);
        // Cached first-line pitch includes the removed object's height. The
        // remaining paragraph must retain its text's own percentage leading.
        const sizes = [...content.matchAll(/font-size:\s*([\d.]+)(pt|px)/gi)].map(m => Number(m[1]) * (m[2].toLowerCase() === 'pt' ? 4 / 3 : 1));
        const font = Math.max(Number(paragraphChar.fontSize) / 75, ...sizes), base = font * Number(properties.lineSpacing) / 100;
        if (font > 0 && base > 0) open = cssStyle(open, `text-indent:0;line-height:${base}px;--hwp-body-line:${encodeHwpBodyLine({ percent: Number(properties.lineSpacing), font, base })};`);
      }
      if (!content && !textLength && !paragraphControls.length && columnCount === 1 && !startsNewFlow &&
          properties.lineSpacingType === 'Percent' && !properties.fontLineHeight &&
          !Number(properties.spacingBefore) && !Number(properties.spacingAfter)) {
        const line = sourceTerminalEmptyLine(doc, section, para, pitches, font, base, percent) ??
          (breakAfter
            ? sourceTerminalEmptyLineAfterTable(doc, section, para, pitches, font, base, percent) : null);
        if (line) open = cssStyle(open, `line-height:${line.base}px;--hwp-body-line:${encodeHwpBodyLine(line)};`);
      }
      // Keep real blank paragraphs, but avoid an extra empty paragraph after a table.
      if (content.trim() || !replacedTextBox && !paragraphControls.some(c => c.ctrlId === 'tbl')) {
        // A blank after a table can end the sheet with its remaining
        // leading outside the body. Require the next line at the new top.
        const trailingBlank = !textLength && wrapPage !== undefined && wrapY !== undefined &&
          byParagraph.get(globalPara - 1)?.some(c => c.ctrlId === 'tbl') &&
          pitches.get(`page:${section}:${para + 1}`) === wrapPage + 1 && (() => {
            const next = JSON.parse(doc.getPageInfo(wrapPage + 1));
            const y = pitches.get(`top:${section}:${para + 1}`);
            return next.columns?.length === 1 && y !== undefined &&
              Math.abs(y - next.marginTop - next.marginHeader) < .15;
          })();
        // At a page boundary only the ink of the final line has to
        // fit. The distance to a hypothetical following baseline is unused.
        // A witnessed top-aligned paragraph already accounts for this
        // trailing space and needs its original line pitch on DOCX save.
        if (lastTopParagraph !== para && wrapPage !== undefined && wrapY !== undefined && !noteStory && columnCount === 1 &&
            !paragraphControls.length && !properties.spacingAfter && !properties.spacingBefore &&
            properties.lineSpacingType === 'Percent' && base > font && font > 0 && largest <= font + .1 &&
            (trailingBlank || para + 1 === paragraphCount || breakAfter)) {
          const room = JSON.parse(doc.getPageInfo(wrapPage)).footerArea?.y - wrapY;
          if (room >= font - .15 && room < (trailingBlank ? base : base * 2)) {
            const metrics = JSON.parse(doc.getParagraphLineMetrics(section, para, '[]'));
            if (metrics.stored && metrics.lines?.length === 1 && Math.abs(metrics.lines[0].height - font) < .15 &&
                Math.abs(metrics.lines[0].height + metrics.lines[0].spacing - base) < .15)
              open = cssStyle(open, `line-height:${font}px;`);
          }
        }
        if (!noteStory && !paragraphControls.length && !startsNewFlow && recordBodyWidth && textLength &&
            !properties.spacingBefore && !properties.spacingAfter && !properties.indent && next?.ctrlId === 'tbl' &&
            wrapPage !== undefined && wrapY !== undefined && pitches.get('lines:' + wrapKey) === 1) {
          const lead = sourcePictureTableGap(doc, section, para, next.controlIndex, wrapPage, wrapY);
          if (lead) open = cssStyle(open, 'margin-bottom:' + lead + 'px;');
        }
        const clearance = clearanceAfterPicture.get(wrapKey);
        const paperGap = paperHeadingGaps.get(wrapKey);
        if (paperGap && !properties.spacingBefore && !startsNewFlow)
          open = cssStyle(open, `margin-top:${paperGap}px;`);
        if (clearance && !properties.spacingAfter && !startsNewFlow && !lastInlineTable && !textLength)
          open = cssStyle(open, `margin-bottom:${clearance}px;`);
        if (lastInlineTable && onlyWhitespace(content)) {
          open = tableSpacesShareSourceLine && /^ +$/.test(entities(content.replace(/<[^>]*>/g, '')))
            ? cssStyle(open, 'line-height:0.1pt;margin-top:0px;margin-bottom:0px;')
              .replace(/>$/, ' data-hwp-inline-table-spaces="after">')
            : cssStyle(open, 'line-height:0.1px;margin-top:0px;');
        }
        else if (onlyFloating(content))
          open = cssStyle(open, 'line-height:1px;margin-top:0;margin-bottom:0;');
        if (para === 0 && columnCount === 2 && properties.lineSpacingType === 'Percent' && !properties.fontLineHeight &&
            !properties.spacingBefore && !properties.spacingAfter && !/<(?:br|svg|table|sup|sub)\b|\bdata-(?:docx-tab|note-reference|document-field)/i.test(content)) {
          const art = content.match(/<img\b[^>]*>/gi) ?? [];
          const actualPage = pitches.get(`page:${section}:${para}`);
          if (actualPage !== undefined && art.length && art.every(image => image.includes('hwpPaperDrawing'))) {
            const text = entities(content.replace(/<[^>]*>/g, ''));
            const line = sourcePaperHeadingLine(doc, section, para, actualPage, text, percent, font, base);
            if (line) open = cssStyle(open, `--hwp-body-line:${encodeHwpBodyLine(line)};`);
          }
        }
        const imageControl = paragraphControls.find(c => c.ctrlId === 'gso');
        if (imageControl && paragraphControls.every(c => c === imageControl || c.ctrlId === 'pghd') &&
          (content.match(/<img\b/g) ?? []).length === 1 && !content.includes('data-image-floating=') &&
          (content.includes('data-hwp-object=') || columnCount === 2 || (columnCount === 1 && !textLength)) &&
          !doc.getTextRange(section, para, 0, 0xffffffff).trim()) {
          // The native object-only line includes the picture's descent inside
          // its measured height. Baseline-aligned CSS images add the font's
          // descent again. Keep the native top alignment as standard OOXML.
          const metrics = JSON.parse(doc.getParagraphLineMetrics(section, para, '[]'));
          const position = controlPosition(section, para, imageControl.controlIndex);
          if (position && (content.includes('data-hwp-object=')
            ? metrics.lines?.length === 1 && Math.abs(Number(metrics.lines[0].height) - position.h) <= 1
            : sourceTightInlinePicture(doc, section, para, imageControl.controlIndex, position)))
            open = open.replace(/>$/, ' data-word-text-alignment="top">');
        }
        const before = tableFollowingHost !== undefined && !onlyWhitespace(content) &&
          !/<(?:br|img|table|svg)\b|data-(?:note-reference|page-number|symbol-font)/i.test(content) && !content.includes('\t')
          ? tableFollowingHost : undefined;
        if (before !== undefined && hostOnPriorPage) {
          const { x, top, bottom, blankUsesTableGap } = hostOnPriorPage;
          const anchor = { x, y: top, bottom, reference: 'paragraph', horizontal: 'margin' };
          const original = pieces[before];
          pieces[before] = original.replace(/^<table\b/, `<table data-table-anchor="${escape(JSON.stringify(anchor))}"`);
          size += hwpHtmlBytes(pieces[before]) - hwpHtmlBytes(original); checkHwpHtmlSize(size);
          // Retain the real blank line. Its native top already includes the
          // table's outer gap, and the following text proves the full pitch.
          if (blankUsesTableGap) blankAfterFloatingTable = para + 1;
        }
        if (measureFlow && !hasColumns && !noteStory && wrapPage !== undefined && wrapY !== undefined &&
            !pitches.has('cross-page:' + wrapKey) && !/<(?:img|table|svg)\b/.test(content)) {
          const width = (pitches.get('ink-right:' + wrapKey) ?? 0) - (pitches.get('ink-left:' + wrapKey) ?? 0);
          open = open.replace(/^<p\b/, '<p' + guide(wrapPage, wrapY, pitches.get('height:' + wrapKey) ?? 0,
            width, pitches.get('lines:' + wrapKey) ?? 0));
        } else if (measureFlow && !hasColumns && !noteStory && painted && painted.length >= 2 &&
            !paragraphControls.length && !positions.length && properties.alignment === 'justify' &&
            properties.indent < 0 && !properties.marginLeft && !properties.marginRight &&
            properties.lineSpacingType === 'Percent' && smallest === largest && Math.abs(font - largest) < .06 &&
            !/<(?:img|svg|table|sup|sub|a)\b|\t/i.test(content) &&
            (content.match(/<br\b/gi) ?? []).length + 1 === painted.length) {
          const width = sourceSplitBodyWidth(doc, section, para, painted, font, base, -properties.indent);
          if (width) open = open.replace(/>$/, ` data-hwp-fit-line="${width} ${painted.length} body">`);
        } else if (measureFlow && !hasColumns && !noteStory && painted && painted.length >= 2 &&
            painted[0].page + 1 === painted.at(-1)!.page && !/<(?:img|br|svg|table|sup|sub)\b/.test(content)) {
          const split = painted.findIndex(line => line.page !== painted[0].page);
          if (split > 0) {
            const last = painted[split - 1];
            const position = [last.page, painted[0].y, last.y, last.h, painted[split].y];
            open = open.replace(/^<p\b/, '<p data-hwp-split-line="' + position.join(' ') + '"');
          }
        } else if (measureFlow && !hasColumns && !noteStory && wrapPage !== undefined && wrapY !== undefined &&
            paragraphControls.length > 1 && pitches.get('lines:' + wrapKey) === 1 && pair[0]?.ctrlId === 'tbl' &&
            (content.match(/data-image-floating=/g) ?? []).length === pair.length - 1 &&
            !/<(?:br|svg|table)\b/.test(content)) {
          const pictures = pair.slice(1).map(c => controlPosition(section, para, c.controlIndex));
          if (pictures[0]?.page > wrapPage && pictures.every(pos => pos?.page === pictures[0].page && pos.wrap === 'inFrontOfText')) {
            const width = (pitches.get('ink-right:' + wrapKey) ?? 0) - (pitches.get('ink-left:' + wrapKey) ?? 0);
            open = open.replace(/^<p\b/, '<p data-hwp-tail-page="' + pictures[0].page + '"' +
              guide(wrapPage, wrapY, pitches.get('height:' + wrapKey) ?? 0, width, 1));
          }
        } else if (measureFlow && !hasColumns && !noteStory && content.includes('<img') && paragraphControls.length === 1) {
          const pos = controlPosition(section, para, paragraphControls[0].controlIndex);
          if (pos && wrapPage !== undefined && wrapPage === pos.page + 1 && wrapY !== undefined && content.includes('data-image-floating=') &&
              pitches.get('lines:' + wrapKey) === 1 && !pitches.has('cross-page:' + wrapKey)) {
            const width = (pitches.get('ink-right:' + wrapKey) ?? 0) - (pitches.get('ink-left:' + wrapKey) ?? 0);
            open = open.replace(/^<p\b/, '<p' + guide(wrapPage, wrapY, pitches.get('height:' + wrapKey) ?? 0, width, 1) +
              ' data-hwp-prior-picture="true"');
          } else if (pos) open = open.replace(/^<p\b/, '<p' + guide(pos.page, pos.y, pos.h, pos.w, -1));
        }
        open = absoluteLine(open, properties, id => layout?.(section, para)?.definitions.get(id));
        append(styledParagraph(section, para, open, content, properties), before);
      }
      onProgress?.({ label: '본문·표·그림을 변환하는 중…', completed: globalPara + 1, total, unit: '문단' });
    }
    closeColumns();
  }
  for (const note of noteStories.notes) {
    const layout = note.layout ? ` ${hwpFootnoteLayoutAttribute}="${escape(note.layout)}"` : '';
    append(`<div data-document-note="${note.id}" data-note-kind="${note.kind}" data-note-label="${escape(note.label)}"${layout}>${note.html}</div>`);
  }
  onProgress?.({ label: '변환한 본문과 그림을 정리하는 중…' });
  let html = pieces.join('\n').replace(/\sdata-hwp-cell-paragraph="\d+"/g, '').replace(/<!--\s*rhwp:\s*셀 안 (ColumnDef|Bookmark|PageHide)\b[\s\S]*?-->/g, (_, type: string) => {
    warnings.add(type === 'ColumnDef' ? '표 안의 단 설정은 단일 흐름으로 가져옵니다. 원본의 셀 안 배치를 확인하세요.'
      : type === 'Bookmark' ? '책갈피 위치 정보는 편집본에 전달되지 않습니다. 본문 내용은 유지합니다.'
      : '원본의 쪽 숨김 설정은 편집본에 전달되지 않습니다. 본문 내용은 유지합니다.');
    return '';
  }).replace(/<div data-column-count="[^"]*"[^>]*>\s*<\/div>/g, '').replace(/<!--\s*rhwp:([\s\S]*?)-->/g, () => {
    warnings.add('표 안에 변환하지 못한 개체가 있습니다. 해당 위치의 표시와 원본을 확인하세요.');
    return '<span>[변환하지 못한 개체 — 원본 보기에서 확인]</span>';
  });
  // Verified Hancom glyph meanings, also used by the core reader's text paint.
  // Limit this to the two forms symbols; never guess arbitrary PUA meanings.
  // This Hancom line glyph advances half an em. A plain Unicode substitution
  // advances a full em in the fallback face and doubles the cut-line's width.
  html = html.replace(/<span style="([^"]*)">([^<]*\u{F081C}[^<]*)<\/span>/gu, (tag, css: string, text: string) => {
    const font = [...css.matchAll(/(?:^|;)font-size:([\d.]+)(pt|px)/g)].at(-1);
    if (!font) return tag;
    const size = Number(font[1]) * (font[2] === 'pt' ? 4 / 3 : 1);
    const content = text.split(/(\u{F081C}+)/gu).map(part => part.includes('\u{F081C}')
      ? `<span style="${css};letter-spacing:${-size / 2}px;">${part.replace(/\u{F081C}/gu, '┈')}</span>` : part).join('');
    return `<span style="${css}">${content}</span>`;
  }).replace(/\u{F081C}/gu, '┈').replace(/\u{F012B}/gu, '(인)');
  // Some HWPX manifests label embedded BMPs as application/octet-stream.
  // Sniff only known raster signatures; never permit arbitrary data resources.
  html = html.replace(/src="data:application\/octet-stream;base64,([A-Za-z0-9+/=\s]+)"/g, (source, base64: string) => {
    const b = base64.replace(/\s/g, '');
    const mime = b.startsWith('Qk') ? 'bmp' : b.startsWith('iVBORw0KGgo') ? 'png' : b.startsWith('/9j/') ? 'jpeg' : b.startsWith('R0lGOD') ? 'gif' : '';
    return mime ? `src="data:image/${mime};base64,${b}"` : source;
  });
  // A paragraph's CSS strut otherwise inherits Word's 11pt font even when every
  // HWP run is 9pt, inflating line-height percentages throughout long tables.
  html = html.replace(/<p\b([^>]*?\s)style="([^"]*)"([^>]*)>(\s*<span (?:data-hwp-source-tracking="[^"]*" )?style="([^"]*)">)/g, (_, before: string, css: string, after: string, span: string, runCss: string) => {
    const font = ['font-size', 'font-family'].map(key => runCss.match(new RegExp(`(?:^|;)${key}:([^;]+)`))?.[0]).filter(Boolean).join(';');
    return `<p${before}style="${css}${font};"${after}>${span}`;
  });
  // HWP percentage leading is based on the character em. Word's AUTO leading
  // multiplies a font's full line box instead, so preserve the physical pitch
  // for these imported paragraphs. Ordinary authored HTML keeps its own rule.
  html = html.replace(/<p\b[^>]*>/g, tag => {
    // Tabs and other source attributes must not bypass line normalization.
    // CSS percentages use the em; DOCX AUTO uses the larger font line box.
    const css = tag.match(/\sstyle="([^"]*)"/)?.[1] ?? '';
    const line = [...css.matchAll(/(?:^|;)line-height:([\d.]+)%;/g)].at(-1);
    const font = [...css.matchAll(/(?:^|;)font-size:([\d.]+)(pt|px)(?=;|$)/g)].at(-1);
    // Do not consume the semicolon: adjacent declarations can override one
    // another, and skipping the second would replace measured exact leading
    // with an earlier percentage again.
    if (!line || !font || [...css.matchAll(/(?:^|;)line-height:([^;]+)(?=;|$)/g)].at(-1)?.[1] !== line[1] + '%') return tag;
    const pitch = Number(font[1]) * (font[2] === 'pt' ? 4 / 3 : 1) * Number(line[1]) / 100;
    return cssStyle(tag, `line-height:${Math.max(.1, Math.round(pitch * 100) / 100)}px;`);
  });
  if (captionDefinitions.length) {
    const rendered = renderTableCaptions(doc, captionDefinitions, isolated => editableHwp(isolated, undefined, undefined, noteStory, captionDepth + 1));
    rendered.warnings.forEach(w => warnings.add(w));
    html = restoreTableCaptions(html, rendered.captions, warnings);
  }
  // Script-relative glyph sizes do not replace the base em in the preceding
  // paragraph and cell leading calculations.
  html = html.replace(/<span(?: style="([^"]*)")? data-hwp-script-size="([\d.]+pt)"( data-hwp-word-space="[\d -]+")?>/g,
    (_, style: string | undefined, size: string, space?: string) => `<span style="${style ?? ''}font-size:${size};"${space ?? ''}>`);
  checkHwpHtmlSize(hwpHtmlBytes(html));
  warnings.add('복잡한 표 테두리·셀 크기, 글상자·수식·각주·필드 등 고급 서식은 완전히 호환되지 않습니다. 편집본과 원본을 비교하세요.');
  return { html: html || '<p></p>', page: firstPage, warnings: [...warnings] };
}

export function setHwpPage(doc: HwpDocument, page: PageSettings, section = 0) {
  doc.setSectionDef(section, JSON.stringify({ hideEmptyLine: page.hideEmptyLines === true }));
  const m = page.margins ?? { top: page.margin, right: page.margin, bottom: page.margin, left: page.margin };
  const letter = page.size === 'Letter';
  const header = Math.min(m.top, page.headerDistance ?? Math.max(0, m.top / 2 - 3));
  const footer = Math.min(m.bottom, page.footerDistance ?? Math.max(0, m.bottom / 2 - 3));
  doc.setPageDef(section, JSON.stringify({ width: page.size === 'Custom' ? hu(page.width!) : letter ? 61200 : 59528, height: page.size === 'Custom' ? hu(page.height!) : letter ? 79200 : 84188, landscape: page.orientation === 'landscape',
    // HWP top/bottom margins locate the furniture at the paper edge; the
    // header/footer areas are the additional distance to the body boundary.
    marginTop: hu(header), marginRight: activeHwpHorizontalMargin(page, 'right') ?? hu(m.right),
    marginBottom: hu(footer), marginLeft: activeHwpHorizontalMargin(page, 'left') ?? hu(m.left),
    marginHeader: hu(m.top - header), marginFooter: hu(m.bottom - footer), marginGutter: hu(page.gutter ?? 0) }));
  if (page.columns) doc.setColumnDef(section, page.columns.count, page.columns.balance ? 1 : 0, 1, Math.round(page.columns.space * 75));
  for (const isHeader of [true, false]) {
    const text = page[isHeader ? 'header' : 'footer'];
    if (text) { doc.createHeaderFooter(section, isHeader, 0); doc.insertTextInHeaderFooter(section, isHeader, 0, 0, 0, text); }
  }
}

// The pinned native paste API returns success after converting oversized
// HTML to plain text. Keep each call within its structured UTF-8 budget.
const nativeStructuredPasteBytes = 2_000_000;
function pasteStructuredHwpHtml(doc: HwpDocument, html: string, pageBreak: string) {
  const before = '<p></p>';
  const fail = () => new Error('문서 내용을 구조를 유지한 한글 형식으로 변환하지 못했습니다.');
  if (hwpHtmlBytes(html) + before.length * 2 <= nativeStructuredPasteBytes) {
    if (!JSON.parse(doc.pasteHtml(0, 0, 0, before + html + before)).ok) throw fail();
    return;
  }

  // Prefer the existing printed page boundaries. An oversized page can be
  // split between complete sibling blocks without inserting a document break.
  const tail = 'WORDSTUDIO-PASTE-END-' + crypto.randomUUID();
  const after = '<p>' + tail + '</p>';
  const budget = nativeStructuredPasteBytes - before.length - after.length;
  let index = 0;
  const append = (body: string) => {
    const start = doc.getParagraphCount(0) - 1;
    if (start < 0 || doc.getParagraphLength(0, start) !== 0 ||
        !JSON.parse(doc.pasteHtml(0, start, 0, before + body + after)).ok) throw fail();
    const end = doc.getParagraphCount(0) - 1;
    if (end <= start || doc.getTextRange(0, end, 0, tail.length + 1) !== tail) throw fail();
    doc.deleteText(0, end, 0, tail.length);
    if (index++) {
      if (doc.getParagraphLength(0, start) !== 0) throw fail();
      doc.deleteParagraph(0, start);
    }
  };

  const batch: string[] = [];
  let size = 0;
  const appendPart = (part: string, bytes: number) => {
    if (bytes > budget) throw new Error('한 문단이나 개체의 변환 데이터가 한글 엔진의 문서 구조 보존 한도를 넘습니다.');
    if (size + bytes > budget) {
      append(batch.join(''));
      batch.length = 0;
      size = 0;
    }
    batch.push(part);
    size += bytes;
  };
  for (const [i, page] of html.split(pageBreak).entries()) {
    const part = i ? pageBreak + page : page;
    const bytes = hwpHtmlBytes(part);
    if (bytes <= budget) appendPart(part, bytes);
    else {
      const blocks = topLevelHwpPasteBlocks(part);
      if (!blocks) throw fail();
      for (const block of blocks) {
        let compact = block;
        // These disposable measurements have already been consumed by
        // planTableDesigns and stay on the source HTML for restoreFlowGrids.
        // Removing them only from the paste copy can keep a large grid
        // within the native parser's limit without splitting a merged row.
        if (hwpHtmlBytes(block) > budget && /^<table\b/i.test(block)) {
          compact = block.replace(/<(?:table|td|th)\b[^>]*>/gi, tag =>
            tag.replace(/ (?:data-export-strokes|data-hwp-flow-grid)="[^"]*"/g, ''));
        }
        appendPart(compact, hwpHtmlBytes(compact));
      }
    }
  }
  if (size) append(batch.join(''));
}

function pasteHwpBody(doc: HwpDocument, converted: string, breakToken: string, onProgress?: HwpProgressReporter) {
  checkHwpHtmlSize(hwpHtmlBytes(converted));
  // The first pasted paragraph inherits the host's paragraph shape even on
  // the multi-paragraph path. Sacrifice a leading blank, then remove both
  // sentinels. The writer rebuilds section controls from the section model.
  onProgress?.({ label: '본문·표·그림을 한글 문서로 변환하는 중…' });
  pasteStructuredHwpHtml(doc, converted, `<p>${breakToken}</p>`);
  onProgress?.({ label: '한글 문서의 쪽 나누기를 반영하는 중…' });
  // These edits address the parsed paragraph model. Intermediate pages
  // cannot be shown until the complete set of authored boundaries is in place.
  doc.beginBatch();
  try {
    const last = doc.getParagraphCount(0) - 1;
    if (last > 0 && doc.getParagraphLength(0, last) === 0) doc.deleteParagraph(0, last);
    if (doc.getParagraphCount(0) > 1) doc.deleteParagraph(0, 0);
    for (let p = 0; p < doc.getParagraphCount(0); p++) {
      if (doc.getTextRange(0, p, 0, 100) !== breakToken) continue;
      if (p + 1 < doc.getParagraphCount(0) && doc.getTextRange(0, p + 1, 0, 100) !== breakToken) doc.deleteParagraph(0, p);
      else doc.deleteText(0, p, 0, breakToken.length);
      doc.applyParaFormat(0, p, JSON.stringify({ pageBreakBefore: true }));
    }
  } finally { doc.endBatch(); }
}

export function serializeHwp(Core: typeof HwpDocument, html: string, page: PageSettings, format: 'hwp' | 'hwpx',
  onProgress?: HwpProgressReporter, textBoxes: readonly HwpExportTextBox[] = [], nativePrint?: NativePrintPlan
): { bytes: Uint8Array; pages: number; warnings: string[] } {
  if (typeof html !== 'string' || !html) throw new Error('저장할 편집 문서가 없습니다.');
  checkHwpHtmlSize(hwpHtmlBytes(html));
  if (!['hwp', 'hwpx'].includes(format)) throw new Error('지원하지 않는 한글 저장 형식입니다.');
  let doc = Core.createEmpty();
  try {
    // A real Hancom template supplies valid HWP 5.1 DocInfo and default styles.
    doc.createBlankDocument();
    const breakToken = 'WORDSTUDIO-PAGE-BREAK-' + crypto.randomUUID();
    // Grid keys match the editable text after the temporary empty-line
    // carriers are removed. Never measure their characters as cell text.
    const gridSource = nativePrint?.emptyParagraphs ?
      withoutPastedEmptyCarriers(html, nativePrint.emptyParagraphs) : html;
    const restoreGrid = planHwpGridRows(gridSource);
    const restoreNestedWidths = planNestedGridWidths(gridSource);
    const tables = stageHwpTables(html);
    const sections = stageHwpSections(tables.html, page);
    const furniture = stageHwpFurniture(sections.html, sections.settings, tables.stage);
    const notes = stageHwpNotes(furniture.html);
    const pictures = stageHwpPictures(notes.html, nativeStructuredPasteBytes);
    const restoreDesigns = planTableDesigns(pictures.html);
    const styles = stageParagraphStyles(pictures.html);
    const fields = stageHwpFields(styles.html);
    const navigation = stageHwpTextNavigation(fields.html);
    const columns = stageHwpColumns(navigation.html, page, sections.columnDefaults);
    let characters = stageHwpCharacterStyles(columns.html);
    const convertPageBreaks = (body: string) => body.replace(/<div\b[^>]*data-page-break=["'][^"']*["'][^>]*>[\s\S]*?<\/div>/gi, `<p>${breakToken}</p>`);
    const paste = (body: string) => pasteHwpBody(doc, convertPageBreaks(body), breakToken, onProgress);
    const retryPaste = (body: string) => {
      const retry = Core.createEmpty();
      doc.free();
      doc = retry;
      doc.createBlankDocument();
      paste(body);
    };
    paste(characters.html);
    let withCharacters: HwpDocument | null;
    try { withCharacters = characters.restore(Core, doc); }
    catch (error) {
      if (!characters.hasSourceFonts) throw error;
      withCharacters = null;
    }
    const warnings: string[] = [];
    if (fields.skippedLinks) warnings.push('지원하지 않는 링크 ' + fields.skippedLinks + '개는 표시 내용만 저장했습니다.');
    if (withCharacters === null && characters.hasSourceFonts) {
      // Font attribution is optional. Retry with the established width
      // transport so unsupported font runs cannot remove unrelated widths.
      characters = stageHwpCharacterStyles(columns.html, false);
      retryPaste(characters.html);
      withCharacters = characters.restore(Core, doc);
      warnings.push('일부 문자의 원본 글꼴을 한글 형식으로 옮기지 못했습니다.');
    }
    if (withCharacters === null) {
      // No temporary color or another run's ratio can leak into the file.
      retryPaste(columns.html);
      warnings.push('일부 글자의 장평을 한글 형식으로 옮기지 못했습니다.');
    } else if (withCharacters !== doc) { doc.free(); doc = withCharacters; }
    setHwpPage(doc, page);
    const textboxPaint: NativeBoxPaint = new Map();
    const withTextBoxes = restoreHwpExportTextBoxes(Core, doc, textBoxes, textboxPaint);
    if (withTextBoxes !== doc) { doc.free(); doc = withTextBoxes; }
    const withPictures = pictures.restore(Core, doc);
    if (withPictures !== doc) { doc.free(); doc = withPictures; }
    const withStyles = styles.restore(Core, doc, warnings);
    if (withStyles !== doc) { doc.free(); doc = withStyles; }
    const withFields = fields.restore(Core, doc);
    if (withFields !== doc) { doc.free(); doc = withFields; }
    const withNavigation = navigation.restore(Core, doc);
    if (withNavigation !== doc) { doc.free(); doc = withNavigation; }
    const empty = nativePrint?.emptyParagraphs;
    const withEmptyParagraphs = empty ? restorePastedEmptyParagraphs(Core, doc, empty) : doc;
    if (nativePrint && empty && !withEmptyParagraphs) {
      const result = serializeHwp(Core, withoutPastedEmptyCarriers(html, empty), page, format, onProgress,
        textBoxes, { ...nativePrint, emptyParagraphs: undefined });
      result.warnings.push('일부 빈 문단의 글자 서식을 한글 형식으로 옮기지 못했습니다.');
      return result;
    }
    if (withEmptyParagraphs && withEmptyParagraphs !== doc) { doc.free(); doc = withEmptyParagraphs; }
    const withTables = tables.restore(Core, doc);
    if (withTables !== doc) { doc.free(); doc = withTables; }
    const designed = restoreDesigns(Core, doc, warnings);
    if (designed !== doc) { doc.free(); doc = designed; }
    const withColumns = columns.restore(Core, doc);
    if (withColumns !== doc) { doc.free(); doc = withColumns; }
    const withNotes = notes.restore(Core, doc);
    if (withNotes !== doc) { doc.free(); doc = withNotes; }
    const withSections = sections.restore(Core, doc, setHwpPage);
    if (withSections !== doc) { doc.free(); doc = withSections; }
    const withFurniture = furniture.restore(Core, doc);
    if (withFurniture !== doc) { doc.free(); doc = withFurniture; }
    const nested = restoreNestedWidths(Core, doc);
    if (nested !== doc) { doc.free(); doc = nested; }
    const withGrid = restoreGrid(Core, doc);
    if (withGrid !== doc) { doc.free(); doc = withGrid; }
    const withTextboxPaint = restoreNativeBoxPaint(Core, doc, textboxPaint);
    if (withTextboxPaint !== doc) { doc.free(); doc = withTextboxPaint; }
    const withSplitGaps = restoreSplitTableGaps(Core, doc, nativePrint?.splitGaps, nativePrint?.pages);
    if (withSplitGaps !== doc) { doc.free(); doc = withSplitGaps; }
    const withTableLead = restoreNativeTableLead(Core,doc,nativePrint,format);
    if (withTableLead !== doc) { doc.free(); doc = withTableLead; }
    const withContinuationPlacement = restoreNativeContinuationPlacement(Core, doc, nativePrint?.continuations, nativePrint?.pages ?? 0, format);
    if (withContinuationPlacement !== doc) { doc.free(); doc = withContinuationPlacement; }
    const withPaperHeaderTable = restoreNativePaperHeaderTable(Core, doc, nativePrint?.paperHeaderTable);
    if (withPaperHeaderTable !== doc) { doc.free(); doc = withPaperHeaderTable; }
    const withPictureLine = restoreStandalonePictureLines(Core, doc, pictures.standaloneIds);
    if (withPictureLine !== doc) { doc.free(); doc = withPictureLine; }
    const withRasterTable = restoreNativeRasterTablePair(Core, doc, nativePrint?.rasterTablePairs, nativePrint?.pages);
    if (withRasterTable !== doc) { doc.free(); doc = withRasterTable; }
    const withEmptyFonts = restoreTerminalEmptyFonts(Core,doc,nativePrint?.terminalEmptyFonts,nativePrint?.pages);
    if (withEmptyFonts !== doc) { doc.free(); doc = withEmptyFonts; }
    const withTerminalBreak = restoreTerminalPageBreak(Core,doc,nativePrint?.terminalPageBreaks,nativePrint?.pages);
    if (withTerminalBreak !== doc) { doc.free(); doc = withTerminalBreak; }
    const withEmptyTableRows = restoreNativeEmptyTableRows(Core,doc,nativePrint?.emptyTableRows,nativePrint?.pages,format);
    if (withEmptyTableRows !== doc) { doc.free(); doc = withEmptyTableRows; }
    const withAuthoredTerminal = restoreAuthoredTerminalWrap(Core, doc, nativePrint?.authoredTerminalWraps, nativePrint?.pages);
    if (withAuthoredTerminal !== doc) { doc.free(); doc = withAuthoredTerminal; }
    const withSourcePageHead = restoreNativePageHead(Core, doc, nativePrint?.pageHeads, nativePrint?.pages);
    if (withSourcePageHead !== doc) { doc.free(); doc = withSourcePageHead; }
    const withAuthoredLine = restoreAuthoredNativeSingleLine(Core, doc, nativePrint?.authoredSingleLines, nativePrint?.pages);
    if (withAuthoredLine !== doc) { doc.free(); doc = withAuthoredLine; }
    if (format === 'hwpx') {
      const withTableFragment = restoreNativeTableFragment(Core, doc, nativePrint?.authoredTableFragments, nativePrint?.pages);
      if (withTableFragment !== doc) { doc.free(); doc = withTableFragment; }
    }
    const listKeys = nativePrint?.bullets && new Set(nativePrint.bullets.map(([key])=>key));
    const repeated: RepeatedGrid[] = [];
    const withFlowGrids = restoreGridsWithParagraphs(Core, doc, html, nativePrint?.flowLines, format, listKeys, repeated);
    if (withFlowGrids !== doc) { doc.free(); doc = withFlowGrids; }
    const withFlowLines = restoreFlowLines(Core,doc,nativePrint?.flowLines,format,doc.pageCount(),listKeys,undefined,html,nativePrint?.bullets);
    const fittedLines = withFlowLines !== doc;
    if (fittedLines) { doc.free(); doc = withFlowLines; }
    const withSingleGrids = fitSingleGrids(Core, doc, html, nativePrint?.flowLines, format, !fittedLines);
    if (withSingleGrids !== doc) { doc.free(); doc = withSingleGrids; }
    const withColumnAnchors = restoreColumnAnchors(Core,doc,html,nativePrint?.columnAnchors,nativePrint?.pages ?? 0,format);
    if (withColumnAnchors !== doc) { doc.free(); doc = withColumnAnchors; }
    const withColumnLines = restoreColumnLines(Core,doc,html,nativePrint?.pages,format);
    if (withColumnLines !== doc) { doc.free(); doc = withColumnLines; }
    const printed = restorePrintedParagraphs(Core,doc,format,nativePrint?.paragraphs,nativePrint?.pages ?? 0);
    if (printed !== doc) { doc.free(); doc = printed; }
    const printedGrids = restorePrintedGrids(Core,doc,format,nativePrint?.grids,nativePrint?.pages ?? 0,nativePrint?.paragraphs,nativePrint?.gridPageKeys);
    if (printedGrids !== doc) { doc.free(); doc = printedGrids; }
    if (html.includes('data-word-no-wrap-dxa=')) {
      const labels = restorePrintedLabels(Core,doc,format);
      if (labels !== doc) { doc.free(); doc = labels; }
    }
    const lists = restoreNativeBullets(Core,doc,format,nativePrint?.bullets);
    if (lists !== doc) { doc.free(); doc = lists; }
    const compactSheets = reclaimTerminalSheets(Core, doc, nativePrint, format);
    if (compactSheets !== doc) { doc.free(); doc = compactSheets; }
    if (format === 'hwpx' && repeated.length) {
      const aligned = alignRepeatedRows(Core, doc, repeated);
      if (aligned !== doc) { doc.free(); doc = aligned; }
    }
    onProgress?.({ label: `${format.toUpperCase()} 파일을 만드는 중…` });
    const output = format === 'hwp' ? doc.exportHwpWithReport() : doc.exportHwpxWithReport();
    try {
      const loss = output.contentLoss(), report = JSON.parse(loss);
      let bytes = output.takeBytes();
      if (bytes.byteLength > documentLimits.documentFileBytes) throw new Error(`변환한 한글 파일이 ${documentLimits.documentFileBytes / 1024 / 1024} MiB를 넘습니다.`);
      // A successful writer alone is insufficient: actually parse its result.
      onProgress?.({ label: '변환한 한글 파일을 다시 읽어 확인하는 중…' });
      const check = new Core(bytes);
      let pages = 0;
      try {
        pages = check.pageCount();
        if (!check.getSectionCount() || !pages) throw new Error('저장한 한글 문서를 다시 읽지 못했습니다.');
        const repaired = format === 'hwp' ?
          repairBinaryTerminalEmptyPage(Core,doc,check,nativePrint?.terminalEmptyFonts,nativePrint?.pages,loss) ??
          repairBinaryExtraPage(Core,doc,check,pages,loss) ??
          restoreBinarySheetProfile(Core,doc,check,bytes,nativePrint,loss) : undefined;
        if (repaired) ({bytes,pages} = repaired);
      } finally { check.free(); }
      if (report.count) warnings.push(`한글 저장 엔진에서 내용 손실 ${report.count}건을 보고했습니다. ${JSON.stringify(report.losses).slice(0, 1600)}`);
      return { bytes, pages, warnings };
    } finally { output.free(); }
  } finally { doc.free(); }
}
