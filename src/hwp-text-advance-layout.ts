import { designWidth, verifyWordFaces } from './hwp-word-advances';
import { useWindowsHwpMetrics } from './hwp/layout-platform';
import type { LayoutCheckpoint } from './editor-layout-task';
import { hwpNestedCellFaceAttribute } from './hwp-nested-table-layout';
import { characterScaleProperty, parseCharacterScale } from './character-scale';
import { hwpBodyFallbackSelector, hwpCellFaceFallbackSelector, hwpCellWidthFallbackSelector, hwpCompactCellFace, hwpCompactHeaderFace, hwpShortCellExpression, hwpShortCellLabel, hwpSingleBodyFace, hwpSourceSpacesAttribute, hwpSourceWrapAttribute, hwpWrapFingerprint, normalizeHwpWrapText, parseHwpSourceWrap, type HwpSourceWrap } from './hwp-text-advances';
import { parseHwpBodyLine } from './hwp-body-line';
import { measuredHwpLineInk } from './hwp-line-ink';
import { paragraphLineOffsets } from './paragraph-fragments';
import { familyName, fontUnavailable, sourceFaces } from './hwp/source-fonts';

export { missingHwpSourceFace } from './hwp/source-fonts';

const paragraphs = `p[${hwpSourceSpacesAttribute}="true"]`;
export const hwpSourceAdvanceRun = 'data-hwp-source-advance-run';
const unsupported = 'li,.document-furniture,.document-textbox,.table-wrap-frame,[data-document-note],[data-column-count]:not([data-column-count="1"])';

export function missingHwpSerifBodyFace() {
  return fontUnavailable('휴먼명조');
}

type InlineAdjustment = { text: Text; from: number; to: number; style: string; hangul: boolean; base: number; delta: number };
function advanceStyle(hangul: boolean, value: number) {
  return `${hangul ? 'letter' : 'word'}-spacing:${value}px`;
}
type ParagraphAdjustment = { paragraph: HTMLElement; runs: InlineAdjustment[]; singleBitmap?: boolean; wordSingle?: boolean };

export function hwpSourceAdvanceParagraph(paragraph: HTMLElement, allowPrintFragment = false, allowPrintTerminal = false) {
  return paragraph.matches(paragraphs) && !paragraph.querySelector('span[style*="--word-character-scale"]') &&
    plainHwpSourceParagraph(paragraph, allowPrintFragment, allowPrintTerminal);
}

export function plainHwpSourceParagraph(paragraph: HTMLElement, allowPrintFragment = false, allowPrintTerminal = false) {
  return paragraph.tagName === 'P' && !paragraph.closest(unsupported) &&
    (allowPrintFragment || !paragraph.hasAttribute('data-print-paragraph-fragment')) &&
    !paragraph.matches('[data-hwp-print-source-flow],[data-hwp-cell-continuation]') &&
    (allowPrintTerminal || !paragraph.hasAttribute('data-hwp-cell-terminal')) &&
    !paragraph.querySelector('img,svg,br:not(.ProseMirror-trailingBreak),sup,sub,[data-flow-widget],[data-note-reference],[data-document-field],[data-docx-tab],[data-word-overlap]' +
      (allowPrintTerminal ? '' : ',[data-hwp-cell-prefix]'));
}

function candidateText(root: Iterable<HTMLElement>) {
  const selected: { paragraph: HTMLElement; text: Text; css: CSSStyleDeclaration; family: string }[] = [];
  for (const paragraph of root) {
    if (!hwpSourceAdvanceParagraph(paragraph)) continue;
    const walker = document.createTreeWalker(paragraph, NodeFilter.SHOW_TEXT);
    while (walker.nextNode()) {
      const text = walker.currentNode as Text;
      if (!/[가-힣 ]/u.test(text.data) &&
          !(paragraph.dataset.hwpSourceWrap?.includes('"authoredNativeLine"') && /[0-9]/.test(text.data))) continue;
      const css = getComputedStyle(text.parentElement!);
      const family = familyName(css.fontFamily);
      if (Object.hasOwn(sourceFaces, family) && css.direction === 'ltr' && css.writingMode === 'horizontal-tb')
        selected.push({ paragraph, text, css, family });
    }
  }
  return selected;
}

// A recorded single line can already fit while the fallback makes the
// rightmost glyph drift. Keep its outlines, using the verified Word widths
// only within the original body box. A new wrap must reject the entire trial.
const gothic = '한양중고딕';
async function measuredWordSingles(selected: ReturnType<typeof candidateText>, faces: ReadonlyMap<string, boolean>) {
  if (!faces.get(gothic) || !useWindowsHwpMetrics()) return;
  const candidates = new Set(selected.filter(({ family, paragraph }) =>
    family === gothic && paragraph.dataset.hwpSourceWrap?.includes('"authoredNativeLine"')).map(run => run.paragraph));
  const eligible = new Set<HTMLElement>();
  for (const paragraph of candidates) {
    if (!paragraph.hasAttribute('data-exact-line-height') || paragraph.closest('td,th') ||
        paragraph.querySelector(':not(span),[data-hwp-source-advance-run]')) continue;
    const ref = parseHwpSourceWrap(paragraph.dataset.hwpSourceWrap), line = ref?.authoredNativeLine;
    const text = paragraph.textContent ?? '';
    if (!ref || !line || text.length > 512 || !/[가-힣]/.test(text) || hwpWrapFingerprint(text) !== ref.fingerprint) continue;
    const css = getComputedStyle(paragraph);
    // The native witness uses tenths of a CSS pixel, Word rounds the
    // indent to a twip and the browser quantizes both edges.
    if (!(Math.abs(parseFloat(css.width) + line.hanging - line.width) <= .05 + 1 / 15 + 2 / 64) ||
        !(Math.abs(parseFloat(css.textIndent) + line.hanging) <= .05 + 1 / 15) ||
        !['start', 'left', 'justify'].includes(css.textAlign)) continue;
    if ([paragraph, ...paragraph.querySelectorAll('span')].every(node => {
      const run = getComputedStyle(node);
      return familyName(run.fontFamily) === gothic && Math.abs(parseFloat(run.fontSize) - line.size) <= .05 &&
        run.fontWeight === '400' && run.fontStyle === 'normal' && run.transform === 'none' &&
        ['normal', '0px'].includes(run.wordSpacing);
    })) eligible.add(paragraph);
  }
  if (!eligible.size) return;
  const verified = await verifyWordFaces(new Map([[gothic, { name: gothic, face: 'batang' }]]));
  if (verified.has(gothic)) return eligible;
}

function createAdvanceMeasurements(zoom = 1, wordSingles?: ReadonlySet<HTMLElement>) {
  const sample = document.createElement('span');
  sample.style.cssText = 'position:fixed;left:-100000px;visibility:hidden;white-space:pre;letter-spacing:0;word-spacing:0';
  const measurements = new Map<string, { hangul: number; space: number; digit?: number }>();
  function collect(selected: ReturnType<typeof candidateText>, availability: ReadonlyMap<string, boolean>) {
    if (!selected.length) return [];
    const programs = new Map<HTMLElement, InlineAdjustment[]>();
    const single = new Set<HTMLElement>();
    try {
      for (const { paragraph, text, css, family } of selected) {
        // The installed Windows bitmap cut snaps a whole Hangul glyph
        // to an even pixel count. Its Latin characters occupy half that
        // width. Use recorded breaks when available. Without them, only
        // reduce excess advance in a fixed, already single-line HWP cell.
        // Neither editor nor print may introduce a new line here.
        const bitmap = family === '돋움체';
        const singleBitmap = bitmap && !paragraph.hasAttribute(hwpSourceWrapAttribute);
        const bold = singleBitmap && css.fontWeight === '700';
        if (bitmap) {
          if (!useWindowsHwpMetrics() || availability.get(family) !== false ||
              !paragraph.closest('td') || (!bold && css.fontWeight !== '400') || css.fontStyle !== 'normal') continue;
          const record = parseHwpSourceWrap(paragraph.getAttribute(hwpSourceWrapAttribute));
          if (record) {
            if (record.ends.length < 2 || record.fingerprint !== hwpWrapFingerprint(paragraph.textContent ?? '')) continue;
          } else if (!singleBitmap || !paragraph.hasAttribute('data-exact-line-height') ||
              !paragraph.matches('td > p') || paragraph.closest('table')?.dataset.wordTableLayout !== 'fixed' ||
              !/[가-힣]/.test(paragraph.textContent || '')) continue;
        } else if (!availability.get(family)) continue;
        const size = parseFloat(css.fontSize);
        if (!(size > 0) || !['normal', '0px'].includes(css.wordSpacing)) continue;
        const props = [css.fontFamily, css.fontSize, css.fontWeight, css.fontStyle,
          text.parentElement?.closest<HTMLElement>('[lang]')?.lang || ''];
        const wordSingle = wordSingles?.has(paragraph);
        const key = (wordSingle ? 'word:' : '') + JSON.stringify(props);
        let measured = measurements.get(key);
        if (!measured) {
          if (!sample.isConnected) {
            if (zoom !== 1) sample.style.zoom = String(zoom);
            document.body.append(sample);
          }
          [sample.style.fontFamily, sample.style.fontSize, sample.style.fontWeight, sample.style.fontStyle, sample.lang] = props;
          sample.textContent = '한글가나다라사아';
          const hangul = sample.getBoundingClientRect().width / 8 / zoom;
          sample.textContent = '        ';
          measured = { hangul, space: sample.getBoundingClientRect().width / 8 / zoom };
          if (wordSingle) {
            sample.textContent = '0123456789';
            measured.digit = sample.getBoundingClientRect().width / 10 / zoom;
          }
          measurements.set(key, measured);
        }
        if (bitmap) {
          // A synthetic bold bitmap adds one pixel to both widths.
          // The full and half widths must agree after removing it.
          const em = measured.hangul - Number(bold), half = measured.space - Number(bold);
          if (Math.abs(em - half * 2) > 1 / 64 || !Number.isInteger(half) ||
              Math.abs(size - em) > size / 10 || Math.abs(size - em) < 1 / 64) continue;
          if (singleBitmap) {
            if (em < size) continue;
            single.add(paragraph);
          }
        }
        // Only the measured narrow substitute, never an arbitrary
        // user fallback or a raster face with integer advances.
        if (wordSingle && (Math.abs(measured.hangul - size * .92) > 1 / 64 ||
            Math.abs(measured.space - size * .28) > 1 / 64 ||
            !measured.digit || Math.abs(measured.digit - size * .555) > 1 / 64)) continue;
        const runs = programs.get(paragraph) ?? [];
        const parts = wordSingle ? /[가-힣]+|[0-9]+| +/gu :
          bitmap ? /[가-힣]+|[\x21-\x7e]+| +/gu : /[가-힣]+| +/gu;
        for (const match of text.data.matchAll(parts)) {
          const hangul = match[0][0] !== ' ', width = hangul ? measured.hangul : measured.space;
          const half = bitmap && /^[\x21-\x7e]/.test(match[0]);
          const digit = wordSingle && /[0-9]/.test(match[0][0]);
          const target = wordSingle ? size * designWidth('batang', match[0][0])! / 1024 :
            size * (hangul && !half ? 1 : .5);
          const delta = target - (digit ? measured.digit! : half ? measured.space : width);
          if (!(width > 0) || Math.abs(delta) < 1 / 64) continue;
          const base = hangul ? parseFloat(css.letterSpacing) || 0 : 0;
          const style = advanceStyle(hangul, base + delta);
          runs.push({ text, from: match.index!, to: match.index! + match[0].length, style, hangul, base, delta });
        }
        if (runs.length) programs.set(paragraph, runs);
      }
    } finally { sample.remove(); }
    return [...programs].map(([paragraph, runs]) => ({
      paragraph, runs, singleBitmap: single.has(paragraph), wordSingle: wordSingles?.has(paragraph),
    }));
  }
  return collect;
}

async function knownMissingFaces(families: Iterable<string>) {
  return new Map(await Promise.all([...new Set(families)].map(async family => [family, await fontUnavailable(family)] as const)));
}

async function candidates(root: HTMLElement, checkpoint?: LayoutCheckpoint, zoom = 1): Promise<ParagraphAdjustment[]> {
  const selected = candidateText(root.querySelectorAll<HTMLElement>(paragraphs));
  if (!selected.length) return [];
  const faces = await knownMissingFaces(selected.map(run => run.family));
  const pause = checkpoint?.();
  if (pause) await pause;
  const singles = await measuredWordSingles(selected, faces);
  return createAdvanceMeasurements(zoom, singles)(selected, faces);
}

function replaceRuns(runs: InlineAdjustment[]) {
  const byText = new Map<Text, InlineAdjustment[]>();
  for (const run of runs) {
    const group = byText.get(run.text);
    if (group) group.push(run);
    else byText.set(run.text, [run]);
  }
  const undo: (() => void)[] = [];
  for (const [text, program] of byText) {
    const result = document.createDocumentFragment();
    let start = 0;
    for (const { from, to, style } of program) {
      if (from > start) result.append(document.createTextNode(text.data.slice(start, from)));
      const span = document.createElement('span');
      span.setAttribute(hwpSourceAdvanceRun, 'true');
      span.style.cssText = style;
      span.textContent = text.data.slice(from, to);
      result.append(span);
      start = to;
    }
    if (start < text.length) result.append(document.createTextNode(text.data.slice(start)));
    const content = [...result.childNodes];
    text.replaceWith(result);
    undo.push(() => { content[0].replaceWith(text); content.slice(1).forEach(node => node.remove()); });
  }
  return () => undo.splice(0).forEach(restore => restore());
}

function ordinarySingleCell(paragraph: HTMLElement) {
  const cell = paragraph.parentElement;
  if (!(cell instanceof HTMLTableCellElement) || cell.tagName !== 'TD' || cell.rowSpan !== 1 || cell.colSpan !== 1) return false;
  const table = cell.closest('table');
  return table?.rows.length === 1 && table.rows[0].cells.length === 1 && !table.querySelector('table') &&
    !table.parentElement?.closest('table') && !table.matches('[data-word-table-width-auto="true"]');
}

type SourcePaper = { index: number; box: DOMRect; bottom: number; scale: number; liveEditor?: boolean; topMargin?: number };

function bodyContinuationOffset(paragraph: HTMLElement, paper: SourcePaper, paragraphTop: number) {
  const { box, scale, topMargin } = paper;
  if (topMargin === undefined || !Number.isFinite(topMargin)) return;
  // The gutter of an earlier continued body paragraph ends at this sheet's
  // text origin. Use its actual edge when the paper and live flow round their
  // accumulated coordinates independently, within the normal fit tolerance.
  for (let sibling = paragraph.previousElementSibling; sibling; sibling = sibling.previousElementSibling) {
    const bounds = sibling.getBoundingClientRect();
    if (bounds.bottom < box.top) return;
    // A manual page break has the same measured end as a paragraph
    // gutter. Only use it if it actually spans the current paper edge.
    if (sibling.matches('.page-break[data-page-break="true"]')) {
      const shift = (bounds.bottom - box.top) / scale - topMargin;
      if (bounds.top < box.top && bounds.bottom <= paragraphTop && Math.abs(shift) <= .5) return shift;
      return;
    }
    if (!sibling.matches('p') || bounds.top >= box.top) continue;
    for (const widget of sibling.querySelectorAll('.pagination-cell-gap.ProseMirror-widget[aria-hidden="true"]')) {
      const gutter = widget.getBoundingClientRect();
      const shift = (gutter.bottom - box.top) / scale - topMargin;
      if (gutter.top < box.top && gutter.bottom <= paragraphTop && Math.abs(shift) <= .5) return shift;
    }
    return;
  }
}

/** A measured paragraph can share a top-level native cell with a child
 * table. Validate the paragraph and cell widths before growing its flow. */
export function sourceContainerText(paragraph: HTMLElement, scale = 1) {
  if (!hwpSourceAdvanceParagraph(paragraph)) return false;
  const cell = paragraph.parentElement;
  if (!(cell instanceof HTMLTableCellElement) || cell.tagName !== 'TD' ||
      cell.rowSpan !== 1 || cell.colSpan !== 1) return false;
  const row = cell.parentElement as HTMLTableRowElement, table = cell.closest('table');
  if (!table || table.parentElement?.closest('table') || table.rows.length !== 1 || row.cells.length !== 1 ||
      row.dataset.rowSplit !== 'allow' || row.dataset.wordRowRule === 'exact' ||
      table.matches('[data-word-table-width-auto="true"]') || !(scale > 0 && Number.isFinite(scale)) ||
      !cell.querySelector(':scope > table, :scope > .tableWrapper > table')) return false;
  const source = parseHwpSourceWrap(paragraph.getAttribute(hwpSourceWrapAttribute));
  if (!source?.cellWidth || hwpWrapFingerprint(paragraph.textContent || '') !== source.fingerprint ||
      !(parseFloat(getComputedStyle(paragraph).textIndent) < 0)) return false;
  const css = getComputedStyle(cell);
  const tolerance = (parseFloat(css.borderLeftWidth) || 0) + (parseFloat(css.borderRightWidth) || 0) + .05 + 1 / 15;
  return Math.abs(cell.getBoundingClientRect().width / scale - source.cellWidth.outer) <= tolerance &&
    Math.abs(paragraph.getBoundingClientRect().width / scale - source.cellWidth.text) <= tolerance;
}

export function sourceFlowAllowance(paragraph: HTMLElement, paper?: SourcePaper) {
  if (!hwpSourceAdvanceParagraph(paragraph)) return;
  const metadata = parseHwpSourceWrap(paragraph.getAttribute(hwpSourceWrapAttribute));
  const text = paragraph.textContent ?? '';
  if (!metadata || hwpWrapFingerprint(text) !== metadata.fingerprint) return;
  const indent = parseFloat(getComputedStyle(paragraph).textIndent);
  if (!(indent < 0)) return;
  if (ordinarySingleCell(paragraph)) return Infinity;
  if (!paper || !metadata.origin || metadata.origin.page !== paper.index ||
      !paragraph.parentElement?.matches('.print-content,.section-editable,.tiptap')) return;
  const precision = .05 + 1 / 64, box = paragraph.getBoundingClientRect();
  const { x, y } = metadata.origin;
  const nativeLine = paper.liveEditor && parseHwpBodyLine(paragraph.dataset.hwpBodyLine);
  // The reader stores tenths of a pixel. Saved Word spacing adds one twip,
  // and layout rounds paragraph and paper positions independently.
  const verticalTolerance = nativeLine && nativeLine.align === 'top' ? precision + 1 / 15 + 1 / 64 : precision;
  if (Math.abs((box.left - paper.box.left) / paper.scale + indent - x) > precision) return;
  const drift = (box.top - paper.box.top) / paper.scale - y;
  if (Math.abs(drift) <= verticalTolerance) return (paper.bottom - box.top) / paper.scale;
  if (!nativeLine || nativeLine.align !== 'top' || Math.abs(drift) > .5 + verticalTolerance) return;
  const offset = bodyContinuationOffset(paragraph, paper, box.top);
  if (offset !== undefined && Math.abs(drift - offset) <= verticalTolerance)
    return (paper.bottom - box.top) / paper.scale;
}

function sourceFlowCandidate(program: ParagraphAdjustment, allowance: number, contains: (paragraph: HTMLElement) => boolean,
  exactEnds?: 'body' | 'container') {
  const { paragraph, runs } = program;
  const metadata = parseHwpSourceWrap(paragraph.getAttribute(hwpSourceWrapAttribute));
  const box = paragraph.getBoundingClientRect();
  if (!metadata || !runs.length || paragraphLineOffsets(paragraph).length + 2 !== metadata.ends.length) return;
  // A substitute face can need only part of the measured adjustment:
  // punctuation, digits and spaces do not all have the same advance.
  // In an intact container, interpolate between its natural and full
  // advances. Only the exact original breaks may change the line count.
  const exact = exactEnds === 'container' || exactEnds === 'body' && metadata.origin;
  const text = paragraph.textContent || '';
  const steps = exactEnds === 'container' && metadata.ends.length <= 8 &&
    text.length <= 512 && runs.every(run => run.delta > 0) ? 9 : 1;
  let lo = 0, hi = 1;
  for (let i = 0; i < steps; i++) {
    const amount = i === 0 ? 1 : (lo + hi) / 2;
    const trial = i === 0 ? runs : runs.map(run =>
      ({ ...run, style: advanceStyle(run.hangul, run.base + amount * run.delta) }));
    const restore = replaceRuns(trial);
    const after = paragraph.getBoundingClientRect();
    const offsets = paragraphLineOffsets(paragraph);
    const ends = metadata.ends;
    let difference = ends.length - (offsets.length + 1);
    if (exact) {
      for (let j = 0; j < Math.min(offsets.length, ends.length - 1); j++) {
        const diff = normalizeHwpWrapText(text.slice(0, offsets[j])).length - ends[j];
        if (diff) { difference = diff; break; }
      }
    }
    if (!difference && (!exact || normalizeHwpWrapText(text).length === ends.at(-1)) &&
        after.width === box.width && after.height > box.height && after.height <= allowance && contains(paragraph))
      return { runs: trial, restore, baseHeight: box.height };
    restore();
    if (!difference) return;
    if (difference > 0) lo = amount;
    else hi = amount;
    if (lo === hi) return;
  }
}

function restoreSingleBodyLine(paragraph: HTMLElement, paper: SourcePaper, native: HwpSourceWrap, range: Range) {
  const before = paragraph.getBoundingClientRect(), css = getComputedStyle(paragraph);
  const pitch = parseFloat(css.lineHeight), size = parseFloat(css.fontSize);
  const precision = .05 + 1 / 15 + 2 / 64;
  if (!native.bodyWidth || !paragraph.hasAttribute('data-exact-line-height') || css.textAlign !== 'justify' ||
      css.direction !== 'ltr' || css.writingMode !== 'horizontal-tb' || css.transform !== 'none' ||
      !(pitch >= size && size > 0 && Math.abs(before.height - 2 * pitch) <= precision) ||
      Math.abs(before.width - parseFloat(css.textIndent) - native.bodyWidth) > precision ||
      !sourceFlowAllowance(paragraph, paper) || paragraphLineOffsets(paragraph).length !== 1 ||
      paragraph.querySelector(':not(span)')) return;
  const styled = [paragraph, ...paragraph.querySelectorAll<HTMLElement>('span')].map(node =>
    ({ node, family: node.style.fontFamily, style: getComputedStyle(node) }));
  if (styled.some(({ family, style }) => familyName(family || style.fontFamily) !== familyName(hwpSingleBodyFace) ||
      (family || style.fontFamily).includes(',') || parseFloat(style.fontSize) !== size ||
      style.fontStyle !== 'normal' || style.fontWeight !== '400' || style.textDecorationLine !== 'none')) return;

  for (const { node, family } of styled) node.style.fontFamily = `${family || JSON.stringify(hwpSingleBodyFace)}, "Noto Sans KR"`;
  const restore = () => {
    for (const { node, family } of styled) node.style.fontFamily = family;
    delete paragraph.dataset.hwpPrintSourceFlow;
  };
  const after = paragraph.getBoundingClientRect(), body = paragraph.parentElement!.getBoundingClientRect();
  range.selectNodeContents(paragraph);
  const boxes = [...range.getClientRects()].filter(rect => rect.width > 0 && rect.height > 0);
  // break-spaces exposes leading preserved spaces as a separate range.
  // Measure the visible line without moving or removing those spaces.
  const ink = measuredHwpLineInk(paragraph, 1, size, true);
  if (after.width !== before.width || after.height >= before.height ||
      Math.abs(after.height - pitch) > precision || after.top !== before.top ||
      paragraphLineOffsets(paragraph).length || !boxes.length || !ink ||
      boxes.some(rect => rect.left < body.left - precision || rect.right > body.right + precision) ||
      ink.top < after.top - precision || ink.bottom > Math.min(after.bottom, paper.bottom) + precision) {
    restore();
    return;
  }
  paragraph.dataset.hwpPrintSourceFlow = 'true';
  return restore;
}

/** Try a naturally missing line before flow is split. Body text must still
 * start at its authored paper coordinates. A one-cell ordinary table keeps
 * its own width as its row grows and follows the usual table pagination. */
export async function prepareHwpSourceFlow(root: HTMLElement) {
  if (!root.querySelector(`p[${hwpSourceWrapAttribute}],p[${hwpNestedCellFaceAttribute}]`)) return;
  const bodyFallback = root.querySelector(`${hwpBodyFallbackSelector},p[${hwpNestedCellFaceAttribute}]`);
  const [availability, missingSingleBodyFace, missingCompactCellFace, missingCompactHeaderFace] = await Promise.all([
    knownMissingFaces(Object.keys(sourceFaces)),
    bodyFallback ? fontUnavailable(familyName(hwpSingleBodyFace),
      [hwpSingleBodyFace, 'KoPubBatang Light', 'KoPubBatang-Light']) : false,
    root.querySelector(`${hwpCellFaceFallbackSelector},${hwpCellWidthFallbackSelector}`) ? fontUnavailable(familyName(hwpCompactCellFace),
      [hwpCompactCellFace, 'KoPubDotum Light', 'KoPubDotum-Light']) : false,
    root.querySelector(`${hwpCellFaceFallbackSelector}[${hwpSourceWrapAttribute}*='"header":true']`)
      ? fontUnavailable(familyName(hwpCompactHeaderFace), [hwpCompactHeaderFace, 'KoPubDotum Bold', 'KoPubDotum-Bold']) : false,
  ]);
  const measurements = createAdvanceMeasurements();
  const range = document.createRange();
  function restoreMissingWrap(paragraph: HTMLElement) {
    if (!paragraph.hasAttribute(hwpSourceWrapAttribute)) return;
    const sheet = paragraph.closest<HTMLElement>('.print-page'), body = paragraph.closest('.print-content');
    const paper = sheet && body && { index: Number(sheet.dataset.page), box: sheet.getBoundingClientRect(),
      bottom: body.getBoundingClientRect().bottom + .5, scale: 1 };
    const native = parseHwpSourceWrap(paragraph.getAttribute(hwpSourceWrapAttribute));
    if (native?.singleBodyFallback)
      return missingSingleBodyFace && paper ? restoreSingleBodyLine(paragraph, paper, native, range) : undefined;
    const containerText = sourceContainerText(paragraph);
    const allowance = containerText ? Infinity : sourceFlowAllowance(paragraph, paper || undefined);
    if (!allowance || !(allowance > 0)) return;
    const program = measurements(candidateText([paragraph]), availability)[0];
    if (!program) return;
    const candidate = sourceFlowCandidate(program, allowance, p => {
      const bounds = p.parentElement!.getBoundingClientRect();
      range.selectNodeContents(p);
      return [...range.getClientRects()].every(box => !(box.width > 0 && box.height > 0) ||
        box.left >= bounds.left - .5 && box.right <= bounds.right + .5);
    }, containerText ? 'container' : undefined);
    if (!candidate) return;
    paragraph.dataset.hwpPrintSourceFlow = 'true';
    return () => { delete paragraph.dataset.hwpPrintSourceFlow; candidate.restore(); };
  }

  // The final print pass cannot compare a shortened cell paragraph against
  // the complete source fingerprint. Check its natural breaks before cutting.
  function preserveSplitCellWrap(paragraph: HTMLElement, verifiedOverhangContinuation = false) {
    const cell = paragraph.parentElement;
    if (!(cell instanceof HTMLTableCellElement) || cell.tagName !== 'TD' ||
        cell.rowSpan !== 1 || cell.colSpan !== 1 || cell.closest('table')?.parentElement?.closest('td,th') ||
        !hwpSourceAdvanceParagraph(paragraph)) return;
    const reference = parseHwpSourceWrap(paragraph.getAttribute(hwpSourceWrapAttribute));
    const text = paragraph.textContent || '';
    if (!reference || reference.ends.length < 2 || hwpWrapFingerprint(text) !== reference.fingerprint ||
        matchesStoredWrap(paragraph, text, reference.ends)) return;
    const before = geometry(paragraph);
    const preserve = (restore: () => void, allowWidth: boolean) => {
      const bounds = cell.getBoundingClientRect();
      range.selectNodeContents(paragraph);
      if (geometry(paragraph).some((value, i) => (!allowWidth || i > 0) && value !== before[i]) ||
          !matchesStoredWrap(paragraph, text, reference.ends) ||
          [...range.getClientRects()].some(rect => rect.width > 0 && rect.height > 0 &&
            (rect.left < bounds.left - .5 || rect.right > bounds.right + .5))) {
        restore();
        return;
      }
      paragraph.dataset.hwpPrintSourceFlow = 'true';
      return () => { delete paragraph.dataset.hwpPrintSourceFlow; restore(); };
    };

    const program = measurements(candidateText([paragraph]), availability)[0];
    if (program) for (const mode of advanceModes) {
      const runs = runsInMode(program.runs, mode);
      if (!runs.length) continue;
      const accepted = preserve(replaceRuns(runs), false);
      if (accepted) return accepted;
    }
    const adjustment = sourceCellWidthAdjustment(paragraph);
    if (!adjustment) return;
    const width = parseFloat(getComputedStyle(paragraph).width) + adjustment.delta;
    if (!(width > 0)) return;
    const oldWidth = paragraph.style.width;
    const restoreWidth = () => { paragraph.style.width = oldWidth; };
    paragraph.style.width = `${width}px`;
    const fittedWidth = preserve(restoreWidth, true);
    if (fittedWidth || !verifiedOverhangContinuation || !program?.runs.length) return fittedWidth;
    // The ordinary final pass can use both measurements together. On a
    // continuation moved by the source boundary, retain them before cutting
    // only when the original line ends and the enclosing row still match.
    const restoreRuns = replaceRuns(program.runs);
    paragraph.style.width = `${width}px`;
    return preserve(() => { restoreWidth(); restoreRuns(); }, true);
  }

  return { restoreMissingWrap, preserveSplitCellWrap, missingSingleBodyFace, missingCompactCellFace, missingCompactHeaderFace,
    missingSerifBodyFace: availability.get('휴먼명조') === true, missingGothicBodyFace: availability.get('malgun gothic') === true };
}

function geometry(paragraph: HTMLElement) {
  return [paragraph, paragraph.closest('td,th'), paragraph.closest('tr')].flatMap(element => {
    if (!element) return [];
    const box = element.getBoundingClientRect();
    return [box.width, box.height, box.left, box.top];
  });
}

function inkWithinPage(paragraph: HTMLElement) {
  const paper = paragraph.closest('.print-page')?.getBoundingClientRect();
  const cell = paragraph.closest('td,th')?.getBoundingClientRect();
  if (!paper) return false;
  const range = document.createRange();
  range.selectNodeContents(paragraph);
  return [...range.getClientRects()].every(box => !(box.width > 0 && box.height > 0) ||
    box.left >= (cell ?? paper).left - .5 && box.right <= (cell ?? paper).right + .5 &&
    box.top >= paper.top && box.bottom <= paper.bottom);
}

export function matchesStoredWrap(paragraph: HTMLElement, text: string, ends: readonly number[]) {
  const breaks = paragraphLineOffsets(paragraph);
  return breaks.length + 1 === ends.length && normalizeHwpWrapText(text).length === ends.at(-1) &&
    breaks.every((position, index) => normalizeHwpWrapText(text.slice(0, position)).length === ends[index]);
}

const advanceModes = ['both', 'hangul', 'space'] as const;

function runsInMode(runs: InlineAdjustment[], mode: typeof advanceModes[number]) {
  if (mode === 'both') return runs;
  const selected = runs.filter(run => run.hangul === (mode === 'hangul'));
  return selected.length === runs.length ? [] : selected;
}

export function hasUnchangedSourceWrap(paragraph: HTMLElement) {
  const text = paragraph.textContent || '';
  const reference = parseHwpSourceWrap(paragraph.getAttribute(hwpSourceWrapAttribute));
  return !!reference && reference.ends.length > 1 && hwpWrapFingerprint(text) === reference.fingerprint &&
    matchesStoredWrap(paragraph, text, reference.ends);
}

/** The original break offsets decide which measured native advance can
 * restore ordinary wrapping. No break is added to the paragraph. */
async function chooseAdvances(programs: ParagraphAdjustment[], contained: (p: HTMLElement) => boolean,
  checkpoint?: LayoutCheckpoint) {
  const pending: (ParagraphAdjustment & { text: string; reference?: readonly number[]; width: number; height: number })[] = [];
  for (const program of programs) {
    const pause = checkpoint?.();
    if (pause) await pause;
    const { paragraph } = program;
    const text = paragraph.textContent || '';
    const metadata = parseHwpSourceWrap(paragraph.getAttribute(hwpSourceWrapAttribute));
    const reference = metadata && hwpWrapFingerprint(text) === metadata.fingerprint ? metadata.ends : undefined;
    if (metadata?.authoredNativeLine && !reference) continue;
    if (program.wordSingle) {
      if (!reference || !matchesStoredWrap(paragraph, text, reference)) continue;
    } else if (reference && matchesStoredWrap(paragraph, text, reference)) continue;
    if (program.singleBitmap && paragraphLineOffsets(paragraph).length) continue;
    const { width, height } = paragraph.getBoundingClientRect();
    pending.push({ ...program, text, reference, width, height });
  }
  const accepted = new Map<HTMLElement, { runs: InlineAdjustment[]; restore: () => void }>();
  for (const mode of advanceModes) {
    const applied: { program: typeof pending[number]; runs: InlineAdjustment[]; restore: () => void }[] = [];
    for (const program of pending) {
      const pause = checkpoint?.();
      if (pause) await pause;
      if (accepted.has(program.paragraph) || mode !== 'both' && (program.wordSingle || !program.reference)) continue;
      const runs = runsInMode(program.runs, mode);
      if (runs.length) applied.push({ program, runs, restore: replaceRuns(runs) });
    }
    const rejected: (() => void)[] = [];
    for (const { program, runs, restore } of applied) {
      const pause = checkpoint?.();
      if (pause) await pause;
      const { paragraph, text, reference, width, height } = program;
      const box = paragraph.getBoundingClientRect();
      if (box.width === width && box.height === height && contained(paragraph) &&
          (!program.singleBitmap || !paragraphLineOffsets(paragraph).length) &&
          (!reference || matchesStoredWrap(paragraph, text, reference))) accepted.set(paragraph, { runs, restore });
      else rejected.push(restore);
    }
    for (const restore of rejected) {
      const pause = checkpoint?.();
      if (pause) await pause;
      restore();
    }
  }
  return accepted;
}

export type HwpCellWidthAdjustment = { delta: number; left: number; right: number };

export function sourceCellWidthAdjustment(paragraph: HTMLElement, scale = 1, active = 0): HwpCellWidthAdjustment | undefined {
  const cell = paragraph.parentElement;
  if (!(cell instanceof HTMLTableCellElement)) return;
  const reference = parseHwpSourceWrap(paragraph.getAttribute(hwpSourceWrapAttribute));
  if (!reference?.cellWidth || hwpWrapFingerprint(paragraph.textContent || '') !== reference.fingerprint) return;
  const box = paragraph.getBoundingClientRect(), cellBox = cell.getBoundingClientRect();
  const style = getComputedStyle(cell);
  const border = (parseFloat(style.borderLeftWidth) || 0) + (parseFloat(style.borderRightWidth) || 0);
  // Native boxes are rounded to tenths of a pixel. DOCX rounds authored
  // borders and widths to twips. Match the outer box before restoring its
  // text width, which excludes the native padding and paragraph indents.
  const tolerance = border + .05 + 1 / 15;
  const delta = reference.cellWidth.text - (box.width / scale - active);
  if (Math.abs(reference.cellWidth.outer - cellBox.width / scale) > tolerance ||
      delta <= .05 || delta > tolerance) return;
  return { delta, left: (cellBox.left - box.left) / scale, right: (cellBox.right - box.left) / scale };
}

export function shortHwpCellWidthParagraph(paragraph: HTMLElement) {
  const cell = paragraph.parentElement;
  if (!(cell instanceof HTMLTableCellElement) || cell.tagName !== 'TD' ||
      cell.colSpan !== 1 || cell.children.length !== 1 ||
      cell.closest('table')?.parentElement?.closest('td,th') || paragraph.closest(unsupported) ||
      paragraph.querySelector('img,svg,br:not(.ProseMirror-trailingBreak),sup,sub,[data-docx-tab],[data-word-overlap]') ||
      paragraph.style.transform) return false;
  const text = paragraph.textContent ?? '';
  const reference = parseHwpSourceWrap(paragraph.dataset.hwpSourceWrap);
  const label = cell.rowSpan === 1 ? hwpShortCellLabel(text) : cell.rowSpan === 2 &&
    paragraph.style.textAlign === 'center' && hwpShortCellExpression(text);
  return !!reference?.cellWidth && reference.ends.length === 1 && label &&
    reference.ends[0] === text.length && reference.fingerprint === hwpWrapFingerprint(text);
}

function tryShortCellWidth(paragraph: HTMLElement, adjustment: HwpCellWidthAdjustment) {
  const text = paragraph.textContent ?? '';
  const box = paragraph.getBoundingClientRect();
  const width = parseFloat(getComputedStyle(paragraph).width) + adjustment.delta;
  if ((!hwpShortCellLabel(text) && !hwpShortCellExpression(text)) || !(width > 0) || matchesStoredWrap(paragraph, text, [text.length])) return;
  const prior = paragraph.style.width;
  paragraph.style.width = `${width}px`;
  const restore = () => { paragraph.style.width = prior; };
  const span = document.createRange();
  span.selectNodeContents(paragraph);
  const left = box.left + adjustment.left, right = box.left + adjustment.right;
  if (!(paragraph.getBoundingClientRect().height < box.height) || !matchesStoredWrap(paragraph, text, [text.length]) ||
      [...span.getClientRects()].some(rect => rect.width > 0 && rect.height > 0 && (rect.left < left || rect.right > right))) {
    restore();
    return;
  }
  return { restore, baseHeight: box.height };
}

export function shortHwpCellInkFits(paragraph: HTMLElement) {
  const cell = paragraph.parentElement;
  if (!(cell instanceof HTMLTableCellElement) || paragraphLineOffsets(paragraph).length) return false;
  const bounds = cell.getBoundingClientRect(), range = document.createRange();
  range.selectNodeContents(paragraph);
  const ink = [...range.getClientRects()].filter(rect => rect.width > 0 && rect.height > 0);
  return ink.length > 0 && ink.every(rect => rect.left >= bounds.left && rect.right <= bounds.right &&
    rect.top >= bounds.top - .5 && rect.bottom <= bounds.bottom + .5);
}

export function mixedHwpCellRunParagraph(paragraph: HTMLElement, scale = 1) {
  const cell = paragraph.parentElement, table = cell?.closest('table');
  if (!(cell instanceof HTMLTableCellElement) || cell.tagName !== 'TD' || cell.rowSpan !== 1 || cell.colSpan !== 1 ||
      cell.children.length !== 1 || !table || table.dataset.wordTableWidthAuto === 'true' ||
      table.parentElement?.closest('td,th') || paragraph.closest(unsupported) ||
      paragraph.querySelector('img,svg,br:not(.ProseMirror-trailingBreak),sup,sub,[data-docx-tab],[data-word-overlap]')) return false;
  const ref = parseHwpSourceWrap(paragraph.dataset.hwpSourceWrap);
  if (!ref?.scaleRun || !ref.cellWidth || ref.fingerprint !== hwpWrapFingerprint(paragraph.textContent || '')) return false;
  const style = getComputedStyle(cell), pstyle = getComputedStyle(paragraph);
  if (pstyle.writingMode !== 'horizontal-tb' || pstyle.direction !== 'ltr' || pstyle.transform !== 'none') return false;
  const tolerance = (parseFloat(style.borderLeftWidth) || 0) + (parseFloat(style.borderRightWidth) || 0) + .16;
  const box = paragraph.getBoundingClientRect();
  const fullWidth = box.width / scale - Math.min(0, parseFloat(pstyle.textIndent) || 0);
  return Math.abs(ref.cellWidth.outer - cell.getBoundingClientRect().width / scale) <= tolerance &&
    Math.abs(ref.cellWidth.text - fullWidth) <= tolerance;
}

function tryMixedHwpCellRun(paragraph: HTMLElement) {
  const reference = parseHwpSourceWrap(paragraph.dataset.hwpSourceWrap);
  const run = reference?.scaleRun, text = paragraph.textContent || '';
  if (!run || reference.fingerprint !== hwpWrapFingerprint(text) || run.start >= text.length ||
      normalizeHwpWrapText(text).length !== reference.ends[0] || !paragraphLineOffsets(paragraph).length) return;
  const walker = document.createTreeWalker(paragraph, NodeFilter.SHOW_TEXT);
  let offset = 0;
  let suffix: Text | undefined;
  while (walker.nextNode()) {
    const node = walker.currentNode as Text;
    let mark = node.parentElement, scale: number | null = null;
    while (mark && mark !== paragraph) {
      scale = parseCharacterScale(mark.style.getPropertyValue(characterScaleProperty));
      if (scale !== null) break;
      mark = mark.parentElement;
    }
    if (offset === run.start && offset + node.length === text.length && scale === run.scale) {
      suffix = node;
    } else if (scale !== null && scale !== 100) return;
    offset += node.length;
  }
  if (!suffix || !suffix.parentElement) return;
  const css = getComputedStyle(suffix.parentElement);
  if (familyName(css.fontFamily) !== familyName(run.font) || Math.abs(parseFloat(css.fontSize) - run.size) > .05) return;
  const prior = paragraph.getBoundingClientRect();
  const span = document.createElement('span');
  span.style.cssText = 'display:inline-block;white-space:pre';
  suffix.replaceWith(span);
  span.append(suffix);
  const restore = () => span.replaceWith(suffix!);
  const natural = parseFloat(getComputedStyle(span).width);
  const factor = run.width / natural;
  if (!(factor >= .5 && factor < 1 && natural - run.width >= 1 / 64)) {
    restore();
    return;
  }
  const style = `display:inline-block;white-space:pre;margin-right:${run.width - natural}px;transform:scaleX(${factor});transform-origin:left center`;
  span.style.cssText = style;
  const box = paragraph.getBoundingClientRect(), range = document.createRange();
  const left = box.left + Math.min(0, parseFloat(getComputedStyle(paragraph).textIndent) || 0);
  const ink = document.createTreeWalker(paragraph, NodeFilter.SHOW_TEXT);
  let content = false;
  while (ink.nextNode()) {
    range.selectNodeContents(ink.currentNode);
    for (const rect of range.getClientRects()) {
      if (!rect.width || !rect.height) continue;
      content = true;
      if (rect.left < left - .5 || rect.right > box.right + .5) {
        restore();
        return;
      }
    }
  }
  if (!content || !(box.height < prior.height) || paragraphLineOffsets(paragraph).length) {
    restore();
    return;
  }
  return { restore, plan: { baseHeight: prior.height, runs: [{ from: run.start, to: text.length, style }] } };
}

export function layoutMixedHwpCellRuns(table: HTMLTableElement) {
  for (const paragraph of table.querySelectorAll<HTMLElement>('p[data-hwp-source-wrap]')) {
    if (!mixedHwpCellRunParagraph(paragraph)) continue;
    const cell = paragraph.parentElement!, width = cell.getBoundingClientRect().width;
    const trial = tryMixedHwpCellRun(paragraph);
    if (trial && Math.abs(cell.getBoundingClientRect().width - width) > 1 / 64) trial.restore();
  }
}

/** Match the measured source content width before testing where the rows fit.
 * Accept the change only when the unchanged text naturally fits in one line. */
export function layoutShortHwpCellWidths(table: HTMLTableElement) {
  for (const p of table.querySelectorAll<HTMLParagraphElement>('p[data-hwp-source-wrap]')) {
    if (!shortHwpCellWidthParagraph(p)) continue;
    const adjustment = sourceCellWidthAdjustment(p);
    if (!adjustment) continue;
    const cell = p.parentElement!;
    const width = cell.getBoundingClientRect().width;
    const trial = tryShortCellWidth(p, adjustment);
    if (!trial) continue;
    if (Math.abs(cell.getBoundingClientRect().width - width) > 1 / 64 || !shortHwpCellInkFits(p))
      trial.restore();
  }
}

type WidthTrial = ParagraphAdjustment & { reference: HwpSourceWrap; text: string; target: number };

function sourceWidthTrial(program: ParagraphAdjustment, adjustment: HwpCellWidthAdjustment): WidthTrial | undefined {
  const { paragraph } = program;
  const reference = parseHwpSourceWrap(paragraph.getAttribute(hwpSourceWrapAttribute));
  const text = paragraph.textContent || '';
  if (!reference || matchesStoredWrap(paragraph, text, reference.ends)) return;
  const target = parseFloat(getComputedStyle(paragraph).width) + adjustment.delta;
  if (target > 0) return { ...program, reference, text, target };
}

async function chooseSourceWidths<T extends WidthTrial>(trials: T[], fits: (trial: T) => boolean,
  checkpoint?: LayoutCheckpoint) {
  type Applied = { trial: T; runs: InlineAdjustment[]; restore: () => void };
  const selected = new Map<HTMLElement, Applied>();
  // Box geometry and the fallback font can each account for part of an
  // inexact line. Keep an isolated width match before trying both together.
  for (const useAdvances of [false, true]) {
    const active: Applied[] = [];
    for (const trial of trials) {
      const pause = checkpoint?.();
      if (pause) await pause;
      const { paragraph, target } = trial;
      if (selected.has(paragraph) || useAdvances && !trial.runs.length) continue;
      const runs = useAdvances ? trial.runs : [];
      const oldWidth = paragraph.style.width;
      const restoreRuns = replaceRuns(runs);
      paragraph.style.width = `${target}px`;
      active.push({ trial, runs, restore: () => { paragraph.style.width = oldWidth; restoreRuns(); } });
    }
    const accepted: Applied[] = [], rejected: Applied[] = [];
    for (const item of active) {
      const pause = checkpoint?.();
      if (pause) await pause;
      (fits(item.trial) ? accepted : rejected).push(item);
    }
    for (const item of rejected) {
      const pause = checkpoint?.();
      if (pause) await pause;
      item.restore();
    }
    let preservesSelection = true;
    for (const item of [...selected.values(), ...accepted]) {
      const pause = checkpoint?.();
      if (pause) await pause;
      if (!fits(item.trial)) { preservesSelection = false; break; }
    }
    for (const item of accepted) {
      const pause = checkpoint?.();
      if (pause) await pause;
      if (preservesSelection) selected.set(item.trial.paragraph, item);
      else item.restore();
    }
  }
  return [...selected.values()];
}

async function correctSourceCellWidths(programs: ParagraphAdjustment[], checkpoint?: LayoutCheckpoint) {
  const attempts: (WidthTrial & { box: ReturnType<typeof geometry> })[] = [];
  for (const program of programs) {
    const pause = checkpoint?.();
    if (pause) await pause;
    const adjustment = sourceCellWidthAdjustment(program.paragraph);
    const trial = adjustment && sourceWidthTrial(program, adjustment);
    if (trial) attempts.push({ ...trial, box: geometry(program.paragraph) });
  }
  return chooseSourceWidths(attempts, ({ paragraph, reference, text, box }) =>
    geometry(paragraph).slice(1).every((value, index) => value === box[index + 1]) &&
    inkWithinPage(paragraph) && matchesStoredWrap(paragraph, text, reference.ends), checkpoint);
}

/** Keep all previous physical paragraph and row boundaries. The measured
 * advance affects text inside that space and leaves the source font intact. */
export async function layoutHwpSourceAdvances(root: HTMLElement, checkpoint?: LayoutCheckpoint, zoom = 1) {
  const programs = await candidates(root, checkpoint, zoom);
  const original = new Map(programs.map(({ paragraph }) => [paragraph, geometry(paragraph)]));
  const accepted = await chooseAdvances(programs, inkWithinPage, checkpoint);
  const widths = await correctSourceCellWidths(programs, checkpoint);
  const expanded = new Set(widths.map(({ trial }) => trial.paragraph));
  if ([...accepted.keys()].some(paragraph =>
    geometry(paragraph).some((size, index) => (!expanded.has(paragraph) || index > 0) &&
      size !== original.get(paragraph)![index]) || !inkWithinPage(paragraph))) {
    for (const { restore } of widths) restore();
    accepted.forEach(item => item.restore());
  }
}

export type HwpSourceAdvanceRun = { from: number; to: number; style: string };
export type HwpSourceAdvancePlan = { runs: HwpSourceAdvanceRun[]; terminalStart?: number; baseHeight?: number; widthDelta?: number };

// A one-cell container may flow onto the next sheet, but the nested
// boxes make it unsafe to accept a different set of line endings.
export type HwpFlowAllowance = number | 'container';
export async function planHwpSourceAdvanceDecorations(root: HTMLElement, allowances: ReadonlyMap<HTMLElement, HwpFlowAllowance>,
  widths: ReadonlyMap<HTMLElement, HwpCellWidthAdjustment>, mixedRuns: ReadonlySet<HTMLElement>, checkpoint?: LayoutCheckpoint) {
  const programs = await candidates(root, checkpoint);
  const offsets = new Map<Text, number>();
  for (const { paragraph } of programs) {
    const pause = checkpoint?.();
    if (pause) await pause;
    const walker = document.createTreeWalker(paragraph, NodeFilter.SHOW_TEXT);
    let offset = 0;
    while (walker.nextNode()) {
      const node = walker.currentNode as Text;
      offsets.set(node, offset);
      offset += node.length;
    }
  }
  const range = document.createRange();
  const contained = (paragraph: HTMLElement) => {
    const box = paragraph.getBoundingClientRect();
    const hanging = Math.min(0, parseFloat(getComputedStyle(paragraph).textIndent) || 0);
    range.selectNodeContents(paragraph);
    return [...range.getClientRects()].every(rect => !(rect.width > 0 && rect.height > 0) ||
      rect.left >= box.left + hanging - .5 && rect.right <= box.right + .5);
  };
  const flow = new Set<HTMLElement>();
  const result = new Map<HTMLElement, HwpSourceAdvancePlan>();
  const savePlan = (paragraph: HTMLElement, runs: InlineAdjustment[], baseHeight?: number, widthDelta?: number) => {
    result.set(paragraph, { baseHeight, widthDelta, runs: runs.map(({ text, from, to, style }) => {
      const start = offsets.get(text)!;
      return { from: start + from, to: start + to, style };
    }) });
  };
  for (const paragraph of mixedRuns) {
    const pause = checkpoint?.();
    if (pause) await pause;
    const trial = tryMixedHwpCellRun(paragraph);
    if (!trial) continue;
    trial.restore();
    result.set(paragraph, trial.plan);
  }
  for (const [paragraph, adjustment] of widths) {
    const pause = checkpoint?.();
    if (pause) await pause;
    const reference = parseHwpSourceWrap(paragraph.dataset.hwpSourceWrap);
    if (reference?.ends.length !== 1) continue;
    const trial = tryShortCellWidth(paragraph, adjustment);
    if (!trial) continue;
    trial.restore();
    savePlan(paragraph, [], trial.baseHeight, adjustment.delta);
  }
  for (const program of programs) {
    const pause = checkpoint?.();
    if (pause) await pause;
    const allowance = allowances.get(program.paragraph);
    if (!allowance) continue;
    const candidate = allowance === 'container'
      ? sourceFlowCandidate(program, Infinity, contained, 'container')
      : sourceFlowCandidate(program, allowance, contained, 'body');
    if (candidate) {
      candidate.restore();
      flow.add(program.paragraph);
      savePlan(program.paragraph, candidate.runs, candidate.baseHeight);
    }
  }
  const accepted = await chooseAdvances(programs.filter(({ paragraph }) => !flow.has(paragraph)), contained, checkpoint);
  for (const [paragraph, { runs, restore }] of accepted) {
    const pause = checkpoint?.();
    if (pause) await pause;
    restore();
    savePlan(paragraph, runs);
  }
  const trials: (WidthTrial & { adjustment: HwpCellWidthAdjustment; box: DOMRect })[] = [];
  for (const program of programs) {
    const pause = checkpoint?.();
    if (pause) await pause;
    const { paragraph } = program;
    const adjustment = widths.get(paragraph);
    if (!adjustment || result.has(paragraph)) continue;
    const trial = sourceWidthTrial(program, adjustment);
    if (trial) trials.push({ ...trial, adjustment, box: paragraph.getBoundingClientRect() });
  }
  const ownedWidths = await chooseSourceWidths(trials, ({ paragraph, adjustment, text, reference, box }) => {
    range.selectNodeContents(paragraph);
    const left = box.left + adjustment.left - .5, right = box.left + adjustment.right + .5;
    return box.height === paragraph.getBoundingClientRect().height &&
      [...range.getClientRects()].every(rect => !(rect.width > 0 && rect.height > 0) || rect.left >= left && rect.right <= right) &&
      matchesStoredWrap(paragraph, text, reference.ends);
  }, checkpoint);
  for (const { trial, runs, restore } of ownedWidths) {
    const pause = checkpoint?.();
    if (pause) await pause;
    restore();
    savePlan(trial.paragraph, runs, undefined, trial.adjustment.delta);
  }
  return result;
}
