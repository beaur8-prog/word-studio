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
import type { StudioDocument } from '../types';
import { HwpReaderSession } from './reader';
import { layoutCheckpoint, type LayoutCheckpoint } from '../editor-layout-task';
import { checkHwpHtmlSize, hwpHtmlBytes, type EditableHwp } from './conversion';
import { createPrintLayout } from '../print-layout';
import { pageMargins, paperDimensions, wordContentLanguage } from '../types';
import { imageFloating, imageOutsidePaper } from '../image-floating';
import { parseTabStops } from '../document-tabs';
import { paintHwpProgress, type HwpProgressReporter } from './progress';
import { hwpCellAdvance, parseHwpCellLine } from '../hwp-cell-line';
import { unwrapHwpCellPrefixes } from '../hwp-cell-terminal';
import { encodeHwpBodyLine, parseHwpBodyLine } from '../hwp-body-line';
import { questionPairTypography } from '../hwp-question-pair';
import { tableAnchor } from '../table-anchor';
import { sealHwpRowReserves } from '../hwp-row-reserve';
import { nativeBoxAnchor, prepareHwpExportTextBoxes } from './export-textbox-projection';
import { measuredTableLead } from './export-table-lead';
import { measuredContinuationPlacement, measuredPaperHeaderTable, measuredRasterTablePair, nativeContinuedTableAttribute, type PaperHeaderTable,
  type RasterTablePair, type TablePlacement } from './export-table-placement';
import { measuredStandalonePictureSources, nativeStandalonePictureAttribute, type StandalonePictureMeasurement } from './export-picture-line';
import { measuredTerminalEmptyFonts, type TerminalEmptyFonts } from './export-empty-paragraph-format';
import { measuredAuthoredSingleLines, type AuthoredSingleLine, measuredAuthoredTerminalWrap, measuredTerminalPageBreak, type AuthoredTerminalWrap, type TerminalPageBreak } from './export-terminal-page-break';
import { measuredNativePageHead, type NativePageHead } from './export-page-head';
import { measuredNativeTableFragment } from './export-native-table-fragment';
import type { AuthoredNativeTableFragment } from '../table-anchor-data';
import { measuredEmptyTableRows, type EmptyTableRows } from './export-empty-table-rows';

async function renderedBody(root: HTMLElement, doc: StudioDocument, checkpoint?: LayoutCheckpoint) {
  // HTML does not carry editor CSS. Resolve the document defaults and heading
  // appearance before handing it to a parser that understands inline styles.
  const margins = pageMargins(doc.page);
  const [width] = paperDimensions(doc.page);
  root.className = 'tiptap';
  root.style.cssText = `position:fixed;visibility:hidden;pointer-events:none;left:-100000px;top:0;padding:0;min-height:0;width:${(width - margins.left - margins.right) * 96 / 25.4}px;`;
  document.body.append(root);
  try {
    const textBoxes = prepareHwpExportTextBoxes(root);
    const latinRuns = [...root.querySelectorAll<HTMLElement>(`span[${hwpLatinFontAttribute}]`)]
      .filter(span => activeHwpLatinFont(span.getAttribute(hwpLatinFontAttribute), span.style.fontFamily))
      .map(span => ({ span, color: getComputedStyle(span).color }));
    const emptyText = 'WORDSTUDIO-EMPTY-PARAGRAPH-' + crypto.randomUUID();
    const literal = root.textContent ?? '';
    const emptyCellText = ['\u2060', '\u200b'].find(text => !literal.includes(text));
    let emptyCount = 0, emptyCells = 0;
    // Read the same rendered source before changing any of its paragraphs.
    // Interleaving computed styles with replacements forces Chromium to
    // recalculate the large attached tree for each paragraph.
    const replacements: { element: HTMLElement; paragraph: HTMLParagraphElement; span: HTMLSpanElement }[] = [];
    for (const element of root.querySelectorAll<HTMLElement>('p,h1,h2,h3,h4,h5,h6')) {
      const computed = getComputedStyle(element), paragraph = document.createElement('p'), span = document.createElement('span');
      paragraph.style.cssText = element.style.cssText;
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
      if (element.children.length === 1 && element.firstElementChild?.hasAttribute(nativeStandalonePictureAttribute) &&
          element.firstElementChild.getAttribute('src')?.startsWith('data:image/bmp;base64,')) {
        const indent = parseFloat(computed.textIndent), left = parseFloat(computed.marginLeft);
        // CSSOM combines the margins, but native paste reads only the
        // longhand. Keep the measured picture's authored hanging offset.
        if (indent < 0 && left > -indent)
          paragraph.setAttribute('style', `${paragraph.style.cssText} margin-left: ${computed.marginLeft};`);
      }
      if (element.tagName === 'P' && !element.childNodes.length && element.style.fontSize && font > 0 && line > 0) {
        const parent = element.parentElement;
        const compactCellLine = parent?.matches('td,th') &&
          parent.closest('table')?.hasAttribute(nativeContinuedTableAttribute) &&
          [element.previousElementSibling, element.nextElementSibling].every(neighbor => {
            if (neighbor?.tagName !== 'P' || !neighbor.textContent?.trim()) return false;
            const style = getComputedStyle(neighbor);
            return font < parseFloat(style.fontSize) && line < parseFloat(style.lineHeight);
          });
        // The native HTML parser drops empty spans. Carry the authored
        // character style without broadening a table's automatic cell width.
        if (parent === root) {
          span.textContent = emptyText;
          emptyCount++;
        } else if (compactCellLine && emptyCellText) {
          span.dataset.hwpEmptyCellCarrier = 'true';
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
      paragraph.append(span);
      element.replaceWith(paragraph);
      const pause = checkpoint?.();
      if (pause) await pause;
    }
    for (const { span, color } of latinRuns) span.style.color = color;
    // The Hancom parser reads cell dimensions, rather than Tiptap's grid attrs
    // and TR heights. Materialize the same grid in TD CSS before serialization.
    for (const table of root.querySelectorAll<HTMLTableElement>('table')) {
      const rows = [...table.rows].filter(row => row.closest('table') === table);
      for (const [index, row] of rows.entries()) {
        for (const cell of row.cells) {
          const widths = cell.getAttribute('colwidth')?.split(',').map(Number);
          if (widths?.length && widths.every(n => Number.isFinite(n) && n > 0)) cell.style.width = `${widths.reduce((sum, n) => sum + n, 0)}px`;
          else cell.style.width = `${cell.getBoundingClientRect().width}px`;
          const height = rows.slice(index, index + cell.rowSpan).reduce((sum, r) => sum + (parseFloat(r.style.height) || r.getBoundingClientRect().height), 0);
          if (height) cell.style.height = `${height}px`;
        }
        const pause = checkpoint?.();
        if (pause) await pause;
      }
    }
    // The native HTML paste decodes &nbsp; to a breakable space. Pass the
    // original Unicode character from the DOM serialization instead.
    // Single quotes also keep font family names readable to its CSS reader.
    const html = root.innerHTML.replaceAll('&nbsp;', '\u00a0')
      .replace(/style="([^"]*)"/g, (_, css: string) => `style="${css.replace(/&quot;/g, "'")}"`) || '<p></p>';
    const cells = emptyCells && emptyCellText ? { text: emptyCellText, count: emptyCells } : undefined;
    return { html, ...textBoxes, emptyParagraphs: emptyCount || cells ? { text: emptyText, count: emptyCount, cells } : undefined };
  } finally { root.remove(); }
}

// Measure the same break opportunities as the editable paragraph. Use a
// common line box so native leading and last-line policy don't affect the
// count. Never lock lines or clip text after an edit.
function fitWrappedText(p: HTMLElement, runs: HTMLElement[], copy: HTMLElement, probe: HTMLElement, width: number, count: number) {
  if (!Number.isInteger(count) || count < 1 || count > 10 || !Number.isFinite(width) || width <= 8) return;
  const targets = [...copy.querySelectorAll<HTMLElement>('span')].filter(isFontRun);
  copy.style.cssText += `;width:${width - (p.closest('td,th') ? 1 : 0)}px;margin:0;white-space:break-spaces;overflow-wrap:break-word;line-height:64px;font-variant-ligatures:none`;
  for (const s of copy.querySelectorAll<HTMLElement>('span')) s.style.lineHeight = '64px';
  probe.replaceChildren(copy);
  if (copy.offsetHeight <= count * 64) return;
  const spacing = targets.map(s => parseFloat(s.style.letterSpacing) || 0);
  const font = Math.min(...targets.map(s => parseFloat(getComputedStyle(s).fontSize)));
  // A merged cell or a mixture of scales cannot use the uniform
  // scaleX projection. Only those runs may use their authored narrowing.
  const cell = p.closest<HTMLTableCellElement>('td,th');
  const scales = targets.map(s => Number(s.firstElementChild instanceof HTMLElement &&
    s.childNodes.length === 1 ? s.firstElementChild.style.getPropertyValue(characterScaleProperty) : 0) || 100);
  const mixed = scales.some(s => s !== scales[0]);
  const allowance = scales.map(scale => cell && (cell.colSpan > 1 || cell.rowSpan > 1 || mixed) && scale >= 70 && scale < 100
    ? Math.floor(font * (100 - scale) / 10) : 0);
  const limit = Math.floor(font * 1.05);
  let low = 1, high = Math.min(30, Math.max(limit, ...allowance));
  const adjusted = (i: number, amount: number) =>
    spacing[i] - Math.min(amount, Math.max(allowance[i], limit)) / 10;
  const fits = (amount: number) => {
    targets.forEach((s, i) => s.style.letterSpacing = adjusted(i, amount) + 'px');
    return copy.offsetHeight <= count * 64;
  };
  if (high < low || !fits(high)) return;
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

export function fitMeasuredHwpLines(root: HTMLElement) {
  const lines = root.querySelectorAll<HTMLElement>('p[data-hwp-fit-line]');
  if (!lines.length) return;
  const probe = document.createElement('div');
  probe.className = 'document-furniture';
  probe.style.cssText = 'position:fixed;left:-100000px;top:0;visibility:hidden;pointer-events:none';
  document.body.append(probe);
  try {
    for (const p of lines) {
      const [lineWidth, lineCount, measure] = p.dataset.hwpFitLine!.split(' ');
      const width = Number(lineWidth), count = lineCount === undefined ? undefined : Number(lineCount);
      const ink = Number(measure);
      delete p.dataset.hwpFitLine;
      const length = Array.from(p.textContent ?? '').length;
      if (!(width > 0) || length < 2 || length > 1000 || p.querySelector('img:not([data-image-floating]),svg,table') ||
          (p.querySelector('br') && !(count === 2 && measure === 'spaces'))) continue;
      const runs = [...p.querySelectorAll<HTMLElement>('span')].filter(isFontRun);
      if (!runs.length) continue;
      const copy = p.cloneNode(true) as HTMLElement;
      copy.querySelectorAll('img[data-image-floating]').forEach(image => image.remove());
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
        const heading = p.style.textAlign === 'center' && parseFloat(getComputedStyle(copy).fontSize) >= 20 && gap > 0;
        if (Math.abs(gap) <= (heading ? 4 : 2.5) &&
            Math.abs(ink - actual) <= actual * (heading ? .25 : .18) && Math.abs(gap) > .02) {
          for (const run of runs) run.style.letterSpacing = ((parseFloat(run.style.letterSpacing) || 0) + gap).toFixed(3) + 'px';
          continue;
        }
        copy.style.cssText = p.style.cssText;
      }
      if (count !== undefined) {
        fitWrappedText(p, runs, copy, probe, width, count);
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
      if (!(target > 200 && target < 4000) || table.closest('td,th') || !table.style.width.endsWith('px')) continue;
      const copy = table.cloneNode(true) as HTMLTableElement;
      copy.style.tableLayout = 'fixed';
      // The editor renders empty paragraphs as full lines. An unmounted
      // HTML paragraph would otherwise contribute zero to the measurement.
      const spacers = [...copy.querySelectorAll('p:empty')].map(p => p.appendChild(document.createElement('br')));
      const paragraphs = [...copy.querySelectorAll('p')];
      const styles = paragraphs.map(p => [p.style.whiteSpace, p.style.wordBreak, p.style.overflowWrap]);
      for (const p of paragraphs) {
        p.style.whiteSpace = 'pre-wrap';
        p.style.wordBreak = 'keep-all';
        p.style.overflowWrap = 'anywhere';
      }
      probe.style.width = copy.style.width;
      probe.replaceChildren(copy);
      const fitRows = kind === 'grid' || !!copy.querySelector('table');
      const lines = paragraphs.map(p => ({ p, line: parseFloat(p.style.lineHeight),
        font: parseFloat(getComputedStyle(p).fontSize) }));
      const images = [...copy.querySelectorAll('img:not([data-image-floating])')].map(img =>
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
        return copy.getBoundingClientRect().height;
      };
      const natural = copy.getBoundingClientRect().height;
      if (natural <= target + 1 || natural > target * 1.4) continue;
      let lo = 0, hi = .22;
      if (adjust(hi) >= natural - 1) continue;
      for (let i = 0; i < 5; i++) {
        const mid = (lo + hi) / 2;
        if (adjust(mid) <= target + 1) hi = mid; else lo = mid;
      }
      adjust(hi);
      spacers.forEach(br => br.remove());
      paragraphs.forEach((p, i) => {
        [p.style.whiteSpace, p.style.wordBreak, p.style.overflowWrap] = styles[i];
      });
      table.replaceWith(copy);
    }
  } finally { probe.remove(); }
}

export function importEditableHwp(source: EditableHwp, name: string): StudioDocument {
  checkHwpHtmlSize(hwpHtmlBytes(source.html));
  const clean = sanitizeImportedHtml(source.html);
  const root = document.createElement('div'); root.innerHTML = clean.html;
  // Engine HTML is pretty-printed. Its indentation/newlines between P/SPAN
  // tags are markup, not HWP text. Preserve actual run whitespace inside SPAN.
  const walker = document.createTreeWalker(root, NodeFilter.SHOW_TEXT), remove: Text[] = [];
  while (walker.nextNode()) {
    const text = walker.currentNode as Text;
    if (/^[\t\r\n ]*[\r\n][\t\r\n ]*$/.test(text.data) && /^(P|TD|TH|TR|TABLE|TBODY|DIV)$/.test(text.parentElement?.tagName ?? '')) remove.push(text);
  }
  remove.forEach(text => text.remove());
  const textNodes: Text[] = [], tabs = document.createTreeWalker(root, NodeFilter.SHOW_TEXT);
  while (tabs.nextNode()) if (tabs.currentNode.textContent?.includes('\t') && tabs.currentNode.parentElement?.closest('[data-tab-stops]')) textNodes.push(tabs.currentNode as Text);
  for (const node of textNodes) {
    const parts = node.data.split('\t'), fragment = document.createDocumentFragment();
    parts.forEach((part, i) => { if (i) { const tab = document.createElement('span'); tab.dataset.docxTab = 'true'; tab.textContent = '\t'; fragment.append(tab); } fragment.append(document.createTextNode(part)); });
    node.replaceWith(fragment);
  }
  fitMeasuredHwpLines(root);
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
  return { format: 'word-studio', version: 1, id: crypto.randomUUID(), title: name.replace(/\.(hwp|hwpx)$/i, ''),
    content: parseDocumentHtml(root.innerHTML), page: source.page, comments: [], updatedAt: new Date().toISOString() };
}

export async function previewEditableHwp(source: EditableHwp, name: string, onProgress?: HwpProgressReporter, signal?: AbortSignal): Promise<EditableHwp> {
  signal?.throwIfAborted();
  if (onProgress) { onProgress({ label: 'Word 편집 형식과 서식을 준비하는 중…' }); await paintHwpProgress(); signal?.throwIfAborted(); }
  const doc = importEditableHwp(source, name);
  const html = generateHTML(doc.content, editorExtensions);
  const { pageTargets, ...original } = source;
  const hwpBreaks = pageTargets && { targets: pageTargets, omitted: new Set<number>() };
  const measure = async (markup: string, guides?: typeof hwpBreaks) => {
    const layout = await createPrintLayout(markup, doc.page, onProgress, signal,
      { paintHwpCellLines: false, interactive: !!signal, hwpBreaks: guides });
    try { return { ...original, html: markup, editorPages: layout.pages, warnings: [...new Set([...source.warnings, ...layout.warnings])] }; }
    finally { layout.dispose(); }
  };
  const measured = await measure(html, hwpBreaks);
  if (!hwpBreaks) return measured;
  const without = (all: boolean) => {
    const fragment = document.createElement('template');
    fragment.innerHTML = html;
    const cuts = fragment.content.querySelectorAll('[data-page-break]');
    if (cuts.length !== hwpBreaks.targets.length) return html;
    cuts.forEach((cut, index) => {
      if (hwpBreaks.omitted.has(index) || (all && hwpBreaks.targets[index])) cut.remove();
    });
    return fragment.innerHTML;
  };
  // Only retain breaks which are still needed after Word pagination.
  // Never remove a break explicitly authored in the HWP.
  const verified = hwpBreaks.omitted.size ? await measure(without(false)) : measured;
  if (source.originalPages && verified.editorPages > source.originalPages) {
    const natural = await measure(without(true));
    if (Math.abs(natural.editorPages - source.originalPages) < verified.editorPages - source.originalPages) return natural;
  }
  return verified;
}

/** Explicitly inventory information that the shared HTML bridge cannot carry.
 * These warnings precede the save dialog, including when the writer reports no loss. */
export async function exportEditableHwp(doc: StudioDocument, format: 'hwp' | 'hwpx', onProgress?: HwpProgressReporter) {
  if (onProgress) { onProgress({ label: '저장할 본문과 서식을 준비하는 중…' }); await paintHwpProgress(); }
  const root = document.createElement('div');
  const source = generateHTML(doc.content, editorExtensions);
  checkHwpHtmlSize(hwpHtmlBytes(source));
  root.innerHTML = sanitizeImportedHtml(source).html;
  const warnings: string[] = [];
  const warn = (selector: string, message: string) => { if (root.querySelector(selector)) warnings.push(message); };
  if ([...root.querySelectorAll<HTMLElement>('[data-section-page]')].some(el => JSON.parse(el.dataset.sectionPage!).breakType === 'continuous')) warnings.push('같은 쪽의 연속 구역은 인쇄 쪽 단위로 저장합니다. 쪽 안에서 바뀌는 여백·머리말은 첫 구역 설정을 따를 수 있습니다.');
  const notes = [...root.querySelectorAll<HTMLElement>('[data-document-note]')].map(note => note.cloneNode(true) as HTMLElement);
  if (notes.some(note => !/^\d+$/.test(note.dataset.noteLabel || ''))) warnings.push('각주·미주의 사용자 지정 표시는 한글의 숫자 번호로 바뀝니다. 본문 참조와 각주·미주 내용은 유지합니다.');
  warn('a', '링크는 표시된 텍스트만 저장합니다. 책갈피 위치는 유지합니다.');
  if ([...root.querySelectorAll<HTMLElement>('[data-tab-stops]')].some(p => parseTabStops(p.dataset.tabStops).some(s => s.position < 0)))
    warnings.push('한글 형식에는 음수 탭 위치를 저장하지 않습니다. 양수 탭 위치와 본문은 유지합니다. 원래 탭 설정은 DOCX 또는 백업으로 보관하세요.');
  warn('[data-image-floating]', '떠 있는 그림은 현재 인쇄 위치를 용지 기준 좌표로 저장합니다. 원래 문단·단에 연결된 이동 규칙은 바뀝니다.');
  if ([...root.querySelectorAll<HTMLElement>('[data-image-floating]')].some(el => { const g = imageFloating(el.dataset.imageFloating); return g?.polygon || g?.wrap?.type === 2 || g?.wrap?.type === 4; })) warnings.push('그림 윤곽을 따르는 감싸기는 사각형 감싸기로 저장합니다. 표시된 그림과 쪽 위치는 유지합니다.');
  warn('[data-hwp-boxed-digit]', '네모 숫자는 한글로 저장할 때 숫자 텍스트로 유지됩니다. 네모 서식은 DOCX 또는 백업으로 보관하세요.');
  warn('[data-word-overlap]', '겹쳐 쓰기와 특수 문자는 표시된 텍스트로 저장합니다.');
  warn('table', '표의 병합과 내용은 저장하지만 복잡한 셀 너비·테두리·쪽 나눔은 달라질 수 있습니다.');
  warn('h1,h2,h3,h4,h5,h6', '제목은 글자·문단 서식으로 저장합니다. Word 제목 수준은 유지되지 않습니다.');
  if (doc.comments.length) warnings.push(`검토 메모 ${doc.comments.length}개는 한글 파일에 저장되지 않습니다. Word Studio 백업을 함께 보관하세요.`);
  const allSettings = [doc.page, ...[...root.querySelectorAll<HTMLElement>('[data-section-page]')].map(el => JSON.parse(el.dataset.sectionPage!))];
  if (allSettings.some(page => page.differentFirstPage)) warnings.push('첫 쪽만 다른 머리말·꼬리말은 별도의 한글 구역으로 저장해 현재 쪽의 모양을 유지합니다.');
  if (allSettings.some(page => [page.headerHtml, page.footerHtml, page.evenHeaderHtml, page.evenFooterHtml].some(html => html?.includes('data-image-floating')))) warnings.push('머리말·꼬리말의 그림은 저장하지만 떠 있는 개체의 좌표·겹침은 달라질 수 있습니다.');
  const layout = await createPrintLayout(source, doc.page, onProgress, undefined, { paintHwpCellLines: false, hwpNativeExport: true,
    language: wordContentLanguage(doc.wordDefaultLanguage), interactive: !!onProgress });
  let rendered: Awaited<ReturnType<typeof renderedBody>>, exportPage = doc.page;
  const checkpoint = onProgress ? layoutCheckpoint(() => {}) : undefined;
  const wordPages = layout.pages;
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
  let paperHeaderTable: PaperHeaderTable | undefined;
  const standalonePictures: StandalonePictureMeasurement[] = [];
  try {
    if (onProgress) { onProgress({ label: '한글 문서의 쪽 나누기를 준비하는 중…' }); await paintHwpProgress(); }
    warnings.push(...layout.warnings);
    if (wordPages > 1) warnings.push('Word 인쇄 쪽 경계를 유지하도록 표·문단을 쪽 단위로 나누어 저장합니다. 이어진 표가 여러 표로 나뉘고 반복 머리행이 각 표에 포함될 수 있습니다.');
    // Preserve Word's measured page boundaries. Letting one enormous HTML table
    // reflow in the engine can collapse hundreds of pages into a few dozen.
    let previousPage = doc.page;
    const sheets = [...layout.element.querySelectorAll<HTMLElement>('.print-page')], pages: string[] = [];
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
        const box = image.getBoundingClientRect();
        // Resolve paragraph/column/margin anchors on the printed sheet before
        // its body is detached. Native page coordinates also survive section
        // sizes and the explicit page fragments used by this writer.
        image.dataset.imageFloating = JSON.stringify({ ...g,
          horizontalPosition: { relative: 'page', offset: Math.round((box.left - paper.left) * 9525) },
          verticalPosition: { relative: 'page', offset: Math.round((box.top - paper.top) * 9525) } });
      }
      const content = sheet.querySelector('.print-content');
      if (!index && content) paperHeaderTable = measuredPaperHeaderTable(content, sheet);
      if (content) standalonePictures.push(...measuredStandalonePictureSources(content, paper));
      const lead = content && index + 1 < wordPages ? measuredTableLead(content,index) : undefined;
      if (lead) tableLeads.push(lead);
      const placement = content && measuredContinuationPlacement(content, sheet, index);
      if (placement) continuations.push(placement);
      const rasterPair = content && measuredRasterTablePair(content,paper);
      if (rasterPair) rasterTablePairs.push(rasterPair);
      const emptyFonts = content && index+1 < wordPages ? measuredTerminalEmptyFonts(content,index) : undefined;
      if (emptyFonts) terminalEmptyFonts.push(emptyFonts);
      const terminalBreak = content && index+1 < wordPages ? measuredTerminalPageBreak(content,index) : undefined;
      if (terminalBreak) terminalPageBreaks.push(terminalBreak);
      const wrap = content && !terminalBreak && index+1 < wordPages ? measuredAuthoredTerminalWrap(content, index) : undefined;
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
      const terminalTable = content?.lastElementChild;
      if (content && terminalTable instanceof HTMLTableElement) markHwpNativeCompactRow(terminalTable, content);
      if (content) clearHwpSingleCellLineProjection(content);
      const body = content?.innerHTML || '<p></p>';
      const original = layout.pageSettings.get(sheet) ?? previousPage;
      const first = sheet.getAttribute('data-section-first') === 'true';
      const settings = original.differentFirstPage ? first ? { ...original, differentFirstPage: false, differentOddEven: false,
        header: original.firstHeader ?? '', footer: original.firstFooter ?? '', headerHtml: original.firstHeaderHtml, footerHtml: original.firstFooterHtml, pageNumbers: original.firstPageNumbers ?? false }
        : { ...original, differentFirstPage: false } : original;
      if (!index) exportPage = settings;
      const section = JSON.stringify(settings) !== JSON.stringify(previousPage);
      const marker = document.createElement('div');
      if (section) marker.dataset.sectionPage = JSON.stringify(settings);
      else marker.dataset.pageBreak = 'true';
      previousPage = settings;
      pages.push((index ? marker.outerHTML : '') + body + (sheet.querySelector('.print-footnotes')?.innerHTML || ''));
      const pause = checkpoint?.();
      if (pause) await pause;
    }
    root.innerHTML = pages.join('');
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
      anchor: table.hasAttribute(nativeContinuedTableAttribute) ? table.dataset.tableAnchor : undefined,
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
      const { anchor, source } = tableProofs[index];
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
    rendered = await renderedBody(root, doc, checkpoint);
    if (rendered.fallback) warnings.push('복잡한 글상자는 한글 저장 시 일반 문단으로 바뀝니다. 원래 위치와 도형은 DOCX 또는 백업으로 보관하세요.');
  } finally { layout.dispose(); }
  const session = new HwpReaderSession();
  try {
    const result = await session.export(rendered.html, exportPage, format, onProgress, rendered.boxes,
      { pages: wordPages, tableLeads, continuations, paperHeaderTable, rasterTablePairs, terminalEmptyFonts, terminalPageBreaks, authoredTerminalWraps, authoredSingleLines, pageHeads, authoredTableFragments, emptyTableRows, emptyParagraphs: rendered.emptyParagraphs });
    warnings.push(`쪽 수 비교: Word 인쇄 ${wordPages}쪽 → ${format.toUpperCase()} 원본 보기 ${result.pages}쪽.` + (wordPages !== result.pages ? ' 쪽 배치가 달라졌습니다. 정확한 쪽 참조가 필요한 문서는 원본과 대조하세요.' : ' 쪽 수가 같아도 세부 배치는 다를 수 있습니다.'));
    return { blob: new Blob([new Uint8Array(result.bytes)], { type: format === 'hwp' ? 'application/x-hwp' : 'application/vnd.hancom.hwpx' }), warnings: [...new Set([...warnings, ...result.warnings])] };
  } finally { session.close(); }
}
