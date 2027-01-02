import type { HwpDocument } from '@rhwp/core';
import type { CellPath, SerializedTablePolicy } from './cell-content';
import { hwpTableGrid } from './table-grid';
import { cellParagraphCss, cellParagraphKey, physicalLineHeight, paragraphAutoSpace, sourceCellBoundsTolerance } from './paragraph-layout';
import { hwpCellDiagonals } from './cell-diagonals';
import { hwpCellBorders, hwpCompoundBorderAttributes, hwpExplicitWhiteFill } from './cell-borders';
import { characterScaleProperty } from '../character-scale';
import { hwpSourceWrapAttribute, parseHwpSourceWrap, hwpWrapFingerprint, normalizeHwpWrapText } from '../hwp-text-advances';
import { sourceNestedHangingScale } from './source-nested-hanging';
const escapeAttribute = (value: string) => value.replace(/&/g, '&amp;').replace(/"/g, '&quot;');

type SourceBox = { pageIndex: number; x: number; y: number; w: number; h: number };

/** Require two authored inline controls and matching painted bounds in the
 * same source cell and page before assigning cell-relative positions. */
function inlinePairPosition(doc: HwpDocument, section: number, paragraph: number, path: CellPath, metrics: {
  stored?: boolean; controlCount: number; lines: unknown[]; tables: { index: number; inline?: boolean }[];
}) {
  if (path.length !== 2 || !metrics.stored || metrics.controlCount !== 2 || metrics.lines.length !== 1 ||
    metrics.tables.length !== 2 || metrics.tables.some(t => !t.inline)) return;
  const [owner, nested] = path;
  const parent = JSON.stringify([owner]);
  if (doc.getCellParagraphCountByPath(section, paragraph, parent) !== 1 ||
    /[^ ]/.test(doc.getTextInCellByPath(section, paragraph, parent, 0, 0xffffffff))) return;
  const owners = (JSON.parse(doc.getTableCellBboxes(section, paragraph, owner.controlIndex)) as (SourceBox & { cellIdx: number; rowSpan: number })[])
    .filter(b => b.cellIdx === owner.cellIndex);
  if (owners.length !== 1 || owners[0].rowSpan !== 1) return;
  const home = owners[0], bounds: { left: number; right: number; top: number }[] = [];
  for (const control of metrics.tables) {
    const address = JSON.stringify([owner, { controlIndex: control.index, cellIndex: 0, cellParaIndex: 0 }]);
    const dims = JSON.parse(doc.getTableDimensionsByPath(section, paragraph, address));
    if (dims.rowCount !== 1 || dims.colCount !== dims.cellCount || dims.colCount < 1 || dims.colCount > 16) return;
    const cells = JSON.parse(doc.getTableCellBboxesByPath(section, paragraph, address)) as SourceBox[];
    if (cells.length !== dims.cellCount || cells.some(b => b.pageIndex !== home.pageIndex || !(b.w > 0 && b.h > 0) ||
      b.x < home.x || b.y < home.y || b.x + b.w > home.x + home.w + .2 || b.y + b.h > home.y + home.h + .2 ||
      Math.abs(b.y - cells[0].y) > .2)) return;
    bounds.push({ left: Math.min(...cells.map(b => b.x)), right: Math.max(...cells.map(b => b.x + b.w)), top: cells[0].y });
  }
  const [first, second] = bounds;
  const slot = metrics.tables.findIndex(t => t.index === nested.controlIndex);
  if (slot < 0 || first.right + .5 >= second.left || Math.abs(first.top - second.top) > .2) return;
  const x = Math.round((bounds[slot].left - home.x) * 15);
  const y = Math.round(((first.top + second.top) / 2 - home.y) * 15);
  return x >= 0 && x <= 32767 && y >= 0 && y <= 1440 ? `${x} ${y}` : undefined;
}

/** A final inline object can occupy the entire content area of its host
 * cell. Both source edges then exclude the line's after-leading. */
function fillsHostCell(doc: HwpDocument, section: number, paragraph: number, path: CellPath,
  cellCount: number, lineHeight: number, outerTop: number, outerBottom: number): boolean {
  const host = path.at(-2);
  if (!host || host.cellParaIndex !== 0 || !(lineHeight > 0 && outerTop >= 0 && outerBottom >= 0)) return false;
  const parent = JSON.stringify(path.slice(0, -1));
  if (doc.getCellParagraphCountByPath(section, paragraph, parent) !== 1) return false;
  type CellBox = SourceBox & { cellIdx: number };
  let boxes: CellBox[], nested: CellBox[];
  try {
    boxes = JSON.parse(doc.getTableCellBboxesByPath(section, paragraph, parent));
    nested = JSON.parse(doc.getTableCellBboxesByPath(section, paragraph, JSON.stringify(path)));
  } catch {
    // Some single-cell wrappers expose no painted boxes for their children.
    return false;
  }
  const own = boxes.filter(box => box.cellIdx === host.cellIndex);
  if (own.length !== 1) return false;
  if (!nested.length || nested.length !== cellCount ||
      new Set(nested.map(box => box.cellIdx)).size !== cellCount ||
      nested.some(box => box.pageIndex !== own[0].pageIndex || !(box.w > 0 && box.h > 0))) return false;
  const padding = JSON.parse(doc.getCellPropertiesByPath(section, paragraph, parent, host.cellIndex));
  const start = Math.min(...nested.map(box => box.y)), end = Math.max(...nested.map(box => box.y + box.h));
  // The source coordinates are rounded to tenths of a CSS pixel.
  return Math.abs(start - outerTop - own[0].y - padding.paddingTop / 75) <= .16 &&
    Math.abs(own[0].y + own[0].h - padding.paddingBottom / 75 - end - outerBottom) <= .16 &&
    Math.abs(lineHeight - (end - start) - outerTop - outerBottom) <= .16;
}

/** A table starting on a continuation page occupies its own line after the
 * preceding cell text. Require both the authored inset and its painted grid. */
function continuationInlineIndent(doc: HwpDocument, section: number, paragraph: number, path: CellPath,
  count: number, outerLeft: number) {
  const [host] = path;
  if (path.length !== 2 || !host.cellParaIndex) return;
  try {
    const previous: [number, number, number, number, number] =
      [section, paragraph, host.controlIndex, host.cellIndex, host.cellParaIndex - 1];
    const length = doc.getCellParagraphLength(...previous);
    if (!length) return;
    const last = JSON.parse(doc.getCursorRectInCell(...previous, length - 1));
    if (!Number.isInteger(last.pageIndex) || last.cellOverflowed) return;
    const page = last.pageIndex;
    type CellBox = SourceBox & { cellIdx: number };
    const owners: CellBox[] = JSON.parse(doc.getTableCellBboxes(section, paragraph, host.controlIndex));
    const fragments = owners.filter(cell => cell.cellIdx === host.cellIndex);
    const home = fragments.find(cell => cell.pageIndex === page + 1);
    if (!home || !fragments.some(cell => cell.pageIndex === page)) return;
    const cells: CellBox[] = JSON.parse(doc.getTableCellBboxesByPath(section, paragraph, JSON.stringify(path)));
    const tolerance = sourceCellBoundsTolerance;
    if (!cells.length || cells.length !== count || new Set(cells.map(cell => cell.cellIdx)).size !== count ||
        !cells.every(cell => cell.pageIndex === home.pageIndex && cell.w > 0 && cell.h > 0 &&
          cell.x >= home.x - tolerance && cell.y >= home.y - tolerance &&
          cell.x + cell.w <= home.x + home.w + tolerance && cell.y + cell.h <= home.y + home.h + tolerance)) return;
    const inset = JSON.parse(doc.getCellProperties(section, paragraph, host.controlIndex, host.cellIndex)).paddingLeft;
    const start = Math.min(...cells.map(cell => cell.x)) - home.x;
    if (Math.abs(start - (inset + outerLeft) / 75) <= tolerance) return outerLeft / 75;
  } catch { /* No painted grid is available for some nested controls. */ }
}

// A hard break occupies a unit of the native text. Keep it in the
// fingerprint and only fit additional, automatic breaks in the editor.
function mixedCellMeasure(original: string, manual: number, lines: { textStart: number }[],
  nestedMeasure: { outer: number; text: number }, fitWidth: number) {
  if (lines.length > 10 || manual >= lines.length || original.length > 1000 || /[\t\r\ufffc\ud800-\udfff]/.test(original) ||
      (original.match(/\n/g)?.length ?? 0) !== manual) return;
  const starts = lines.map(l => l.textStart);
  if (!starts.every((v, i) => Number.isInteger(v) && v < original.length && (i ? v > starts[i - 1] : v === 0))) return;
  const ends = starts.map((_, i) => normalizeHwpWrapText(original.slice(0, starts[i + 1])).length);
  const record = JSON.stringify({ fingerprint: hwpWrapFingerprint(original), ends, nestedMeasure });
  if (!parseHwpSourceWrap(record)) return;
  const fit = fitWidth ? ' data-hwp-fit-line="' + fitWidth + ' ' + starts.length + ' cell ' + starts.join(',') + '"' : '';
  return ' ' + hwpSourceWrapAttribute + '="' + escapeAttribute(record) + '"' + fit;
}

/** The clipboard HTML carries nested text and padding but omits its grid.
 * Restore source widths and minimum row heights without clipping content or scaling text. */
export function nestedTableGeometry(doc: HwpDocument, section: number, paragraph: number, path: CellPath, html: string, pitches: Map<string, number>, whiteFills: ReadonlySet<number>, policy?: SerializedTablePolicy, windowsMetrics = false): string {
  const json = JSON.stringify(path), dims = JSON.parse(doc.getTableDimensionsByPath(section, paragraph, json));
  if (dims.cellCount > 50000 || dims.colCount > 1000 || dims.rowCount > 10000) throw Error('편집할 표의 셀 수가 너무 많습니다.');
  const cells = Array.from({ length: dims.cellCount }, (_, index) => ({
    index,
    ...JSON.parse(doc.getCellInfoByPath(section, paragraph, JSON.stringify([...path.slice(0, -1), { ...path.at(-1)!, cellIndex: index }]))),
    ...JSON.parse(doc.getCellPropertiesByPath(section, paragraph, json, index)),
  })).sort((a, b) => a.row - b.row || a.col - b.col);
  const columns = hwpTableGrid(cells, 'col', dims.colCount);
  const rows = hwpTableGrid(cells, 'row', dims.rowCount);
  const parent = JSON.stringify(path.slice(0, -1));
  const metrics = JSON.parse(doc.getParagraphLineMetrics(section, paragraph, parent));
  const table = metrics.tables.find((t: { index: number }) => t.index === path.at(-1)!.controlIndex);
  const cellPosition = inlinePairPosition(doc, section, paragraph, path, metrics);
  let spacing = Math.max(0, Number(table?.outerBottom) || 0);
  // A control-only inline table replaces its host line. Preserve that line's
  // trailing leading, rather than adding the editor's default 18px table gap.
  const hostText = table?.inline && metrics.controlCount === 1
    ? doc.getTextInCellByPath(section, paragraph, parent, 0, 0xffffffff) : undefined;
  let indent = hostText === '' && metrics.stored && metrics.lines.length === 1 && policy?.outerLeft
    ? continuationInlineIndent(doc, section, paragraph, path, dims.cellCount, policy.outerLeft) : undefined;
  if (hostText !== undefined && !hostText.trim()) {
    const properties = JSON.parse(doc.getCellParaPropertiesAtByPath(section, paragraph, parent));
    const char = JSON.parse(doc.getCellCharPropertiesAtByPath(section, paragraph, parent, 0));
    const leading = metrics.lines[0]?.spacing ??
      (['Percent', 'SpaceOnly'].includes(properties.lineSpacingType) ? physicalLineHeight(properties, char) - Number(char.fontSize) / 75 : 0);
    if (Number.isFinite(leading) && leading > 0 && !(hostText.length === 0 && metrics.stored && metrics.lines.length === 1 &&
        fillsHostCell(doc, section, paragraph, path, dims.cellCount, metrics.lines[0].height, table.outerTop, table.outerBottom)))
      spacing += leading;
  }
  const declaredCellBreak = policy?.pageBreak === 'CELL' && policy.treatAsChar === false;
  const splittableRows = new Set<number>();
  if (declaredCellBreak) for (const c of cells)
    if (c.rowSpan === 1 && (!c.isHeader || !policy.repeatHeader)) splittableRows.add(c.row);
  let physicalBoxes: { cellIdx: number; pageIndex: number; y: number; h: number; w: number }[] | undefined;
  // A floating nested grid can occupy the left of its parent while the
  // following paragraphs use the remaining width. Require both the
  // stored text measure and an intact grid at the parent's left edge.
  const besideText = (() => {
    if (path.length !== 2 || path[0].cellParaIndex !== 0 || table?.inline !== false ||
        metrics.controlCount !== 1 || !metrics.stored || metrics.lines?.length !== 1 ||
        metrics.lines[0].width < 32 || dims.colCount !== 1 || dims.rowCount < 2 ||
        doc.getCellParagraphCountByPath(section, paragraph, parent) < 2) return;
    const outer = JSON.parse(doc.getTableCellBboxes(section, paragraph, path[0].controlIndex));
    if (outer.length !== 1) return;
    const home = outer[0], textWidth = metrics.lines[0].width;
    const right = home.w - columns[0] - textWidth;
    if (!(right >= 0 && right <= 32 && textWidth < home.w)) return;
    const boxes: SourceBox[] = JSON.parse(doc.getTableCellBboxesByPath(section, paragraph, json));
    if (boxes.length !== rows.length || !boxes.every(b => b.pageIndex === home.pageIndex &&
        b.y >= home.y - .15 && b.y + b.h <= home.y + home.h + .15 &&
        Math.abs(b.x - home.x) <= 16 && Math.abs(b.w - columns[0]) < .15)) return;
    const next = JSON.stringify([{ ...path[0], cellParaIndex: 1 }]);
    const following = JSON.parse(doc.getParagraphLineMetrics(section, paragraph, next));
    if (!following.stored || following.lines?.[0]?.width !== textWidth) return;
    const x = Math.max(0, boxes[0].x - home.x);
    if (x > right) return;
    boxes.forEach((box, i) => { rows[i] = box.h; });
    return escapeAttribute(JSON.stringify({ x, y: 0, bottom: 0, reference: 'paragraph',
      horizontal: 'margin', wrap: 'right', right: right - x }));
  })();
  // In a full-height side-by-side form, nested grids share a single
  // outer row. Allow for collapsed borders inside the authored insets.
  // A single-column form can instead wrap its entire page in a header,
  // body and footer. Defer its line measurements until the page boundaries
  // are known. Other nested tables need no extra per-paragraph queries.
  let formCell: SourceBox | undefined;
  const form = (() => {
    if (path.length !== 2 || !table?.inline || !metrics.stored || metrics.controlCount !== 1 ||
        hostText?.trim() || metrics.lines?.length !== 1) return false;
    const outer = JSON.parse(doc.getTableCellBboxes(section, paragraph, path[0].controlIndex));
    if (outer.length >= 3 && outer.every((box: SourceBox & { col: number; row: number }, index: number) =>
      box.pageIndex === outer[0].pageIndex && box.col === 0 && box.row === index)) {
      formCell = outer.find((box: { cellIdx: number }) => box.cellIdx === path[0].cellIndex);
      return 'page';
    }
    if (outer.length !== 2 || outer[0].pageIndex !== outer[1].pageIndex ||
        outer[0].row !== outer[1].row || outer[0].h !== outer[1].h) return false;
    const page = JSON.parse(doc.getPageInfo(outer[0].pageIndex));
    const height = page.footerArea?.y - page.marginTop - page.marginHeader;
    return page.columns?.length === 1 && height > 0 && outer[0].h >= height * .9 && outer[0].h <= height * 1.02 ? 'shared' : false;
  })();
  // A single inline grid replaces its right-aligned host paragraph.
  // Retain the observed inset only for an intact form on one sheet.
  if (formCell && indent === undefined && !cellPosition && !besideText && metrics.lines[0].width > 0) {
    const home = formCell;
    const host = JSON.parse(doc.getCellParaPropertiesAtByPath(section, paragraph, parent));
    if (host.alignment === 'right' && !host.marginLeft && !host.marginRight) {
      try {
        const boxes: SourceBox[] = JSON.parse(doc.getTableCellBboxesByPath(section, paragraph, json));
        if (boxes.length && boxes.length === cells.length && boxes.every(b => b.pageIndex === home.pageIndex &&
            b.x >= home.x && b.x + b.w <= home.x + home.w + .2 && b.y >= home.y && b.y + b.h <= home.y + home.h + .2)) {
          const left = Math.min(...boxes.map(b => b.x)), right = Math.max(...boxes.map(b => b.x + b.w));
          const width = columns.reduce((sum, n) => sum + n, 0);
          const padding = (home.w - metrics.lines[0].width) / 2;
          const remaining = home.x + home.w - right - padding;
          if (padding >= 0 && Math.abs(right - left - width) < .3 && remaining >= 0 && remaining < 4 &&
              left - home.x > padding) indent = left - home.x - padding;
        }
      } catch { /* Some nested controls do not expose cell bounds. */ }
    }
  }
  const sharedRow = form === 'shared';
  let depth = 0, cell = 0, cellParagraph = 0, row = 0, inHeader = false;
  let diagonal: ReturnType<typeof hwpCellDiagonals> | undefined;
  if (cells.some(c => c.diagonalSlash || c.diagonalBackSlash)) {
    try { diagonal = hwpCellDiagonals(doc, JSON.parse(doc.getTableCellBboxesByPath(section, paragraph, json))); }
    catch { /* A drawing without verified geometry stays unpainted. */ }
  }
  const style = (tag: string, css: string) => /\sstyle="/.test(tag) ? tag.replace(/(?<=\s)style="([^"]*)"/, (_, old) => `style="${old};${css}"`) : tag.replace(/>$/, ` style="${css}">`);
  return html.replace(/<\/?(?:table|tr|td|p)\b[^>]*>/g, (tag, offset: number) => {
    if (/^<table\b/.test(tag)) {
      depth++;
      if (depth !== 1) return tag;
      if (cellPosition) tag = tag.replace(/>$/, ` data-cell-table-position="${cellPosition}">`);
      if (besideText) tag = tag.replace(/>$/, ` data-table-anchor="${besideText}">`);
      const left = indent ? `margin-left:${Math.round(indent * 100) / 100}px;` : '';
      return style(tag, `${left}width:${columns.reduce((sum, n) => sum + n, 0)}px;margin-bottom:${Math.round(spacing * 100) / 100}px;`);
    }
    if (tag === '</table>') { depth--; return tag; }
    if (depth !== 1) return tag;
    // CSS table-row height is a minimum; text and nested content may grow it.
    if (/^<tr\b/.test(tag)) {
      if (splittableRows.has(row)) tag = tag.replace(/>$/, ' data-row-split="allow">');
      const height = rows[row++] ?? 1;
      return style(tag, `height:${sharedRow ? Math.max(1, height - 1) : height}px;`);
    }
    if (/^<p\b/.test(tag)) {
      const c = cells[cell - 1]; if (!c) return tag;
      const sourceIndex = tag.match(/\bdata-hwp-cell-paragraph="(\d+)"/)?.[1];
      if (sourceIndex !== undefined) cellParagraph = Number(sourceIndex);
      const current = [...path.slice(0, -1), { ...path.at(-1)!, cellIndex: c.index, cellParaIndex: cellParagraph }];
      const currentJson = JSON.stringify(current), key = cellParagraphKey(section, paragraph, current);
      const properties = JSON.parse(doc.getCellParaPropertiesAtByPath(section, paragraph, currentJson));
      const char = JSON.parse(doc.getCellCharPropertiesAtByPath(section, paragraph, currentJson, 0));
      const count = doc.getCellParagraphCountByPath(section, paragraph, currentJson);
      const text = html.slice(offset + tag.length, html.indexOf('</p>', offset));
      const final = ++cellParagraph === count, simple = !/<(?:img|table)\b|<!--\s*rhwp:/i.test(text);
      if (path.length === 2 && c.rowSpan === 1 && c.colSpan === 1 && !c.isHeader && !c.textDirection &&
          !c.diagonalSlash && !c.diagonalBackSlash && simple && !table?.inline && !cellPosition &&
          !properties.marginLeft && !properties.marginRight && properties.indent < 0 &&
          text.includes(characterScaleProperty) && !tag.includes(hwpSourceWrapAttribute)) {
        try {
          const boxes = physicalBoxes ??= JSON.parse(doc.getTableCellBboxesByPath(section, paragraph, json)) as NonNullable<typeof physicalBoxes>;
          const witness = sourceNestedHangingScale(doc, section, paragraph, current, boxes, pitches, -properties.indent);
          if (witness) tag = tag.replace(/>$/, ` ${hwpSourceWrapAttribute}="${escapeAttribute(JSON.stringify(witness))}">`);
        } catch { /* Missing nested geometry retains the original model. */ }
      }
      // An empty or whitespace-only line has no painted run. Its native line
      // still exists and needs the same terminal budget as an ordinary cell;
      // absence from the paint index does not mean its layout is unknown.
      const lines = pitches.get(`lines:${key}`) ?? (final && simple
        ? JSON.parse(doc.getParagraphLineMetrics(section, paragraph, currentJson)).lines.length : undefined);
      const firstAdvance = pitches.get('break-pitch:' + key);
      const pitch = firstAdvance && simple && !c.textDirection && properties.lineSpacingType === 'Percent' &&
        Math.abs(firstAdvance - physicalLineHeight(properties, char)) <= sourceCellBoundsTolerance
        ? physicalLineHeight(properties, char) : pitches.get(key);
      const css = cellParagraphCss(properties, char, { pitch, inkHeight: pitches.get(`height:${key}`), final, lines, simple });
      // A nested form label may gain a line on Windows even though
      // both the stored and painted line count are intact. Measure with
      // the original hanging inset, leaving the paragraph editable.
      const measured = windowsMetrics && c.rowSpan === 1 && !!lines && lines <= 4 &&
        pitches.get('lines:' + key) === lines && !pitches.has('cross-page:' + key);
      const narrow = measured && c.width / 75 <= 140 && !properties.indent &&
        (lines === 1 && /text-align:\s*center/.test(tag) && (/letter-spacing:\s*-/.test(text) || char.fontFamily === '돋움체') ||
          form === 'page' && lines > 1);
      const hanging = measured && (form === 'page' ||
        char.fontFamily === '돋움체' && c.colSpan === 1 && tag.includes(hwpSourceWrapAttribute)) && properties.indent < 0;
      if ((sharedRow || narrow || hanging || form === 'page' && lines) && simple && (!properties.indent || hanging) && !properties.marginLeft && !properties.marginRight &&
          !c.textDirection && !/<(?:a|br|sup|sub)\b|\t/i.test(text)) {
        const native = JSON.parse(doc.getParagraphLineMetrics(section, paragraph, currentJson));
        const width = native.lines?.[0]?.width;
        if (native.stored && native.controlCount === 0 && width > 8 && width <= c.width / 75 &&
            native.lines.length === lines && native.lines.every((l: { width: number }) => l.width === width))
          tag = tag.replace(/>$/, ` data-hwp-${sharedRow || hanging || narrow ? 'fit-line' : 'nested-lines'}="${hanging ? width + properties.indent : width} ${lines}">`);
      }
      // The source stores the first line width before a hanging indent.
      // Project it onto the actual rounded grid used by the nested table.
      // Keep it separate from top-level and floating-cell measurements.
      if (path.length === 2 && simple && !c.textDirection && !cellPosition && !c.diagonalSlash && !c.diagonalBackSlash &&
          (char.fontFamily === '돋움체' || (char.fontFamily === '휴먼명조' || char.fontFamily === '맑은 고딕') && properties.indent < 0 ||
            char.fontFamily === '돋움' && /<br\b/i.test(text)) &&
          properties.koreanBreakUnit === 1 && properties.indent <= 0 &&
          !/<(?:a|sup|sub)\b|\t/i.test(text) && !text.includes(characterScaleProperty)) {
        const found = tag.match(/ data-hwp-source-wrap="([^"]+)"/);
        const proof = found && parseHwpSourceWrap(found[1].replace(/&quot;/g, '"'));
        const manual = text.match(/<br\b/gi)?.length ?? 0;
        const mixed = manual && !found && c.rowSpan === 1 && c.colSpan === 1 && !properties.marginLeft &&
          !properties.marginRight && (char.fontFamily === '돋움체' || char.fontFamily === '돋움');
        if (mixed || (!manual && found && proof && Object.keys(proof).length === 2 && proof.ends.length >= 2 && proof.ends.length <= 16)) {
          try {
            const original = doc.getTextInCellByPath(section, paragraph, currentJson, 0, 0xffffffff);
            const native = JSON.parse(doc.getParagraphLineMetrics(section, paragraph, currentJson));
            const width = native.lines?.[0]?.width;
            const rounded = columns.slice(c.col, c.col + c.colSpan).reduce((sum, n) => sum + Math.max(1, Math.round(n)), 0);
            const body = width + properties.indent + rounded - c.width / 75;
            if (native.stored && native.controlCount === 0 && width > 0 &&
                native.lines.length >= 2 && native.lines.every((l: { width: number }) => l.width === width) &&
                Math.abs(rounded - c.width / 75) <= .5 * c.colSpan + .1 && body >= 12 && body <= rounded && rounded <= 10000) {
              const nestedMeasure = { outer: rounded, text: Math.round(body * 1000) / 1000 };
              if (mixed) {
                const attrs = mixedCellMeasure(original, manual, native.lines, nestedMeasure, windowsMetrics ? width + properties.indent : 0);
                if (attrs) tag = tag.replace(/>$/, attrs + '>');
              } else if (found && proof && hwpWrapFingerprint(original) === proof.fingerprint && native.lines.length === proof.ends.length) {
                proof.nestedMeasure = nestedMeasure;
                tag = tag.replace(found[0], ' ' + hwpSourceWrapAttribute + '="' + escapeAttribute(JSON.stringify(proof)) + '"');
              }
            }
          } catch { /* Absent source metrics leave the existing wrap untouched. */ }
        }
      }
      const tableSpaces = tag.includes('data-hwp-inline-table-spaces="true"');
      return paragraphAutoSpace(style(tag, css + (tableSpaces ? 'line-height:0.1pt;' : '')), properties);
    }
    if (tag === '</td>') return inHeader ? '</th>' : tag;
    if (!/^<td\b/.test(tag)) return tag;
    cellParagraph = 0;
    const c = cells[cell++]; if (!c) return tag;
    inHeader = !!c.isHeader && !!policy?.repeatHeader;
    if (inHeader) tag = tag.replace(/^<td/, '<th');
    if (policy?.noWrap?.has(c.index))
      tag = style(tag.replace(/>$/, ' data-word-no-wrap-dxa="' + Math.round(c.width / 5) + '">'), 'white-space:nowrap;');
    if (sharedRow) tag = tag.replace(/padding:([\d.]+)px ([\d.]+)px;/,
      (_, y, x) => `padding:${Math.max(0, Number(y) - 1)}px ${Math.max(0, Number(x) - 1)}px;`);
    if (declaredCellBreak && c.rowSpan > 1 && (!c.isHeader || !policy.repeatHeader)) tag = tag.replace(/>$/, ' data-cell-split="allow">');
    const widths = columns.slice(c.col, c.col + c.colSpan).map(n => Math.max(1, Math.round(n)));
    return style(tag.replace(/>$/, `${diagonal?.(c) ?? ''}${hwpCompoundBorderAttributes(c)} colwidth="${widths.join(',')}">`), `width:${Math.round(c.width / 75 * 100) / 100}px;vertical-align:${['top', 'middle', 'bottom'][c.verticalAlign] ?? 'top'};${hwpExplicitWhiteFill(c, whiteFills)}${hwpCellBorders(c)}`);
  });
}
