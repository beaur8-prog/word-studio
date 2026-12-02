import type { HwpDocument } from '@rhwp/core';
import { hwpScaledCellFace, hwpWrapFingerprint, normalizeHwpWrapText, type HwpSourceWrap } from '../hwp-text-advances';
import { sourceCellBoundsTolerance } from './paragraph-layout';

type CellBox = { x: number; y: number; w: number; h: number };
export type NativeCellInkRun = { secIdx: number; parentParaIdx: number; x: number; y: number; w: number; h: number; text?: string; charStart?: number; ratio?: number;
  fontFamily?: string; fontSize?: number; letterSpacing?: number; bold?: boolean; italic?: boolean;
  cellPath?: { controlIndex: number; cellIndex: number; cellParaIndex: number }[] };

/** A cell with mixed hanging and ordinary indents cannot use a single
 * transform for the entire cell. Check its complete native line stack, then
 * keep the paragraph-specific scale only for lines that need it to fit. */
export function sourceMixedIndentCellLines(doc: HwpDocument, section: number, paragraph: number, control: number,
  cell: number, box: CellBox, padding: { left: number; right: number; top: number; bottom: number },
  count: number, painted: readonly NativeCellInkRun[]): (HwpSourceWrap | undefined)[] | undefined {
  const width = box.w - padding.left - padding.right, tolerance = sourceCellBoundsTolerance;
  if (count < 2 || count > 12 || !(width > 0 && box.h > 0 && box.h <= 180)) return;
  const runs = painted.filter(r => r.secIdx === section && r.parentParaIdx === paragraph && r.cellPath?.length === 1 &&
    r.cellPath[0].controlIndex === control && r.cellPath[0].cellIndex === cell && r.text);
  const proofs: (HwpSourceWrap | undefined)[] = [];
  const indents = new Set<number>();
  let top = box.y + padding.top, bottom = top;
  for (let i = 0; i < count; i++) {
    const style = JSON.parse(doc.getCellParaPropertiesAt(section, paragraph, control, cell, i));
    const hanging = -style.indent;
    if (style.alignment !== 'justify' || !(hanging >= 0 && hanging < width) || style.marginLeft || style.marginRight ||
        style.spacingBefore || style.spacingAfter || style.headType !== 'None' || style.tabStops?.length) return;
    indents.add(hanging);
    const key = JSON.stringify([{ controlIndex: control, cellIndex: cell, cellParaIndex: i }]);
    const metrics = JSON.parse(doc.getParagraphLineMetrics(section, paragraph, key));
    const line = metrics.lines?.[0];
    if (!metrics.stored || metrics.controlCount || metrics.lines?.length !== 1 || line.textStart !== 0 ||
        !(line.height > 0 && line.spacing >= 0 && Math.abs(line.height - line.textHeight) <= tolerance &&
        Math.abs(line.width - width) <= tolerance && Math.abs(box.y + padding.top + line.verticalPosition - top) <= tolerance)) return;
    const literal = doc.getTextInCellByPath(section, paragraph, key, 0, 0xffffffff);
    const textLength = normalizeHwpWrapText(literal).length;
    const band = runs.filter(r => r.cellPath![0].cellParaIndex === i);
    if (textLength < 2 || textLength > 40 || /[\u0000-\u001f\p{Bidi_Control}\ufffc]/u.test(literal) ||
        !band.length || band.map(r => r.text).join('') !== literal) return;
    const scale = Math.round(Number(band[0].ratio) * 100);
    if (!(scale >= 50 && scale < 100)) return;
    let end = box.x + padding.left;
    for (const run of band) {
      if (!(run.w > 0 && Math.abs(run.h - line.height) <= tolerance && Math.abs(run.y - top) <= tolerance &&
          Math.abs(run.x - end) <= tolerance && run.ratio === scale / 100)) return;
      end = run.x + run.w;
    }
    if (end > box.x + box.w - padding.right + tolerance) return;
    const reliesOnScale = (end - box.x - padding.left) * 100 / scale > width + tolerance;
    proofs.push(reliesOnScale ? { fingerprint: hwpWrapFingerprint(literal), ends: [textLength],
      cellWidth: { outer: box.w, text: width }, scaledCellLine: { scale, size: line.height, rowHeight: box.h, hanging } } : undefined);
    bottom = top + line.height;
    top = bottom + line.spacing;
  }
  if (indents.has(0) && indents.size > 1 && Math.abs(bottom + padding.bottom - box.y - box.h) <= tolerance) return proofs;
}

export function sourceScaledCellLine(doc: HwpDocument, section: number, paragraph: number, control: number, cell: number,
  box: CellBox, leftPadding: number, rightPadding: number, rowHeight: number,
  painted: readonly NativeCellInkRun[]): HwpSourceWrap | undefined {
  const tolerance = sourceCellBoundsTolerance;
  const width = box.w - leftPadding - rightPadding;
  if (!(width > 0 && rowHeight > 0 && Math.abs(box.h - rowHeight) <= tolerance)) return;
  const address = JSON.stringify([{ controlIndex: control, cellIndex: cell, cellParaIndex: 0 }]);
  const literal = doc.getTextInCellByPath(section, paragraph, address, 0, 0xffffffff);
  if (!/^[가-힣0-9]+(?: [가-힣0-9]+)*$/u.test(literal) || literal.length > 60) return;
  const text = normalizeHwpWrapText(literal);
  if (text.length < 2 || text.length > 40 || !/[가-힣]/u.test(text)) return;
  const metrics = JSON.parse(doc.getParagraphLineMetrics(section, paragraph, address));
  if (!metrics.stored || metrics.controlCount || metrics.lines?.length !== 1 || metrics.lines[0].textStart !== 0 ||
      Math.abs(metrics.lines[0].width - width) > tolerance) return;
  const runs = JSON.parse(doc.getCharShapeRunsInCellByPath(section, paragraph, address, 0, literal.length));
  if (runs.length !== 1 || runs[0].startOffset !== 0 || runs[0].endOffset !== literal.length) return;
  const { fontFamily, fontSize, ratios, spacings, relativeSizes } =
    JSON.parse(doc.getCellCharPropertiesAtByPath(section, paragraph, address, 0));
  const scale = ratios?.[0], size = fontSize / 75;
  if (fontFamily !== hwpScaledCellFace || !Array.isArray(ratios) || ratios.length !== 7 ||
      !Number.isInteger(scale) || scale < 50 || scale >= 100 || ratios.some(value => value !== scale) ||
      !Array.isArray(spacings) || spacings.length !== 7 || spacings.some(value => value !== 0) ||
      !Array.isArray(relativeSizes) || relativeSizes.length !== 7 || relativeSizes.some(value => value !== 100) ||
      !(size > 0 && size <= rowHeight && rowHeight <= 180)) return;
  const hits = painted.filter(run => {
    const path = run.cellPath?.[0];
    return run.secIdx === section && run.parentParaIdx === paragraph && run.cellPath?.length === 1 &&
      path?.controlIndex === control && path.cellIndex === cell && path.cellParaIndex === 0 &&
      !!normalizeHwpWrapText(run.text || '');
  });
  if (hits.length !== 1) return;
  const [run] = hits;
  if (run.text !== literal || !(run.w > 0 && run.h > 0) ||
      !(run.x >= box.x + leftPadding - tolerance && run.x + run.w <= box.x + box.w - rightPadding + tolerance &&
        run.y >= box.y - tolerance && run.y + run.h <= box.y + box.h + tolerance)) return;
  return { fingerprint: hwpWrapFingerprint(literal), ends: [text.length], cellWidth: { outer: box.w, text: width },
    scaledCellLine: { scale, size, rowHeight } };
}

/** A hanging line immediately before a merged page break can fit only
 * at its authored compression. Verify the full native line and both edges. */
export function sourceHangingCellLine(doc: HwpDocument, section: number, paragraph: number, control: number,
  cell: number, index: number, box: CellBox, left: number, right: number, hanging: number,
  painted: readonly NativeCellInkRun[]): HwpSourceWrap | undefined {
  const address = JSON.stringify([{controlIndex: control, cellIndex: cell, cellParaIndex: index}]);
  const text = doc.getTextInCellByPath(section, paragraph, address, 0, 0xffffffff);
  const length = normalizeHwpWrapText(text).length;
  const width = box.w - left - right, tolerance = sourceCellBoundsTolerance;
  if (length < 2 || length > 40 || !(hanging > 0 && hanging < width && box.h <= 180)) return;
  const metric = JSON.parse(doc.getParagraphLineMetrics(section, paragraph, address));
  const line = metric.lines?.[0];
  if (!metric.stored || metric.controlCount || metric.lines?.length !== 1 || line.textStart !== 0 ||
      !(line.textHeight >= 4 && line.textHeight <= 120) || Math.abs(line.width - width) > tolerance) return;
  const shapes = JSON.parse(doc.getCharShapeRunsInCellByPath(section, paragraph, address, 0, text.length));
  if (!shapes.length) return;
  let scale: number | undefined;
  for (const shape of shapes) {
    const props = JSON.parse(doc.getCellCharPropertiesAtByPath(section, paragraph, address, shape.startOffset));
    const ratio = props.ratios?.[0];
    if (!Number.isInteger(ratio) || ratio < 50 || ratio >= 100 || props.ratios?.length !== 7 ||
        !props.ratios.every((v: number) => v === ratio) || scale !== undefined && scale !== ratio ||
        Math.abs(props.fontSize / 75 - line.textHeight) > tolerance) return;
    scale = ratio;
  }
  const runs = painted.filter(run => run.secIdx === section && run.parentParaIdx === paragraph &&
    run.cellPath?.length === 1 && run.cellPath[0].controlIndex === control && run.cellPath[0].cellIndex === cell &&
    run.cellPath[0].cellParaIndex === index && run.text);
  if (!scale || !runs.length || runs.map(run => run.text).join('') !== text) return;
  let end = box.x + left;
  for (const run of runs) {
    if (!(run.w > 0 && run.h > 0) || Math.abs(run.x - end) > tolerance ||
        Math.abs(run.y - runs[0].y) > tolerance || run.y < box.y - tolerance ||
        run.y + run.h > box.y + box.h + tolerance) return;
    end = run.x + run.w;
  }
  const ink = end - box.x - left;
  if (ink > width + tolerance || ink * 100 / scale <= width) return;
  return { fingerprint: hwpWrapFingerprint(text), ends: [length], cellWidth: {outer: box.w, text: width},
    scaledCellLine: {scale, size: line.textHeight, rowHeight: box.h, hanging} };
}

export function sourceCellCaptionLine(doc: HwpDocument, section: number, paragraph: number, control: number, cell: number,
  box: CellBox, leftPadding: number, rightPadding: number, painted: readonly NativeCellInkRun[], repeatedHeader = false): HwpSourceWrap | undefined {
  if (![box.x, box.y, box.w, box.h, leftPadding, rightPadding].every(Number.isFinite)) return;
  const ordinal = repeatedHeader ? 0 : 1;
  const address = JSON.stringify([{ controlIndex: control, cellIndex: cell, cellParaIndex: ordinal }]);
  const literal = doc.getTextInCellByPath(section, paragraph, address, 0, 0xffffffff);
  if (literal.length > 60 || /[\u0000-\u001f\u007f-\u009f\uD800-\uDFFF\p{Cf}\ufffc]/u.test(literal)) return;
  const text = normalizeHwpWrapText(literal);
  if ((repeatedHeader ? !/^[가-힣]{2}$/u.test(text) : text.length <= 12 || text.length > 40) || literal.trim() !== literal) return;

  const metrics = JSON.parse(doc.getParagraphLineMetrics(section, paragraph, address));
  const width = box.w - leftPadding - rightPadding, tolerance = sourceCellBoundsTolerance;
  if (!metrics.stored || metrics.controlCount || metrics.lines?.length !== 1 || metrics.lines[0].textStart !== 0 ||
      !(width > 0) || Math.abs(metrics.lines[0].width - width) > tolerance) return;
  const runs = JSON.parse(doc.getCharShapeRunsInCellByPath(section, paragraph, address, 0, literal.length));
  if (runs.length !== 1 || runs[0].startOffset !== 0 || runs[0].endOffset !== literal.length) return;
  const { ratios, spacings, relativeSizes } = JSON.parse(doc.getCellCharPropertiesAtByPath(section, paragraph, address, 0));
  if (!Array.isArray(ratios) || ratios.length !== 7 || ratios.some(value => value !== 100) ||
      !Array.isArray(spacings) || spacings.length !== 7 || spacings.some(value => value !== 0) ||
      !Array.isArray(relativeSizes) || relativeSizes.length !== 7 || relativeSizes.some(value => value !== 100)) return;

  const hits = painted.filter(run => {
    const item = run.cellPath?.[0];
    return run.secIdx === section && run.parentParaIdx === paragraph && run.cellPath?.length === 1 &&
      item?.controlIndex === control && item.cellIndex === cell && item.cellParaIndex === ordinal &&
      !!normalizeHwpWrapText(run.text || '');
  });
  if (hits.length !== 1) return;
  const [run] = hits;
  if (normalizeHwpWrapText(run.text || '') !== text || ![run.x, run.y, run.w, run.h].every(Number.isFinite) || !(run.w > 0 && run.h > 0) ||
      run.x < box.x + leftPadding - tolerance || run.x + run.w > box.x + box.w - rightPadding + tolerance ||
      run.y < box.y - tolerance || run.y + run.h > box.y + box.h + tolerance) return;
  return { fingerprint: hwpWrapFingerprint(literal), ends: [text.length], cellWidth: { outer: box.w, text: width },
    ...(repeatedHeader ? { singleHeaderLine: true } : { singleCellLine: true }) };
}

/** Establish the line ends of an intact hanging cell paragraph from both its
 * stored segments and the reader's painted text. A leading ColumnDef occupies
 * eight HWP units in the segment offsets but has no selectable characters. */
export function sourcePaintedHangingLines(doc: HwpDocument, section: number, paragraph: number, control: number,
  cell: number, index: number, box: CellBox, left: number, right: number, hanging: number,
  painted: readonly NativeCellInkRun[], authoredBreak = false): HwpSourceWrap | undefined {
  const path = JSON.stringify([{controlIndex: control, cellIndex: cell, cellParaIndex: index}]);
  const text = doc.getTextInCellByPath(section, paragraph, path, 0, 0xffffffff);
  const width = box.w - left - right, tolerance = sourceCellBoundsTolerance;
  const unbroken = authoredBreak ? text.replace('\n', '') : text;
  const breakAt = text.indexOf('\n');
  if (authoredBreak && (breakAt <= 0 || breakAt >= text.length - 1)) return;
  if (text.length > 200 || !/[가-힣]/u.test(text) || /[\u0000-\u001f\u007f-\u009f\uD800-\uDFFF\ufffc]/u.test(unbroken) ||
      ![box.x, box.y, box.w, box.h, left, right].every(Number.isFinite) ||
      !(hanging > 0 && hanging < width / 2 && box.h > 0 && box.h <= 2000)) return;
  const metrics = JSON.parse(doc.getParagraphLineMetrics(section, paragraph, path));
  const lines: { textStart: number; textHeight: number; verticalPosition: number; width: number }[] = metrics.lines;
  if (!metrics.stored || !Array.isArray(lines) || lines.length < 2 || lines.length > 6 ||
      lines[0].textStart !== 0 || (metrics.controlCount !== 0 && metrics.controlCount !== 1) || metrics.tables?.length) return;
  if (authoredBreak && (metrics.controlCount || lines.length !== 2 || lines[1].textStart !== breakAt + 1)) return;
  if (metrics.controlCount && !/<!--\s*rhwp:\s*셀 안 ColumnDef\s+컨트롤/.test(doc.exportControlHtml(section, paragraph, path, 0))) return;
  const shapes = JSON.parse(doc.getCharShapeRunsInCellByPath(section, paragraph, path, 0, text.length));
  if (shapes.length !== 1 || shapes[0].startOffset !== 0 || shapes[0].endOffset !== text.length) return;
  const props = JSON.parse(doc.getCellCharPropertiesAtByPath(section, paragraph, path, 0));
  const size = props.fontSize / 75, scale = props.ratios?.[0];
  if (!(size >= 4 && size <= 120 && Number.isInteger(scale) && scale >= 50 && scale < 100) ||
      props.ratios.length !== 7 || !props.ratios.every((v: number) => v === scale) ||
      lines.some(line => ![line.textHeight, line.width, line.verticalPosition].every(Number.isFinite) ||
        Math.abs(line.textHeight - size) > tolerance || Math.abs(line.width - width) > tolerance)) return;
  const runs = painted.filter(run => run.secIdx === section && run.parentParaIdx === paragraph && run.text &&
    run.cellPath?.length === 1 && run.cellPath[0].controlIndex === control &&
    run.cellPath[0].cellIndex === cell && run.cellPath[0].cellParaIndex === index);
  if (!runs.length || runs.map(run => run.text).join('') !== unbroken) return;

  const ends: number[] = [];
  let line = -1, offset = 0, y = -Infinity, start = 0, end = 0, needsScale = false;
  for (const run of runs) {
    if (![run.x, run.y, run.w, run.h].every(Number.isFinite) || run.ratio !== scale / 100 || !(run.w > 0 && run.h > 0 &&
        run.y >= box.y - tolerance && run.y + run.h <= box.y + box.h + tolerance)) return;
    if (Math.abs(run.y - y) > tolerance) {
      if (line >= 0) ends.push(normalizeHwpWrapText(text.slice(0, offset)).length);
      if (authoredBreak && line === 0) {
        if (offset !== breakAt) return;
        offset++;
      }
      line++;
      if (line >= lines.length || lines[line].textStart !== offset + (line ? metrics.controlCount * 8 : 0) ||
          Math.abs(run.y - runs[0].y - lines[line].verticalPosition + lines[0].verticalPosition) > tolerance) return;
      y = run.y;
      start = end = box.x + left + (line ? hanging : 0);
    }
    if (run.charStart !== offset || Math.abs(run.x - end) > tolerance) return;
    end = run.x + run.w;
    if (end > box.x + box.w - right + tolerance) return;
    if ((end - start) * 100 / scale > box.x + box.w - right - start + tolerance) needsScale = true;
    offset += run.text!.length;
  }
  ends.push(normalizeHwpWrapText(text).length);
  if (!needsScale || ends.length !== lines.length || ends.at(-1)! > 160 ||
      ends.some((v, i) => v <= (i ? ends[i - 1] : 0))) return;
  return { fingerprint: hwpWrapFingerprint(text), ends, cellWidth: {outer: box.w, text: width - hanging},
    scaledCellLine: {scale, size, rowHeight: box.h, hanging} };
}
