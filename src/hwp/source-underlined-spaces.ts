import type { HwpFontRun } from './script-fonts';

type Box = { x: number; y: number; width: number; height: number };
type Source = { id: number; stableSourceKey: string; utf16Range?: { start: number; end: number } };
type SpaceStyle = {
  fontFamily: string; fontSize: number; ratio: number; bold: boolean; italic: boolean;
  underline: string; underlineShape: number; strikethrough: boolean; superscript: boolean; subscript: boolean;
};
type Decoration = {
  kind: string; underline: string; shape: number; rotation: number; isVertical: boolean;
  ratio: number; fontSize: number; positionsComplete: boolean; positions: number[];
};
type PaintOperation = {
  type: string; source?: Source; text?: string; bbox?: Box; rotation?: number;
  projectionKind?: string; isVertical?: boolean; paintStyle?: SpaceStyle; decoration?: Decoration;
};
export type UnderlineLayer = { ops?: PaintOperation[]; children?: UnderlineLayer[]; child?: UnderlineLayer };

type TrackedField = { sizePt: number; trackingPt: number };
export type UnderlinedSpaces = ReadonlyMap<HwpFontRun, TrackedField>;

const samePixels = (a: number, b: number) => Math.abs(a - b) <= .08;

function matchingUnderline(run: HwpFontRun, blank: string, operations: PaintOperation[]) {
  if (operations.length !== 2) return;
  const text = operations.find(op => op.type === 'textRun');
  const stroke = operations.find(op => op.type === 'textDecoration');
  const style = text?.paintStyle, underline = stroke?.decoration;
  const textBox = text?.bbox, strokeBox = stroke?.bbox;
  if (!style || !underline || !textBox || !strokeBox || !text?.source || !stroke?.source ||
      text.text !== blank || !Number.isSafeInteger(text.source.id) || text.source.id !== stroke.source.id ||
      text.source.utf16Range?.start !== 0 || text.source.utf16Range.end !== blank.length ||
      stroke.source.utf16Range?.start !== 0 || stroke.source.utf16Range.end !== blank.length) return;
  if (text.rotation !== 0 || text.isVertical !== false || text.projectionKind !== 'verbatim' ||
      style.fontFamily !== run.fonts[0] || !(run.base && samePixels(style.fontSize, run.base / 75)) ||
      style.ratio !== (run.widths?.[0] || 100) / 100 || style.bold || style.italic || style.strikethrough ||
      style.superscript || style.subscript || style.underline !== 'bottom' || style.underlineShape !== 0) return;
  if (underline.kind !== 'underline' || underline.underline !== 'bottom' || underline.shape !== 0 ||
      underline.rotation !== 0 || underline.isVertical !== false || underline.ratio !== style.ratio ||
      !samePixels(underline.fontSize, style.fontSize) || !(textBox.width > 0 && textBox.height > 0) ||
      !samePixels(textBox.x, strokeBox.x) || !samePixels(textBox.y, strokeBox.y) ||
      !samePixels(textBox.width, strokeBox.width) || !samePixels(textBox.height, strokeBox.height)) return;

  const positions = underline.positions;
  if (!underline.positionsComplete || !Array.isArray(positions) || positions.length !== blank.length + 1 ||
      positions[0] !== 0 || !samePixels(positions[blank.length], textBox.width)) return;
  return { positions, widthPx: textBox.width, box: textBox, halfEm: style.fontSize * style.ratio / 2 };
}

function matchesPitch(positions: readonly number[], pitch: number) {
  return positions.slice(1).every((x, i) => samePixels(x - positions[i], pitch));
}

function hasPrintedNeighbours(text: string, run: HwpFontRun, scalarStart: number, paragraphKey: string,
  box: Box, neighbours: readonly PaintOperation[]) {
  function matches(op: PaintOperation, left: boolean) {
    const literal = op.text, other = op.bbox, source = op.source;
    if (!other || !literal?.trim() || !source || !Number.isSafeInteger(source.id) ||
        source.utf16Range?.start !== 0 || source.utf16Range.end !== literal.length ||
        op.isVertical !== false || op.rotation !== 0 || op.projectionKind !== 'verbatim' ||
        !(other.width > 0) || !samePixels(other.y, box.y)) return false;
    if (left) {
      return source.stableSourceKey === paragraphKey + (scalarStart - Array.from(literal).length) &&
        text.slice(0, run.start).endsWith(literal) && samePixels(other.x + other.width, box.x);
    }
    return source.stableSourceKey === paragraphKey + (scalarStart + run.end - run.start) &&
      text.startsWith(literal, run.end) && samePixels(box.x + box.width, other.x);
  }

  return run.start > 0 && neighbours.filter(op => matches(op, true)).length === 1 &&
    (run.end === text.length || neighbours.filter(op => matches(op, false)).length === 1);
}

/** A blank answer can be painted with the Hangul face while both adjacent
 * words use Latin. Match the complete text run and its underline in the
 * print layer before applying their face and scale to the editable spaces. */
export function sourceUnderlinedSpaces(text: string, runs: readonly HwpFontRun[], section: number, paragraph: number,
  readLayer: () => UnderlineLayer | undefined): UnderlinedSpaces | undefined {
  if (!text.includes('\u00a0\u00a0')) return;
  const candidates = runs.filter(run => run.baseTracking && run.fonts[0] && run.fonts[1] && run.fonts[0] !== run.fonts[1] &&
    /^\u00a0{2,}$/u.test(text.slice(run.start, run.end)));
  if (!candidates.length) return;
  const paragraphKey = `section:${section}/para:${paragraph}/char:`;
  const neighbours: PaintOperation[] = [];
  const targets = new Map<string, { run: HwpFontRun; scalarStart: number; operations: PaintOperation[] }>();
  let scalarOffset = 0, previousStart = 0;
  for (const run of candidates) {
    // Character-shape ranges use JS offsets here; print keys count Unicode scalars.
    scalarOffset += Array.from(text.slice(previousStart, run.start)).length;
    previousStart = run.start;
    targets.set(paragraphKey + scalarOffset, { run, scalarStart: scalarOffset, operations: [] });
  }
  const collect = (layer: UnderlineLayer | undefined, depth: number) => {
    if (!layer || depth > 60) return;
    for (const operation of layer.ops ?? []) {
      if (operation.type === 'textRun' && operation.source?.stableSourceKey?.startsWith(paragraphKey)) neighbours.push(operation);
      if (operation.source && (operation.type === 'textRun' || operation.type === 'textDecoration'))
        targets.get(operation.source.stableSourceKey)?.operations.push(operation);
    }
    for (const child of layer.children ?? []) collect(child, depth + 1);
    collect(layer.child, depth + 1);
  };
  try { collect(readLayer(), 0); } catch { return; }
  const matched = new Map<HwpFontRun, TrackedField>();
  for (const { run, scalarStart, operations } of targets.values()) {
    const field = matchingUnderline(run, text.slice(run.start, run.end), operations);
    if (!field) continue;
    if (matchesPitch(field.positions, field.halfEm)) continue;
    // HWP applies the authored tracking percentage to each scaled half-em
    // advance. Word adds tracking in twips after rounding the run to half-points.
    const rate = run.baseTracking;
    if (!rate || !run.base || !run.widths?.[0] ||
        !hasPrintedNeighbours(text, run, scalarStart, paragraphKey, field.box, neighbours)) continue;
    const factor = 1 + rate / 100;
    const sourcePitchPt = run.base / 100 * run.widths[0] / 200 * factor;
    if (!matchesPitch(field.positions, field.halfEm * factor) ||
        !samePixels(field.widthPx, sourcePitchPt * (4 / 3) * (run.end - run.start))) continue;
    const sizePt = Math.round(run.base / 50) / 2;
    const twips = Math.round((sourcePitchPt - sizePt * run.widths[0] / 200) * 20);
    matched.set(run, { sizePt, trackingPt: twips / 20 });
  }
  return matched.size ? matched : undefined;
}
