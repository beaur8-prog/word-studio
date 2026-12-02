import { compoundBorderSides } from '../cell-compound-borders';

export const hwpBorderWidthsMillimeters = [.1, .12, .15, .2, .25, .3, .4, .5, .6, .7, 1, 1.5, 2, 3, 4, 5];

/** HWP stores a width index, not a CSS pixel width, at every nesting depth. */
export function hwpCellBorders(cell: Record<string, any>): string {
  return ['Left', 'Right', 'Top', 'Bottom'].map(side => {
    const border = cell['border' + side];
    const kind = !border?.type ? 'none' : border.type >= 8 && border.type <= 11 ? 'double'
      : border.type === 3 || border.type === 7 ? 'dotted' : border.type >= 2 && border.type <= 6 ? 'dashed' : 'solid';
    return `border-${side.toLowerCase()}:${hwpBorderWidthsMillimeters[border?.width] ?? .1}mm ${kind} ${/^#[a-f0-9]{6}$/i.test(border?.color) ? border.color : '#000000'};`;
  }).join('');
}

/** Selection HTML elides white on the reader's white page. Confirm the brush
 * in the engine's normalized HWPX because the cell API omits its opacity. */
export function opaqueWhiteCellFills(header?: Uint8Array): Set<number> {
  const ids = new Set<number>();
  if (!header) return ids;
  const xml = new TextDecoder().decode(header);
  for (const [, id, body] of xml.matchAll(/<hh:borderFill id="(\d+)"[^>]*>([\s\S]*?)<\/hh:borderFill>/g)) {
    const brush = /<hc:fillBrush>\s*(<hc:winBrush\b[^>]*\/>)\s*<\/hc:fillBrush>/.exec(body)?.[1];
    if (brush && /\bfaceColor="#ffffff"/i.test(brush) && /\balpha="0"/.test(brush) && !/\bhatchStyle=/.test(brush))
      ids.add(Number(id));
  }
  return ids;
}

export function hwpExplicitWhiteFill(cell: Record<string, unknown>, fills: ReadonlySet<number>): string {
  return cell.fillType === 'solid' && typeof cell.borderFillId === 'number' && fills.has(cell.borderFillId)
    ? 'background-color:#ffffff;' : '';
}

/** Both formats order their component strokes along the page axes. In HWP's
 * THICK_SLIM the first (upper or left) stroke is the heavier one. */
export function hwpCompoundBorderAttributes(cell: Record<string, any>) {
  let attributes = '';
  for (const side of compoundBorderSides) {
    const type = cell['border' + side[0].toUpperCase() + side.slice(1)]?.type;
    const style = type === 10 ? 'thinThickMediumGap' : type === 9 ? 'thickThinMediumGap' : undefined;
    if (style) attributes += ` data-word-compound-${side}="${style}"`;
  }
  return attributes;
}
