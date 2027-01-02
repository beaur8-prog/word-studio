/**
 * A collapsed border, narrow column or continued grid may subtract part
 * of a cell margin for Word layout. That allowance belongs to this one
 * projection. Reapplying it to the already adjusted margin on each round
 * trip shrinks the editable cell. Keep a per-side pair of the native
 * HWP units and the corresponding displayed Word twips (top, right,
 * bottom, left). No source file or cell contents are embedded.
 */
export const hwpCellInsetsAttribute = 'data-hwp-cell-insets';
export const hwpCellInsetsNamespace = 'urn:wordstudio:hwp-cell-insets:1';
const sides = ['paddingTop', 'paddingRight', 'paddingBottom', 'paddingLeft'] as const;

type Side = (typeof sides)[number];
type Values = Partial<Record<Side, unknown>>;
type Pair = { units: number; projected: number };
type Insets = (Pair | null)[];

function encoded(pairs: Insets) {
  return pairs.some(Boolean)
    ? '1 ' + pairs.map((pair) => (pair ? pair.units + ':' + pair.projected : '-')).join(' ')
    : undefined;
}

function valid(units: number, projected: number) {
  // Projection only reduces a margin and never by more than four px.
  return (
    Number.isSafeInteger(units) &&
    units > 0 &&
    units <= 32767 &&
    Number.isSafeInteger(projected) &&
    projected >= 0 &&
    projected < Math.round(units / 5) &&
    units - projected * 5 <= 303
  );
}

export function projectedHwpInsets(cell: Values, padding: readonly number[]) {
  return encoded(
    sides.map((side, index) => {
      const units = Number(cell[side]);
      const projected = Math.round(padding[index] * 15);
      return valid(units, projected) ? { units, projected } : null;
    }),
  );
}

export function parseHwpInsets(raw: unknown): Insets | undefined {
  if (typeof raw !== 'string' || raw.length > 48) return;
  const [version, ...parts] = raw.split(' ');
  if (version !== '1' || parts.length !== sides.length) return;
  const result: Insets = [];
  for (const part of parts) {
    if (part === '-') result.push(null);
    else {
      const pair = /^([1-9]\d{0,4}):(0|[1-9]\d{0,3})$/.exec(part);
      if (!pair || !valid(+pair[1], +pair[2])) return;
      result.push({ units: +pair[1], projected: +pair[2] });
    }
  }
  return result.some(Boolean) ? result : undefined;
}

function current(raw: unknown, values: Values) {
  return parseHwpInsets(raw)?.map((pair, index) => {
    const value = values[sides[index]];
    if (!pair || typeof value !== 'string') return null;
    const css = /^(\d+(?:\.\d+)?)(px|pt)$/.exec(value);
    const twips = css && Number(css[1]) * (css[2] === 'px' ? 15 : 20);
    // CSSOM rounds to 6 significant digits. A complete twip edit must
    // always win, including edits made in another Word application.
    return twips !== null && Math.abs(twips - pair.projected) <= 0.501 ? pair : null;
  });
}

export function retainedHwpInsets(raw: unknown, values: Values) {
  const pairs = current(raw, values);
  return pairs && encoded(pairs);
}

export function restoreHwpInsets(cell: HTMLTableCellElement) {
  if (!cell.hasAttribute(hwpCellInsetsAttribute)) return;
  const pairs = current(cell.getAttribute(hwpCellInsetsAttribute), cell.style);
  cell.removeAttribute(hwpCellInsetsAttribute);
  pairs?.forEach((pair, index) => {
    if (pair) cell.style[sides[index]] = pair.units / 75 + 'px';
  });
}

/** Deferred border fitting runs after HTML import, when a table that
 * initially looked roomy actually crosses the last sheet. Record that
 * reduction too, or each trip through Word spends another pixel. */
export function reserveHwpCellStrokes(cell: HTMLTableCellElement) {
  const pairs = current(cell.getAttribute(hwpCellInsetsAttribute), cell.style) ?? [null, null, null, null];
  for (const index of [0, 2] as const) {
    const side = sides[index];
    const value = cell.style[side];
    if (!value.endsWith('px') || pairs[index]) continue;
    const pixels = parseFloat(value);
    const units = Math.round(pixels * 75);
    const reduced = Math.max(0, pixels - 1);
    const projected = Math.round(reduced * 15);
    if (!valid(units, projected)) continue;
    pairs[index] = { units, projected };
    cell.style[side] = reduced + 'px';
  }
  const proof = encoded(pairs);
  if (proof) cell.setAttribute(hwpCellInsetsAttribute, proof);
  else cell.removeAttribute(hwpCellInsetsAttribute);
}
