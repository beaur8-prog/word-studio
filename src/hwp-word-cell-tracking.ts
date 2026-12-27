import { all, child, val, W } from './docx-format';
import { hwpSourceSpacesNamespace, hwpWrapFingerprint, normalizeHwpWrapText, parseHwpSourceWrap } from './hwp-text-advances';

const mc = 'http://schemas.openxmlformats.org/markup-compatibility/2006';
const runProperties = new Set(['rFonts', 'b', 'bCs', 'color', 'spacing', 'sz', 'szCs', 'u', 'highlight', 'shd', 'lang']);
const dotum = /^(?:돋움체|DotumChe)$/i;
type Spacing = number | null;

// A standard w:spacing value adjusts every glyph in the run by one signed
// amount in twips. The Word print engine uses one em for DotumChe Hangul
// and half an em for ASCII. Do not use a particular host's bitmap widths.
function readRun(run: Element) {
  const properties = child(run, 'rPr'), literal = child(run, 't');
  if (run.namespaceURI !== W || run.localName !== 'r' || run.children.length !== 2 ||
      !properties || !literal?.textContent || literal.children.length || run.attributes.length ||
      Array.from(properties.children).some(c => c.namespaceURI !== W || !runProperties.has(c.localName))) return;
  const fonts = child(properties, 'rFonts'), size = Number(val(child(properties, 'sz')));
  if (!dotum.test(val(fonts, 'eastAsia')) || !dotum.test(val(fonts, 'ascii')) || !dotum.test(val(fonts, 'hAnsi')) ||
      !Number.isInteger(size) || size < 16 || size > 24) return;
  const spacing = child(properties, 'spacing');
  const base = spacing ? Number(val(spacing)) : null;
  if (!validSpacing(base)) return;
  return { run, text: literal.textContent, base, em: size * 10 };
}

function validSpacing(n: unknown): n is Spacing {
  return n === null || (typeof n === 'number' && Number.isInteger(n) && Math.abs(n) <= 80);
}

type Run = NonNullable<ReturnType<typeof readRun>>;

function readCell(p: Element) {
  if (p.getAttributeNS(hwpSourceSpacesNamespace, 'fixed') !== '1') return;
  const source = parseHwpSourceWrap(p.getAttributeNS(hwpSourceSpacesNamespace, 'wrap'));
  const measure = source?.cellWidth ?? source?.nestedMeasure;
  if (!measure || !source || source.ends.length < 2 || source.ends.length > 16 ||
      source.splitCell || source.columnCellHeight || source.expandedRowHeight) return;
  const cell = p.parentElement, table = cell?.parentElement?.parentElement;
  if (cell?.localName !== 'tc' || table?.localName !== 'tbl' ||
      (source.nestedMeasure && table.parentElement?.localName !== 'tc') ||
      val(child(child(table, 'tblPr'), 'tblLayout'), 'type') !== 'fixed') return;
  const tc = child(cell, 'tcPr'), width = child(tc, 'tcW'), margins = child(tc, 'tcMar');
  const props = child(p, 'pPr'), indent = child(props, 'ind');
  if (child(tc, 'vMerge') || child(tc, 'textDirection') || child(tc, 'noWrap') ||
      val(width, 'type') !== 'dxa' || !margins || !props ||
      !['0', 'off', 'false'].includes(val(child(props, 'wordWrap'))) ||
      val(child(props, 'spacing'), 'lineRule') !== 'exact' ||
      !['both', 'left'].includes(val(child(props, 'jc'))) || child(props, 'numPr')) return;
  const outer = Number(val(width, 'w'));
  const room = outer - Number(val(child(margins, 'left'), 'w')) - Number(val(child(margins, 'right'), 'w')) -
    Number(val(indent, 'left')) - Number(val(indent, 'right'));
  const hanging = Number(val(indent, 'hanging')) - Number(val(indent, 'firstLine'));
  // The grid was rounded once to a CSS pixel. Check the insets separately
  // from the outer rounding so resizing a cell cannot revive a stale plan.
  if (Math.min(Math.abs(outer - measure.outer * 15), Math.abs(outer - Math.round(measure.outer) * 15)) > 1 ||
      !(Math.abs(outer - room - (measure.outer - measure.text) * 15) <= 4) ||
      !Number.isSafeInteger(hanging) || !(room > 0 && room + hanging > 0)) return;
  const runs: Run[] = [];
  for (const c of p.children) {
    if (c === props) continue;
    const run = readRun(c);
    if (!run || runs.length >= 256) return;
    runs.push(run);
  }
  const text = runs.map(r => r.text).join('');
  if (!/[가-힣]/u.test(text) || /[^\x20-\x7e가-힣一-龥①-⑳ㆍ「」『』※▪]/u.test(text) ||
      text.length > 8192 || hwpWrapFingerprint(text) !== source.fingerprint) return;
  return { runs, text, ends: source.ends, room, hanging };
}

type Cell = NonNullable<ReturnType<typeof readCell>>;

// The stored ends count non-space NFKC units. Map them back to the exact
// text without changing a single character, including ordinary trailing
// spaces (Word hangs them outside the last ink of a line).
function offsets({ text, ends }: Cell) {
  const breaks = [0];
  let normalized = 0;
  for (let i = 0; i < text.length; i++) {
    if (text[i] === ' ') continue;
    if (ends[breaks.length - 1] === normalized) breaks.push(i);
    normalized += normalizeHwpWrapText(text[i]).length;
  }
  if (breaks.length === ends.length && normalized === ends.at(-1)) return [...breaks, text.length];
}

function plan(cell: Cell, base: Spacing[]) {
  const breaks = offsets(cell);
  if (!breaks) return;
  const advances: number[] = [], delta = new Int8Array(cell.text.length);
  for (const [i, r] of cell.runs.entries())
    for (const c of r.text) advances.push((c.charCodeAt(0) < 128 ? r.em / 2 : r.em) + (base[i] ?? 0));
  let changes = false;
  for (let i = 0; i < breaks.length - 2; i++) {
    const first = breaks[i], next = breaks[i + 1];
    let ink = next;
    while (ink > first && cell.text[ink - 1] === ' ') ink--;
    const count = ink - first;
    if (count < 12) continue;
    const room = cell.room + (i ? 0 : cell.hanging);
    const width = advances.slice(first, ink).reduce((sum, n) => sum + n, 0);
    const following = advances.slice(ink, next + 1).reduce((sum, n) => sum + n, 0);
    // Allow a quarter point for the print engine's line-end quantization.
    // Keep naturally fitting lines, short labels and the final line intact.
    if (width <= room - 5 && width + following > room + 5) continue;
    const adjustment = Math.floor((room - width - 5) / count);
    if (!adjustment || Math.abs(adjustment) > 12 || width + adjustment * count + following <= room + 5) continue;
    delta.fill(adjustment, first, next);
    changes = true;
  }
  return changes ? delta : undefined;
}

function setSpacing(run: Element, amount: Spacing) {
  const props = child(run, 'rPr')!, existing = child(props, 'spacing');
  if (amount === null) { existing?.remove(); return; }
  const spacing = existing ?? run.ownerDocument.createElementNS(W, 'w:spacing');
  if (!existing) props.insertBefore(spacing, child(props, 'sz')!);
  spacing.setAttributeNS(W, 'w:val', String(amount));
}

function project(p: Element, cell: Cell, delta: Int8Array) {
  const originals: Spacing[] = [];
  const splits: [Element, Element[]][] = [];
  let offset = 0;
  for (const { run, base, text } of cell.runs) {
    const parts: Element[] = [];
    for (let first = 0, end = 1; end <= text.length; end++) {
      const step = delta[offset + first];
      if (end < text.length && step === delta[offset + end]) continue;
      const value = (base ?? 0) + step;
      if (!validSpacing(value) || originals.length >= 256) return;
      const fragment = run.cloneNode(true) as Element;
      child(fragment, 't')!.textContent = text.slice(first, end);
      if (step) setSpacing(fragment, value);
      originals.push(base);
      parts.push(fragment);
      first = end;
    }
    offset += text.length;
    splits.push([run, parts]);
  }
  for (const [run, parts] of splits) run.replaceWith(...parts);
  p.setAttributeNS(hwpSourceSpacesNamespace, 'wsa:tracking', JSON.stringify(originals));
  p.setAttributeNS(mc, 'mc:PreserveAttributes', p.getAttributeNS(mc, 'PreserveAttributes') + ' wsa:tracking');
}

/** The Word copy contains editable text and ordinary run properties. The
 * original tracking is only for Studio, and only if re-projecting it yields
 * exactly the current Word spacing. Never overwrite an external edit. */
export function projectHwpWordTracking(body: Document) {
  for (const p of all(body, 'p')) {
    const cell = readCell(p);
    if (!cell) continue;
    const delta = plan(cell, cell.runs.map(r => r.base));
    if (delta) project(p, cell, delta);
  }
}

function tryRestore(p: Element, raw: string) {
  if (raw.length > 1400) return;
  const cell = readCell(p);
  if (!cell) return;
  let original: unknown;
  try { original = JSON.parse(raw); } catch { return; }
  if (!Array.isArray(original) || original.length !== cell.runs.length || !original.every(validSpacing)) return;
  const delta = plan(cell, original);
  if (!delta) return;
  let offset = 0;
  for (const [i, r] of cell.runs.entries()) {
    const step = delta[offset];
    if (r.base !== (step ? (original[i] ?? 0) + step : original[i])) return;
    for (let j = 0; j < r.text.length; j++) if (delta[offset++] !== step) return;
  }
  cell.runs.forEach((r, i) => setSpacing(r.run, original[i]));
  return true;
}

export function restoreHwpWordTracking(p: Element) {
  const raw = p.getAttributeNS(hwpSourceSpacesNamespace, 'tracking');
  if (raw === null) return;
  // The exported widths, marks or text changed elsewhere. Keep those
  // edits on subsequent saves as well as on the initial import.
  if (!tryRestore(p, raw)) p.removeAttributeNS(hwpSourceSpacesNamespace, 'wrap');
  p.removeAttributeNS(hwpSourceSpacesNamespace, 'tracking');
}
