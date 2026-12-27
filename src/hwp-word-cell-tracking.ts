import { all, child, val, W } from './docx-format';
import { hwpSourceSpacesNamespace, hwpWrapFingerprint, normalizeHwpWrapText, parseHwpSourceWrap, splitWordSpacingProof } from './hwp-text-advances';
import { activeHwpLatinFont, hwpLatinFontNamespace } from './hwp-latin-font';
import { faceFor, designWidth, verifyWordFaces } from './hwp-word-advances';

const mc = 'http://schemas.openxmlformats.org/markup-compatibility/2006';
const runProperties = new Set(['rFonts', 'b', 'bCs', 'color', 'spacing', 'sz', 'szCs', 'u', 'highlight', 'shd', 'lang']);
type Spacing = number | null;

function readRun(run: Element) {
  const properties = child(run, 'rPr'), literal = child(run, 't');
  if (run.namespaceURI !== W || run.localName !== 'r' || run.children.length !== 2 ||
      !properties || !literal?.textContent || literal.children.length ||
      Array.from(properties.children).some(c => c.namespaceURI !== W || !runProperties.has(c.localName))) return;
  const fonts = child(properties, 'rFonts'), size = Number(val(child(properties, 'sz')));
  const name = val(fonts, 'eastAsia'), bold = !!child(properties, 'b');
  const face = faceFor(name, bold);
  if (run.attributes.length && (!activeHwpLatinFont(run.getAttributeNS(hwpLatinFontNamespace, 'face'), name) ||
      Array.from(run.attributes).some(a => a.namespaceURI !== hwpLatinFontNamespace && a.namespaceURI !== mc &&
        a.namespaceURI !== 'http://www.w3.org/2000/xmlns/'))) return;
  if (!face || name !== val(fonts, 'ascii') || name !== val(fonts, 'hAnsi') ||
      !Number.isInteger(size) || size < 16 || size > (face === 'mono' ? 24 : 28)) return;
  const spacing = child(properties, 'spacing');
  const base = spacing ? Number(val(spacing)) : null;
  if (!validSpacing(base)) return;
  return { run, text: literal.textContent, base, em: size * 10, face, name };
}

function validSpacing(n: unknown): n is Spacing {
  return n === null || (typeof n === 'number' && Number.isInteger(n) && Math.abs(n) <= 80);
}

type Run = NonNullable<ReturnType<typeof readRun>>;

function readCell(p: Element, singleSection: boolean) {
  const fixed = p.getAttributeNS(hwpSourceSpacesNamespace, 'fixed') === '1';
  const source = parseHwpSourceWrap(p.getAttributeNS(hwpSourceSpacesNamespace, 'wrap'));
  if (!source || (!fixed && !source.nestedMeasure) || source.ends.length < 2 || source.ends.length > 16 ||
      source.splitCell || source.columnCellHeight || source.expandedRowHeight) return;
  const parent = p.parentElement;
  const props = child(p, 'pPr'), indent = child(props, 'ind');
  const hanging = Number(val(indent, 'hanging')) - Number(val(indent, 'firstLine'));
  const inset = Number(val(indent, 'left')) + Number(val(indent, 'right'));
  const words = val(child(props, 'wordWrap')) === '1';
  if (!props || !words && !['0', 'off', 'false'].includes(val(child(props, 'wordWrap'))) ||
      val(child(props, 'spacing'), 'lineRule') !== 'exact' ||
      (!['both', 'left'].includes(val(child(props, 'jc'))) && (fixed || val(child(props, 'jc')) !== 'center')) || child(props, 'numPr')) return;
  let room: number;
  if (source.bodyWidth) {
    if (parent?.localName !== 'body' || source.ends.length !== 2 || child(props, 'sectPr') ||
        source.columnWidth || source.inlineTextBox || source.floatingTextBox || source.mixedBodyPitches) return;
    const section = child(parent, 'sectPr');
    if (!singleSection || !section || Number(val(child(section, 'cols'), 'num')) > 1) return;
    const margins = child(section, 'pgMar');
    const body = Number(val(child(section, 'pgSz'), 'w')) - Number(val(margins, 'left')) - Number(val(margins, 'right'));
    if (!margins || val(margins, 'gutter') !== '0' || Math.abs(body - source.bodyWidth * 15) > 2) return;
    room = body - inset;
  } else {
    const measure = source.cellWidth ?? source.nestedMeasure;
    const table = parent?.parentElement?.parentElement;
    if (!measure || parent?.localName !== 'tc' || table?.localName !== 'tbl' ||
        (source.nestedMeasure && table.parentElement?.localName !== 'tc') ||
        val(child(child(table, 'tblPr'), 'tblLayout'), 'type') !== 'fixed') return;
    const tc = child(parent, 'tcPr'), width = child(tc, 'tcW'), margins = child(tc, 'tcMar');
    if (child(tc, 'vMerge') || child(tc, 'textDirection') || child(tc, 'noWrap') ||
        val(width, 'type') !== 'dxa' || !margins) return;
    const outer = Number(val(width, 'w'));
    room = outer - Number(val(child(margins, 'left'), 'w')) - Number(val(child(margins, 'right'), 'w')) - inset;
    // The HWP importer may release 1.5px of horizontal padding in
    // a full-size top-level cell. Do not confuse that with a resize.
    const delta = outer - room - (measure.outer - measure.text) * 15;
    if (Math.min(Math.abs(outer - measure.outer * 15), Math.abs(outer - Math.round(measure.outer) * 15)) > 1 ||
        !(Math.abs(delta) <= 4 || measure.outer >= 85 && !source.nestedMeasure && Math.abs(delta + 22.5) <= 1.5)) return;
  }
  if (!Number.isSafeInteger(hanging) || !Number.isSafeInteger(room) || !(room > 0 && room + hanging > 0)) return;
  const runs: Run[] = [];
  for (const c of p.children) {
    if (c === props) continue;
    const br = !fixed && child(c, 'br');
    const run = br && c.localName === 'r' && c.namespaceURI === W && c.children.length === 2 && child(c, 'rPr') &&
      !br.attributes.length && !br.children.length && !child(child(c, 'rPr'), 'spacing')
      ? { run: c, text: '\n', base: null, em: 0, face: 'mono' as const, name: '' } : readRun(c);
    if (!run || runs.length >= 256) return;
    runs.push(run);
  }
  const text = runs.map(r => r.text).join('');
  if ((!fixed && !text.includes('\n')) || !/[가-힣]/u.test(text) ||
      /[^\n\x20-\x7e가-힣ㄱ-ㅎ一-龥①-⑳ㆍ「」『』※▪◈‘’“”◁▷]/u.test(text) ||
      text.length > 8192 || hwpWrapFingerprint(text) !== source.fingerprint) return;
  const manual = !fixed;
  const fit = source.nestedMeasure?.fit;
  const mono = runs.every(r => r.face === 'mono' || (manual && r.face === 'dotum' && /^ +$/.test(r.text)));
  if ((fit && !manual) || mono && (words || source.bodyWidth) ||
      !mono && (manual || source.ends.length !== 2 || runs.some(r => r.face === 'mono') ||
        words && !runs.every(r => r.face === 'batang'))) return;
  return { runs, text, ends: source.ends, room, hanging, nested: !!source.nestedMeasure, manual, fit, mono, words };
}
type Cell = NonNullable<ReturnType<typeof readCell>>;

// The stored ends count non-space NFKC units. Map them back to the exact
// text without changing a single character, including ordinary trailing
// spaces (Word hangs them outside the last ink of a line).
function offsets({ text, ends }: Cell) {
  const breaks = [0];
  let normalized = 0;
  for (let i = 0; i < text.length; i++) {
    if (text[i] === '\n') {
      // Preserve any leading spaces on the next line. The break
      // itself is a separate Word run with no character spacing.
      if (ends[breaks.length - 1] !== normalized) return;
      breaks.push(i + 1);
      continue;
    }
    if (text[i] === ' ') continue;
    if (ends[breaks.length - 1] === normalized) breaks.push(i);
    normalized += normalizeHwpWrapText(text[i]).length;
  }
  if (breaks.length === ends.length && normalized === ends.at(-1)) return [...breaks, text.length];
}

function proportionalLine(delta: Int8Array, spaces: number[], first: number, ink: number, available: number, following: number, words: boolean) {
  // HWP can use a half-em space where Word uses its narrower design
  // space. Spend the available width on real spaces first. Retain the
  // whole word at an authored word boundary. Never add any characters.
  const budget = available - 24; // leave 1.2 pt for rounding
  const total = spaces.slice(first, ink).reduce((sum, n) => sum + n, 0);
  if (!(budget > 0 && total > 0)) return;
  const factor = Math.min(1, budget / total);
  const gaps = spaces.slice(first, ink).map(n => Math.floor(factor * n));
  const reclaimed = gaps.reduce((sum, n) => sum + n, 0);
  const extra = words ? 0 : Math.floor((budget - reclaimed) / gaps.length);
  if (extra > 12 || reclaimed + extra * gaps.length + following < available + 16) return;
  for (let j = first; j < ink; j++) delta[j] = gaps[j - first] + extra;
}

function plan(cell: Cell, base: Spacing[], protectHanging = true) {
  const breaks = offsets(cell);
  if (!breaks) return;
  let hangingReserve = false;
  const advances: number[] = [], spaces: number[] = [], delta = new Int8Array(cell.text.length);
  // Undo the measured Windows bitmap adjustment for the Word projection.
  // A manual line break is a separate run and must never receive spacing.
  for (const [i, shift] of (cell.fit ?? []).entries()) {
    const next = breaks[i + 1];
    delta.fill(-shift, breaks[i], cell.text[next - 1] === '\n' ? next - 1 : next);
  }
  for (const [i, r] of cell.runs.entries()) {
    for (const c of r.text) {
      const metric = designWidth(r.face, c);
      if (metric === undefined) return;
      advances.push(metric / 1024 * r.em + (base[i] ?? 0) + delta[advances.length]);
      spaces.push(c === ' ' ? Math.max(0, Math.round((512 - metric) / 1024 * r.em)) : 0);
    }
  }
  for (let i = 0; i < breaks.length - (cell.manual ? 1 : 2); i++) {
    const first = breaks[i], next = breaks[i + 1];
    let ink = next;
    while (ink > first && /[ \n]/.test(cell.text[ink - 1])) ink--;
    const count = ink - first;
    if (count < (cell.nested ? 9 : 12)) continue;
    const room = cell.room + (i ? 0 : cell.hanging);
    const width = advances.slice(first, ink).reduce((sum, n) => sum + n, 0);
    let stop = next + 1;
    if (cell.words) {
      if (cell.text[ink] !== ' ') continue;
      while (stop < cell.text.length && cell.text[stop] !== ' ') stop++;
    }
    const following = advances.slice(ink, stop).reduce((sum, n) => sum + n, 0);
    const explicit = cell.manual && (next === cell.text.length || cell.text[next - 1] === '\n');
    // Word rounds the hanging indent separately. At exactly a quarter
    // point of clearance an in-word break can still lose its last glyph.
    // Reserve the next twip only for that first line, never a manual end.
    const reserve = protectHanging && cell.mono && !i && cell.hanging > 0 && !explicit && ink === next ? 6 : 5;
    if (width <= room - reserve && (explicit || width + following > room + 5)) continue;
    if (!cell.mono) {
      proportionalLine(delta, spaces, first, ink, room - width, following, cell.words);
      continue;
    }
    const adjustment = Math.floor((room - width - reserve) / count);
    // A Windows-compressed short label can need most of that space
    // back. Only relax the cap for uniformly tight nested labels.
    const limit = cell.nested && adjustment > 0 && base.every(n => n !== null && n <= -15) ? 21 : 12;
    if (!adjustment || Math.abs(adjustment) > limit ||
        !explicit && width + adjustment * count + following <= room + 5) continue;
    if (reserve === 6 && (room - width - 5) % count === 0) hangingReserve = true;
    delta.fill(delta[first] + adjustment, first, explicit ? ink : next);
  }
  return delta.some(Boolean) ? { delta, hangingReserve } : undefined;
}

function setSpacing(run: Element, amount: Spacing) {
  const props = child(run, 'rPr')!, existing = child(props, 'spacing');
  if (amount === null) { existing?.remove(); return; }
  const spacing = existing ?? run.ownerDocument.createElementNS(W, 'w:spacing');
  if (!existing) props.insertBefore(spacing, child(props, 'sz')!);
  spacing.setAttributeNS(W, 'w:val', String(amount));
}

function project(p: Element, cell: Cell, delta: Int8Array, hangingReserve = false) {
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
      if (text !== '\n') child(fragment, 't')!.textContent = text.slice(first, end);
      if (step) setSpacing(fragment, value);
      originals.push(base);
      parts.push(fragment);
      first = end;
    }
    offset += text.length;
    splits.push([run, parts]);
  }
  for (const [run, parts] of splits) run.replaceWith(...parts);
  // Identify the applied rule only when it changes the result. Accepting
  // both calculations on import would erase a one-twip edit made in Word.
  p.setAttributeNS(hwpSourceSpacesNamespace, 'wsa:tracking', JSON.stringify(hangingReserve ? { hanging: originals } : originals));
  p.setAttributeNS(mc, 'mc:PreserveAttributes', p.getAttributeNS(mc, 'PreserveAttributes') + ' wsa:tracking');
}

// A new proportional projection needs measured fonts. When re-saving a
// previously verified DOCX, retain the exact Word spacing even on hosts
// without those fonts. Adjacent equivalent runs may have been merged by
// the editor. Compare their lengths and style in plain-text order.
function spacingProof(cell: Cell, original: Spacing[], delta: Int8Array) {
  const styles: [string, number][] = [];
  for (const [i, r] of cell.runs.entries()) {
    const style = JSON.stringify([r.name, r.face, r.em, original[i], r.run.getAttributeNS(hwpLatinFontNamespace, 'face')]);
    const previous = styles.at(-1);
    if (previous?.[0] === style) previous[1] += r.text.length;
    else styles.push([style, r.text.length]);
  }
  return hwpWrapFingerprint(JSON.stringify([cell.text, cell.ends, cell.room, cell.hanging, cell.words, styles, [...delta]]));
}

// The proof lives only in Studio's editable model. On import discard any
// supplied proof and rebuild it from the actual Word runs. On export take
// it out of the serialized wrap, including when an edit invalidated it.
function takeSpacingProof(p: Element) {
  const saved = splitWordSpacingProof(p.getAttributeNS(hwpSourceSpacesNamespace, 'wrap'));
  if (!saved) return;
  p.setAttributeNS(hwpSourceSpacesNamespace, 'wsa:wrap', saved.source);
  return saved.proof;
}

/** The Word copy contains editable text and ordinary run properties. The
 * original tracking is only for Studio, and only if re-projecting it yields
 * exactly the current Word spacing. Never overwrite an external edit. */
export async function projectHwpWordTracking(body: Document) {
  const single = body.getElementsByTagNameNS(W, 'sectPr').length === 1;
  const requested = new Map<string, Run>();
  const pending: [Element, Cell, Int8Array][] = [];
  const key = (r: Run) => r.face + '/' + r.name;
  for (const p of all(body, 'p')) {
    const saved = takeSpacingProof(p);
    if (p.hasAttributeNS(hwpSourceSpacesNamespace, 'tracking')) continue;
    const cell = readCell(p, single);
    if (!cell) continue;
    const base = cell.runs.map(r => r.base);
    const projection = plan(cell, base);
    if (!projection) continue;
    const { delta, hangingReserve } = projection;
    if (saved) {
      if (!cell.mono && spacingProof(cell, base, delta) === saved) project(p, cell, delta);
      continue;
    }
    if (cell.mono) project(p, cell, delta, hangingReserve);
    else {
      for (const r of cell.runs) requested.set(key(r), r);
      pending.push([p, cell, delta]);
    }
  }
  if (!pending.length) return;
  const verified = await verifyWordFaces(requested);
  for (const [p, cell, delta] of pending) if (cell.runs.every(r => verified.has(key(r)))) project(p, cell, delta);
}

function tryRestore(p: Element, raw: string, single: boolean) {
  if (raw.length > 1400) return;
  const cell = readCell(p, single);
  if (!cell) return;
  let original: unknown;
  try { original = JSON.parse(raw); } catch { return; }
  const hanging = !!original && typeof original === 'object' && 'hanging' in original && Object.keys(original).length === 1;
  if (hanging) original = (original as { hanging: unknown }).hanging;
  if (!Array.isArray(original) || original.length !== cell.runs.length || !original.every(validSpacing)) return;
  const projection = plan(cell, original, hanging);
  if (!projection || projection.hangingReserve !== hanging) return;
  const { delta } = projection;
  let offset = 0;
  for (const [i, r] of cell.runs.entries()) {
    const step = delta[offset];
    if (r.base !== (step ? (original[i] ?? 0) + step : original[i])) return;
    for (let j = 0; j < r.text.length; j++) if (delta[offset++] !== step) return;
  }
  if (!cell.mono) {
    const source = parseHwpSourceWrap(p.getAttributeNS(hwpSourceSpacesNamespace, 'wrap'))!;
    const value = JSON.stringify({ ...source, wordSpacingProof: spacingProof(cell, original, delta) });
    if (parseHwpSourceWrap(value)) p.setAttributeNS(hwpSourceSpacesNamespace, 'wsa:wrap', value);
  }
  cell.runs.forEach((r, i) => setSpacing(r.run, original[i]));
  return { starts: cell.fit && offsets(cell)?.slice(0, -1) };
}

export function restoreHwpWordTracking(p: Element, single?: boolean) {
  takeSpacingProof(p);
  const raw = p.getAttributeNS(hwpSourceSpacesNamespace, 'tracking');
  if (raw === null) return;
  // The exported widths, marks or text changed elsewhere. Keep those
  // edits on subsequent saves as well as on the initial import.
  const singleSection = single ?? p.ownerDocument.getElementsByTagNameNS(W, 'sectPr').length === 1;
  const verified = tryRestore(p, raw, singleSection);
  if (!verified) p.removeAttributeNS(hwpSourceSpacesNamespace, 'wrap');
  p.removeAttributeNS(hwpSourceSpacesNamespace, 'tracking');
  return verified?.starts;
}
