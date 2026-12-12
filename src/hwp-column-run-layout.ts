import { hwpWrapFingerprint, normalizeHwpWrapText, parseHwpSourceWrap } from './hwp-text-advances';
import { paragraphLineOffsets } from './paragraph-fragments';
import type { HwpColumnRun } from './hwp-column-runs';

const selector = ':scope > p[data-hwp-source-wrap*="authoredColumnRuns"]';

/** Compare authored values at the resolution available in a DOCX. The font
 * actually drawing the glyphs can differ across machines. Measure that font. */
function matchesRun(span: HTMLElement, run: HwpColumnRun, scale: number, cell: boolean) {
  const style = getComputedStyle(span);
  // The column-end painter marks a final authored space in the preceding
  // paragraph. It belongs to the same run on both sides of a DOCX save.
  const tail = span.lastChild;
  const plain = span.childNodes.length === 1 || span.childNodes.length === 2 &&
    tail instanceof HTMLSpanElement && tail.matches('[data-hwp-column-tail="true"]') &&
    // ProseMirror leaves style="" when it withdraws the last decoration.
    (tail.attributes.length === 1 || tail.attributes.length === 2 && tail.getAttribute('style') === '') &&
    tail.childNodes.length === 1 && tail.firstChild instanceof Text && tail.textContent === ' ';
  return span.tagName === 'SPAN' && plain && span.firstChild instanceof Text &&
    Array.from(span.textContent ?? '').length === run.length &&
    span.style.fontFamily.replace(/^["']|["']$/g, '') === run.font &&
    Number(span.style.getPropertyValue('--word-character-scale')) === scale &&
    Math.abs(parseFloat(style.fontSize) * 1.5 - run.size) < .01 &&
    Math.abs(Math.round((parseFloat(style.letterSpacing) || 0) * 15) - run.spacing) <= (cell ? 1 : 0) &&
    style.fontWeight === '400' && style.fontStyle === 'normal' && style.textTransform === 'none';
}

function fittedTracking(span: HTMLElement, run: HwpColumnRun, natural: number, width: number, scale: number) {
  if (!(natural > 0 && width > 0)) return;
  const spacing = parseFloat(getComputedStyle(span).letterSpacing) || 0;
  const target = spacing + (width - natural) / run.length;
  // Reject a width that would require overlapping glyphs by half an em.
  if (Math.abs(target - spacing) >= parseFloat(getComputedStyle(span).fontSize) / 2) return;
  const range = document.createRange();
  range.selectNodeContents(span);
  const measure = (value: number) => {
    span.style.letterSpacing = value + 'px';
    return range.getBoundingClientRect().width / scale;
  };
  let result = target, actual = measure(result);
  if (actual > width || actual < width - 1 / 64) {
    // The browser quantizes physical advances. Choose the nearest attainable
    // width below the source edge so a one-subpixel excess cannot wrap it.
    const step = (Math.abs(actual - width) + 1) / run.length;
    let low = target - step, high = target + step;
    for (let i = 0; i < 14; i++) {
      const mid = (low + high) / 2;
      if (measure(mid) > width) high = mid;
      else low = mid;
    }
    result = low;
    actual = measure(result);
  }
  if (actual > width + .0001 || width - actual > .16) return;
  return result;
}

/** Measure an intact print paragraph or an offscreen editor probe. */
export function measureHwpColumnRuns(p: HTMLElement, scale = 1, cellWidthDelta?: number): [number, number] | undefined {
  const proof = parseHwpSourceWrap(p.dataset.hwpSourceWrap);
  const source = cellWidthDelta === undefined ? proof?.authoredColumnRuns : proof?.authoredCellRuns;
  const literal = p.textContent ?? '';
  if (!proof || !source || normalizeHwpWrapText(literal).length !== proof.ends[0] || p.childNodes.length !== 2 || p.children.length !== 2 ||
      hwpWrapFingerprint(literal) !== proof.fingerprint) return;
  const spans = Array.from(p.children) as HTMLElement[];
  if (!spans.every((span, i) => matchesRun(span, source.runs[i], source.scale, cellWidthDelta !== undefined))) return;
  const style = getComputedStyle(p), rect = p.getClientRects()[0];
  const indent = parseFloat(style.textIndent) * (cellWidthDelta === undefined ? 1 : source.scale / 100);
  if (!rect || (source.leftInset !== undefined ? !['left','start'].includes(style.textAlign) : style.textAlign !== 'justify') || Math.abs(indent - source.indent) > .08 ||
      Math.abs(rect.width / scale + (cellWidthDelta ?? 0) - indent - source.width) > .25) return;
  const range = document.createRange();
  range.selectNodeContents(p);
  const first = range.getClientRects()[0];
  if (!first || !Array.from(range.getClientRects()).some(r => Math.abs(r.top - first.top) > scale)) return;
  const ruler = p.cloneNode(true) as HTMLElement;
  Object.assign(ruler.style, { position: 'absolute', visibility: 'hidden', whiteSpace: 'pre', width: 'max-content',
    minWidth: '0', maxWidth: 'none', textAlign: 'start', textIndent: '0', padding: '0' });
  p.parentElement!.append(ruler);
  try {
    const copies = Array.from(ruler.children) as HTMLElement[];
    // The terminal-space marker also selects the editor's fallback font.
    // Keep it on the ruler and only disable wrapping inside that space.
    const tail = ruler.querySelector<HTMLElement>('[data-hwp-column-tail]');
    if (tail) tail.style.whiteSpace = 'pre';
    const widths = copies.map(span => {
      range.selectNodeContents(span);
      return range.getBoundingClientRect().width / scale;
    });
    if (widths[0] + widths[1] <= rect.width / scale - indent) return;
    const targets = [source.runs[0].width, Math.min(source.runs[1].width, source.width - source.runs[0].width)];
    const values = copies.map((span, i) => fittedTracking(span, source.runs[i], widths[i], targets[i], scale));
    if (values[0] === undefined || values[1] === undefined) return;
    return [values[0], values[1]];
  } finally { ruler.remove(); }
}

/** The print tree is disposable. Its source marks remain available in the model. */
export function fitHwpColumnRuns(group: HTMLElement) {
  if (group.dataset.columnCount !== '2' || group.closest('td,th,li,[data-document-textbox],[data-document-note]')) return;
  for (const p of group.querySelectorAll<HTMLElement>(selector)) {
    // Save the authored typography check before fitting tracking on the print
    // copy. The DOCX exporter also checks the final, possibly wrapped line.
    if (p.hasAttribute('data-hwp-export-line') && p.dataset.hwpBodyLine?.startsWith('8 ')) {
      const runs = parseHwpSourceWrap(p.dataset.hwpSourceWrap)?.authoredColumnRuns;
      if (runs && p.childNodes.length === 2 && p.children.length === 2 &&
          [...p.children].every((s, i) => matchesRun(s as HTMLElement, runs.runs[i], runs.scale, false)))
        p.dataset.hwpExportIntactRuns = 'true';
    }
    const tracking = measureHwpColumnRuns(p);
    if (tracking) Array.from(p.children).forEach((span, i) => {
      (span as HTMLElement).style.letterSpacing = tracking[i] + 'px';
    });
  }
}

/** A cell may lose the half-stroke on each side and the fractional grid
 * width on DOCX conversion. A resized cell no longer has this geometry. */
export function justifiedCellRunWidth(p: HTMLElement, scale: number, active = 0) {
  const cell = p.parentElement, proof = parseHwpSourceWrap(p.dataset.hwpSourceWrap);
  if (!proof?.authoredCellRuns || !proof.cellWidth || !(cell instanceof HTMLTableCellElement) ||
      cell.tagName !== 'TD' || cell.colSpan !== 1 || cell.rowSpan !== 1 ||
      cell.closest('table')?.parentElement?.closest('td,th')) return;
  const transform = getComputedStyle(p).transform;
  if (transform === 'none') return;
  const matrix = new DOMMatrixReadOnly(transform);
  if (Math.abs(matrix.a - proof.authoredCellRuns.scale / 100) > .0001 || matrix.d !== 1 ||
      matrix.b || matrix.c || matrix.e || matrix.f) return;
  const width = p.getBoundingClientRect().width / scale - active;
  const paragraph = getComputedStyle(p);
  const indent = parseFloat(paragraph.textIndent) * matrix.a;
  if (Math.abs(indent - proof.authoredCellRuns.indent) > .1 ||
      Math.abs((parseFloat(paragraph.marginLeft) || 0) + indent) > .1) return;
  const runs = proof.authoredCellRuns, css = getComputedStyle(cell);
  const overhang = runs.width - proof.cellWidth.text;
  if (runs.leftInset !== undefined) {
    const inset = (proof.cellWidth.outer - proof.cellWidth.text) / 2;
    if (Math.abs(parseFloat(css.paddingLeft) - inset) > .55 ||
        Math.abs(parseFloat(css.paddingRight) - inset) > .55 ||
        Math.abs(proof.cellWidth.text - (width - indent)) > .75) return;
  }
  const delta = runs.width - (width - indent);
  if (Math.abs(proof.cellWidth.outer - cell.getBoundingClientRect().width / scale) > .55 ||
      delta < -.16 || delta > overhang + parseFloat(css.borderLeftWidth) + parseFloat(css.borderRightWidth) + .55) return;
  return Math.max(0, delta);
}

/** Apply the run measurements on a print copy or an isolated editor probe.
 * Keep them only when the complete paragraph fits as one native line. */
export function fitJustifiedCellRuns(p: HTMLElement, delta: number) {
  if (!paragraphLineOffsets(p).length) return;
  const tracking = measureHwpColumnRuns(p, 1, delta);
  if (!tracking) return;
  const spans = Array.from(p.children) as HTMLElement[];
  const saved = spans.map(span => span.style.letterSpacing), margin = p.style.marginRight, width = p.style.width;
  // A uniformly scaled cell already lays its paragraph out at 100% / scale.
  // Widen the pre-transform box while testing the painted (post-transform) ink.
  const factor = new DOMMatrixReadOnly(getComputedStyle(p).transform).a;
  if (!(factor > 0)) return;
  if (width && width !== 'auto') p.style.width = (parseFloat(getComputedStyle(p).width) + delta / factor) + 'px';
  else p.style.marginRight = ((parseFloat(getComputedStyle(p).marginRight) || 0) - delta) + 'px';
  spans.forEach((span, i) => { span.style.letterSpacing = tracking[i] + 'px'; });
  const rect = p.getBoundingClientRect(), range = document.createRange();
  const start = rect.left + Math.min(0, parseFloat(getComputedStyle(p).textIndent) * factor);
  range.selectNodeContents(p);
  if (!paragraphLineOffsets(p).length && [...range.getClientRects()].every(ink =>
      !ink.width || !ink.height || ink.left >= start - .16 && ink.right <= rect.right + .16)) return tracking;
  spans.forEach((span,i) => { span.style.letterSpacing = saved[i]; });
  p.style.marginRight = margin;
  p.style.width = width;
}

export function layoutJustifiedCellRuns(table: HTMLTableElement) {
  for (const p of table.querySelectorAll<HTMLElement>('td > p[data-hwp-source-wrap*="authoredCellRuns"]')) {
    const delta = justifiedCellRunWidth(p, 1);
    if (delta !== undefined && fitJustifiedCellRuns(p, delta)) {
      const proof = parseHwpSourceWrap(p.dataset.hwpSourceWrap);
      if (proof?.authoredCellRuns?.leftInset !== undefined && proof.cellWidth)
        p.style.translate = (proof.cellWidth.text - proof.authoredCellRuns.width) / 2 + 'px';
    }
  }
}
