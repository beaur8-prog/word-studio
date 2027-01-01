import { numericLabel } from './hwp/fixed-pitch-numbers';
import { hwpWrapFingerprint, normalizeHwpWrapText, parseHwpSourceWrap } from './hwp-text-advances';
import { familyName, fontUnavailable, missingHwpSourceFace } from './hwp/source-fonts';
import { hwpSourceAdvanceRun, matchesStoredWrap, type HwpSourceAdvancePlan } from './hwp-text-advance-layout';
import { sourceLineBoundaries } from './hwp-source-cell-lines';
import { paragraphTextWalker } from './paragraph-fragments';

// Reference advances for U+0020 in the recorded Korean faces.
// Keep the fallback's outlines and strut. Only recover its missing advance.
const faces = new Map([['휴먼명조', .25], ['돋움체', .5], ['돋움', 342 / 1024], ['malgun gothic', 360 / 1024]]);

function exactText(p: HTMLElement) {
  if (!p.querySelector('br')) return p.textContent || '';
  const walk = paragraphTextWalker(p), chunks: string[] = [];
  while (walk.nextNode()) chunks.push(walk.currentNode instanceof Text ? walk.currentNode.data : '\n');
  return chunks.join('');
}
const selector = 'td > p[data-hwp-source-wrap][data-exact-line-height]';

// DotumChe is fixed pitch. On systems without it, a proportional Korean
// fallback and a quarter-em space can lose entire lines in large form cells.
// Use the viewer's *original* text and width only, never a target page count.
export function missingFixedCellCandidate(p: HTMLElement, scale = 1) {
  const cell = p.parentElement, table = cell?.closest('table');
  if (!p.matches(selector) || !(cell instanceof HTMLTableCellElement) || !table ||
      !(scale > 0) || cell.parentElement?.dataset.wordRowRule === 'exact' ||
      table.dataset.wordTableLayout === 'autofit' || getComputedStyle(table).tableLayout !== 'fixed' ||
      p.closest('[data-document-note],[data-document-textbox],[data-column-count]:not([data-column-count="1"])') ||
      p.querySelector(':not(span,b,strong,i,em,u,s,br),[data-word-overlap],[data-docx-tab],[data-flow-widget],[id]')) return false;
  const proof = parseHwpSourceWrap(p.dataset.hwpSourceWrap);
  const width = proof?.cellWidth ?? proof?.nestedMeasure;
  const text = exactText(p);
  if (!width || !proof || proof.ends.length < 2 || proof.ends.length > 16 ||
      text.length > 2048 || !/[가-힣]/.test(text) || /[\r\t]/.test(text) ||
      hwpWrapFingerprint(text) !== proof.fingerprint || normalizeHwpWrapText(text).length !== proof.ends.at(-1)) return false;
  const style = getComputedStyle(p), c = getComputedStyle(cell);
  if (familyName(style.fontFamily) === '휴먼명조' &&
      (!(proof.nestedMeasure || proof.splitCell) || parseFloat(style.textIndent) >= 0 || p.querySelector('[style*="--word-character-scale"]'))) return false;
  if (!faces.has(familyName(style.fontFamily)) || style.writingMode !== 'horizontal-tb' || style.direction !== 'ltr' ||
      style.transform !== 'none' || !['justify', 'left', 'start', 'center'].includes(style.textAlign)) return false;
  const outer = cell.getBoundingClientRect().width / scale;
  const projection = width.text + outer - width.outer - (parseFloat(c.borderLeftWidth) + parseFloat(c.borderRightWidth)) / 2;
  const delta = p.getBoundingClientRect().width / scale - projection;
  // One twip, a source tenth and both rounded edges. The converter can
  // recover .75px of padding on each side of a wide fixed grid.
  const tolerance = .05 + 1/15 + 2/64;
  return Math.min(Math.abs(outer - width.outer), Math.abs(outer - Math.round(width.outer))) <= tolerance &&
    (Math.abs(delta) <= tolerance || width.outer >= 85 && Math.abs(delta - 1.5) <= tolerance);
}

export async function prepareFixedCellFace(paragraphs: Iterable<HTMLElement>) {
  const names = new Set<string>();
  for (const p of paragraphs) {
    const name = familyName(p.style.fontFamily);
    if (faces.has(name) || name === '굴림체') names.add(name);
  }
  const missing = new Set<string>();
  await Promise.all([...names].map(async name => {
    const absent = name === '굴림체' ? fontUnavailable(name, ['굴림체', 'GulimChe']) : missingHwpSourceFace(name);
    if (await absent) missing.add(name);
  }));
  return missing;
}

type Part = { node: HTMLSpanElement; from: number; to: number; size: number; base: number };

// This runs on the detached editor probe or the disposable print tree. The
// editor installs only the verified inline decorations. Nothing is written
// to the document and an edit invalidates the plan with the text fingerprint.
export function projectFixedCell(p: HTMLElement): HwpSourceAdvancePlan | undefined {
  const proof = parseHwpSourceWrap(p.dataset.hwpSourceWrap), text = exactText(p);
  if (!proof || proof.ends.length < 2 || hwpWrapFingerprint(text) !== proof.fingerprint || matchesStoredWrap(p,text,proof.ends) ||
      p.querySelector('['+hwpSourceAdvanceRun+']')) return;
  const boundaries = sourceLineBoundaries(p, proof.ends.slice(0, -1));
  if (!boundaries) return;
  const box = p.getBoundingClientRect(), style = getComputedStyle(p);
  const indent = parseFloat(style.textIndent) || 0;
  const lines: Part[][] = proof.ends.map(() => []);
  const walker = paragraphTextWalker(p);
  const face = familyName(style.fontFamily);
  const space = faces.get(face);
  const ctx = document.createElement('canvas').getContext('2d');
  if (!ctx || !space) return;
  let manual = 0;
  let line = 0, offset = 0;
  const replacements: { leaf: Text; nodes: HTMLSpanElement[] }[] = [];
  while (walker.nextNode()) {
    if (walker.currentNode instanceof HTMLBRElement) {
      if (!offset || boundaries[line]?.offset !== offset) return;
      manual++;
      continue;
    }
    const leaf = walker.currentNode as Text;
    if (!leaf.length) continue;
    const css = getComputedStyle(leaf.parentElement!);
    const base = parseFloat(css.letterSpacing) || 0, size = parseFloat(css.fontSize);
    // The HWP serif often switches face for the list bullet and for
    // Western numbers. Measure each actual run in its own fallback.
    const runFace = familyName(css.fontFamily);
    const companion = face === '휴먼명조' && (
      runFace === '한양신명조' && !/[가-힣a-z0-9]/iu.test(leaf.data) ||
      // Hanyang's heavy serif is also used for article numbers in
      // hanging lists. Its digits are a separate, proportional run.
      runFace === 'hy견명조' && /^[\d.()\u0020\u00a0]+$/.test(leaf.data) ||
      (runFace === 'palatino linotype' || runFace === 'times new roman') && /^[\u0020-\u007e\u00a0]+$/.test(leaf.data)
    );
    if ((!companion && runFace !== face) || !(size >= 6 && size <= 100) ||
        css.fontStyle !== 'normal' || css.transform !== 'none' || parseFloat(css.wordSpacing)) return;
    ctx.font = css.fontWeight + ' ' + css.fontSize + ' ' + css.fontFamily;
    const gap = space * size - ctx.measureText(' ').width;
    if (Math.abs(gap) > size / 3) return;
    const nodes: HTMLSpanElement[] = [];
    for (let from = 0; from < leaf.length;) {
      const end = boundaries[line+1]?.offset;
      if (!end || end <= offset + from) return;
      const to = Math.min(leaf.length, end - offset);
      const node = document.createElement('span');
      node.setAttribute(hwpSourceAdvanceRun,'true');
      node.style.cssText = 'white-space:pre;position:absolute;width:max-content;text-indent:0;text-align:left';
      node.style.wordSpacing = gap + 'px';
      node.textContent = leaf.data.slice(from,to);
      nodes.push(node);
      lines[line].push({node,from:offset+manual+from,to:offset+manual+to,size,base});
      if (offset+to === boundaries[line+1].offset) line++;
      from = to;
    }
    replacements.push({leaf,nodes});
    offset += leaf.length;
  }
  if (line !== lines.length || offset + manual !== text.length) return;
  for (const { leaf, nodes } of replacements) leaf.replaceWith(...nodes);
  let keep = false;
  try {
    const measures = lines.map((parts,index) => {
      const used = parts.reduce((n,part) => n + part.node.getBoundingClientRect().width,0);
      const room = box.width - (index === 0 ? indent : 0);
      const units = parts.reduce((n,part) => n + (part.to-part.from)*part.size,0);
      // Leave room for the two independently snapped edges and the
      // half-pixel used by collapsed table borders. Accept a trial only
      // if every line offset and the ink bounds are subsequently proved.
      return (room - used - 1.5) / units;
    });
    for (const [i,parts] of lines.entries()) {
      const delta = i+1 === lines.length ? Math.min(.06,measures[i]) : measures[i];
      if (!(delta >= -.045 && delta <= .20)) return;
      for (const {node,size,base} of parts) {
        const gap = node.style.wordSpacing;
        node.style.cssText='word-spacing:'+gap;
        node.style.letterSpacing = base + delta * size + 'px';
      }
    }
    const after = p.getBoundingClientRect();
    if (after.width !== box.width || !matchesStoredWrap(p,text,proof.ends) || exactText(p) !== text) return;
    const range = document.createRange();
    range.selectNodeContents(p);
    if ([...range.getClientRects()].some(r => r.width && r.height &&
        (r.left < after.left + Math.min(0,indent) - .5 || r.right > after.right + .5))) return;
    keep = true;
    return {
      baseHeight: box.height,
      // End before an explicit BR as it belongs to the last-line strut.
      terminalStart: lines.at(-2)?.at(-1)?.to,
      runs: lines.flat().map(({ node, from, to }) => ({ from, to, style: node.style.cssText })),
    };
  } finally {
    if (!keep) for (const { leaf, nodes } of replacements) {
      nodes[0].replaceWith(leaf);
      for (const node of nodes.slice(1)) node.remove();
    }
  }
}

const labelRuns = 'span[style*="font-family"]:not([data-hwp-source-advance-run])';

// A substitute font can make a middle dot or pair of parentheses wider.
// Measure the actual styled text including any character scaling. Return a
// view-only adjustment, never a target line break or stored DOCX spacing.
export function narrowCellTracking(p: HTMLElement, zoom = 1) {
  if (p.style.textAlign !== 'center' || !p.dataset.hwpSourceWrap?.includes('"cellWidth"') ||
      !(zoom > 0) || p.querySelector(':not(span),[data-flow-widget],[data-docx-tab],[data-word-overlap]')) return;
  const proof = parseHwpSourceWrap(p.dataset.hwpSourceWrap);
  const cell = p.parentElement, label = p.textContent || '';
  if (!proof?.cellWidth || proof.ends.length !== 1 || proof.ends[0] !== normalizeHwpWrapText(label).length ||
      !(cell instanceof HTMLTableCellElement) || cell.colSpan !== 1 || cell.rowSpan !== 1 ||
      Math.abs(cell.getBoundingClientRect().width / zoom - proof.cellWidth.outer) > 1.2 ||
      !/^[가-힣0-9· ()]{3,36}$/u.test(label) || !label.includes('·') || proof.fingerprint !== hwpWrapFingerprint(label)) return;
  const spans = [...p.querySelectorAll<HTMLElement>(labelRuns)];
  if (!spans.length || spans.map(s => s.textContent).join('') !== label ||
      spans.some(s => s.style.cssText !== spans[0].style.cssText)) return;
  const css = getComputedStyle(spans[0]), width = parseFloat(getComputedStyle(p).width), size = parseFloat(css.fontSize);
  const ratio = Number(spans[0].style.getPropertyValue('--word-character-scale') || '100') / 100;
  if (!(ratio >= .75 && ratio <= 1 && width > 0 && size >= 6 && size <= 48) ||
      (p.style.transform || 'scaleX(1)') !== 'scaleX(' + ratio + ')' || familyName(css.fontFamily) !== 'malgun gothic' ||
      Math.abs(width * ratio - proof.cellWidth.text) > 2 || parseFloat(css.wordSpacing)) return;
  const probe = document.createElement('span');
  probe.lang = p.closest<HTMLElement>('[lang]')?.lang || document.documentElement.lang;
  probe.setAttribute('aria-hidden', 'true');
  probe.style.cssText = 'position:fixed;top:0;left:-100000px;visibility:hidden;white-space:pre;width:max-content';
  for (const prop of ['fontFamily', 'fontWeight', 'fontStyle', 'fontSize', 'letterSpacing', 'fontKerning', 'fontFeatureSettings'] as const)
    probe.style[prop] = css[prop];
  probe.textContent = label;
  document.body.append(probe);
  try {
    const excess = probe.getBoundingClientRect().width - width;
    if (!(excess > 0 && excess < size * .06 * label.length)) return;
    const delta = Math.ceil((excess + .5) * 15 / label.length) / 15;
    if (delta > size * .065) return;
    probe.style.letterSpacing = (parseFloat(css.letterSpacing) || 0) - delta + 'px';
    if (probe.getBoundingClientRect().width <= width) return 'letter-spacing:' + probe.style.letterSpacing;
  } finally { probe.remove(); }
}


// Keep the visible advance of a fixed-pitch HWP label when the fallback
// is proportional. Single-run only: links, controls and explicit width
// overrides retain their own positions. Never stretch past the live cell.
const fixedPitchSelector = ':is(td,th) > p[data-hwp-source-spaces="true"]:not([data-hwp-source-wrap])';
export const fixedFaceSelector = 'td > p[data-hwp-source-wrap*="cellWidth"],td > p[data-hwp-source-wrap*="nestedMeasure"],' +
  fixedPitchSelector + ':is([style*="굴림체"],[style*="gulimche" i])';
export function fixedLabelTracking(p: HTMLElement, scale: number) {
  if (!p.matches(fixedPitchSelector) || familyName(p.style.fontFamily) !== '굴림체' ||
      !['center','right'].includes(p.style.textAlign) || p.childElementCount !== 1 ||
      p.querySelector(':not(span),[data-word-overlap],[data-docx-tab],[data-flow-widget],[id]')) return;
  const text = p.textContent ?? '', numbers = numericLabel(text);
  if (!numbers && (!p.dataset.hwpCellLine?.startsWith('1 ') || !/^[가-힣]+(?: [가-힣]+)*$/u.test(text) ||
      text.length > 64)) return;
  const run = p.querySelector<HTMLElement>(labelRuns);
  if (!run || run.textContent !== text || familyName(run.style.fontFamily) !== '굴림체' ||
      run.style.getPropertyValue('--word-character-scale')) return;
  const css = getComputedStyle(run), paragraph = getComputedStyle(p);
  if (css.direction !== 'ltr' || css.writingMode !== 'horizontal-tb' || css.transform !== 'none' ||
      paragraph.transform !== 'none' || parseFloat(css.wordSpacing) || parseFloat(paragraph.textIndent)) return;
  const size = parseFloat(css.fontSize), raw = run.style.letterSpacing;
  if (raw && !/^(?:-?[\d.]+(?:px|pt)|normal)$/.test(raw)) return;
  const spacing = (parseFloat(raw) || 0) * (raw.endsWith('pt') ? 4/3 : 1);
  if (!(size > 0 && scale > 0 && Math.abs(spacing) <= size * .25)) return;
  const halves = numbers ? text.length : text.split(' ').length - 1;
  const width = size * (text.length - halves/2) + spacing * (numbers ? text.length : text.length - halves/2);
  if (!(width > 0 && width + .5 <= parseFloat(paragraph.width))) return;
  // Canvas can choose a different fallback from a table's text in
  // Chromium. Measure the actual single line and subtract any existing
  // editor decoration so repeated layout passes cannot accumulate changes.
  const rects = run.getClientRects();
  if (rects.length !== 1 || !(rects[0].width > 0)) return;
  const painted = run.querySelector<HTMLElement>('[' + hwpSourceAdvanceRun + ']') || run;
  const current = parseFloat(getComputedStyle(painted).letterSpacing) || 0;
  const correction = (width - rects[0].width / scale) / text.length;
  const tracking = Math.round((current + correction) * 1000)/1000;
  if (Math.abs(tracking) <= .24 * size && Math.abs(tracking - spacing) > 1 / 64)
    return (Math.abs(correction) < .001 ? current : tracking) + 'px';
}

export function layoutFixedCells(table: HTMLTableElement, missing: ReadonlySet<string>) {
  if (missing.has('굴림체')) {
    const plans = [...table.querySelectorAll<HTMLElement>(fixedPitchSelector)]
      .map(p => ({ p, tracking: fixedLabelTracking(p, 1) }));
    for (const { p, tracking } of plans) if (tracking) p.style.setProperty('--hwp-grid-tracking', tracking);
  }
  for (const p of table.querySelectorAll<HTMLElement>(selector)) {
    if (!missing.has(familyName(p.style.fontFamily))) continue;
    const tracking = narrowCellTracking(p);
    if (tracking) {
      for (const span of p.querySelectorAll<HTMLElement>(labelRuns))
        span.style.cssText += ';' + tracking;
    } else if (missingFixedCellCandidate(p)) projectFixedCell(p);
  }
}
