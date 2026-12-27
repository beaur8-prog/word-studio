import { hwpWrapFingerprint, normalizeHwpWrapText, parseHwpSourceWrap } from '../hwp-text-advances';
import { paragraphLineOffsets } from '../paragraph-fragments';
import { setHwpPrintMeasureScale, useWindowsHwpMetrics } from './layout-platform';
import { dotumCellMetrics } from './dotum-cell-metrics';

// Only the DOCX importer passes positions whose Word run spacing was
// verified against the saved projection. Leave manual or external edits
// alone. A host with different local strikes may need a new measured fit.
export function refitMixedCellLines(mixed: Map<HTMLElement, number[]>) {
  if (!useWindowsHwpMetrics()) return;
  const probe = document.createElement('div');
  probe.className = 'document-furniture';
  probe.style.cssText = 'position:fixed;left:-100000px;top:0;visibility:hidden;pointer-events:none';
  document.body.append(probe);
  try {
    for (const [p, starts] of mixed) {
      const measure = parseHwpSourceWrap(p.dataset.hwpSourceWrap)?.nestedMeasure;
      if (!measure?.fit || (p.textContent?.length ?? 0) > 1000) continue;
      fitMixedCellLines(p, p.cloneNode(true) as HTMLElement, probe, measure.text, starts);
    }
  } finally { probe.remove(); }
}

// Measure each stored line independently when an explicit line break and
// automatic line wraps share a paragraph. A single adjustment for the
// whole paragraph can fit the last line but move words between earlier ones.
export function fitMixedCellLines(p: HTMLElement, copy: HTMLElement, probe: HTMLElement,
  width: number, offsets: number[]) {
  const count = offsets.length;
  if (count < 2 || count > 10 ||
      offsets.some((v, i) => !Number.isInteger(v) || (i ? v <= offsets[i - 1] : v !== 0)) ||
      !p.closest('td') || p.querySelector(':not(span,strong,b,br)')) return;
  copy.style.cssText += ';width:' + (width - 1) + 'px;margin:0;white-space:pre;line-height:64px';
  probe.replaceChildren(copy);
  const scale = setHwpPrintMeasureScale(copy);
  const indent = parseFloat(getComputedStyle(copy).textIndent);
  if (!(indent <= 0)) return;
  const raw: { node: Text; from: number; to: number; base: number }[] = [];
  const walker = document.createTreeWalker(copy, NodeFilter.SHOW_TEXT | NodeFilter.SHOW_ELEMENT);
  const context = document.createElement('canvas').getContext('2d');
  if (!context) return;
  let text = '', measured = false;
  while (walker.nextNode()) {
    const node = walker.currentNode;
    if (node instanceof HTMLBRElement) {
      text += '\n';
      if (!offsets.includes(text.length)) return;
    } else if (node instanceof Text && node.length) {
      const css = getComputedStyle(node.parentElement!);
      const family = css.fontFamily.replace(/["']/g, '');
      if (css.fontStyle !== 'normal') return;
      if (/^(돋움체|DotumChe)$/i.test(family)) {
        context.font = css.fontSize + ' ' + css.fontFamily;
        const size = parseFloat(css.fontSize);
        if (!(size >= 10 && size <= 16) || !dotumCellMetrics(context, size)) return;
        measured = true;
      } else if (!/^(돋움|Dotum)$/i.test(family) || !/^ +$/.test(node.data)) return;
      raw.push({ node, from: text.length, to: text.length + node.length, base: Math.floor((parseFloat(css.letterSpacing) || 0) * 15 + .001) });
      text += node.data;
    }
  }
  const proof = parseHwpSourceWrap(p.dataset.hwpSourceWrap);
  if (!measured || !text.includes('\n') || !proof?.nestedMeasure || hwpWrapFingerprint(text) !== proof.fingerprint || proof.ends.length !== count) return;
  const previous = proof.nestedMeasure.fit;
  if (previous) {
    copy.style.whiteSpace = 'pre-wrap';
    const actual = paragraphLineOffsets(copy);
    if (actual.length === count - 1 && actual.every((offset, i) => offset === offsets[i + 1])) return;
    copy.style.whiteSpace = 'pre';
  }
  const range = document.createRange();
  // Allow a pixel for the rounded grid and a small reserve for ink.
  // Test the full result again using the same automatic wrap as print.
  const shifts: number[] = [];
  for (const [index, start] of offsets.entries()) {
    const segment = text.slice(start, offsets[index + 1]);
    const end = start + (segment.endsWith('\n') ? segment.slice(0, -1) : segment.trimEnd()).length;
    const first = raw.find(r => start >= r.from && start < r.to);
    const last = raw.find(r => end > r.from && end <= r.to);
    if (!first || !last || start >= end) return;
    range.setStart(first.node, start - first.from);
    range.setEnd(last.node, end - last.from);
    const room = width - (indent < 0 ? 1.3 : 1.8) - (index ? 0 : indent);
    // The range includes the old shift on every glyph. Replace that
    // shift instead of applying the new one on top of an earlier fit.
    const change = Math.floor((room - range.getBoundingClientRect().width / scale) * 15 / (end - start));
    const shift = Math.min(0, (previous?.[index] ?? 0) + change);
    const limit = Math.min(30, Math.floor(parseFloat(getComputedStyle(first.node.parentElement!).fontSize) * 15 / 7));
    if (shift < -limit) return;
    shifts.push(shift);
  }
  if (previous ? shifts.every((n, i) => n === previous[i]) : !shifts.some(Boolean)) return;
  for (const { node, from, to, base } of raw) {
    const parts = document.createDocumentFragment();
    for (const [i, start] of offsets.entries()) {
      const a = Math.max(from, start), b = Math.min(to, offsets[i + 1] ?? to);
      if (a >= b) continue;
      const span = document.createElement('span');
      span.style.letterSpacing = (base + shifts[i] - (previous?.[i] ?? 0)) / 15 + 'px';
      span.textContent = text.slice(a, b);
      parts.append(span);
    }
    node.replaceWith(parts);
  }
  copy.style.whiteSpace = 'pre-wrap';
  copy.style.wordBreak = 'normal';
  copy.style.overflowWrap = 'anywhere';
  const breaks = paragraphLineOffsets(copy);
  const plain = copy.textContent || '';
  if (plain !== p.textContent || breaks.length !== count - 1 ||
      breaks.some((pos, i) => normalizeHwpWrapText(text.slice(0, pos)).length !== proof.ends[i])) return;
  proof.nestedMeasure.fit = shifts;
  p.dataset.hwpSourceWrap = JSON.stringify(proof);
  p.replaceChildren(...copy.childNodes);
}
