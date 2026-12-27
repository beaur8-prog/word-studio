import type { EditorView } from '@tiptap/pm/view';
import { Decoration } from '@tiptap/pm/view';
import { measuredHwpPageCut } from './hwp-page-cut';
import { measureParagraphLines } from './editor-lines';
import { wordWidowSplitBounds } from './word-keep-policy';
import { keepShortWordParagraphTogether, paragraphPrefixHeight, paragraphTextOffset } from './paragraph-fragments';

// A gap at the start of a paragraph is a sibling of both blocks.
// Their margins can collapse during measurement, but the visible
// spacer separates them again. Count that shared space only once.
function collapsedParagraphSpace(paragraph: HTMLElement, scale: number) {
  let prior = paragraph.previousElementSibling;
  while (prior?.matches('.pagination-cell-gap.ProseMirror-widget')) prior = prior.previousElementSibling;
  if (!(prior instanceof HTMLParagraphElement) || !(paragraph instanceof HTMLParagraphElement) || !(scale > 0)) return 0;
  const above = parseFloat(getComputedStyle(prior).marginBottom), below = parseFloat(getComputedStyle(paragraph).marginTop);
  if (!(above > 0 && below > 0)) return 0;
  const measured = (paragraph.getBoundingClientRect().top - prior.getBoundingClientRect().bottom) / scale;
  return Math.abs(measured - Math.max(above, below)) < .1 ? Math.min(above, below) : 0;
}

/** Continue ordinary body text at the same line boundaries used by print.
 * Widgets affect the view only; the paragraph and undo history stay intact. */
export function paginateParagraph(view: EditorView, paragraph: HTMLElement, g: {
  origin: number; scale: number; top: number; bottom: number; height: number; extra: number;
  removed: { top: number; height: number }[];
  wrappingAnchors: boolean;
  references?: { id: string; top: number }[];
  reserveAt?: (page: number, references: { id: string; page: number }[]) => number;
}) {
  if (paragraph.querySelector('img:not(.ProseMirror-separator),table,[data-page-number]')) return null;
  const naturalY = (value: number) => {
    const y = (value - g.origin) / g.scale;
    return y - g.removed.filter(gap => gap.top < y - .5).reduce((sum, gap) => sum + gap.height, 0);
  };
  const lines = measureParagraphLines(view, paragraph, naturalY);
  const bodyHeight = g.height - g.top - g.bottom;
  if (lines.length < 2 || keepShortWordParagraphTogether(paragraph, lines.length, bodyHeight, g.scale)) return null;
  const stride = g.height + 24, decorations: Decoration[] = [], signatures: string[] = [];
  const bounds = g.wrappingAnchors ? undefined : wordWidowSplitBounds(paragraph, lines.length, bodyHeight, g.scale, () => {
    const next = view.domAtPos(lines[1].pos());
    if (paragraph.contains(next.node)) return paragraphTextOffset(paragraph, next.node, next.offset);
  });
  let breakBefore: number | undefined;
  if (bounds) {
    const firstPage = Math.max(0, Math.floor((lines[0].top + g.extra - g.top + .5) / stride));
    const boundary = firstPage * stride + g.height - g.bottom - (g.reserveAt?.(firstPage, []) ?? 0);
    const firstOverflow = lines.findIndex(line => line.bottom + (line.after || 0) + g.extra > boundary + .5);
    if (firstOverflow >= 0) {
      const head = Math.min(firstOverflow, bounds.maximumHead);
      // A tabbed paragraph moving intact uses the caller's block gap, so
      // its first-line text indent and tab are not split by an inline widget.
      if (head < bounds.minimumHead && paragraph.querySelector('[data-docx-tab]')) return null;
      // Leave enough lines for the next page or move the entire paragraph.
      breakBefore = head < bounds.minimumHead ? 0 : head;
    }
  }
  let extra = 0;
  const listParagraph = !!paragraph.closest('li');
  const references: { id: string; page: number }[] = [];
  for (let index = 0; index < lines.length; index++) {
    const line = lines[index];
    if (line.bottom - line.top > g.height - g.top - g.bottom) return null;
    const y = line.top + g.extra + extra;
    let page = Math.max(0, Math.floor((y - g.top + .5) / stride));
    const here = (g.references ?? []).filter(ref => ref.top >= line.top - .5 && ref.top < line.bottom - .5 && !references.some(placed => placed.id === ref.id));
    const reserve = () => g.reserveAt?.(page, [...references, ...here.map(ref => ({ id: ref.id, page }))]) ?? 0;
    const boundary = page * stride + g.height - g.bottom - reserve();
    let bottom = line.bottom + (line.after || 0) + g.extra + extra;
    // Uniform lines already have an exact measured grid. Avoid repeatedly
    // cloning a growing prefix on every page of a very long list paragraph.
    const irregular = listParagraph && [lines[index - 1], lines[index + 1]].some(other => other &&
      (Math.abs((other.bottom - other.top) - (line.bottom - line.top)) > .5 ||
        Math.abs((other.before || 0) - (line.before || 0)) > .5 || Math.abs((other.after || 0) - (line.after || 0)) > .5));
    if (listParagraph && irregular && index + 1 < lines.length && Math.abs(bottom - boundary) <= line.bottom - line.top + (line.before || 0) + (line.after || 0)) {
      const point = view.domAtPos(lines[index + 1].pos());
      const offset = paragraphTextOffset(paragraph, point.node, point.offset);
      bottom = naturalY(paragraph.getBoundingClientRect().top) + paragraphPrefixHeight(paragraph, offset, g.scale) + g.extra + extra;
    }
    if (bottom <= boundary + .5 && index !== breakBefore) {
      references.push(...here.map(ref => ({ id: ref.id, page }))); continue;
    }
    // A right/decimal tab's box can itself wrap before its trailing text.
    // Moving only the following glyphs then leaves an unprintable prefix and
    // adds a second empty line. A fitting tabbed paragraph must use a prefix
    // that print can actually retain before inserting an inline page gutter.
    if (paragraph.querySelector('[data-docx-tab]') && !paragraph.querySelector('[data-note-reference]') &&
      paragraph.getBoundingClientRect().height / g.scale <= g.height - g.top - g.bottom + .5) {
      const point = view.domAtPos(line.pos()), offset = paragraphTextOffset(paragraph, point.node, point.offset);
      const prefixBottom = naturalY(paragraph.getBoundingClientRect().top) + paragraphPrefixHeight(paragraph, offset, g.scale) + g.extra + extra;
      if (!offset || prefixBottom > boundary + .5) return null;
    }
    const gap = Math.max(0, Math.ceil(((page + 1) * stride + g.top + (line.before || 0) - y) * 64) / 64);
    page++;
    if (line.bottom - line.top + (line.before || 0) + (line.after || 0) + reserve() > g.height - g.top - g.bottom + .5) return null;
    references.push(...here.map(ref => ({ id: ref.id, page })));
    let pos = line.pos();
    if (index) {
      const cut = measuredHwpPageCut(paragraph, page, lines.length, g.scale);
      if (cut && cut.head === index) {
        const start = view.posAtDOM(paragraph, 0), offset = start + cut.offset;
        if (offset > lines[index - 1].pos()) {
          pos = offset;
          if (cut.style) {
            const node = view.state.doc.nodeAt(start - 1);
            if (!node) return null;
            decorations.push(Decoration.node(start - 1, start - 1 + node.nodeSize,
              { 'data-word-cell-scale-hanging': 'true', style: cut.style }, { hwpScaleNode: node }));
            signatures.push(`scale:${start}:${cut.style}`);
          }
        }
      }
    }
    const uncollapsed = !index && pos === view.posAtDOM(paragraph, 0) - 1 ? collapsedParagraphSpace(paragraph, g.scale) : 0;
    const spacerHeight = Math.max(0, gap - uncollapsed);
    decorations.push(Decoration.widget(pos, () => {
      const spacer = document.createElement('span'); spacer.className = 'pagination-cell-gap';
      spacer.contentEditable = 'false'; spacer.setAttribute('aria-hidden', 'true');
      spacer.style.cssText = `display:block;height:${spacerHeight}px;line-height:0;pointer-events:none`;
      return spacer;
    }, { side: -1, key: `paragraph-gap-${pos}-${spacerHeight}`, ignoreSelection: true }));
    signatures.push(`paragraph:${pos}:${gap}:${spacerHeight}`); extra += gap;
  }
  return { decorations, signatures, extra, references };
}
