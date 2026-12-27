import { useWindowsHwpMetrics } from './hwp/layout-platform';
import { paperInset } from './paper-inset';
import { Extension } from '@tiptap/core';
import { Plugin } from '@tiptap/pm/state';
import { layoutTabs } from './document-tabs';
import { layoutWordLines } from './word-line-metrics';
import { layoutHwpBodyLines } from './hwp-body-line-metrics';
import { documentScale } from './document-scale';
import { parseHwpBodyLine } from './hwp-body-line';
import { measureHwpColumnEnd } from './hwp-column-end';
import { applySourceColumnEnd, measureSourceColumnEnd, restoreSourceColumnEnd } from './hwp-column-source-layout';

const keptTables = new WeakMap<HTMLElement, { breakBefore: string; paddingTop: string }>();
/** Static print fragments can carry layout styles directly. Live paragraphs
 * use a ProseMirror decoration to keep their HTML and selection intact. */
function layoutHwpColumnEnds(group: HTMLElement, scale: number, bottom: number) {
  for (const p of group.querySelectorAll<HTMLElement>(':scope > p[data-hwp-column-end-source]')) {
    restoreSourceColumnEnd(p);
    delete p.dataset.hwpColumnEnd;
    p.style.removeProperty('--hwp-column-em');
    p.style.removeProperty('--hwp-column-height');
    const line = parseHwpBodyLine(p.dataset.hwpBodyLine);
    if (line?.align !== 'column-end') continue;
    const ordinary = measureHwpColumnEnd(p, line, scale);
    const source = measureSourceColumnEnd(p, line, scale, bottom, ordinary);
    const height = source?.height ?? ordinary;
    if (height === null) continue;
    p.dataset.hwpColumnEnd = 'true';
    p.style.setProperty('--hwp-column-em', `${line.font}px`);
    p.style.setProperty('--hwp-column-height', `${height}px`);
    if (source) applySourceColumnEnd(p, source);
  }
}

/** A rounded collapsed border is not overflowing column content. */
export function columnGroupFits(group: HTMLElement): boolean {
  const right = group.getBoundingClientRect().right;
  return [...group.children].every(child => [...child.getClientRects()].every(rect => {
    if (rect.right <= right + .5) return true;
    if (!(child instanceof HTMLTableElement) || getComputedStyle(child).borderCollapse !== 'collapse' || !/^\d+(?:\.\d+)?px$/.test(child.style.width)) return false;
    const nominal = parseFloat(child.style.width), actual = child.getBoundingClientRect().width;
    // The fixed grid can acquire one extra pixel from collapsed half borders.
    // Require both the nominal grid and its inline content to remain in bounds.
    if (actual - nominal < 0 || actual - nominal > 1.01 || rect.left + nominal > right + .5) return false;
    for (const atom of child.querySelectorAll('img,svg')) if (atom.getBoundingClientRect().right > right + .5) return false;
    const walker = document.createTreeWalker(child, NodeFilter.SHOW_TEXT);
    while (walker.nextNode()) {
      if (!walker.currentNode.textContent?.trim()) continue;
      const range = document.createRange(); range.selectNodeContents(walker.currentNode);
      if ([...range.getClientRects()].some(r => r.width > .1 && r.right > right + .5)) return false;
    }
    return true;
  }));
}

function keepTablesOnColumnPage(group: HTMLElement, cap: number, scale: number) {
  const count = Number(group.dataset.columnCount) || 1, box = group.getBoundingClientRect();
  const gap = parseFloat(getComputedStyle(group).columnGap) || 0;
  const pitch = (box.width / scale + gap) / count;
  for (const child of [...group.children] as HTMLElement[]) {
    if (!child.matches('table,.tableWrapper')) continue;
    const fragments = [...child.getClientRects()].filter(rect => rect.height > .5);
    const first = fragments[0]; if (!first || fragments.length < 2) continue;
    const column = Math.round((first.left - box.left) / scale / pitch);
    const crossesPage = fragments.some(rect => rect.top > first.top + cap * scale / 2);
    const flowHeight = fragments.reduce((sum, rect) => sum + rect.height / scale, 0);
    // Print starts a table on a fresh sheet when it cannot finish in the last
    // column. Match that decision for tables which fit one full column row;
    // truly multi-page tables retain their ordinary continuation behavior.
    if (column !== count - 1 || !crossesPage || flowHeight > cap * count + .5) continue;
    keptTables.set(child, { breakBefore: child.style.breakBefore, paddingTop: child.style.paddingTop });
    child.style.breakBefore = 'column';
    const moved = child.getClientRects()[0];
    // A break coalesces with an automatic break when the preceding column is
    // already full. In that case reserve the last column before the table.
    if (moved && moved.top < first.top + cap * scale / 2 && child.classList.contains('tableWrapper')) child.style.paddingTop = `${cap}px`;
  }
}

/** A column row is a paper's text area. Its gap includes the bottom margin,
 * the paper gap and the following top margin. A view-only spanning prefix
 * reserves text already above a continuous section on the first sheet. */
export function layoutColumns(root: HTMLElement, bottom?: number, referenceDensity = false) {
  for (const group of root.querySelectorAll<HTMLElement>('[data-column-count]')) {
    for (const child of [...group.children] as HTMLElement[]) if (keptTables.has(child)) {
      const previous = keptTables.get(child)!;
      child.style.breakBefore = previous.breakBefore; child.style.paddingTop = previous.paddingTop; keptTables.delete(child);
    }
    // Prefer the bundled Hangul advances to Batang only for the HY serif
    // fallback on Windows. Native HY, other scripts and other OSes keep
    // their normal font choices. Tag only the current layout tree.
    group.toggleAttribute('data-hwp-windows-hy', group.dataset.columnCount === '2' && useWindowsHwpMetrics() &&
      !!group.querySelector(`:scope > p [data-hwp-latin-font^='["HY신명조",']`));
    if (Number(group.dataset.columnCount) === 1) {
      // CSS column-count:1 still creates a multicol container. Forced column
      // breaks then create columns to the right, even with automatic height.
      // One-column sections use ordinary vertical flow and page gaps instead.
      group.style.columnCount = 'auto';
      for (const property of ['column-height', 'column-wrap', 'row-gap', '--column-prefix', 'margin-top', 'height']) group.style.removeProperty(property);
      continue;
    }
    group.style.columnCount = group.dataset.columnCount!;
    const sheet = group.closest<HTMLElement>('[data-page-height]');
    const scale = documentScale(group);
    const height = Number(sheet?.dataset.pageHeight) || 1122.52;
    const top = paperInset(sheet?.dataset.margin, 96), marginBottom = paperInset(sheet?.dataset.bottomMargin, top);
    const usable = Math.max(1, height - top - marginBottom), stride = height + 24;
    const oldOffset = -(parseFloat(group.style.marginTop) || 0);
    const previous = group.previousElementSibling;
    const newPage = previous?.matches('.page-break,.section-break') &&
      previous.getBoundingClientRect().height / scale > .5;
    const origin = sheet?.getBoundingClientRect().top || 0;
    const naturalTop = (group.getBoundingClientRect().top - origin) / scale + oldOffset;
    let prefix = bottom === undefined ? Math.max(0, ((naturalTop - top) % stride + stride) % stride) : 0;
    // Browser subpixel rounding at the page start must not turn -0.01px
    // into an entire page's spanning prefix.
    if (prefix < .5 || stride - prefix < .5) prefix = 0;
    const cap = bottom === undefined ? usable : Math.max(1, (bottom - group.getBoundingClientRect().top) / scale);
    if (CSS.supports('column-wrap', 'wrap')) {
      group.style.setProperty('column-height', `${cap}px`);
      group.style.setProperty('column-wrap', bottom === undefined ? 'wrap' : 'nowrap');
      group.style.rowGap = `${top + marginBottom + 24}px`;
      // An explicit page break can leave a small physical offset from
      // the preceding flow. Correct the origin without reserving it as
      // text on the new sheet.
      group.style.setProperty('--column-prefix', `${newPage ? 0 : prefix}px`);
      group.style.marginTop = prefix ? `${-prefix}px` : '0px';
      group.style.removeProperty('height');
      if (bottom !== undefined) layoutHwpColumnEnds(group, scale, bottom);
      if (bottom === undefined) keepTablesOnColumnPage(group, cap, scale);
      // column-height preserves fragment geometry even when the outside box is
      // trimmed to the final row's actual content (balanced or unbalanced).
      const rect = group.getBoundingClientRect();
      const extent = Math.max(prefix, ...[...group.children].flatMap(child => [...child.getClientRects()].map(r => (r.bottom - rect.top) / scale)));
      group.style.height = `${Math.max(1, extent)}px`;
    } else {
      const count = Number(group.dataset.columnCount) || 1, gap = Number(group.dataset.columnSpace) || 0;
      const measure = document.createElement('div'); measure.className = 'tiptap column-measure';
      Object.assign(measure.style, { position: 'absolute', visibility: 'hidden', left: '-100000px', top: '0', width: `${(group.clientWidth - gap * (count - 1)) / count}px`, padding: '0', minHeight: '0' });
      measure.innerHTML = group.innerHTML; document.body.append(measure); layoutWordLines(measure, referenceDensity); layoutHwpBodyLines(measure); layoutTabs(measure);
      const natural = Math.ceil(measure.getBoundingClientRect().height); measure.remove();
      group.style.height = `${Math.min(natural || 1, cap)}px`;
    }
  }
}

export const ColumnLayout = Extension.create({
  name: 'columnLayout',
  addProseMirrorPlugins() {
    return [new Plugin({ view(view) {
      let frame = 0;
      const calculate = () => { cancelAnimationFrame(frame); frame = requestAnimationFrame(() => { if (!view.composing) layoutColumns(view.dom); }); };
      const observer = new ResizeObserver(calculate); observer.observe(view.dom); calculate();
      document.fonts.addEventListener('loadingdone', calculate);
      return { update: calculate, destroy() { cancelAnimationFrame(frame); observer.disconnect(); document.fonts.removeEventListener('loadingdone', calculate); } };
    } })];
  },
});
