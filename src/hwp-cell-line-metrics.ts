import { documentScale } from './document-scale';
import { hwpWrapFingerprint, parseHwpSourceWrap } from './hwp-text-advances';
import { releaseOvercompressedCellLines } from './cell-character-scale';
import { useWindowsHwpMetrics } from './hwp/layout-platform';
import { dispatchLayoutDecorations } from './editor-layout-decorations';
import { editorLayoutResume, editorLayoutSuspended } from './editor-layout-task';
import { Extension } from '@tiptap/core';
import { Plugin, PluginKey } from '@tiptap/pm/state';
import { Decoration, DecorationSet } from '@tiptap/pm/view';
import { activeHwpCellLine, encodeHwpCellLine, hwpCellAdvance, hwpCellFontProfile, parseHwpCellLine, type HwpCellLine } from './hwp-cell-line';
import { applyHwpCellTerminal, hwpCellPrefixStyle, hwpCellTerminalLayout, unwrapHwpCellPrefixes } from './hwp-cell-terminal';

// DOCX takes the paragraph's East Asian face from the first run.
// On a continued row an extra strut from the fallback family can move
// a few characters to a different sheet. Use the same face in the view
// when the source text, cell width and split-row evidence survive.
function cellStrut(p: HTMLElement, windows: boolean, fixedSplit: boolean, splitRow: boolean) {
  // A single Korean label may have a Western fallback on the mark
  // used by the editor. Its only visible run and both imported
  // script names identify the font to use for the paragraph strut.
  if (windows && !p.dataset.hwpSourceWrap && p.dataset.hwpKoreanSerifStrut === 'true' &&
      (fixedSplit || p.closest('table')?.dataset.hwpHeaderEdge === 'true') &&
      p.matches(':is(td,th) > p[data-hwp-cell-line]')) {
    const label = p.firstElementChild as HTMLElement | null;
    if (label?.matches('span[data-hwp-latin-font]') && p.childNodes.length === 1 && !label.children.length &&
        label.style.fontFamily === '휴먼명조' && /^[가-힣 ]+$/.test(label.textContent ?? '')) return '휴먼명조';
  }
  if (!p.dataset.hwpSourceWrap || p.dataset.wordLineRule || !p.style.lineHeight.endsWith('px') ||
      !/^(?:휴먼명조|"휴먼명조"),\s*(?:"?Palatino Linotype"?|"?HY견명조"?)$/i.test(p.style.fontFamily) ||
      !p.matches('td > p[data-hwp-cell-line]') || !p.children.length ||
      p.querySelector('img,br,[data-note-reference],[data-docx-tab],[data-document-field]') ||
      [...p.childNodes].some(node => node.nodeType === Node.TEXT_NODE && node.textContent?.trim())) return;
  const wrap = parseHwpSourceWrap(p.dataset.hwpSourceWrap);
  if (!wrap || hwpWrapFingerprint(p.textContent ?? '') !== wrap.fingerprint) return;
  if (!windows) {
    const cell = p.parentElement, width = Number(cell?.getAttribute('colwidth'));
    if (!fixedSplit || !splitRow || wrap.ends.length < 2 || !wrap.cellWidth ||
        !width || Math.abs(width - wrap.cellWidth.outer) > 1 ||
        (p.firstElementChild as HTMLElement).style.fontFamily !== '휴먼명조') return;
  }
  if (wrap.ends.length < 2 && !(wrap.cellInk?.fonts.length === 1 && p.closest('table')?.dataset.hwpHeaderEdge === 'true')) return;
  // A nested example inside a split row belongs to the same page
  // sequence even if the inner table has no independent continuation.
  if (fixedSplit) return '휴먼명조';
  if (wrap.cellInk && p.closest('table')?.dataset.hwpCenteredBorders === 'continuation') {
    // This grid has a repeated header but no fixed first-page split.
    // The first authored run supplies Word's paragraph face.
    let run = p.firstElementChild as HTMLElement | null;
    while (run?.dataset.hwpCellPrefix && !run.style.fontFamily) run = run.firstElementChild as HTMLElement | null;
    const face = run?.style.fontFamily;
    if (face && wrap.cellInk.fonts.includes(face.replace(/^"|"$/g, ''))) return face;
  }
}

// At fractional Windows scaling the two faces can round their ascents
// differently. Each run then adds leading to the other side of a line
// whose paragraph already owns its full height. Keep the common baseline
// and let only the paragraph determine line spacing on plain, equal-size
// source runs in an unsplit grid. Text, glyphs and advances stay untouched.
function mixedGridStrut(p: HTMLElement, line: HwpCellLine, font: number) {
  const header = p.parentElement?.tagName === 'TH' && p.dataset.hwpKoreanSerifStrut === 'true' &&
    p.children.length === 1 && /^[가-힣 -]+$/.test(p.textContent ?? '');
  if (Math.abs(line.font - font) > .05 || !header && p.children.length < 2 ||
      !p.matches('tr[data-hwp-grid-row]:not([data-row-split="allow"]) > :is(td,th) > p[data-exact-line-height]') ||
      !p.closest('table')?.matches('[data-hwp-centered-borders="true"],[data-hwp-centered-borders="continuation"]') ||
      p.childNodes.length !== p.children.length ||
      line.authoredTerminal && hwpWrapFingerprint(p.textContent ?? '') !== line.authoredTerminal.text) return false;
  let korean = false, western = false;
  for (const span of p.querySelectorAll('*')) {
    if (!(span instanceof HTMLSpanElement)) return false;
    // ProseMirror can place its line prefix inside or around a mark.
    // It has its own advance and is not a new font run.
    if (span.hasAttribute('data-hwp-cell-prefix')) continue;
    if (span.style.verticalAlign || span.style.lineHeight) return false;
    if (span.style.fontFamily === '휴먼명조' && span.hasAttribute('data-hwp-latin-font')) korean = true;
    else if (span.style.fontFamily.replace(/^"|"$/g, '') === 'Palatino Linotype') western = true;
    else return false;
  }
  return korean && (western || header);
}

export function matchHwpCellStruts(root: HTMLElement) {
  const windows = useWindowsHwpMetrics();
  const selector = windows
    ? 'table:is([data-hwp-table-continuation],[data-hwp-centered-borders="continuation"]) td > p[data-hwp-cell-line][data-hwp-source-wrap],' +
      'table[data-hwp-header-edge="true"] :is(td,th) > p[data-hwp-cell-line][data-hwp-korean-serif-strut]'
    : 'table[data-hwp-table-continuation] tr[data-hwp-split-row-minimum] > td > p[data-hwp-cell-line][data-hwp-source-wrap]';
  for (const p of root.querySelectorAll<HTMLParagraphElement>(selector)) {
    const continued = windows ? !!p.closest('table[data-hwp-table-continuation]') : !!p.closest('table')?.dataset.hwpTableContinuation;
    const family = cellStrut(p, windows, continued, !!p.parentElement?.parentElement?.hasAttribute('data-hwp-split-row-minimum'));
    if (family) p.style.fontFamily = family;
  }
}

export function hwpCellHasMultipleLines(p: HTMLElement, range = document.createRange()): boolean {
  if (p.querySelector('br:not(.ProseMirror-trailingBreak)')) return true;
  const seen = new Map<string, number>();
  let top: number | undefined, bottom = 0;
  const walker = document.createTreeWalker(p, NodeFilter.SHOW_TEXT);
  while (walker.nextNode()) {
    if (!walker.currentNode.textContent?.trim()) continue;
    const style = getComputedStyle(walker.currentNode.parentElement!);
    range.selectNodeContents(walker.currentNode);
    for (const rect of range.getClientRects()) if (rect.width > .1 && rect.height > 1) {
      // A computed shorthand can be empty for two different font faces.
      // Their tops can differ on a single shared baseline.
      const font = `${style.fontFamily}:${style.fontSize}:${style.fontStyle}:${style.fontWeight}:${rect.height}`;
      const previous = seen.get(font);
      if (previous !== undefined && Math.abs(rect.top - previous) > .75) return true;
      seen.set(font, rect.top);
      // Small and large runs share a baseline but have different glyph tops.
      // Their overlapping boxes are one line; a wrapped run of the same font
      // is identified above even before a previously compact strut expands.
      if (top !== undefined && Math.min(bottom, rect.bottom) - Math.max(top, rect.top) <= Math.min(bottom - top, rect.height) * .4) return true;
      top = Math.min(top ?? rect.top, rect.top); bottom = Math.max(bottom, rect.bottom);
    }
  }
  return false;
}
function viewHeight(p: HTMLElement, line: HwpCellLine, font: number, mixedGrowth: boolean, range: Range): number {
  const advance = hwpCellAdvance(line, font);
  // Inline objects must be allowed their full line budget. Mixed-size text
  // runs may still share a single baseline and retain its terminal height.
  const simple = !p.querySelector('img:not(.ProseMirror-separator),sub,sup,[data-note-reference],[data-word-overlap],[data-page-number]');
  return simple && !mixedGrowth && !hwpCellHasMultipleLines(p, range) ? Math.min(advance, line.end * font / line.font)
    : line.rule === 'Fixed' ? advance : Math.max(advance, font);
}
// A right-aligned HWP label can have a separate trailing run of
// spaces outside the text area. Keep the characters for editing and
// DOCX, but align the visible end. Never fold an interior blank field.
function rightLabelPadding(p: HTMLElement) {
  if (p.style.textAlign !== 'right') return false;
  const value = p.textContent ?? '';
  const padding = p.dataset.hwpSourceSpaces === 'true' && /^\S+(?: \S+)* +$/u.test(value) &&
    /^ +$/.test(p.lastElementChild?.textContent ?? '');
  // For narrow decimal cells and Windows thousands, break-spaces can wrap only the
  // trailing pad of a compressed number. Discard its advance, keeping
  // the source character. Digits must still wrap in an edited cell.
  if (!padding) {
    if (!/^[+-]?\d+\.\d+ $/.test(value) && (!/^[+-]?\d{1,3}(?:,\d{3})+(?:\.\d+)? $/.test(value) || !useWindowsHwpMetrics())) return false;
    const run = p.firstElementChild as HTMLElement | null;
    const scale = Number(run?.style.getPropertyValue('--word-character-scale'));
    if (!(scale > 0 && scale < 100) || run?.textContent !== value) return false;
  }
  return !p.querySelector('br,img,svg,u,s,mark,[data-docx-tab],[data-note-reference],[data-document-field]');
}

// Only reuse measurements inside one print job. Replacing a row, editing
// a cell or changing its width must trigger a fresh terminal measurement.
export type HwpPrintCellCache = WeakMap<HTMLElement, {
  parent: HTMLElement; cell: string | null; html: string; width: number; height: number;
}>;
export function layoutHwpCellLines(root: HTMLElement, cache?: HwpPrintCellCache) {
  const windows = useWindowsHwpMetrics();
  const paragraphs = [...(root.matches('[data-hwp-cell-line]') ? [root] : []), ...root.querySelectorAll<HTMLElement>('[data-hwp-cell-line]')];
  const cells: { p: HTMLElement; parent: HTMLElement; line: HwpCellLine; font: number; mixedGrowth: boolean;
    advance: number; end: number }[] = [];
  for (const p of paragraphs) {
    const parent = p.closest<HTMLElement>('td,th');
    if (!parent) continue;
    const last = cache?.get(p);
    if (last && parent === last.parent && last.cell === parent.getAttribute('style') &&
        last.html === p.outerHTML && document.fonts.status === 'loaded') {
      const box = p.getBoundingClientRect();
      if (box.width === last.width && box.height === last.height) continue;
    }
    const line = parseHwpCellLine(p.dataset.hwpCellLine);
    if (!line) continue;
    unwrapHwpCellPrefixes(p);
    if (rightLabelPadding(p)) p.style.whiteSpace = 'normal';
    delete p.dataset.hwpCellTerminal; delete p.dataset.hwpCellAdvance; delete p.dataset.hwpCellEnd;
    const inherited = p.dataset.hwpCellSourceSize || p.style.fontSize;
    if (!p.dataset.hwpCellSourceSize) p.dataset.hwpCellSourceSize = inherited;
    const content = [], walker = document.createTreeWalker(p, NodeFilter.SHOW_TEXT);
    while (walker.nextNode()) if (walker.currentNode.textContent?.length && !walker.currentNode.parentElement?.closest('.pagination-gap,.pagination-cell-gap,[data-flow-widget]')) {
      let parent = walker.currentNode.parentElement, size = inherited;
      while (parent && parent !== p) { if (parent.style.fontSize) { size = parent.style.fontSize; break; } parent = parent.parentElement; }
      content.push({ type: 'text', text: walker.currentNode.textContent, marks: [{ type: 'textStyle', attrs: { fontSize: size } }] });
    }
    const profile = hwpCellFontProfile({ attrs: { paragraphSize: inherited }, content }, line), { font } = profile;
    p.toggleAttribute('data-hwp-grid-strut', windows && profile.uniform && mixedGridStrut(p, line, font));
    p.style.fontSize = `${profile.uniform ? font : profile.inherited}px`;
    const advance = hwpCellAdvance(line, font), end = Math.min(advance, line.end * font / line.font);
    p.style.lineHeight = `${end}px`;
    p.style.setProperty('--exact-line-height', `${end}px`);
    cells.push({ p, parent, line, font, advance, end, mixedGrowth: !profile.uniform && font > line.font + .05 });
  }

  // Style the whole grid in phases. Interleaving each line-height write
  // with its glyph rectangles forces Chromium to reflow the same table
  // once per paragraph. Each terminal belongs to a distinct paragraph.
  // Chromium maintains every live Range when splitting or joining text.
  // Reuse one scratch range per pass, resetting both endpoints in each cell.
  const range = document.createRange();
  const heights = cells.map(({ p, line, font, mixedGrowth, advance }) =>
    p.dataset.hwpCellContinuation || p.dataset.hwpCellFullLine ? advance : viewHeight(p, line, font, mixedGrowth, range));
  cells.forEach(({ p, end }, i) => {
    if (heights[i] === end) return;
    p.style.lineHeight = heights[i] + 'px';
    p.style.setProperty('--exact-line-height', heights[i] + 'px');
  });
  const terminals = cells.map(({ p, mixedGrowth, font, advance, end }) =>
    !p.dataset.hwpCellFullLine && !mixedGrowth && hwpCellTerminalLayout(p, font, advance, end, range));
  cells.forEach(({ p, advance, end }, i) => {
    const terminal = terminals[i];
    if (terminal) applyHwpCellTerminal(p, terminal, advance, end, range);
  });
  if (!cache) return;
  for (const { p, parent } of cells) {
    if (document.fonts.status === 'loaded' && !parent.querySelector('img,[data-docx-tab],[data-page-number]')) {
      const { width, height } = p.getBoundingClientRect();
      cache.set(p, { parent, cell: parent.getAttribute('style'), html: p.outerHTML, width, height });
    } else cache.delete(p);
  }
}
// The layout grid is recorded to tenths of a pixel in HWP and to
// twentieths of a point in DOCX.
export const terminalTolerance = .12;

export function cellLineInk(p: HTMLElement, box: DOMRect, range: Range, scale = 1) {
  range.selectNodeContents(p);
  return [...range.getClientRects()].filter(rect => rect.width > .1 && rect.height > 1)
    .map(rect => [(rect.left - box.left) / scale, (rect.top - box.top) / scale,
      (rect.right - box.left) / scale, (rect.bottom - box.top) / scale]);
}

// A mixed-font strut can add a fraction of a pixel to each row of a long
// table. Only remove that leading if the original text still fits on one
// baseline. The live editor cannot run the print copy's destructive trial.
export function measureHwpTerminal(p: HTMLElement, line: HwpCellLine, range: Range, live = false) {
  const proof = line.authoredTerminal;
  if (!proof || live && proof.middle) return;
  const cell = p.parentElement, row = cell?.parentElement;
  const active = live && p.dataset.hwpEditorTerminal === 'true';
  if (!(cell instanceof HTMLTableCellElement) || cell.tagName !== 'TD' || cell.rowSpan !== 1 ||
      cell.children.length !== 1 || !(row instanceof HTMLTableRowElement) || row.querySelector('th') ||
      (p.style.height && !active) ||
      p.querySelector('a,br,img,svg,sub,sup,[data-docx-tab],[data-page-number],[data-note-reference],[data-hwp-cell-prefix]') ||
      hwpWrapFingerprint(p.textContent ?? '') !== proof.text) return;
  const alignment = getComputedStyle(cell).verticalAlign, centered = alignment === 'middle';
  if ((alignment !== 'top' && !centered) || centered !== !!proof.middle ||
      Math.abs(parseFloat(getComputedStyle(p).lineHeight) - line.end) > terminalTolerance) return;
  // A paragraph's character scaling can include scaleX. Read the
  // document zoom from the cell, which has the same scale on both axes.
  const scale = live ? documentScale(cell) : 1, size = cell.getBoundingClientRect();
  const width = size.width / scale, minimum = proof.row;
  if (Math.abs(width - proof.width) > 1 ||
      (!active && p.getBoundingClientRect().height / scale <= line.end + terminalTolerance)) return;
  const ink = cellLineInk(p, size, range, scale);
  if (!ink.length || ink.some(r => Math.max(r[1], ink[0][1]) >= Math.min(r[3], ink[0][3]))) return;
  // Restrict editor decorations to top-aligned cells with a guaranteed
  // minimum. The baseline then stays fixed even if adjacent cells shrink.
  if (live && (!row.style.height.endsWith('px') || parseFloat(row.style.height) < minimum - terminalTolerance ||
      size.height / scale < minimum - terminalTolerance ||
      ink.some(r => r[0] < -.5 || r[1] < -.5 || r[2] > width + .5 || r[3] > minimum - .5))) return;
  return { cell, end: line.end, row, minimum, ink, centered };
}

const key = new PluginKey('hwpCellLineMetrics');
export const HwpCellLineMetrics = Extension.create({
  name: 'hwpCellLineMetrics',
  addGlobalAttributes: () => [{ types: ['paragraph', 'heading'], attributes: {
    hwpCellLine: { default: null,
      parseHTML: el => { const line = parseHwpCellLine(el.dataset.hwpCellLine || el.style.getPropertyValue('--hwp-cell-line')); return line ? encodeHwpCellLine(line) : null; },
      renderHTML: attrs => {
        const line = activeHwpCellLine(attrs);
        return line ? {
          'data-hwp-cell-line': encodeHwpCellLine(line),
          // The live line decoration changes font-size after an edit.
          'data-hwp-cell-authored-size': attrs.paragraphSize,
        } : {};
      },
    },
  } }],
  addProseMirrorPlugins: () => [new Plugin({
    key,
    state: { init: () => DecorationSet.empty, apply: (tr, old) => {
      const next = tr.getMeta(key);
      if (next) return next;
      if (!tr.docChanged) return old;
      const mapped = old.map(tr.mapping, tr.doc);
      const fixed = mapped.find(undefined, undefined, spec => spec.terminalOwner);
      return mapped.remove(fixed.filter(d => tr.doc.nodeAt(d.from) !== d.spec.terminalOwner));
    } },
    props: { decorations: state => key.getState(state) },
    view(view) {
      let frame = 0, signature = '', lastDocument = view.state.doc;
      // Other planners dispatch transactions during the same animation frame.
      // Keep the pending callback: cancelling it on every update can postpone
      // cell metrics indefinitely in documents with floating drawings.
      const schedule = () => { if (frame || editorLayoutSuspended()) return; frame = requestAnimationFrame(() => { frame = 0;
        if (editorLayoutSuspended() || !view.dom.isConnected || view.composing) return;
        if (releaseOvercompressedCellLines(view)) return;
        const decorations: Decoration[] = [], values: string[] = [];
        const range = document.createRange();
        const windows = useWindowsHwpMetrics();
        view.state.doc.descendants((node, pos) => {
          const line = activeHwpCellLine(node.attrs);
          if (!line) return;
          const dom = view.nodeDOM(pos);
          if (!(dom instanceof HTMLElement) || !dom.closest('td,th')) return;
          const profile = hwpCellFontProfile(node.toJSON(), line), { font } = profile;
          const advance = hwpCellAdvance(line, font), end = Math.min(advance, line.end * font / line.font);
          let face: string | undefined, fixedSplit = false;
          if (windows ? dom.dataset.hwpKoreanSerifStrut || dom.dataset.hwpSourceWrap :
              dom.dataset.hwpSourceWrap?.includes('"cellWidth"')) {
            // The live table view keeps the continuation witness on the
            // model. It need not serialize its cell hashes on every frame.
            const position = view.state.doc.resolve(pos);
            let depth = position.depth;
            while (depth > 0 && !position.node(depth).attrs.hwpTableContinuation) depth--;
            fixedSplit = depth > 0;
            const splitRow = depth > 0 && depth < position.depth && !!position.node(depth + 1).attrs.hwpSplitRowMinimum;
            face = cellStrut(dom, windows, fixedSplit, splitRow);
          }
          const terminal = (profile.uniform || font <= line.font + .05) && hwpCellTerminalLayout(dom, font, advance, end, range, fixedSplit);
          const height = terminal ? end : viewHeight(dom, line, font, !profile.uniform && font > line.font + .05, range);
          const attributes: Record<string, string> = { style: `font-size:${profile.uniform ? font : profile.inherited}px;line-height:${height}px;--exact-line-height:${height}px` };

          if (face) {
            if (face === '휴먼명조') attributes['data-hwp-cell-serif'] = 'true';
            else {
              attributes['data-hwp-cell-strut'] = 'true';
              attributes.style += ';--hwp-cell-strut:' + face;
            }
          }
          const gridStrut = windows && profile.uniform && mixedGridStrut(dom, line, font);
          if (gridStrut) attributes['data-hwp-grid-strut'] = 'true';
          if (rightLabelPadding(dom)) attributes.style += ';white-space:normal';
          const fixed = !terminal && !!line.authoredTerminal && Math.abs(height - line.end) <= terminalTolerance &&
            !!measureHwpTerminal(dom, line, range, true);
          if (fixed) {
            attributes['data-hwp-editor-terminal'] = 'true';
            attributes.style += ';height:' + line.end + 'px';
          }
          if (terminal) Object.assign(attributes, { 'data-hwp-cell-terminal': 'true', 'data-hwp-cell-advance': String(advance), 'data-hwp-cell-end': String(end) });
          decorations.push(Decoration.node(pos, pos + node.nodeSize, attributes, fixed ? { terminalOwner: node } : undefined));
          // A restoration can re-wrap a paragraph while the previous prefix
          // still raises part of the new last line. Such a run looks like a
          // separate line in the live Range. Use the boundary measured in
          // the undecorated clone, only for its verified advance projection.
          const measured = Number(dom.dataset.hwpMeasuredTerminal);
          const prefixEnd = !terminal ? pos + 1 :
            measured > 0 && measured < node.content.size && Number.isInteger(measured)
              ? pos + 1 + measured : view.posAtDOM(terminal.node, terminal.offset);
          if (terminal && prefixEnd > pos + 1) decorations.push(Decoration.inline(pos + 1, prefixEnd,
            { 'data-hwp-cell-prefix': 'true', style: hwpCellPrefixStyle(advance, end) }));
          values.push(`${pos}:${font}:${height}:${face || ''}:${prefixEnd}:${terminal ? terminal.shift : ''}:${fixed}:${gridStrut}`);
        });
        const next = values.join(',');
        if (next !== signature || lastDocument !== view.state.doc) {
          signature = next; lastDocument = view.state.doc;
          dispatchLayoutDecorations(view, key, DecorationSet.create(view.state.doc, decorations));
        }
      }); };
      const resize = new ResizeObserver(schedule); resize.observe(view.dom);
      document.fonts.addEventListener('loadingdone', schedule);
      document.addEventListener(editorLayoutResume, schedule);
      schedule();
      return { update: schedule, destroy() {
        cancelAnimationFrame(frame);
        resize.disconnect();
        document.fonts.removeEventListener('loadingdone', schedule);
        document.removeEventListener(editorLayoutResume, schedule);
      } };
    },
  })],
});
