import { Extension } from '@tiptap/core';
import { Plugin } from '@tiptap/pm/state';
import type { Node as PMNode } from '@tiptap/pm/model';
import { Decoration, DecorationSet } from '@tiptap/pm/view';
import { parseWordParagraphBottomBorder } from './word-paragraph-border';

function bottomLine(value: unknown) {
  const border = parseWordParagraphBottomBorder(value);
  return border?.style === 'single' ? { size: border.size, space: border.space ?? 0, color: border.color ?? 'auto', paired: !!border.paired } : null;
}

function paragraphBorderEdges<T>(nodes: T[], description: (node: T) => unknown) {
  const borders = nodes.map(node => bottomLine(description(node)));
  const keys = borders.map(border => JSON.stringify(border));
  return borders.flatMap((border, i) => {
    if (!border) return [];
    const top = border.paired && keys[i] !== keys[i - 1];
    const bottom = keys[i] !== keys[i + 1];
    return top || bottom ? [{ target: nodes[i], border, top, bottom }] : [];
  });
}

const marker = 'data-word-bottom-border-layout';
const topMarker = 'data-word-top-border-layout';
export const wordBottomBorderEnd = 'data-word-bottom-border-end';
export const wordFloatingBottomBorder = 'data-word-bottom-border-floating';
const variables = (border: NonNullable<ReturnType<typeof bottomLine>>) => ({
  '--word-bottom-border-width': `${border.size / 8}pt`,
  '--word-bottom-border-space': `${border.space}pt`,
  '--word-bottom-border-color': border.color === 'auto' ? (border.paired ? '#000' : 'currentColor') : `#${border.color}`,
});
function markBottomBorder(target: HTMLElement, border: NonNullable<ReturnType<typeof bottomLine>>, top = border.paired, bottom = true) {
  if (top) target.setAttribute(topMarker, 'true');
  if (bottom) target.setAttribute(marker, 'true');
  for (const [name, value] of Object.entries(variables(border))) target.style.setProperty(name, value);
}
export function floatingBottomBorderPaint(paragraph: HTMLElement, leftInset: number) {
  const border = bottomLine(paragraph.dataset.wordParagraphBottomBorder);
  if (!border) return null;
  const properties = { ...variables(border), '--word-bottom-border-inset': `${leftInset}px` };
  return { [marker]: 'true', ...(border.paired ? { [topMarker]: 'true' } : {}), [wordFloatingBottomBorder]: 'true',
    style: Object.entries(properties).map(([key, value]) => `${key}:${value}`).join(';') };
}
export function floatingBottomBorderDimensions(paragraph: HTMLElement) {
  const border = bottomLine(paragraph.dataset.wordParagraphBottomBorder);
  return border ? { gap: border.space * 4 / 3, stroke: border.size / 8 * 4 / 3, paired: border.paired } : null;
}
export function applyFloatingBottomBorder(paragraph: HTMLElement, inset: number) {
  const border = bottomLine(paragraph.dataset.wordParagraphBottomBorder);
  if (!border) return;
  markBottomBorder(paragraph, border);
  paragraph.setAttribute(wordFloatingBottomBorder, 'true');
  paragraph.style.setProperty('--word-bottom-border-inset', `${inset}px`);
}
export function clearFloatingBottomBorders(root: HTMLElement) {
  for (const p of root.querySelectorAll<HTMLElement>(`[${wordFloatingBottomBorder}]`)) {
    p.removeAttribute(marker); p.removeAttribute(topMarker); p.removeAttribute(wordFloatingBottomBorder);
    for (const name of ['width', 'space', 'color', 'inset']) p.style.removeProperty(`--word-bottom-border-${name}`);
  }
}

/** The static tree is still in source order when group ends are determined.
 * The print fitter can subsequently move a whole group end onto a new page. */
export function layoutWordParagraphBottomBorders(root: HTMLElement) {
  const floating = !!root.querySelector('img[data-image-floating],[data-document-textbox],table[data-table-anchor]');
  const wrappedFlow = floating && !root.querySelector('[data-note-reference],table[data-table-anchor],[data-column-count]:not([data-column-count="1"])');
  if (floating && !wrappedFlow) return;
  for (const { target, border, top, bottom } of paragraphBorderEdges(Array.from(root.children), node =>
    node.matches('p,h1,h2,h3,h4,h5,h6') ? node.getAttribute('data-word-paragraph-bottom-border') : null)) {
    if (!(target instanceof HTMLElement) || (floating && (!target.textContent?.trim() || (border.paired && !(top && bottom)))) ||
        target.querySelector('img,svg,[data-note-reference],[data-docx-tab],[data-document-field],[data-page-number],[data-symbol-font],[data-word-overlap],[data-drawing-group-anchor]')) continue;
    if (floating) target.setAttribute(wordBottomBorderEnd, 'true');
    else markBottomBorder(target, border, top, bottom);
  }
}

function bottomBorderDecorations(doc: PMNode) {
  const paragraphs: { node: PMNode; offset: number }[] = [];
  doc.forEach((node, offset) => paragraphs.push({ node, offset }));
  const ends = paragraphBorderEdges(paragraphs, ({ node }) =>
    node.type.name === 'paragraph' || node.type.name === 'heading' ? node.attrs.wordParagraphBottomBorder : null);
  if (!ends.length) return DecorationSet.empty;
  let floating = false, canWrap = true;
  doc.descendants(node => {
    if (floating && !canWrap) return false;
    floating ||= !!node.attrs.floating || !!node.attrs.tableAnchor || node.type.name === 'documentTextBox';
    canWrap &&= !node.attrs.tableAnchor && node.type.name !== 'noteReference' &&
      !(node.type.name === 'columnGroup' && Number(node.attrs.count) !== 1);
  });
  if (floating && !canWrap) return DecorationSet.empty;
  return DecorationSet.create(doc, ends.flatMap(({ target: { node, offset }, border, top, bottom }) => {
    if (floating && (!node.textContent.trim() || (border.paired && !(top && bottom)))) return [];
    let complex = false;
    node.forEach(child => {
      complex ||= !child.isText && !['hardBreak', 'documentBookmark'].includes(child.type.name);
    });
    if (complex) return [];
    if (floating) return [Decoration.node(offset, offset + node.nodeSize, { [wordBottomBorderEnd]: 'true' })];
    const style = Object.entries(variables(border)).map(([key, value]) => `${key}:${value}`).join(';');
    return [Decoration.node(offset, offset + node.nodeSize, {
      ...(top ? { [topMarker]: 'true' } : {}), ...(bottom ? { [marker]: 'true' } : {}), style,
    })];
  }));
}

export const WordParagraphBottomBorderLayout = Extension.create({
  name: 'wordParagraphBottomBorderLayout',
  addProseMirrorPlugins: () => [new Plugin<DecorationSet>({
    state: { init: (_, state) => bottomBorderDecorations(state.doc),
      apply: (transaction, decorations) => transaction.docChanged ? bottomBorderDecorations(transaction.doc) : decorations },
    props: { decorations(state) { return this.getState(state); } },
  })],
});
