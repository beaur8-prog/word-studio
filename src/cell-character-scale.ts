import { Extension } from '@tiptap/core';
import type { Node as ProseMirrorNode } from '@tiptap/pm/model';
import { Plugin, PluginKey } from '@tiptap/pm/state';
import { Decoration, DecorationSet } from '@tiptap/pm/view';
import { characterScaleProperty, parseCharacterScale } from './character-scale';

import { hwpWrapFingerprint, normalizeHwpWrapText, parseHwpSourceWrap } from './hwp-text-advances';

const inlineTags = new Set(['SPAN', 'STRONG', 'B', 'EM', 'I', 'U', 'S', 'DEL', 'MARK']);
const inlineMarks = new Set(['textStyle', 'bold', 'italic', 'underline', 'strike', 'highlight']);
const excludedCharacter = /[\t\r\n\p{Bidi_Control}\u0590-\u08ff\ufb1d-\ufeff]/u;

function uniformScale(scales: number[]): number | null {
  const scale = scales[0];
  return scale >= 50 && scale <= 200 && scale !== 100 && scales.every(value => value === scale) ? scale : null;
}

function hangingIndent(left: number, right: string, first: string): number | null {
  const indent = parseFloat(first) || 0;
  if (parseFloat(right)) return null;
  if (!left && !indent) return 0;
  // A fully hanging first line starts at the cell's unindented text edge.
  // Only pixel lengths are comparable to the model's left indent.
  return Number.isFinite(left) && left > 0 && first.endsWith('px') &&
    indent < 0 && Math.abs(left + indent) < .05 ? left : null;
}

export function cellCharacterScaleDimensions(scale: number, hanging = 0, justifiedRuns = false,
  indentProperty: 'text-indent' | '--word-cell-scale-indent' = 'text-indent') {
  // Lay out against the width that the scaled glyphs actually have available.
  // The painted box then fits the original cell without changing the strut.
  const factor = scale / 100;
  const percent = `${100 / factor}%`;
  const width = justifiedRuns ? `calc(${percent} + var(--hwp-cell-run-extra, 0px))` : percent;
  const horizontal = hanging ? `width:calc(${width} - ${hanging / factor}px);${indentProperty}:${-hanging / factor}px` : `width:${width}`;
  return `${horizontal};transform:scaleX(${factor});transform-origin:left center`;
}

export function authoredCellParagraphScale(paragraph: HTMLParagraphElement, preserveHardBreak = false): number | null {
  if (paragraph.matches('[data-paragraph-border-box],[data-word-paragraph-bottom-border],[data-word-paragraph-reflection]')) return null;

  const scales: number[] = [];
  const contents = document.createTreeWalker(paragraph, NodeFilter.SHOW_TEXT | NodeFilter.SHOW_ELEMENT);
  while (contents.nextNode()) {
    const child = contents.currentNode;
    if (child instanceof HTMLElement) {
      if (preserveHardBreak && child instanceof HTMLBRElement) continue;
      if (!inlineTags.has(child.tagName) || child.hasAttribute('data-word-reflection')) return null;
      continue;
    }
    if (excludedCharacter.test(child.textContent || '')) return null;
    let parent = child.parentElement;
    let scale: number | null = null;
    while (parent && parent !== paragraph) {
      scale = parseCharacterScale(parent.style.getPropertyValue(characterScaleProperty));
      if (scale !== null) break;
      parent = parent.parentElement;
    }
    if (scale === null || scale === 100) return null;
    scales.push(scale);
  }
  return uniformScale(scales);
}

function sourceHangingScale(value: unknown, text: string, width: number, indent: number | null, scale: number | null) {
  const proof = parseHwpSourceWrap(value);
  const line = proof?.scaledCellLine;
  const runs = proof?.authoredCellRuns;
  const hanging = runs ? -runs.indent : line?.hanging;
  if (hanging === undefined || !proof?.cellWidth || proof.ends.length !== 1 || indent === null || scale === null ||
      scale !== (runs?.scale ?? line?.scale) || Math.abs(indent - hanging) > .1 ||
      !Number.isFinite(width) || Math.abs(width - proof.cellWidth.outer) > .75 ||
      normalizeHwpWrapText(text).length !== proof.ends[0] || hwpWrapFingerprint(text) !== proof.fingerprint) return;
  return { scale, hanging: indent, justifiedRuns: !!runs };
}

// A source hard break occupies one model position but has no painted width.
function measuredBreakScale(value: unknown, text: string, width: number, indent: number | null, scale: number | null) {
  const proof = parseHwpSourceWrap(value);
  const line = proof?.scaledCellLine;
  const parts = text.split('\n');
  if (!line?.hanging || !proof?.cellWidth || parts.length !== 2 || proof.ends.length !== 2 ||
      normalizeHwpWrapText(parts[0]).length !== proof.ends[0] || normalizeHwpWrapText(text).length !== proof.ends[1] ||
      hwpWrapFingerprint(text) !== proof.fingerprint || scale !== line.scale || indent === null ||
      Math.abs(indent - line.hanging) > .1 || !Number.isFinite(width) || Math.abs(width - proof.cellWidth.outer) > .75) return;
  return { scale, hanging: indent };
}

function hasExplicitGrid(table: HTMLTableElement) {
  const columns = [...table.querySelectorAll<HTMLTableColElement>(':scope > colgroup > col')];
  return columns.length > 0 && columns.every(column =>
    column.style.width.endsWith('px') && parseFloat(column.style.width) > 0);
}

export function layoutCellCharacterScale(root: HTMLElement) {
  // An explicit table width keeps its grid even when Word's saved layout is
  // autofit. A different cell's span does not change this cell's column.
  for (const cell of root.querySelectorAll<HTMLTableCellElement>('td')) {
    if (!cell.closest('tr') || !cell.children.length ||
        !cell.querySelector(`span[style*="${characterScaleProperty}"]`) ||
        ![...cell.children].every(child => child instanceof HTMLParagraphElement)) continue;
    const table = cell.closest('table');
    if (!table || table.dataset.wordTableWidthAuto === 'true') continue;
    const owner = table.parentElement?.closest<HTMLTableCellElement>('td,th');
    if (owner ? owner.tagName !== 'TD' || owner.rowSpan !== 1 || owner.colSpan !== 1 ||
      !!table.dataset.cellTablePosition || !!table.dataset.tableAnchor : cell.colSpan !== 1) continue;
    const paragraphs = [...cell.children] as HTMLParagraphElement[];
    if ((owner || paragraphs.length > 1) && !hasExplicitGrid(table)) continue;
    // Each independent paragraph wraps against the same cell width. Require
    // a uniform authored scale throughout a cell with several paragraphs.
    const indents = paragraphs.map(({ style }) => {
      const left = style.marginLeft;
      if (parseFloat(left) && !left.endsWith('px')) return null;
      return hangingIndent(parseFloat(left) || 0, style.marginRight, style.textIndent);
    });
    const first = paragraphs[0];
    if (!owner && paragraphs.length === 1 && first.dataset.hwpSourceWrap?.includes('"scaledCellLine"') &&
        first.querySelector('br') && hasExplicitGrid(table)) {
      const copy = first.cloneNode(true) as HTMLParagraphElement;
      for (const br of copy.querySelectorAll('br')) br.replaceWith('\n');
      const measured = measuredBreakScale(first.dataset.hwpSourceWrap, copy.textContent || '', Number(cell.getAttribute('colwidth')),
        indents[0], authoredCellParagraphScale(first, true));
      if (measured) first.style.cssText += ';' + cellCharacterScaleDimensions(measured.scale, measured.hanging);
    }
    if (cell.rowSpan !== 1) continue;
    if (!owner && paragraphs.length > 1) {
      paragraphs.forEach((p, i) => {
        if (!/"(?:scaledCellLine|authoredCellRuns)"/.test(p.dataset.hwpSourceWrap ?? '')) return;
        const measured = sourceHangingScale(p.dataset.hwpSourceWrap, p.textContent || '', Number(cell.getAttribute('colwidth')),
          indents[i], authoredCellParagraphScale(p));
        if (measured) p.style.cssText += ';' + cellCharacterScaleDimensions(measured.scale, measured.hanging, measured.justifiedRuns);
      });
    }
    if (indents.some(indent => indent === null)) continue;
    const hanging = indents.find(indent => indent) || 0;
    if (hanging && (owner || paragraphs.length !== 1 || !hasExplicitGrid(table))) continue;
    const scale = uniformScale(paragraphs.map(paragraph => authoredCellParagraphScale(paragraph) ?? 0));
    if (scale !== null && (!hanging || scale < 100)) {
      for (const paragraph of paragraphs) paragraph.style.cssText += ';' + cellCharacterScaleDimensions(scale, hanging);
    }
  }
}

function nodeScale(paragraph: ProseMirrorNode, preserveHardBreak = false): number | null {
  const attrs = paragraph.attrs;
  if (attrs.paragraphBorderBox || attrs.wordParagraphBottomBorder || attrs.wordParagraphReflection) return null;
  const scales: number[] = [];
  for (let index = 0; index < paragraph.childCount; index++) {
    const child = paragraph.child(index);
    if (preserveHardBreak && child.type.name === 'hardBreak') continue;
    if (!child.isText || excludedCharacter.test(child.text || '') || child.marks.some(mark => !inlineMarks.has(mark.type.name))) return null;
    const scale = parseCharacterScale(child.marks.find(mark => mark.type.name === 'textStyle')?.attrs.characterScale);
    if (scale === null || scale === 100) return null;
    scales.push(scale);
  }
  return uniformScale(scales);
}

function hasExplicitModelGrid(table: ProseMirrorNode) {
  const firstRow = table.firstChild;
  return !!firstRow?.childCount && firstRow.content.content.every(cell => {
    const widths = cell.attrs.colwidth;
    return Array.isArray(widths) && widths.length === cell.attrs.colspan &&
      widths.every(width => Number.isFinite(width) && width > 0);
  });
}

function scaleDecoration(from: number, paragraph: ProseMirrorNode, scale: number, hanging = 0, justifiedRuns = false) {
  // Removing a node decoration clears its inline properties. Keep the authored
  // text-indent on the paragraph so edits that invalidate the measurement restore it.
  const style = cellCharacterScaleDimensions(scale, hanging, justifiedRuns, '--word-cell-scale-indent');
  return Decoration.node(from, from + paragraph.nodeSize, hanging ? { style, 'data-word-cell-scale-hanging': 'true' } : { style });
}

function cellDecorations(doc: ProseMirrorNode) {
  const decorations: Decoration[] = [];
  doc.descendants((row, position, table) => {
    if (row.type.name !== 'tableRow') return;
    if (!table || table.attrs.wordTableWidthAuto) return false;
    const context = doc.resolve(position);
    const owner = context.depth > 1 ? context.node(context.depth - 1) : null;
    const nested = owner?.type.name === 'tableCell' || owner?.type.name === 'tableHeader';
    if (nested && (owner.type.name !== 'tableCell' || owner.attrs.rowspan !== 1 || owner.attrs.colspan !== 1 ||
      table.attrs.cellTablePosition || table.attrs.tableAnchor || !hasExplicitModelGrid(table))) return false;
    row.forEach((cell, offset) => {
      if (cell.type.name !== 'tableCell' || !nested && cell.attrs.colspan !== 1 ||
        !cell.childCount || (cell.childCount > 1 && !hasExplicitModelGrid(table)) ||
        !cell.content.content.every(paragraph => paragraph.type.name === 'paragraph')) return;
      const indents = cell.content.content.map(({ attrs }) =>
        hangingIndent(attrs.indent, attrs.rightIndent || '', attrs.firstLineIndent || ''));
      const first = cell.firstChild!;
      if (!nested && cell.childCount === 1 && first.attrs.hwpSourceWrap?.includes('"scaledCellLine"') &&
          first.content.content.some(node => node.type.name === 'hardBreak') && hasExplicitModelGrid(table)) {
        const text = first.textBetween(0, first.content.size, '', node => node.type.name === 'hardBreak' ? '\n' : '\ufffc');
        const measured = measuredBreakScale(first.attrs.hwpSourceWrap, text, Number(cell.attrs.colwidth?.[0]), indents[0], nodeScale(first, true));
        if (measured) decorations.push(scaleDecoration(position + offset + 2, first, measured.scale, measured.hanging));
      }
      if (cell.attrs.rowspan !== 1) return;
      if (!nested && cell.childCount > 1) {
        cell.forEach((p, innerOffset, i) => {
          if (!/"(?:scaledCellLine|authoredCellRuns)"/.test(p.attrs.hwpSourceWrap ?? '')) return;
          const measured = sourceHangingScale(p.attrs.hwpSourceWrap, p.textContent, Number(cell.attrs.colwidth?.[0]),
            indents[i], nodeScale(p));
          if (measured) {
            const from = position + offset + innerOffset + 2;
            decorations.push(scaleDecoration(from, p, measured.scale, measured.hanging, measured.justifiedRuns));
          }
        });
      }
      if (indents.some(indent => indent === null)) return;
      const hanging = indents.find(indent => indent) || 0;
      if (hanging && (nested || cell.childCount !== 1 || !hasExplicitModelGrid(table))) return;
      const scale = uniformScale(cell.content.content.map(paragraph => nodeScale(paragraph) ?? 0));
      if (scale === null || (hanging && scale >= 100)) return;
      cell.forEach((paragraph, innerOffset) => {
        const from = position + offset + innerOffset + 2;
        decorations.push(scaleDecoration(from, paragraph, scale, hanging,
          typeof paragraph.attrs.hwpSourceWrap === 'string' && paragraph.attrs.hwpSourceWrap.includes('"authoredCellRuns"')));
      });
    });
  });
  return DecorationSet.create(doc, decorations);
}

const key = new PluginKey<DecorationSet>('cellCharacterScale');
export const CellCharacterScale = Extension.create({
  name: 'cellCharacterScale',
  addProseMirrorPlugins: () => [new Plugin({
    key,
    state: { init: (_, state) => cellDecorations(state.doc), apply: (transaction, previous) =>
      transaction.docChanged ? cellDecorations(transaction.doc) : previous },
    props: { decorations: state => key.getState(state) },
  })],
});
