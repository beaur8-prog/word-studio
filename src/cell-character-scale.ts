import { Extension } from '@tiptap/core';
import type { Node as ProseMirrorNode } from '@tiptap/pm/model';
import { Plugin, PluginKey } from '@tiptap/pm/state';
import { dispatchLayoutDecorations } from './editor-layout-decorations';
import { Decoration, DecorationSet, type EditorView } from '@tiptap/pm/view';
import { cssPixels } from './hwp-cell-line';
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

// Whitespace inset in the source is physical, never stretched with the
// glyphs. Only consume a measured centre label in its original fixed column.
type CentreRun = { text: string; scale: number | null };
function measuredCentre(value: unknown, literal: string, outer: number, left: number, right: number, runs: CentreRun[]) {
  const proof = parseHwpSourceWrap(value);
  if (!proof?.cellWidth || !Number.isFinite(outer) || Math.abs(proof.cellWidth.outer - outer) > .75 ||
      proof.ends.length > 8 || Object.keys(proof).some(k => !['fingerprint','ends','cellWidth'].includes(k)) ||
      proof.fingerprint !== hwpWrapFingerprint(literal) || normalizeHwpWrapText(literal).length !== proof.ends.at(-1) ||
      !runs.length || runs.map(r => r.text).join('') !== literal || excludedCharacter.test(literal)) return;
  const scale = runs[0].scale;
  if (!scale || scale < 75 || scale >= 100) return;
  const separator = runs.length === 3 && !left && !right && proof.ends.length === 1 &&
    /^[가-힣]+[·ㆍ][가-힣]+$/u.test(literal) && /^[·ㆍ]$/u.test(runs[1].text) &&
    (runs[1].scale ?? 100) === 100 && runs[2].scale === scale;
  const inset = left + right;
  if (!separator && !(proof.ends.length >= 2 && left > 0 && right > 0 && Math.abs(left - right) < .1 &&
      inset < outer - 8 && runs.every(r => r.scale === scale))) return;
  const factor = scale / 100;
  const width = inset ? 'calc(' + 100 / factor + '% - ' + inset / factor + 'px)' : 100 / factor + '%';
  return { style: 'width:' + width + ';transform:scaleX(' + factor + ');transform-origin:left center',
    lines: proof.ends.length };
}

function centreOnPaper(p: HTMLParagraphElement, cell: HTMLTableCellElement) {
  if (p.style.textAlign !== 'center' || !p.dataset.hwpSourceWrap || parseFloat(p.style.textIndent) ||
      p.querySelector(':not(span),span span') || p.style.transform || p.style.width ||
      p.matches('[data-paragraph-border-box],[data-word-paragraph-reflection]')) return;
  const measured = measuredCentre(p.dataset.hwpSourceWrap, p.textContent || '', Number(cell.getAttribute('colwidth')),
    parseFloat(p.style.marginLeft) || 0, parseFloat(p.style.marginRight) || 0,
    [...p.children].map(r => ({ text: r.textContent || '', scale: parseCharacterScale((r as HTMLElement).style.getPropertyValue(characterScaleProperty)) })));
  if (!measured) return;
  p.style.cssText += ';' + measured.style;
  if (measured.lines > 1) p.dataset.hwpCentredLines = String(measured.lines);
}

export function releaseCentredScale(table: HTMLTableElement) {
  for (const p of table.querySelectorAll<HTMLElement>('p[data-hwp-centred-lines]')) {
    const count = paintedLineCount(p);
    if (count > 0 && count < Number(p.dataset.hwpCentredLines)) {
      p.style.removeProperty('width');
      p.style.removeProperty('transform');
      p.style.removeProperty('transform-origin');
    }
    delete p.dataset.hwpCentredLines;
  }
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
    if (!owner) for (const p of paragraphs) centreOnPaper(p, cell);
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

export function paintedLineCount(paragraph: HTMLElement, range = document.createRange()) {
  const centers: number[] = [];
  const text = document.createTreeWalker(paragraph, NodeFilter.SHOW_TEXT);
  while (text.nextNode()) {
    const leaf = text.currentNode as Text;
    if (!leaf.data.trim()) continue;
    range.selectNodeContents(leaf);
    for (const rect of range.getClientRects()) {
      if (!rect.height || !rect.width) continue;
      const center = rect.top + rect.height / 2;
      if (!centers.some(value => Math.abs(value - center) < rect.height * .4)) centers.push(center);
    }
  }
  return centers.length;
}

function scaleDecoration(from: number, paragraph: ProseMirrorNode, scale: number, hanging = 0, justifiedRuns = false, sourceLines = 0) {
  // Removing a node decoration clears its inline properties. Keep the authored
  // text-indent on the paragraph so edits that invalidate the measurement restore it.
  const style = cellCharacterScaleDimensions(scale, hanging, justifiedRuns, '--word-cell-scale-indent');
  return Decoration.node(from, from + paragraph.nodeSize, hanging ? { style, 'data-word-cell-scale-hanging': 'true' } : { style },
    scale < 100 && sourceLines > 1 ? { sourceLines } : undefined);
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
      if (!nested) cell.forEach((p, innerOffset) => {
        if (p.attrs.textAlign !== 'center' || !p.attrs.hwpSourceWrap || parseFloat(p.attrs.firstLineIndent) ||
            p.attrs.paragraphBorderBox || p.attrs.wordParagraphReflection ||
            !p.content.content.every(r => r.isText && r.marks.every(m => m.type.name === 'textStyle'))) return;
        const measured = measuredCentre(p.attrs.hwpSourceWrap, p.textContent, Number(cell.attrs.colwidth?.[0]),
          Number(p.attrs.indent) || 0, parseFloat(p.attrs.rightIndent) || 0,
          p.content.content.map(r => ({ text: r.text || '', scale: parseCharacterScale(r.marks[0]?.attrs.characterScale) })));
        if (measured) {
          const from = position + offset + innerOffset + 2;
          decorations.push(Decoration.node(from, from + p.nodeSize, { style: measured.style }, { sourceLines: measured.lines }));
        }
      });
      // A nested cell can mix normal paragraphs and a paragraph with
      // its own measured scale. Apply only that paragraph's transform
      // while its width, text, hanging indent and runs still agree.
      if (nested && cell.attrs.colspan === 1) {
        cell.forEach((p, innerOffset, i) => {
          if (!p.attrs.hwpSourceWrap?.includes('"nestedHanging"')) return;
          const source = parseHwpSourceWrap(p.attrs.hwpSourceWrap), fit = source?.nestedHanging;
          const width = Number(cell.attrs.colwidth?.[0]), indent = indents[i];
          if (!fit || !source.cellWidth || !Number.isFinite(width) || Math.abs(width - source.cellWidth.outer) > .75 ||
              indent === null || Math.abs(indent - fit.hanging) > .08 || nodeScale(p) !== fit.scale ||
              hwpWrapFingerprint(p.textContent) !== source.fingerprint ||
              normalizeHwpWrapText(p.textContent).length !== source.ends.at(-1) ||
              !p.content.content.every(run => {
                const size = run.marks.find(mark => mark.type.name === 'textStyle')?.attrs.fontSize;
                return Math.abs((cssPixels(size || p.attrs.paragraphSize) ?? 0) - fit.size) <= .06;
              })) return;
          decorations.push(scaleDecoration(position + offset + innerOffset + 2, p, fit.scale, indent));
        });
      }
      if (!nested && cell.childCount > 1) {
        cell.forEach((p, innerOffset, i) => {
          // A continued cell can have a normal heading followed by a
          // compressed paragraph. Retain its authored scale independently
          // while the grid, literal, indentation and font size still agree.
          if (p.attrs.hwpSourceWrap?.includes('"cellInk"') && cell.attrs.rowspan === 1) {
            const source = parseHwpSourceWrap(p.attrs.hwpSourceWrap), ink = source?.cellInk;
            const indent = indents[i], width = Number(cell.attrs.colwidth?.[0]);
            if (!ink || !indent || !Number.isFinite(width) || Math.abs(width - ink.outer) > .75 ||
                Math.abs(ink.indent + indent) > .1 || nodeScale(p) !== ink.scale ||
                hwpWrapFingerprint(p.textContent) !== source.fingerprint || p.textContent.length !== ink.lines.at(-1) ||
                !ink.styles.every(run => run[2] === ink.styles[0][2]) ||
                !p.content.content.every(run => {
                  const size = run.marks.find(mark => mark.type.name === 'textStyle')?.attrs.fontSize;
                  return Math.abs((cssPixels(size || p.attrs.paragraphSize) ?? 0) * 1.5 - ink.styles[0][2]) <= .11;
                })) return;
            decorations.push(scaleDecoration(position + offset + innerOffset + 2, p, ink.scale, indent, false, ink.lines.length));
            return;
          }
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
// A width adjustment can save an unwanted wrap, but must never
// swallow a short source line. Only drop the measured decoration.
// The next edit recomputes the candidate from the current model.
export function releaseOvercompressedCellLines(view: EditorView) {
  const set = key.getState(view.state);
  if (!set || document.fonts.status !== 'loaded') return false;
  const range = document.createRange();
  const extra = set.find(undefined, undefined, spec => spec.sourceLines > 1).filter(decoration => {
    const p = view.nodeDOM(decoration.from);
    if (!(p instanceof HTMLParagraphElement)) return false;
    const count = paintedLineCount(p, range);
    return count > 0 && count < decoration.spec.sourceLines;
  });
  if (!extra.length) return false;
  dispatchLayoutDecorations(view, key, set.remove(extra));
  return true;
}

export const CellCharacterScale = Extension.create({
  name: 'cellCharacterScale',
  addProseMirrorPlugins: () => [new Plugin({
    key,
    state: { init: (_, state) => cellDecorations(state.doc), apply: (transaction, previous) =>
      transaction.docChanged ? cellDecorations(transaction.doc) : transaction.getMeta(key) ?? previous },
    props: { decorations: state => key.getState(state) },
  })],
});
