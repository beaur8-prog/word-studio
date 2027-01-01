import type { Editor } from '@tiptap/core';
import { Fragment, type Node as PMNode } from '@tiptap/pm/model';
import { Selection } from '@tiptap/pm/state';
import { closeHistory } from '@tiptap/pm/history';
import { pageMargins, paperDimensions, type PageSettings } from './types';

type Section = { page: PageSettings; blocks: PMNode[]; start: number };
const settings = (node: PMNode) => JSON.parse(node.attrs.page) as PageSettings;

function collect(doc: PMNode, page: PageSettings, position: number) {
  const sections: Section[] = [{ page, blocks: [], start: 0 }];
  const notes: PMNode[] = [];
  let selected = 0, block = 0, framed = false;
  const visit = (node: PMNode, pos: number) => {
    if (node.type.name === 'sectionContent') {
      framed = true;
      node.forEach((child, offset) => visit(child, pos + 1 + offset));
    } else if (node.type.name === 'sectionBreak') {
      sections.push({ page: settings(node), blocks: [], start: pos + node.nodeSize });
      if (position >= pos) { selected = sections.length - 1; block = 0; }
    } else if (node.type.name === 'documentNote') notes.push(node);
    else {
      const current = sections[sections.length - 1];
      if (pos <= position && pos + node.nodeSize > position) {
        selected = sections.length - 1;
        block = current.blocks.length;
      }
      current.blocks.push(node);
    }
  };
  doc.forEach(visit);
  return { sections, selected, block, notes, framed };
}

export function sectionAtCursor(editor: Editor, page: PageSettings) {
  const { sections, selected } = collect(editor.state.doc, page, editor.state.selection.from);
  return { page: sections[selected].page, index: selected, length: sections.length };
}

/** Change just this section, or split the selected text block at the caret.
 * A table or a text box is atomic here. Never split through a cell or note. */
export function editSection(editor: Editor, initial: PageSettings, next: PageSettings, split: boolean, reflowColumns: boolean) {
  const { state } = editor, { schema } = state;
  const tr = closeHistory(state.tr).setMeta('studioStructure', true);
  const { $from } = state.selection;
  const parents = Array.from({length:$from.depth}, (_,i) => $from.node(i + 1).type.name);
  if (parents.includes('documentNote')) throw Error('각주·미주 밖의 본문에서 구역을 선택하세요.');
  let pos = $from.pos, after = false;
  if (split && $from.parent.isTextblock && parents.slice(0,-1).every(type => type === 'sectionContent')) {
    if ($from.parentOffset > 0 && $from.parentOffset < $from.parent.content.size) {
      tr.split(pos);
      pos += 2;
    } else after = $from.parentOffset !== 0 || $from.parent.content.size === 0;
  }
  const { sections, selected, block, notes, framed } = collect(tr.doc, initial, pos);
  let index = selected;
  const paragraph = () => schema.nodes.paragraph.create();
  if (split) {
    const blocks = sections[selected].blocks.splice(block + Number(after));
    if (!sections[selected].blocks.length) sections[selected].blocks.push(paragraph());
    if (!blocks.length) blocks.push(paragraph());
    sections.splice(++index, 0, { page: { ...next, breakType: 'nextPage' }, blocks, start: pos });
  } else sections[index].page = next;
  const current = sections[index];
  if (reflowColumns) {
    const chunks: PMNode[] = [], line: PMNode[] = [];
    const flush = () => {
      if (!line.length) return;
      if ((next.columns?.count || 1) > 1) chunks.push(schema.nodes.columnGroup.createChecked(next.columns, line.splice(0)));
      else chunks.push(...line.splice(0));
    };
    for (const node of current.blocks) {
      if (node.type.name === 'columnGroup') node.forEach(n => line.push(n));
      else if (node.type.name === 'pageBreak') { flush(); chunks.push(node); }
      else line.push(node);
    }
    flush(); current.blocks = chunks;
  }
  const papers = new Set(sections.map(s => JSON.stringify([paperDimensions(s.page),pageMargins(s.page)])));
  const frames = framed || papers.size > 1;
  let caret = 0, offset = 0;
  const output: PMNode[] = [];
  const append = (node: PMNode) => { output.push(node); offset += node.nodeSize; };
  sections.forEach((s,i) => {
    const attrs = { page: JSON.stringify(s.page) };
    if (i) append(schema.nodes.sectionBreak.create(attrs));
    if (i === index) caret = offset + (frames ? 1 : 0);
    if (!s.blocks.length) return;
    if (frames) append(schema.nodes.sectionContent.createChecked(attrs, s.blocks));
    else s.blocks.forEach(append);
  });
  output.push(...notes);
  tr.replaceWith(0, tr.doc.content.size, Fragment.fromArray(output));
  tr.setSelection(Selection.near(tr.doc.resolve(Math.min(caret, tr.doc.content.size)), 1));
  return { page: sections[0].page, tr:tr.scrollIntoView() };
}
