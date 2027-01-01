import type { Editor } from '@tiptap/core';
import type { Node } from '@tiptap/pm/model';
import type { Comment } from './types';
import { changeDocumentMetadata, documentMetadata } from './document-history';

type Range = { from: number; to: number };
const idsOf = (node: Node): string[] =>
  (node.marks.find((mark) => mark.type.name === 'commentAnchor')?.attrs.ids || '').split(' ').filter(Boolean);

export function commentQuote(editor: Editor, range: Range) {
  if (range.from >= range.to) return '';
  const text = editor.state.doc.textBetween(range.from, range.to, ' ');
  // Only the preview is bounded. Highlight the entire selected text, including
  // text in adjacent cells or paragraphs, even for a very long selection.
  return text.length > 100000 ? text.slice(0, 99999).replace(/[\ud800-\udbff]$/, '') + '…' : text;
}

export function commentLocation(editor: Editor, id: string) {
  let from = -1,
    to = -1;
  editor.state.doc.descendants((node, pos) => {
    if (node.isInline && idsOf(node).includes(id)) {
      if (from < 0) from = pos;
      to = pos + node.nodeSize;
    }
  });
  return from < 0 ? null : { from, to };
}

// The mark set and the comment list must share one history event, including
// when a second comment overlaps part of an existing comment.
export function addReviewComment(editor: Editor, text: string, range: Range = editor.state.selection) {
  const before = documentMetadata.getState(editor.state);
  if (!editor.isEditable || !before || !text.trim() || text.length > 100000 || before.comments.length >= 10000)
    return;
  const id = crypto.randomUUID();
  const entry: Comment = {
    id,
    quote: commentQuote(editor, range),
    text: text.trim(),
    createdAt: new Date().toISOString(),
    resolved: false,
  };
  const tr = editor.state.tr.setMeta('studioStructure', true);
  if (range.from < range.to)
    editor.state.doc.nodesBetween(range.from, range.to, (node, pos) => {
      if (!node.isText) return;
      const mark = editor.schema.marks.commentAnchor.create({ ids: [...idsOf(node), id].join(' ') });
      tr.addMark(Math.max(pos, range.from), Math.min(pos + node.nodeSize, range.to), mark);
    });
  changeDocumentMetadata(editor, before, { ...before, comments: [...before.comments, entry] }, tr);
  return id;
}

export function updateReviewComment(editor: Editor, id: string, action: 'toggle' | 'remove') {
  const before = documentMetadata.getState(editor.state);
  if (!editor.isEditable || !before?.comments.some((c) => c.id === id)) return;
  const tr = editor.state.tr.setMeta('studioStructure', true);
  const comments =
    action === 'remove'
      ? before.comments.filter((c) => c.id !== id)
      : before.comments.map((c) => (c.id === id ? { ...c, resolved: !c.resolved } : c));
  if (action === 'remove')
    editor.state.doc.descendants((node, pos) => {
      if (!node.isInline) return;
      const ids = idsOf(node);
      if (!ids.includes(id)) return;
      const rest = ids.filter((key) => key !== id);
      const type = editor.schema.marks.commentAnchor;
      if (rest.length) tr.addMark(pos, pos + node.nodeSize, type.create({ ids: rest.join(' ') }));
      else tr.removeMark(pos, pos + node.nodeSize, type);
    });
  changeDocumentMetadata(editor, before, { ...before, comments }, tr);
}
