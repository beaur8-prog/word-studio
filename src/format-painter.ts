import { useEffect, useState } from 'react';
import type { Editor } from '@tiptap/core';
import { dispatchHistoryEvent } from './document-history';
import type { Mark } from '@tiptap/pm/model';
import { TextSelection } from '@tiptap/pm/state';

// Only copy visible character formatting. Never transplant a link, comment ID,
// imported field, or source line measurement to another stretch of text.
const characterMarks = ['bold', 'italic', 'underline', 'strike', 'subscript', 'superscript', 'highlight'];
const textAttributes = ['fontFamily', 'fontSize', 'color', 'backgroundColor'];

function sample(editor: Editor) {
  const { selection, storedMarks, doc } = editor.state;
  let source: readonly Mark[] | undefined;
  if (selection.empty) source = storedMarks ?? selection.$from.marks();
  else doc.nodesBetween(selection.from, selection.to, node => {
    if (source) return false;
    if (node.isText) source = node.marks;
  });
  if (!source) return;
  const style = source.find(mark => mark.type.name === 'textStyle')?.attrs;
  return {
    attributes: Object.fromEntries(textAttributes.map(key => [key, style?.[key] ?? null])),
    marks: source.filter(mark => characterMarks.includes(mark.type.name)),
  };
}

type Format = NonNullable<ReturnType<typeof sample>>;

function paint(editor: Editor, format: Format) {
  if (!editor.isEditable || editor.view.composing) return false;
  const { selection, doc } = editor.state;
  if (!(selection instanceof TextSelection) || selection.empty) return false;
  const { from, to } = selection, tr = editor.state.tr;
  const style = editor.schema.marks.textStyle;
  let found = false;
  doc.nodesBetween(from, to, (node, pos) => {
    if (!node.isText) return;
    found = true;
    const start = Math.max(pos, from), end = Math.min(to, pos + node.nodeSize);
    const current = style.isInSet(node.marks);
    const next = { ...current?.attrs, ...format.attributes };
    if (Object.values(next).some(value => value != null)) tr.addMark(start, end, style.create(next));
    else if (current) tr.removeMark(start, end, style);
    for (const name of characterMarks) {
      const mark = format.marks.find(item => item.type.name === name);
      if (mark) tr.addMark(start, end, mark);
      else tr.removeMark(start, end, editor.schema.marks[name]);
    }
  });
  if (tr.docChanged) dispatchHistoryEvent(editor, tr);
  return found;
}

export function useFormatPainter(editor: Editor | null, documentId: string, blocked: boolean) {
  const [brush, setBrush] = useState<{ format: Format; repeat: boolean } | null>(null);
  const stop = () => setBrush(null);
  useEffect(stop, [documentId, editor]);
  useEffect(() => {
    if (!brush || !editor) return;
    if (blocked) { stop(); return; }
    const view = editor.view.dom;
    let frame = 0;
    const apply = () => {
      cancelAnimationFrame(frame);
      // Allow the native selection change to reach ProseMirror first.
      frame = requestAnimationFrame(() => {
        if (!editor.isDestroyed && paint(editor, brush.format) && !brush.repeat) stop();
      });
    };
    const keyboard = (e: KeyboardEvent) => {
      if (e.key === 'Escape' && !e.isComposing) stop();
    };
    const release = (e: KeyboardEvent) => {
      if (e.key === 'Shift' && !e.isComposing) apply();
    };
    const pointer = (e: PointerEvent) => {
      if (e.button === 0) apply();
    };
    view.addEventListener('pointerup', pointer);
    view.addEventListener('keyup', release);
    document.addEventListener('keydown', keyboard);
    return () => {
      cancelAnimationFrame(frame);
      view.removeEventListener('pointerup', pointer);
      view.removeEventListener('keyup', release);
      document.removeEventListener('keydown', keyboard);
    };
  }, [editor, blocked, brush]);
  // The second click upgrades single use without recapturing the source.
  const start = (clicks: number) => {
    if (!editor?.isEditable || blocked || editor.view.composing) return;
    if (brush && clicks < 2) { stop(); return; }
    const format = clicks === 2 && brush ? brush.format : sample(editor);
    if (format) setBrush({ format, repeat: clicks === 2 });
  };
  return { active: !!brush, repeat: !!brush?.repeat, start };
}
