import { useEffect, useRef, useState } from 'react';
import type { Editor } from '@tiptap/core';
import type { Node } from '@tiptap/pm/model';
import type { StudioDocument } from './types';

type Snapshot = { body: Node; metadata: string };

function metadata(doc: StudioDocument) {
  return JSON.stringify([doc.id, doc.title, doc.page, doc.comments, doc.wordDefaultLanguage,
    doc.wordAutoHyphenation, doc.wordDoNotExpandShiftReturn, doc.wordWrapTrailSpaces, doc.wordDefaultHangingSpaces]);
}

// Recovery can finish every few seconds. Only an explicit file save changes
// this baseline. Keep the immutable tree so undo-to-saved also clears dirty.
export function useDesktopDocument(editor: Editor | null, current: { current: StudioDocument }) {
  const desktop = window.wordDesktop;
  const active = !!desktop?.updateDocument;
  const baseline = useRef<Snapshot | null | undefined>(undefined);
  const [name, setName] = useState('');
  const [, refresh] = useState(0);
  const capture = (doc: StudioDocument): Snapshot => ({ body: editor!.state.doc, metadata: metadata(doc) });
  const isDirty = () => {
    if (!active || !editor || editor.isDestroyed || baseline.current === undefined) return false;
    return !baseline.current || !baseline.current.body.eq(editor.state.doc)
      || baseline.current.metadata !== metadata(current.current);
  };
  if (active && editor && baseline.current === undefined) baseline.current = capture(current.current);
  const dirty = isDirty();
  const { id, title } = current.current;
  useEffect(() => {
    if (id && editor) desktop?.updateDocument?.({ id, title, dirty });
  }, [desktop, editor, id, title, dirty]);

  function adopt(doc: StudioDocument, unsaved: boolean, filename = '') {
    if (!active) return;
    baseline.current = unsaved ? null : capture(doc);
    setName(filename);
  }
  function saved(snapshot: Snapshot, filename: string) {
    baseline.current = snapshot;
    setName(filename);
    refresh(n => n + 1);
  }
  return { active, dirty, isDirty, capture, adopt, saved, name };
}
