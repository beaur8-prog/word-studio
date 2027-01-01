import { useEffect, useRef, useState } from 'react';
import type { Editor } from '@tiptap/core';
import type { Node } from '@tiptap/pm/model';
import { closeHistory } from '@tiptap/pm/history';
import type { StudioDocument } from './types';

type Snapshot = { body: Node; metadata: string };
export type SaveSnapshot = { doc: StudioDocument; baseline: Snapshot };
export type PendingSave = {
  job: { writing: SaveSnapshot; next?: SaveSnapshot };
  task: Promise<boolean>;
};

function metadata(doc: StudioDocument) {
  return JSON.stringify([doc.id, doc.title, doc.page, doc.comments, doc.wordDefaultLanguage,
    doc.wordAutoHyphenation, doc.wordDoNotExpandShiftReturn, doc.wordWrapTrailSpaces, doc.wordDefaultHangingSpaces, doc.wordTrackRevisions]);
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
  const matches = (snapshot: Snapshot) => !!editor && !editor.isDestroyed &&
    snapshot.body.eq(editor.state.doc) && snapshot.metadata === metadata(current.current);
  const isDirty = () => {
    if (!active || !editor || editor.isDestroyed || baseline.current === undefined) return false;
    return !baseline.current || !matches(baseline.current);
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
  async function verifySaved() {
    const expected = baseline.current;
    if (!expected || !desktop?.verifyDocument) return !isDirty();
    let valid = false;
    try { valid = await desktop.verifyDocument(); } catch { /* Keep the open copy until it can be saved. */ }
    // A concurrent Save As may already have established a new file.
    if (baseline.current !== expected) return false;
    if (!valid) {
      baseline.current = null;
      refresh(n => n + 1);
      throw new Error('원본 파일이 변경되었거나 이동했습니다. 다른 이름으로 저장해 주세요.');
    }
    return matches(expected);
  }
  const snapshot = (): SaveSnapshot => {
    // Undo after a quick save must stop at the saved revision, even inside
    // the editor's normal typing-coalescence interval.
    editor!.view.dispatch(closeHistory(editor!.state.tr));
    const doc = structuredClone(current.current);
    return { doc, baseline: capture(doc) };
  };
  return { active, dirty, isDirty, matches, snapshot, adopt, saved, verifySaved, name };
}
