import type { Editor } from '@tiptap/core';
import type { Node as DocumentNode } from '@tiptap/pm/model';
import { dispatchHistoryEvent } from '../document-history';
import type { EditCommands, EditError, EditPlan } from './contract';
import { findText, type SearchResults, type TextChange, type TextEdit } from './text';

export interface WordApi {
  readonly read: {
    find(query: string): SearchResults;
  };
  readonly edits: EditCommands<TextEdit, TextChange>;
}

/** One instance per editor. The immutable body, not the cursor, identifies a search snapshot. */
export function createWordApi(editor: Editor): WordApi {
  const searches = new WeakMap<SearchResults, DocumentNode>();
  const plans = new WeakMap<EditPlan<TextChange>, DocumentNode>();

  function blocked(): EditError | undefined {
    if (editor.isDestroyed) return 'DOCUMENT_GONE';
    if (!editor.isEditable) return 'READ_ONLY';
    if (editor.view.composing) return 'EDITOR_BUSY';
  }

  return {
    read: {
      find(query) {
        const doc = editor.state.doc;
        const results = findText(doc, query);
        searches.set(results, doc);
        return results;
      },
    },
    edits: {
      plan(operations) {
        const code = blocked();
        if (code) return { ok: false, code };
        const doc = editor.state.doc;
        const changes: TextChange[] = [];
        for (const operation of operations) {
          const { results, text } = operation;
          // ProseMirror treats missing replacement text as a deletion.
          if (typeof text !== 'string') return { ok: false, code: 'INVALID_ARGUMENT' };
          if (searches.get(results) !== doc) return { ok: false, code: 'REVISION_CONFLICT' };
          if (operation.op === 'word.replaceText') {
            const match = results[operation.index];
            if (!Number.isInteger(operation.index) || !match || match.text !== operation.expectedText)
              return { ok: false, code: 'TARGET_CHANGED' };
            changes.push(Object.freeze({ match, after: text }));
          } else if (operation.op === 'word.replaceMatches') {
            if (results.length !== operation.expectedCount) return { ok: false, code: 'TARGET_CHANGED' };
            for (const match of results) changes.push(Object.freeze({ match, after: text }));
          } else {
            return { ok: false, code: 'UNSUPPORTED_OPERATION' };
          }
        }
        changes.sort((a, b) => a.match.from - b.match.from);
        for (let i = 1; i < changes.length; i++) {
          if (changes[i].match.from < changes[i - 1].match.to)
            return { ok: false, code: 'OVERLAPPING_EDITS' };
        }
        const plan = Object.freeze({
          changes: Object.freeze(changes.filter(c => c.match.text !== c.after)),
        });
        plans.set(plan, doc);
        return { ok: true, value: plan };
      },
      commit(plan) {
        const code = blocked();
        if (code) return { ok: false, code };
        const doc = plans.get(plan);
        if (!doc) return { ok: false, code: 'INVALID_PLAN' };
        plans.delete(plan);
        if (editor.state.doc !== doc) return { ok: false, code: 'REVISION_CONFLICT' };

        // Later positions first: earlier offsets remain valid even for variable-length edits.
        const tr = editor.state.tr;
        for (let i = plan.changes.length - 1; i >= 0; i--) {
          const { match, after } = plan.changes[i];
          tr.insertText(after, match.from, match.to);
        }
        if (tr.docChanged) dispatchHistoryEvent(editor, tr);
        return { ok: true, value: { applied: tr.docChanged, changedCount: plan.changes.length } };
      },
    },
  };
}
