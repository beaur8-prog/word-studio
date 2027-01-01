import { Mark, Node, type Editor } from '@tiptap/core';
import { Fragment, type Node as PMNode } from '@tiptap/pm/model';
import { Plugin, TextSelection, type Transaction, type EditorState } from '@tiptap/pm/state';
import { isHistoryTransaction } from '@tiptap/pm/history';
import { canJoin, canSplit, Mapping, ReplaceStep } from '@tiptap/pm/transform';
import {
  insertedBreak,
  deletedBreak,
  deletedParagraph,
  paragraphSnapshot,
  readParagraphSnapshot,
} from './revision-paragraphs';
import { documentMetadata, dispatchHistoryEvent } from './document-history';
import {
  controlText,
  deletedControlAttribute,
  deletedTextAttribute,
  deletionAttribute,
  insertionAttribute,
  deletionPieces,
  readRevision,
  type RevisionInfo,
} from './revision-data';

export const DeletedText = Node.create({
  name: 'deletedText',
  group: 'inline',
  inline: true,
  atom: true,
  selectable: false,
  draggable: false,
  addAttributes: () => ({
    info: { default: null, rendered: false },
    value: { default: '', rendered: false },
    boundary: { default: null, rendered: false },
    control: { default: null, rendered: false },
  }),
  parseHTML: () => [
    {
      tag: 'span[' + deletionAttribute + ']',
      getAttrs: (el) => {
        const info = el.getAttribute(deletionAttribute);
        let value: unknown;
        try {
          value = JSON.parse(el.getAttribute(deletedTextAttribute) || 'null');
        } catch {
          return false;
        }
        const boundary = el.getAttribute(deletedParagraph);
        const control = el.getAttribute(deletedControlAttribute);
        if (control !== null && (boundary !== null || !controlText(control) || controlText(control) !== value))
          return false;
        if (boundary !== null && (!readParagraphSnapshot(boundary) || value !== '\n')) return false;
        return readRevision(info) && typeof value === 'string' && value && value.length <= 8000
          ? { info, value, boundary, control }
          : false;
      },
    },
  ],
  // The final view has no text node for deleted glyphs, including when
  // copied to a printer, a plain text search or another file format.
  renderHTML: ({ node }) => [
    'span',
    {
      [deletionAttribute]: node.attrs.info,
      [deletedTextAttribute]: JSON.stringify(node.attrs.value),
      ...(node.attrs.control ? { [deletedControlAttribute]: node.attrs.control } : {}),
      ...(node.attrs.boundary ? { [deletedParagraph]: node.attrs.boundary } : {}),
      hidden: '',
      'aria-hidden': 'true',
      contenteditable: 'false',
    },
  ],
  renderText: () => '',
});

export const Insertion = Mark.create({
  name: 'insertion',
  inclusive: false,
  priority: 102,
  addGlobalAttributes: () => [
    {
      types: ['paragraph', 'heading'],
      attributes: {
        wordInsertedBreak: {
          default: null,
          keepOnSplit: false,
          parseHTML: (el: HTMLElement) =>
            readRevision(el.getAttribute(insertedBreak)) ? el.getAttribute(insertedBreak) : null,
          renderHTML: (attrs) =>
            readRevision(attrs.wordInsertedBreak) ? { [insertedBreak]: attrs.wordInsertedBreak } : {},
        },
        // Used only on the way from Word XML to the merged final view.
        wordDeletedBreak: {
          default: null,
          keepOnSplit: false,
          rendered: false,
          parseHTML: (el: HTMLElement) =>
            readRevision(el.getAttribute(deletedBreak)) ? el.getAttribute(deletedBreak) : null,
        },
      },
    },
  ],
  addAttributes: () => ({ info: { default: null, rendered: false } }),
  parseHTML: () => [
    {
      tag: 'span[' + insertionAttribute + ']',
      consuming: false,
      getAttrs: (el: HTMLElement) => {
        const info = el.getAttribute(insertionAttribute);
        return readRevision(info) ? { info } : false;
      },
    },
  ],
  renderHTML: ({ mark }) => ['span', { [insertionAttribute]: mark.attrs.info }, 0],
  addProseMirrorPlugins() {
    return [
      new Plugin({
        appendTransaction: trackText,
        props: {
          handleKeyDown(view, event) {
            const state = view.state,
              { $from, empty } = state.selection;
            if (
              !empty ||
              event.isComposing ||
              event.altKey ||
              event.metaKey ||
              event.ctrlKey ||
              event.shiftKey ||
              !['Backspace', 'Delete'].includes(event.key)
            )
              return false;
            // Step past invisible deletion anchors. Backspace after a delete
            // must delete the preceding letter, not accept the pending change.
            const direction = event.key === 'Backspace' ? -1 : 1;
            let pos = $from;
            while ((direction < 0 ? pos.nodeBefore : pos.nodeAfter)?.type.name === 'deletedText')
              pos = state.doc.resolve(pos.pos + direction);
            if (pos.pos !== $from.pos) {
              view.dispatch(state.tr.setSelection(TextSelection.create(state.doc, pos.pos)));
              // Let the standard input method handle graphemes at the new caret.
              return direction < 0 ? !pos.parentOffset : pos.parentOffset === pos.parent.content.size;
            }
            return false;
          },
        },
      }),
    ];
  },
});

const author = 'Word Studio';
function revisionAt(node: PMNode | null, deleted: boolean) {
  const value =
    deleted && node?.type.name === 'deletedText'
      ? node.attrs.info
      : !deleted
        ? node?.marks.find((m) => m.type.name === 'insertion')?.attrs.info
        : undefined;
  const info = readRevision(value);
  return info &&
    info.author === author &&
    Date.now() - Date.parse(info.date) < 90000 &&
    Date.parse(info.date) <= Date.now()
    ? (value as string)
    : undefined;
}
const newRevision = () => JSON.stringify({ id: crypto.randomUUID(), author, date: new Date().toISOString() });

function ordinaryBlock(node?: PMNode | null) {
  return node?.type.name === 'paragraph' || node?.type.name === 'heading';
}

// Restrict the operation to sibling text blocks. Splitting a list or a
// table is a structural edit and must not manufacture paragraph history.
function siblingRange(doc: PMNode, start: number, end: number) {
  const a = doc.resolve(start),
    b = doc.resolve(end);
  if (!a.depth || a.depth !== b.depth || a.node(-1) !== b.node(-1)) return;
  const parent = a.node(-1),
    count = b.index(-1) - a.index(-1);
  for (let i = 0; i <= count; i++) if (!ordinaryBlock(parent.child(a.index(-1) + i))) return;
  return { count, following: b.parent.attrs.wordInsertedBreak ?? null };
}

function trackText(transactions: readonly Transaction[], _old: EditorState, state: EditorState) {
  if (transactions.some((t) => isHistoryTransaction(t)) || !transactions.some((tx) => tx.docChanged)) return null;
  const tracking = !!documentMetadata.getState(state)?.wordTrackRevisions;
  const annotations: { from: number; to: number; removed: Fragment; breaks?: ReturnType<typeof siblingRange> }[] =
    [];
  // Map each user replace step through the rest of a composite transaction.
  // Paragraph wrapping, metadata edits, undo/redo and review commands never
  // generate a second layer of changes.
  const maps = new Mapping();
  for (const tx of transactions) maps.appendMapping(tx.mapping);
  let index = maps.maps.length;
  for (let i = transactions.length - 1; i >= 0; i--) {
    const tr = transactions[i];
    const skip =
      tr.getMeta('studioStructure') || tr.getMeta('addToHistory') === false || tr.getMeta('appendedTransaction');
    for (let j = tr.steps.length - 1; j >= 0; j--) {
      const step = tr.steps[j];
      index--;
      if (!skip && step instanceof ReplaceStep) {
        if (!tracking && step.from === step.to) continue;
        const tail = maps.slice(index + 1);
        const source = tr.docs[j];
        let from = tail.map(step.from, -1),
          to = tail.map(step.from + step.slice.size, 1);
        let first = step.from,
          last = step.to;
        // AllSelection includes the outer paragraph tokens. Anchor inside
        // the replacement text block, never at the root or across tables.
        if (
          first === 0 &&
          last === source.content.size &&
          from === 0 &&
          to === state.doc.content.size &&
          ordinaryBlock(source.firstChild) &&
          ordinaryBlock(source.lastChild) &&
          ordinaryBlock(state.doc.firstChild) &&
          ordinaryBlock(state.doc.lastChild) &&
          siblingRange(source, 1, last - 1) &&
          siblingRange(state.doc, 1, to - 1)
        ) {
          from++;
          to--;
          first++;
          last--;
        }
        const old = source.slice(first, last).content;
        let hidden = false,
          reused = false;
        old.descendants((n) => {
          if (n.type.name === 'deletedText') hidden = true;
          return !hidden;
        });
        if (hidden)
          step.slice.content.descendants((n) => {
            if (n.type.name === 'deletedText') reused = true;
            return !reused;
          });
        if (!tracking && (!hidden || reused)) continue;
        const breaks = tracking ? siblingRange(source, first, last) : undefined;
        // Mark-only replacements and automatic block restructuring can
        // also arrive as ReplaceSteps. Do not report text when it did not change.
        const visible = (fragment: Fragment) =>
          fragment.textBetween(0, fragment.size, '\n', (node) => controlText(node.type.name));
        if (
          visible(old) !== visible(step.slice.content) ||
          (hidden && !reused) ||
          breaks?.count ||
          (step.slice.openStart === 1 && step.slice.content.childCount > 1)
        )
          annotations.push({ from, to, removed: old, breaks });
      }
    }
  }
  if (!annotations.length) return null;
  const tr = state.tr,
    insertion = state.schema.marks.insertion;
  for (const { from, to, removed, breaks } of annotations.sort((a, b) => b.from - a.from)) {
    if (from > tr.doc.content.size || from < 0 || to < from) continue;
    const at = tr.doc.resolve(from);
    const addInfo = revisionAt(at.nodeBefore, false) || newRevision();
    const change = insertion.create({ info: addInfo });
    const output = breaks && to <= tr.doc.content.size ? siblingRange(tr.doc, from, to) : undefined;
    if (output && breaks && (output.count || breaks.count)) {
      let left = at.before();
      for (let k = 0; k <= output.count; k++) {
        const block = tr.doc.nodeAt(left)!;
        const value = k === output.count ? breaks.following : newRevision();
        if (block.attrs.wordInsertedBreak !== value) tr.setNodeAttribute(left, 'wordInsertedBreak', value);
        left += block.nodeSize;
      }
    }
    if (tracking && to > from && to <= tr.doc.content.size) {
      tr.doc.nodesBetween(from, to, (node, pos, parent) => {
        if (
          (node.isText || controlText(node.type.name)) &&
          parent?.type.allowsMarkType(insertion) &&
          !insertion.isInSet(node.marks)
        ) {
          tr.addMark(Math.max(from, pos), Math.min(to, pos + node.nodeSize), change);
        }
      });
    }
    if (!removed.size || !at.parent.inlineContent || !at.parent.type.allowsMarkType(insertion)) continue;
    // Chromium sometimes includes the adjacent hidden anchor in a native
    // backspace replacement. Reuse its revision instead of splitting a word.
    const info =
      revisionAt(at.nodeAfter, true) ||
      revisionAt(at.nodeBefore, true) ||
      revisionAt(removed.firstChild, true) ||
      revisionAt(removed.lastChild, true) ||
      newRevision();
    const deleted: PMNode[] = [];
    let index = 0;
    removed.descendants((node) => {
      if (output && breaks?.count && ordinaryBlock(node)) {
        if (index > 0 && !readRevision(removed.child(index - 1).attrs.wordInsertedBreak)) {
          const boundary = paragraphSnapshot(node.type.name, node.attrs);
          deleted.push(state.schema.nodes.deletedText.create({ info, value: '\n', boundary }));
        }
        index++;
      }
      if (node.type.name === 'deletedText') deleted.push(node);
      if (!tracking || insertion.isInSet(node.marks)) return;
      const control = controlText(node.type.name);
      if (control)
        deleted.push(
          state.schema.nodes.deletedText.create(
            { info, value: control, control: node.type.name },
            null,
            at.parent.type.allowedMarks(node.marks),
          ),
        );
      if (node.isText) {
        for (const value of deletionPieces(node.text!))
          deleted.push(
            state.schema.nodes.deletedText.create({ info, value }, null, at.parent.type.allowedMarks(node.marks)),
          );
      }
    });
    if (!deleted.length) continue;
    tr.insert(from, deleted);
    if (from === to && state.selection.empty && state.selection.from === from)
      tr.setSelection(TextSelection.create(tr.doc, from));
  }
  return tr.docChanged ? tr.setMeta('studioStructure', true) : null;
}

export type ChangeRange = RevisionInfo & {
  from: number;
  to: number;
  text: string;
  kind: 'insert' | 'delete';
  paragraph?: boolean;
};
export function changeRanges(doc: PMNode) {
  const ranges: ChangeRange[] = [];
  doc.descendants((node, pos, parent, index) => {
    if (ordinaryBlock(node) && parent && index + 1 < parent.childCount && ordinaryBlock(parent.child(index + 1))) {
      const mark = readRevision(node.attrs.wordInsertedBreak);
      if (mark)
        ranges.push({
          ...mark,
          kind: 'insert',
          paragraph: true,
          from: pos + node.nodeSize - 1,
          to: pos + node.nodeSize + 1,
          text: '문단 나눔',
        });
    }
    const deleted = node.type.name === 'deletedText';
    const control = controlText(node.type.name);
    if (!node.isText && !deleted && !control) return;
    const rev = readRevision(
      deleted ? node.attrs.info : node.marks.find((m) => m.type.name === 'insertion')?.attrs.info,
    );
    if (!rev) return;
    if (deleted && node.attrs.boundary) {
      ranges.push({
        ...rev,
        kind: 'delete',
        paragraph: true,
        from: pos,
        to: pos + node.nodeSize,
        text: '문단 나눔',
      });
      return;
    }
    const kind = deleted ? 'delete' : 'insert',
      text = deleted ? node.attrs.value : control || node.text!;
    const last = ranges.at(-1);
    if (
      last &&
      !last.paragraph &&
      last.id === rev.id &&
      last.kind === kind &&
      last.to === pos &&
      last.author === rev.author &&
      last.date === rev.date
    ) {
      last.to += node.nodeSize;
      last.text += text;
    } else ranges.push({ ...rev, from: pos, to: pos + node.nodeSize, text, kind });
  });
  return ranges.sort((a, b) => a.from - b.from);
}

export function resolveChanges(editor: Editor, accept: boolean, only?: ChangeRange) {
  if (!editor.isEditable) return 0;
  const { state } = editor,
    tr = state.tr.setMeta('studioStructure', true);
  const changes = changeRanges(state.doc).filter(
    (r) => !only || (r.id === only.id && r.from === only.from && r.to === only.to && r.text === only.text),
  );
  let resolved = 0;
  for (const change of changes.reverse()) {
    const { from, to, kind } = change;
    if (change.paragraph && kind === 'insert') {
      const left = tr.doc.resolve(from).before();
      if (accept) tr.setNodeAttribute(left, 'wordInsertedBreak', null);
      else if (canJoin(tr.doc, from + 1)) {
        const next = tr.doc.nodeAt(from + 1);
        tr.join(from + 1).setNodeAttribute(left, 'wordInsertedBreak', next?.attrs.wordInsertedBreak ?? null);
      } else continue;
    } else if (change.paragraph && !accept) {
      const next = readParagraphSnapshot(tr.doc.nodeAt(from)?.attrs.boundary);
      if (!next) continue;
      const block = tr.doc.resolve(from);
      const attrs = { ...next.attrs, wordInsertedBreak: block.parent.attrs.wordInsertedBreak };
      const after = [{ type: state.schema.nodes[next.type!], attrs }];
      if (!canSplit(tr.doc, from, 1, after)) continue;
      tr.delete(from, to).split(from, 1, after).setNodeAttribute(block.before(), 'wordInsertedBreak', null);
    } else if (kind === 'insert') {
      if (accept) tr.removeMark(from, to, state.schema.marks.insertion);
      else tr.delete(from, to);
    } else if (accept) tr.delete(from, to);
    else {
      const nodes: PMNode[] = [];
      state.doc.nodesBetween(from, to, (node) => {
        if (node.type.name === 'deletedText')
          nodes.push(
            controlText(node.attrs.control)
              ? state.schema.nodes[node.attrs.control].create(null, null, node.marks)
              : state.schema.text(node.attrs.value, node.marks),
          );
      });
      tr.replaceWith(from, to, Fragment.fromArray(nodes));
    }
    resolved++;
  }
  if (tr.docChanged) dispatchHistoryEvent(editor, tr);
  return resolved;
}
