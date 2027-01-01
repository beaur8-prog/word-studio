import { Extension, type Editor } from '@tiptap/core';
import { AllSelection, Plugin, TextSelection } from '@tiptap/pm/state';

/** Native mouse/arrow selectionchange can arrive after the next keydown.
 * Custom insertion commands must use the visible caret instead of a stale
 * text selection. Leave node/cell/gap selections and IME composition alone. */
export function synchronizeTextSelection(editor: Editor) {
  const { view, state } = editor;
  if (!view.editable || view.composing || view.dom.ownerDocument.activeElement !== view.dom ||
      !(state.selection instanceof TextSelection || state.selection instanceof AllSelection)) return;
  const selection = view.dom.ownerDocument.getSelection();
  if (state.selection instanceof AllSelection && !selection?.isCollapsed) return;
  if (!selection?.anchorNode || !selection.focusNode ||
      !view.dom.contains(selection.anchorNode) || !view.dom.contains(selection.focusNode)) return;
  try {
    const anchor = view.posAtDOM(selection.anchorNode, selection.anchorOffset);
    const head = view.posAtDOM(selection.focusNode, selection.focusOffset);
    if (!state.doc.resolve(anchor).parent.inlineContent || !state.doc.resolve(head).parent.inlineContent) return;
    const next = TextSelection.create(state.doc, anchor, head);
    if (!next.eq(state.selection)) view.dispatch(state.tr.setSelection(next));
  } catch {
    // A native selection outside the editable document has no model position.
  }
}

// ProseMirror only scrolls its DOM selection while the editor owns focus.
// Find keeps focus in its input, so use the model positions in the scaled
// document instead. Move just the paper viewport on an explicit navigation.
export function revealFindResult(editor: Editor, viewport: HTMLElement | null) {
  if (!viewport) return;
  const { from, to } = editor.state.selection;
  const start = editor.view.coordsAtPos(from), end = editor.view.coordsAtPos(to, -1);
  const box = viewport.getBoundingClientRect();
  const offset = (a: number, b: number, size: number) => {
    if (Math.min(a, b) >= 0 && Math.max(a, b) <= size) return 0;
    // A wrapped phrase may be larger than the entire split pane.
    return Math.abs(b - a) > size ? a - 8 : (a + b - size) / 2;
  };
  viewport.scrollBy({
    left: offset(start.left - box.left, end.right - box.left, viewport.clientWidth),
    top: offset(start.top - box.top, end.bottom - box.top, viewport.clientHeight),
  });
}

// Native range collapse can stop at our noneditable flow widgets. The table
// keymap can instead move a selected cell paragraph into its neighbouring cell.
// Leave bidi text to the browser, whose horizontal navigation is visual.
const simpleLtrText = /^[\p{Script=Latin}\p{Script=Hangul}\p{Script=Han}\p{Script=Hiragana}\p{Script=Katakana}\p{Script=Greek}\p{Script=Cyrillic}\p{Number}\p{Punctuation}\p{Symbol}\p{Mark}\p{Separator}\s]*$/u;

export const SelectionNavigation = Extension.create({
  name: 'selectionNavigation',
  priority: 1200,
  addProseMirrorPlugins() {
    // A native arrow can collapse Select All several keys before Chromium
    // delivers selectionchange. Never replace that stale range on the next key.
    const syncCollapsed = () => {
      const { state, view } = this.editor;
      if (!state.selection.empty && view.dom.ownerDocument.getSelection()?.isCollapsed)
        synchronizeTextSelection(this.editor);
      return false;
    };
    return [new Plugin({ props: { handleDOMEvents: {
      keydown: (_, event) => !event.isComposing && event.keyCode !== 229 && syncCollapsed(),
      beforeinput: (_, event) => !event.isComposing && syncCollapsed(),
    } } })];
  },
  addKeyboardShortcuts() {
    const collapse = (right: boolean) => {
      const { state, view } = this.editor, selection = state.selection;
      if (view.composing || !(selection instanceof TextSelection) || selection.empty ||
          !selection.$from.sameParent(selection.$to) || !selection.$from.parent.isTextblock ||
          !simpleLtrText.test(selection.$from.parent.textContent)) return false;
      const block = view.nodeDOM(selection.$from.before());
      if (!(block instanceof HTMLElement) || getComputedStyle(block).direction !== 'ltr') return false;
      let inCell = false;
      for (let depth = selection.$from.depth - 1; depth > 0; depth--) {
        if (['cell', 'header_cell'].includes(selection.$from.node(depth).type.spec.tableRole)) {
          inCell = true; break;
        }
      }
      if (!inCell && !block.querySelector('[data-flow-widget]')) return false;
      view.dispatch(state.tr.setSelection(TextSelection.create(state.doc, right ? selection.to : selection.from)).scrollIntoView());
      return true;
    };
    // Synchronize before the table/list/paragraph keymaps split a block.
    // Let those keymaps decide how to handle Enter in the new context.
    const beforeBreak = () => {
      synchronizeTextSelection(this.editor);
      return false;
    };
    return { Enter: beforeBreak, 'Shift-Enter': beforeBreak,
      ArrowLeft: () => collapse(false), ArrowRight: () => collapse(true) };
  },
});
