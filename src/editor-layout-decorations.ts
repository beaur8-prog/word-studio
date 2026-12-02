import { TextSelection, type PluginKey } from '@tiptap/pm/state';
import type { DecorationSet, EditorView } from '@tiptap/pm/view';

/** A decoration redraw can replace text nodes before the browser delivers
 * selectionchange. Carry the focused cell's native caret into that redraw. */
export function dispatchLayoutDecorations(view: EditorView, key: PluginKey, decorations: DecorationSet) {
  const tr = view.state.tr.setMeta(key, decorations).setMeta('addToHistory', false);
  if (view.editable && !view.composing && view.hasFocus() && tr.selection instanceof TextSelection && tr.selection.empty) {
    const selected = view.dom.ownerDocument.getSelection();
    const node = selected?.focusNode;
    const parent = node?.parentElement;
    if (selected?.isCollapsed && node?.nodeType === Node.TEXT_NODE && parent?.isContentEditable &&
        parent.closest('td,th') && view.dom.contains(node)) {
      const pos = view.posAtDOM(node, selected.focusOffset);
      if (pos !== tr.selection.head && tr.doc.resolve(pos).parent.inlineContent) {
        tr.setSelection(TextSelection.create(tr.doc, pos));
      }
    }
  }
  view.dispatch(tr);
}
