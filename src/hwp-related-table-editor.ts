import { DOMSerializer, type Node as ModelNode } from '@tiptap/pm/model';
import { Decoration, type EditorView } from '@tiptap/pm/view';
import { parseHwpRelatedTableLayout } from './hwp-related-table-layout';
import { gridWidths, relatedTableMargins } from './hwp-related-table-print';

// Keep the original cell nodes and caret positions. Measure the two
// neighbouring grids as a unit only while print still accepts their
// serialized content, preceding row, separator and current page frame.
export function editorRelatedTables(view: EditorView, root: ModelNode, start: number, dom: HTMLElement, scale: number,
  height: number, decorations: Decoration[], signatures: string[]) {
  const pairs = new Map<HTMLElement, number>();
  const old = new Set(dom.querySelectorAll<HTMLElement>('.hwp-pair-left,.hwp-pair-right'));
  root.forEach((left, offset, index) => {
    const proof = parseHwpRelatedTableLayout(left.attrs.hwpRelatedTableLayout);
    if (!proof || !index || index + 2 >= root.childCount) return;
    const before = root.child(index - 1), carrier = root.child(index + 1), right = root.child(index + 2);
    const spacer = before.type.name === 'paragraph' && !before.content.size && index > 1;
    const table = spacer ? root.child(index - 2) : before;
    if (table.type.name !== 'table' || right.type.name !== 'table' || carrier.type.name !== 'paragraph' ||
        table.childCount !== proof.rows) return;
    const a = start + offset, b = a + left.nodeSize, c = b + carrier.nodeSize;
    const prior = a - table.nodeSize - (spacer ? before.nodeSize : 0);
    const first = view.nodeDOM(a), between = view.nodeDOM(b), last = view.nodeDOM(c);
    const previous = (view.nodeDOM(prior) as HTMLElement | null)?.querySelector('table');
    if (!(first instanceof HTMLElement && between instanceof HTMLElement && last instanceof HTMLElement && previous)) return;
    const css = getComputedStyle(dom);
    const width = dom.getBoundingClientRect().width / scale - parseFloat(css.paddingLeft) - parseFloat(css.paddingRight);
    const serializer = DOMSerializer.fromSchema(root.type.schema);
    const row = table.child(proof.row);
    const margins = relatedTableMargins(proof, width, height,
      serializer.serializeNode(left) as HTMLTableElement, serializer.serializeNode(carrier) as HTMLElement,
      serializer.serializeNode(right) as HTMLTableElement, serializer.serializeNode(row) as HTMLTableRowElement,
      table.childCount, gridWidths(previous));
    if (!margins) return;
    const firstHeight = first.getBoundingClientRect().height / scale;
    const lastHeight = (last.getBoundingClientRect().height + between.getBoundingClientRect().height) / scale;
    const total = Math.max(firstHeight, lastHeight);
    if (!(total > 0 && total <= height + .5)) return;
    first.classList.add('hwp-pair-left'); last.classList.add('hwp-pair-right');
    old.delete(first); old.delete(last);
    pairs.set(first, total); pairs.set(between, 0); pairs.set(last, 0);
    let base = prior + 2;
    for (let i = 0; i < proof.row; i++) base += table.child(i).nodeSize;
    row.forEach((cell, cellOffset, col) => cell.forEach((p, paraOffset, i) => {
      const pos = base + cellOffset + 1 + paraOffset;
      decorations.push(Decoration.node(pos, pos + p.nodeSize,
        { style: 'margin-top:' + proof.before[col][i].gap + 'px' }));
    }));
    signatures.push('paired:' + a);
  });
  for (const frame of old) frame.classList.remove('hwp-pair-left', 'hwp-pair-right');
  return pairs;
}
