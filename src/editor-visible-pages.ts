import { documentScale } from './document-scale';

/** Paper backgrounds must cover the committed editor content, even when a
 * table reflow makes the pagination event lag one sheet behind. Never use
 * the editor's min-height: it already depends on the previous page count. */
export function visibleEditorPages(root: HTMLElement, pageHeight: number, paginated: number) {
  const requested = Math.max(1, paginated);
  // Sections have their own paper sizes and backgrounds. A single global
  // stride cannot measure their physical page count.
  if (root.querySelector('[data-section-content]')) return requested;
  const range = document.createRange(); range.selectNodeContents(root);
  const bounds = range.getBoundingClientRect();
  if (!bounds.height) return requested;
  const extent = (bounds.bottom - root.getBoundingClientRect().top) / documentScale(root);
  return Math.max(requested, Math.ceil((extent - .5) / (pageHeight + 24)));
}

export const windowPagesFrom = 100;

export type VisibleSheets = { start: number; end: number };

/** Keep multiple nearby sheets ready for wheel scrolling and text selection.
 * The ProseMirror content remains a single editable, searchable document. */
export function visibleSheets(owner: HTMLElement, viewport: HTMLElement, count: number, height: number): VisibleSheets {
  if (count < windowPagesFrom) return { start: 0, end: count };
  const stride = (height + 24) * documentScale(owner);
  const top = owner.getBoundingClientRect().top;
  const view = viewport.getBoundingClientRect();
  return {
    start: Math.max(0, Math.min(count, Math.floor((view.top - top) / stride) - 3)),
    end: Math.min(count, Math.max(0, Math.ceil((view.bottom - top) / stride) + 3)),
  };
}

/** Include representative first, odd, even and largest-number stories.
 * Their measured height affects pagination even on a different page. */
export function mountedSheets(count: number, {start, end}: VisibleSheets, changes: readonly { index: number }[] = []) {
  if (count < windowPagesFrom) return Array.from({length:count}, (_, i) => i);
  const result = new Set<number>();
  for (let i = start; i < Math.min(count, end); i++) if (i >= 0) result.add(i);
  const include = (index: number) => {
    for (let i = Math.max(0, index - 2); i < Math.min(count, index + 3); i++) result.add(i);
  };
  include(0);
  include(count);
  for (const change of changes) include(change.index);
  return Array.from(result).sort((a,b) => a - b);
}

/** Map a stored one-based HWP page back to the same document sheet even
 * when it is far outside the editor viewport. Never index mounted sheets
 * as though they were a dense array. */
export function editorPaperRects(stack: Element | null | undefined): DOMRect[] {
  if (!stack) return [];
  const owners = Array.from(stack.querySelectorAll<HTMLElement>('.document-section-content'));
  if (!owners.length && stack instanceof HTMLElement) owners.push(stack);
  const result: DOMRect[] = [];
  for (const owner of owners) {
    const section = owner !== stack;
    const container = owner.querySelector(section ? ':scope > .section-papers' : ':scope > .paper-backgrounds');
    const first = container?.firstElementChild?.getBoundingClientRect();
    if (!first?.height || !container) continue;
    const count = Number(container.getAttribute('data-sheet-count')) || 0;
    if (!count || container.childElementCount === count) {
      for (const paper of container.children) {
        const box = paper.getBoundingClientRect();
        if (box.height) result.push(box);
      }
    } else {
      const stride = (Number(owner.dataset.pageHeight) + 24) * documentScale(owner);
      for (let i = 0; i < count; i++)
        result.push(new DOMRect(first.left, first.top + i * stride, first.width, first.height));
    }
  }
  return result;
}

export function currentEditorSheet(stack: HTMLElement, viewport: HTMLElement, pages: number,
  framed: boolean, height: number, zoom: number) {
  if (viewport.scrollTop <= 0) return 1;
  if (viewport.scrollTop + viewport.clientHeight >= viewport.scrollHeight - 1) return pages;
  if (framed) {
    const y = viewport.getBoundingClientRect().top + Math.min(120, viewport.clientHeight / 4);
    const scale = documentScale(stack);
    let before = 0;
    for (const owner of stack.querySelectorAll<HTMLElement>('.document-section-content')) {
      const rect = owner.getBoundingClientRect(), count = Number(owner.dataset.pages) || 1;
      if (rect.bottom >= y) {
        const stride = ((Number(owner.dataset.pageHeight) || height) + 24) * scale;
        return Math.min(pages, before + Math.min(count, Math.max(1, 1 + Math.floor((y - rect.top) / stride))));
      }
      before += count;
    }
    return pages;
  }
  return Math.min(pages, Math.max(1, Math.floor(viewport.scrollTop / ((height + 24) * zoom / 100)) + 1));
}
