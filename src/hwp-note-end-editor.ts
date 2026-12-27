import { layoutHwpFootnotes } from './print-hwp-footnotes';
import { sourceFootnoteEndBottom } from './print-hwp-note-terminal';

export type EditorNoteEnd = {
  transform: string;
  reserve: number;
  width: number;
  notes: Map<string, { top: number; font: string; label: string; separator: string }>;
};

// Reuse the same ink and reference checks as print. Only the small group
// around a witnessed break is cloned. The live paragraph, note text and
// selection stay in ProseMirror.
export function editorHwpNoteEnd(p: HTMLParagraphElement, stories: (Node | null)[],
  scale: number, lineTop: number, fullHeight: number): EditorNoteEnd | undefined {
  const blank = p.previousElementSibling, prior = blank?.previousElementSibling;
  if (!p.dataset.hwpSourceWrap?.includes('"noteTerminal"') || stories.length !== 2 ||
      !(blank instanceof HTMLParagraphElement) || !(prior instanceof HTMLParagraphElement) ||
      !(scale > 0 && lineTop > 0 && fullHeight > lineTop) ||
      p.closest('td,th,li,[data-column-count],[data-document-textbox]')) return;
  const css = getComputedStyle(p);
  const width = p.getBoundingClientRect().width / scale + parseFloat(css.marginLeft);
  if (!(width > 0) || parseFloat(css.marginRight)) return;

  const root = document.createElement('div'), paper = document.createElement('div');
  const body = document.createElement('div'), notes = document.createElement('div');
  root.className = 'print-layout measuring';
  root.setAttribute('aria-hidden', 'true');
  paper.className = 'print-page';
  paper.style.cssText = `width:${width}px;height:${fullHeight}px`;
  body.className = 'tiptap print-content';
  body.style.cssText = 'top:0;left:0;width:100%';
  body.dataset.bodyHeight = String(fullHeight);
  notes.className = 'tiptap print-footnotes';
  notes.style.cssText = 'bottom:0;left:0;width:100%';
  for (const story of stories) {
    if (!(story instanceof HTMLElement) || !story.dataset.hwpFootnoteLayout) return;
    const copy = story.cloneNode(true) as HTMLElement;
    copy.className = 'document-note';
    copy.removeAttribute('style');
    notes.append(copy);
  }
  const paragraph = p.cloneNode(true) as HTMLParagraphElement;
  if (paragraph.hasAttribute('data-hwp-editor-note-end')) {
    paragraph.style.removeProperty('transform');
    delete paragraph.dataset.hwpEditorNoteEnd;
  }
  body.append(prior.cloneNode(true), blank.cloneNode(true), paragraph);
  paper.append(body, notes);
  root.append(paper);
  for (const widget of root.querySelectorAll('.ProseMirror-widget,.ProseMirror-trailingBreak')) widget.remove();
  document.body.append(root);
  try {
    const gap = layoutHwpFootnotes(notes);
    if (gap === undefined) return;
    const bounds = paper.getBoundingClientRect();
    const reserve = bounds.bottom - notes.getBoundingClientRect().top + gap;
    const before = lineTop - (paragraph.getBoundingClientRect().top - bounds.top);
    if (!(before >= 0 && fullHeight > reserve)) return;
    body.style.height = `${fullHeight - reserve}px`;
    body.style.paddingTop = `${before}px`;
    if (Math.abs(paragraph.getBoundingClientRect().height - p.getBoundingClientRect().height / scale) > .15 ||
        sourceFootnoteEndBottom(paragraph, body, notes) === undefined) return;
    const positions: EditorNoteEnd['notes'] = new Map();
    for (const [index, story] of [...notes.children].entries()) {
      const id = story.getAttribute('data-document-note'), label = story.firstElementChild?.getAttribute('data-hwp-footnote-label');
      if (!(story instanceof HTMLElement) || !id || !label || positions.has(id)) return;
      const separator = index ? '' : '--hwp-note-separator-width:' + notes.style.getPropertyValue('--hwp-note-separator-width') +
        ';--hwp-note-separator-stroke:' + notes.style.getPropertyValue('--hwp-note-separator-stroke') +
        ';--hwp-note-offset:' +
        (notes.getBoundingClientRect().top - story.getBoundingClientRect().top) + 'px';
      positions.set(id, { top: story.getBoundingClientRect().top - bounds.top, font: story.style.font, label, separator });
    }
    return { transform: paragraph.style.transform, reserve, width, notes: positions };
  } finally { root.remove(); }
}
