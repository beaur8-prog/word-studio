/** A continuous HWP header can start after an explicit page advance
 * and an empty body line above a grid. That line already leaves room
 * for the title. Reserve it once, on its own sheet. The leading empty
 * story paragraph collapses in the HWP HTML and regains a Word line
 * on DOCX import. Leave both paragraphs intact for editing and saving. */
export function layoutHwpReservedHeader(header: HTMLElement, blank: Element | null, next: Element | null, top: number, scale = 1) {
  const first = header.firstElementChild, title = header.lastElementChild;
  const reserved = !!(blank?.matches('p[data-exact-line-height]') && !blank.textContent?.trim() &&
    !blank.querySelector('img,svg,br:not(.ProseMirror-trailingBreak),[data-note-reference]') &&
    next?.matches('table,.tableWrapper') && next.querySelector('tr[data-hwp-grid-row]') &&
    header.children.length === 2 && first?.matches('p:empty') && title?.matches('p') && title.textContent?.trim() &&
    !header.querySelector('img,svg,br,table,[data-page-number]') &&
    parseFloat(header.style.top) + (header.getBoundingClientRect().height - first.getBoundingClientRect().height) / scale + 2
      <= top + blank.getBoundingClientRect().height / scale + .5);
  header.classList.toggle('hwp-reserved-header', reserved);
  return reserved;
}
