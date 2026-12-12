/** A placeable WMF may back a drawing and a run of blank writing lines.
 * The clipboard marks it inline even when the lines reserve its full height. */
export function restoreCellBackdrop(image: HTMLImageElement) {
  const anchor = image.closest('p');
  if (!anchor?.parentElement?.matches('td,th') || image.dataset.imageFloating ||
      anchor.textContent?.trim() || anchor.querySelectorAll('img').length !== 1) return;
  const height = Number(image.getAttribute('height'));
  let reserved = 0, drawing = false, lines = 0;
  for (let p: Element | null = anchor; p?.matches('p') && !p.textContent?.trim(); p = p.nextElementSibling) {
    const pitch = (p as HTMLElement).style.lineHeight;
    if (!pitch.endsWith('px') || ++lines > 100) return;
    if (p !== anchor && p.querySelector('img[data-hwp-object]')) drawing = true;
    reserved += parseFloat(pitch);
  }
  if (!drawing || lines < 4 || !(reserved >= height && reserved <= height * 1.2)) return;
  image.dataset.imageFloating = JSON.stringify({
    horizontalPosition: { relative: 'column', offset: 0 }, verticalPosition: { relative: 'paragraph', offset: 0 },
    wrap: { type: 0 }, behindDocument: true, allowOverlap: true, layoutInCell: true,
    margins: { left: 0, right: 0, top: 0, bottom: 0 },
  });
}

// When large inline illustrations wrap onto successive lines the default
// alphabetic baseline adds a descent below each bitmap, even with no text.
export function alignStackedIllustrations(image: HTMLImageElement) {
  const p = image.closest('p');
  if (!p || p.textContent?.trim() || p.closest('td,th') || p.dataset.wordTextAlignment) return;
  const images = [...p.querySelectorAll('img')];
  if (images.length >= 2 && images.every(img => !img.dataset.imageFloating &&
      Number(img.getAttribute('height')) > 100 && Number(img.getAttribute('width')) > 300))
    p.dataset.wordTextAlignment = 'top';
}

// These measurements are local to the native reader. Consume them once, before
// HTML import. The resulting paragraphs and tables remain regular Word blocks.
export function applyHwpFlow(root: DocumentFragment) {
  for (const p of root.querySelectorAll<HTMLElement>('p[data-hwp-space-break]')) {
    const [start, available] = p.dataset.hwpSpaceBreak!.split(' ').map(Number);
    delete p.dataset.hwpSpaceBreak;
    const span = p.firstElementChild;
    if (p.children.length !== 1 || !span?.matches('span') || span.childNodes.length !== 1 ||
        span.firstChild?.nodeType !== Node.TEXT_NODE || p.textContent?.trim() !== span.textContent?.trim()) continue;
    const run = span.firstChild as Text;
    const chars = Array.from(run.data);
    if (!Number.isInteger(start) || start < 3 || chars.slice(start - 3, start + 6).join('') !== ' '.repeat(9)) continue;
    run.splitText(chars.slice(0, start).join('').length).before(root.ownerDocument.createElement('br'));
    delete p.dataset.hwpSourceWrap;
    p.dataset.hwpFitLine = available + ' 2 spaces';
  }
  const blocks = [...root.children] as HTMLElement[];
  const boxes = blocks.map(el => {
    const values = el.dataset.hwpGuide?.split(' ').map(Number);
    if (!values || values.length !== 7 || !values.every(Number.isFinite)) return;
    const [page, y, height, width, lines, top, body] = values;
    return { page, y, height, width, lines, top, body };
  });
  for (const el of root.querySelectorAll<HTMLElement>('[data-hwp-guide]')) delete el.dataset.hwpGuide;
  if (!boxes.some(Boolean)) return;
  const cuts = new Map<HTMLElement, number>();
  let last = -1, boundary = true;
  for (let i = 0; i < blocks.length; i++) {
    const el = blocks[i], box = boxes[i], next = boxes[i+1];
    if (el.matches('[data-page-break],[data-section-page],[data-column-count]')) {
      boundary = true;
      last = -1;
    }
    if (!box) continue;
    const head = box.y >= box.top - 1 && box.y <= box.top + 12;
    if (!boundary && box.page === last + 1 && head &&
        (el.textContent?.trim() || el.matches('table') || el.querySelector('img'))) {
      // Do not let the wrapping area of a page-relative picture leak back onto
      // the preceding paper. A title can also fit there without its table.
      const cut = root.ownerDocument.createElement('div');
      cut.dataset.pageBreak = 'true';
      el.before(cut);
      cuts.set(cut, box.page + 1);
    }
    const first = boundary || box.page !== last;
    boundary = false;
    last = box.page;
    if (el.tagName === 'TABLE' && el.dataset.hwpInlineTableTop && !el.dataset.hwpCenteredBorders &&
        !el.dataset.tableAnchor && next?.page === box.page && next.lines === 1) {
      // In a paragraph/table/paragraph sequence the browser collapses the
      // two touching margins. Use the measured gap only when the native
      // spacing on both sides independently accounts for the difference.
      const before = boxes[i - 1], label = blocks[i - 1], following = blocks[i + 1];
      const top = Number(el.dataset.hwpInlineTableTop) / 75;
      const bottom = parseFloat(el.style.marginBottom);
      const space = parseFloat(following.style.marginTop);
      if (before?.page === box.page && before.lines === 1 && label.style.lineHeight.endsWith('px') &&
          top > 0 && top <= 12 && bottom > 0 && space > 0 && space <= 8 &&
          Math.abs(next.y - box.y - box.height - bottom - space) < .2) {
        const gap = box.y - before.y - parseFloat(label.style.lineHeight);
        const collapsed = blocks[i - 2]?.tagName === 'TABLE' ? parseFloat(label.style.marginTop) || 0 : 0;
        if (Math.abs(gap - top - collapsed) < .2 && !(parseFloat(label.style.marginBottom) > 0))
          label.style.marginBottom = gap + 'px';
        el.style.marginBottom = (bottom + space) + 'px';
      }
    }
    if (el.tagName !== 'P' || box.lines !== 1 || box.width < 12 || box.width > box.body + 1 ||
        !el.textContent?.trim() || /[\t\n]/.test(el.textContent) ||
        el.querySelector('img,br,svg,sup,sub,[data-hwp-source-tracking]')) continue;
    const centered = el.style.textAlign === 'center';
    // Some forms position a short label with a long run of typed spaces.
    // Only use the run's total advance when it includes the padding itself.
    if (!centered && !el.dataset.hwpSourceWrap && !el.dataset.hwpBodyLine &&
        el.children.length === 1 && /^ {24,}\S/.test(el.firstElementChild?.textContent ?? '') &&
        box.width > box.body / 2 && box.width < box.body - 2) {
      el.dataset.hwpFitLine = [box.body, 1, box.width].join(' ');
      continue;
    }
    if ((first && head || centered && box.height >= 18) && !el.dataset.hwpSourceWrap && !el.dataset.hwpBodyLine) {
      // Trailing fill spaces can belong to the run width but hang outside
      // its painted line. They are not a reliable measure of tracking.
      if (!/ {2,}$/.test(el.textContent)) el.dataset.hwpFitLine = [box.body, 1, box.width].join(' ');
      // Place the first line at the top of the type area, retaining the rest
      // of its leading below it. Extra space is real paragraph spacing.
      const pitch = parseFloat(el.style.lineHeight);
      if (first && head && el.style.lineHeight.endsWith('px') && pitch > box.height + 1 &&
          pitch < box.height * 2.2 && box.height >= 10 && next?.page === box.page) {
        const distance = next.y - box.y;
        if (distance >= box.height && Math.abs(distance - pitch) <= 10) {
          el.style.lineHeight = box.height + 'px';
          // A native grid already budgets its outside borders. Keep the
          // original paragraph advance in tightly filled forms.
          const advance = blocks[i + 1].dataset.hwpNativeGrid ? Math.min(pitch, distance) : distance;
          el.style.marginBottom = (advance - box.height) + 'px';
        }
      }
    }
  }
  if (cuts.size) return [...root.querySelectorAll<HTMLElement>('[data-page-break]')].map(el => cuts.get(el) ?? 0);
}
