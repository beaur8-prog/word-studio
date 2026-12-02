import { inlineContainerHeight } from './hwp-row-reserve';
import { layoutHwpCellLines } from './hwp-cell-line-metrics';
import { matchesStoredWrap } from './hwp-text-advance-layout';
import { hwpWrapFingerprint, parseHwpSourceWrap } from './hwp-text-advances';

/** In a container with an observed height, use the font already painting the
 * terminal cell text for its line box. Check the original wrapping and the
 * actual glyph boxes before allowing the smaller natural row into page flow. */
export function layoutHwpContainerTerminal(table: HTMLTableElement) {
  const cell = table.rows[0]?.cells[0], p = cell?.lastElementChild;
  if (!(p instanceof HTMLParagraphElement) || p.dataset.hwpKoreanSerifStrut !== 'true' ||
      !p.dataset.hwpCellLine || p.dataset.hwpCellTerminal || !p.dataset.hwpSourceWrap ||
      !cell.querySelector(':scope > table') || !p.textContent || p.textContent.length > 1000) return;
  const height = inlineContainerHeight(table);
  if (!height || cell.getBoundingClientRect().height <= height + .15) return;
  const proof = parseHwpSourceWrap(p.dataset.hwpSourceWrap), text = p.textContent;
  if (!proof?.cellWidth || proof.ends.length < 2 || proof.fingerprint !== hwpWrapFingerprint(text) ||
      !matchesStoredWrap(p, text, proof.ends)) return;

  const range = document.createRange();
  const readGlyphs = (paragraph: HTMLElement) => {
    const walker = document.createTreeWalker(paragraph, NodeFilter.SHOW_TEXT);
    const boxes: DOMRect[] = [], families = new Set<string>();
    while (walker.nextNode()) {
      const node = walker.currentNode as Text;
      if (!node.data.trim()) continue;
      families.add(getComputedStyle(node.parentElement!).fontFamily);
      let offset = 0;
      for (const ch of node.data) {
        const start = offset;
        offset += ch.length;
        if (!ch.trim()) continue;
        range.setStart(node, start);
        range.setEnd(node, offset);
        boxes.push(range.getBoundingClientRect());
      }
    }
    return {boxes, families};
  };
  const original = readGlyphs(p), [family] = original.families;
  if (!family || original.families.size !== 1 || !original.boxes.length || getComputedStyle(p).fontFamily === family) return;
  const trial = p.cloneNode(true) as HTMLParagraphElement;
  p.replaceWith(trial);
  let keep = false;
  try {
    trial.style.fontFamily = family;
    layoutHwpCellLines(trial);
    if (trial.dataset.hwpCellTerminal !== 'true' || !matchesStoredWrap(trial, text, proof.ends)) return;
    const bounds = cell.getBoundingClientRect(), actual = readGlyphs(trial);
    if (Math.abs(bounds.height - height) > .15 || actual.families.size !== 1 ||
        !actual.families.has(family) || actual.boxes.length !== original.boxes.length) return;
    const dy = actual.boxes[0].top - original.boxes[0].top;
    keep = actual.boxes.every((box, i) => {
      const prior = original.boxes[i];
      return box.width > 0 && box.height > 0 && Math.abs(box.left - prior.left) <= .1 &&
        Math.abs(box.width - prior.width) <= .1 && Math.abs(box.height - prior.height) <= .1 &&
        Math.abs(box.top - prior.top - dy) <= .15 && box.left >= bounds.left && box.right <= bounds.right &&
        box.top >= bounds.top && box.bottom <= bounds.bottom;
    });
  } finally {
    if (!keep) trial.replaceWith(p);
  }
}
