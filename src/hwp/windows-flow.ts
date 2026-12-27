import { parseHwpTableContinuation } from '../hwp-table-continuation';
import { imageFloating } from '../image-floating';
import { hwpWrapFingerprint, parseHwpSourceWrap } from '../hwp-text-advances';
import type { HwpFlowBox } from './measured-flow';

// The HWP reader paints text in physical CSS pixels. On Windows a
// substituted face can add a line, even when glyphs still fit the sheet.
// The caller gates these adjustments on the actual renderer platform.
type Guides = ReadonlyArray<HwpFlowBox | undefined>;

// A repeated grid has independent measurements of the header, line
// ends and glyph advances. Only use a fixed split when its merged
// continuation also identifies the original row positions.
export function measuredWindowsGrid(p: HTMLElement) {
  const table = p.closest('table');
  if (table?.dataset.hwpHeaderEdge !== 'true' || table.dataset.hwpCenteredBorders !== 'continuation') return false;
  const value = table.dataset.hwpTableContinuation;
  return value === undefined || !!parseHwpTableContinuation(value)?.overhang?.merged;
}

export function fitWindowsLeading(blocks: HTMLElement[], boxes: Guides, i: number) {
  const el = blocks[i], box = boxes[i], next = boxes[i + 1];
  // A full-width page-relative scan excludes even the final few pixels
  // of a heading. A taller Windows header moves the heading's baseline
  // down into this exclusion zone. Keep the original scan size and anchor.
  const scan = boxes[i + 2];
  if (box && box.lines === 0 && !el.hasChildNodes() && !el.id && box.height >= 8 &&
      Math.abs(box.y - box.top) < .2 && el.style.lineHeight.endsWith('px') &&
      next?.page === box.page && next.lines === 1 && blocks[i + 1].tagName === 'P' &&
      blocks[i + 1].style.lineHeight.endsWith('px') && scan?.page === box.page && scan.lines === -1 &&
      scan.width >= box.body * .98 && scan.height > (box.bottom - box.top) * .8 &&
      scan.y + scan.height <= box.bottom && Math.abs(next.y - box.y - parseFloat(el.style.lineHeight)) < .2 &&
      Math.abs(scan.y - next.y - parseFloat(blocks[i + 1].style.lineHeight)) < .2) {
    const image = blocks[i + 2].querySelector<HTMLImageElement>('img[data-image-floating]');
    const g = imageFloating(image?.dataset.imageFloating);
    if (g?.wrap?.type === 3 && g.verticalPosition.relative === 'page' &&
        Math.abs((g.verticalPosition.offset ?? 0) / 9525 - scan.y) < 1 &&
        parseFloat(el.style.lineHeight) > box.height) el.style.lineHeight = box.height + 'px';
  }
}

// A Windows font or border can push the last intact line onto the
// following sheet. Share the measured excess only between empty spacers
// on the same sheet. Keep all text, font sizes, grids and authored breaks.
export function fitWindowsTerminalSpacing(markup: string, print: HTMLElement, targets: number[]) {
  const sheets = print.querySelectorAll<HTMLElement>('.print-page .print-content');
  const root = document.createElement('template');
  root.innerHTML = markup;
  const cuts = root.content.querySelectorAll<HTMLElement>('[data-page-break]');
  if (cuts.length !== targets.length) return;
  let changed = false;
  for (const [i, cut] of [...cuts].entries()) {
    const end = cut.previousElementSibling;
    if (!targets[i] || !(end instanceof HTMLParagraphElement)) continue;
    const wrap = parseHwpSourceWrap(end.dataset.hwpSourceWrap), line = wrap?.authoredNativeLine;
    if (!line || line.origin.page + 1 !== targets[i] || !end.textContent?.trim() ||
        hwpWrapFingerprint(end.textContent) !== wrap.fingerprint) continue;
    const sheet = sheets[line.origin.page - 1], spill = sheets[line.origin.page]?.firstElementChild;
    const last = sheet?.lastElementChild;
    if (!last || !(spill instanceof HTMLParagraphElement) || spill.dataset.hwpSourceWrap !== end.dataset.hwpSourceWrap ||
        spill.textContent !== end.textContent || last.textContent !== end.previousElementSibling?.textContent) continue;
    const frame = sheet.getBoundingClientRect(), height = spill.getBoundingClientRect().height;
    if (Math.abs(line.width - frame.width) > 1 || Math.abs(line.top + line.size - frame.height) > 1 ||
        Math.abs(height - line.pitch) > 1) continue;
    const room = Math.ceil(last.getBoundingClientRect().bottom + height - frame.bottom + 1);
    if (room <= 0 || room > height * .8) continue;
    const gaps: HTMLElement[] = [];
    let total = 0;
    let printed: Element | null = last;
    for (let p: Element | null = end.previousElementSibling; p && printed; p = p.previousElementSibling) {
      if (!p.matches('p,table') || p.tagName !== printed.tagName || p.textContent !== printed.textContent) break;
      printed = printed.previousElementSibling;
      if (!(p instanceof HTMLParagraphElement) || p.hasChildNodes() || p.id || p.dataset.hwpBodyLine ||
          !p.style.lineHeight.endsWith('px')) continue;
      const h = parseFloat(p.style.lineHeight);
      if (h >= 4 && h < height) { total += h; gaps.push(p); }
    }
    if (gaps.length < 3 || room > total * .35) continue;
    for (const gap of gaps) {
      const value = Math.floor(parseFloat(gap.style.lineHeight) * (1 - room / total) * 15) / 15;
      gap.style.lineHeight = value + 'px';
      gap.style.setProperty('--exact-line-height', gap.style.lineHeight);
    }
    changed = true;
  }
  return changed ? root.innerHTML : undefined;
}
