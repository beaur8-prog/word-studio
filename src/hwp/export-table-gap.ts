import type { HwpDocument } from '@rhwp/core';
import { nativeBodyRuns, nativePaintedControls, type NativePaintedControl } from './export-binary-pages';

export type SplitTableGap = { page: number; text: string; gap: number; width: number };

/** The same logical table ID must have crossed an actual print boundary.
 * Take the gap before detaching fragments, while margins are resolved. */
export function measuredSplitTableGaps(layout: HTMLElement): SplitTableGap[] {
  const previous = new Map<string, number>();
  const gaps: SplitTableGap[] = [];
  for (const table of layout.querySelectorAll<HTMLTableElement>('table[data-export-grid]')) {
    const sheet = table.closest<HTMLElement>('.print-page'),
      page = Number(sheet?.dataset.page) - 1;
    if (!sheet || !Number.isInteger(page) || page < 0) continue;
    const id = table.dataset.exportGrid!;
    const prior = previous.get(id);
    previous.set(id, page);
    const next = table.nextElementSibling;
    if (
      prior !== page - 1 ||
      !(next instanceof HTMLParagraphElement) ||
      next.matches('[data-print-paragraph-fragment]') ||
      next.querySelector('br,img,table,svg,[data-docx-tab],[data-document-field],[data-note-reference]') ||
      parseFloat(getComputedStyle(next).marginTop)
    )
      continue;
    const text = next.textContent ?? '';
    if (!text.trim() || text.length > 4096) continue;
    const box = table.getBoundingClientRect(),
      gap = next.getBoundingClientRect().top - box.bottom;
    if (gap > 0 && Math.abs(parseFloat(getComputedStyle(table).marginBottom) - gap) < 0.2)
      gaps.push({ page, text, gap, width: box.width });
  }
  return gaps;
}

const sameTable = (a: NativePaintedControl, b: NativePaintedControl) =>
  a.type === 'table' &&
  !a.cellPath?.length &&
  a.secIdx === b.secIdx &&
  a.paraIdx === b.paraIdx &&
  a.controlIdx === b.controlIdx;

function measure(doc: HwpDocument, table: NativePaintedControl, proof: SplitTableGap) {
  const { secIdx: s, paraIdx: p } = table;
  if (
    p + 1 >= doc.getParagraphCount(s) ||
    doc.getParagraphLength(s, p) ||
    doc.getTextRange(s, p + 1, 0, 0xffffffff) !== proof.text
  )
    return;
  const next = nativeBodyRuns(doc, proof.page).find(
    (r) => r.secIdx === s && r.paraIdx === p + 1 && !r.cellPath?.length && r.text,
  );
  if (!next || next.charStart !== 0) return;
  return next.y - table.y - table.h;
}

// Comparing only the global text misses a displaced line at the top
// of the next page. Check every owner, cell, line and grid per sheet.
function retainedPages(doc: HwpDocument, candidate: HwpDocument) {
  const pageSignature = (source: HwpDocument, page: number) =>
    JSON.stringify([
      nativeBodyRuns(source, page).map((r) => [
        r.secIdx,
        r.parentParaIdx,
        r.paraIdx,
        r.charStart,
        r.cellPath,
        r.text,
        r.x,
        r.w,
        r.h,
      ]),
      nativePaintedControls(source, page).map((t) => [
        t.secIdx,
        t.paraIdx,
        t.controlIdx,
        t.type,
        t.cellPath,
        t.x,
        t.w,
        t.h,
      ]),
    ]);
  for (let i = 0; i < doc.pageCount(); i++) if (pageSignature(doc, i) !== pageSignature(candidate, i)) return false;
  return true;
}

/** The native layout can ignore an outside bottom margin on the last
 * piece of a flow table. Preserve the real table property and reserve
 * the missing gap on its dedicated empty host, never on the user's next
 * paragraph. Reject the whole trial if any printed text or grid moves
 * to another sheet, or if the engine has already applied the gap. */
export function restoreSplitTableGaps(
  Core: typeof HwpDocument,
  doc: HwpDocument,
  proofs: readonly SplitTableGap[] | undefined,
  pages?: number,
) {
  if (!proofs?.length || !pages || doc.pageCount() !== pages) return doc;
  let candidate: HwpDocument | undefined;
  try {
    const wishes: { proof: SplitTableGap; table: NativePaintedControl; units: number; before: number }[] = [];
    for (const proof of proofs) {
      const prior = nativePaintedControls(doc, proof.page - 1);
      const tables = nativePaintedControls(doc, proof.page).filter(
        (t) =>
          t.type === 'table' &&
          !t.cellPath?.length &&
          Math.abs(t.w - proof.width) < 1.5 &&
          prior.some((p) => sameTable(p, t)),
      );
      if (tables.length !== 1) continue;
      const table = tables[0],
        { secIdx: s, paraIdx: p, controlIdx: c } = table;
      const props = JSON.parse(doc.getTableProperties(s, p, c));
      const host = JSON.parse(doc.getParaPropertiesAt(s, p));
      if (
        c ||
        host.spacingAfter ||
        props.treatAsChar ||
        props.hasCaption ||
        props.allowOverlap ||
        props.textWrap !== 'TopAndBottom' ||
        props.vertOffset ||
        !(props.outerBottom > 0) ||
        Math.abs(props.outerBottom / 75 - proof.gap) > 0.2
      )
        continue;
      const before = measure(doc, table, proof);
      if (before !== undefined && Math.abs(before) < 0.65)
        wishes.push({ proof, table, units: props.outerBottom, before });
    }
    if (!wishes.length) return doc;
    candidate = new Core(doc.exportHwpx());
    for (const { table, units } of wishes) {
      // ParaShape uses twice the stored HWPX paragraph distance.
      const adjusted = candidate.applyParaFormat(
        table.secIdx,
        table.paraIdx,
        JSON.stringify({ spacingAfter: units * 2 }),
      );
      if (!JSON.parse(adjusted).ok) return doc;
    }
    if (candidate.pageCount() !== pages || !retainedPages(doc, candidate)) return doc;
    for (const { proof, table, before } of wishes) {
      const after = nativePaintedControls(candidate, proof.page).find((t) => sameTable(t, table));
      if (!after || Math.abs(after.y - table.y) > 0.1) return doc;
      const gap = measure(candidate, after, proof);
      if (gap === undefined || Math.abs(gap - before - proof.gap) > 0.2) return doc;
    }
    const accepted = candidate;
    candidate = undefined;
    return accepted;
  } catch {
    return doc;
  } finally {
    candidate?.free();
  }
}
