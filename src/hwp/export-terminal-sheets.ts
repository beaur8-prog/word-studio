import type { HwpDocument } from '@rhwp/core';
import { strFromU8, strToU8, zipSync } from 'fflate';
import documentLimits from '../../electron/document-limits.json';
import { hwpWrapFingerprint } from '../hwp-text-advances';
import { nativeBodyRuns, nativePaintedControls } from './export-binary-pages';
import { paragraphText, readParts } from './native-column-lines';
import { binaryProfile, editSpacings } from './native-flow-grid';
import { elementRanges } from './markup-ranges';
import type { NativePrintPlan } from './export-table-lead';

type Owner = { section: number; index: number };
type Sheet = { key: string; overflow: number; blank?: Owner };
function sheets(doc: HwpDocument, compareTableSize = true) {
  const out: Sheet[] = [];
  for (let i = 0; i < doc.pageCount(); i++) {
    const info = JSON.parse(doc.getPageInfo(i)),
      bottom = info.height - info.marginBottom - info.marginFooter;
    const runs = nativeBodyRuns(doc, i),
      controls = nativePaintedControls(doc, i);
    const text = runs.filter((r) => r.text.length > 0);
    const key = hwpWrapFingerprint(
      JSON.stringify([
        text.map((r) => [r.secIdx, r.paraIdx, r.cellPath, r.charStart, r.text]),
        controls.map((c) => [
          c.secIdx,
          c.paraIdx,
          c.controlIdx,
          c.type,
          c.rowStart,
          c.rowEnd,
          compareTableSize || c.type !== 'table' ? Math.round(c.w) : null,
          compareTableSize || c.type !== 'table' ? Math.round(c.h) : null,
        ]),
      ]),
    );
    const blank =
      runs.length === 1 && !runs[0].text && !runs[0].cellPath?.length && !controls.length
        ? { section: runs[0].secIdx, index: runs[0].paraIdx }
        : undefined;
    out.push({ key, blank, overflow: text.reduce((v, r) => v + (r.y + r.h > bottom + 2 ? r.text.length : 0), 0) });
  }
  return out;
}

// Studio lays out a copy with physical page cuts. A taller fallback face
// can push the final empty paragraph alone onto a new sheet immediately
// before one of those cuts. Retain the paragraph, its formatting and all
// explicit user breaks. Release only the redundant, witnessed guide.
export function reclaimTerminalSheets(
  Core: typeof HwpDocument,
  doc: HwpDocument,
  plan: NativePrintPlan | undefined,
  format: 'hwp' | 'hwpx',
) {
  const samples = plan?.flowLines,
    keys = plan?.measuredCuts;
  if (!samples?.length || !keys?.length || doc.pageCount() > 512) return doc;
  const target = Math.max(plan!.pages, samples[0][2]);
  if (doc.pageCount() <= target || samples.some((s) => s[2] !== samples[0][2])) return doc;
  let candidate: HwpDocument | undefined;
  try {
    const before = sheets(doc);
    if (!before.some((item) => item.blank)) return doc;
    const files = readParts(doc),
      header = 'Contents/header.xml';
    const shapes = editSpacings(strFromU8(files[header]));
    const allowed = new Set(keys),
      unique = new Map<string, number>();
    for (const sample of samples)
      if (allowed.has(sample[7][0])) unique.set(sample[7][0], (unique.get(sample[7][0]) || 0) + 1);
    const removed = new Set<number>();
    for (let section = 0; section < doc.getSectionCount(); section++) {
      const file = 'Contents/section' + section + '.xml';
      const xml = strFromU8(files[file]),
        owners = elementRanges(xml, 'hp:p');
      if (
        owners.length !== doc.getParagraphCount(section) ||
        JSON.parse(doc.getColumnDef(section)).columnCount !== 1
      )
        continue;
      let start = 0,
        body = '';
      for (let page = 1; page + 1 < before.length; page++) {
        const anchor = before[page].blank;
        if (!anchor || anchor.section !== section || anchor.index < 1) continue;
        const left = owners[anchor.index],
          right = owners[anchor.index + 1];
        if (
          !left ||
          !right ||
          right.start < start ||
          shapes.hard(left) ||
          !shapes.hard(right) ||
          paragraphText(left.inner) ||
          /<hp:(?!run\b|t\b|lineseg(?:array)?\b)/.test(left.inner) ||
          // Fixed-width and nonbreaking spaces are text in the following
          // paragraph. paragraphText includes them in the live fingerprint.
          /<hp:(?!(?:run|t|fwSpace|nbSpace|lineseg|linesegarray)\b)/.test(right.inner)
        )
          continue;
        const text = paragraphText(right.inner).replace(/[\u00a0\u2007]/g, ' '),
          key = hwpWrapFingerprint(text);
        if (!text.trim() || unique.get(key) !== 1) continue;
        const next = nativeBodyRuns(doc, page + 1).find((r) => r.text);
        if (!next || next.secIdx !== section || next.paraIdx !== anchor.index + 1 || next.cellPath?.length)
          continue;
        const open = shapes.soft(right.open);
        if (!open) continue;
        body += xml.slice(start, right.start) + open;
        start = right.start + right.open.length;
        removed.add(page);
        unique.delete(key);
      }
      if (start) files[file] = strToU8(body + xml.slice(start));
    }
    if (!removed.size || before.length - removed.size < target) return doc;
    files[header] = strToU8(shapes.finish());
    candidate = new Core(zipSync(files, { level: 1 }));
    const saved = new Core(format === 'hwp' ? candidate.exportHwp() : candidate.exportHwpx());
    try {
      if (saved.getSectionCount() !== doc.getSectionCount() || saved.pageCount() !== before.length - removed.size)
        return doc;
      const expected = before.filter((_, i) => !removed.has(i));
      const result = sheets(saved);
      if (!result.every((s, i) => s.key === expected[i].key && s.overflow <= expected[i].overflow)) return doc;
      const accepted = candidate;
      candidate = undefined;
      return accepted;
    } finally {
      saved.free();
    }
  } catch {
    // Optional readback must never make an otherwise valid save fail.
    return doc;
  } finally {
    candidate?.free();
  }
}
// An empty paragraph that fits in the transient HWPX can overflow only
// on binary readback. The normal HWP profile keeps the actual break and
// all body streams intact. Require its reopened output to place every
// text run and control on the same page as the measured layout.
export function restoreBinarySheetProfile(
  Core: typeof HwpDocument,
  source: HwpDocument,
  binary: HwpDocument,
  bytes: Uint8Array,
  plan: NativePrintPlan | undefined,
  loss: string,
) {
  const target = plan?.pages;
  if (!target || target > 512 || plan.flowLines?.[0]?.[2] !== target ||
      source.pageCount() !== target || binary.pageCount() !== target + 1) return;
  let alternate: HwpDocument | undefined;
  try {
    const spill = sheets(binary);
    if (!spill.some((sheet, i) => sheet.blank && i && i < target)) return;
    let verified: Uint8Array | undefined;
    alternate = binaryProfile(Core, bytes, (next, saved) => {
      if (next.pageCount() !== target || next.getSectionCount() !== source.getSectionCount()) return false;
      // The two profiles may reserve different border widths. Compare
      // the actual grid owners, cuts and painted cells on each sheet.
      const expected = sheets(source, false);
      if (!sheets(next, false).every((s, i) => s.key === expected[i].key && s.overflow <= expected[i].overflow))
        return false;
      verified = saved;
      return true;
    });
    if (!alternate || !verified) return;
    const output = alternate.exportHwpWithReport();
    try {
      if (output.contentLoss() === loss && verified.length <= documentLimits.documentFileBytes) return { bytes: verified, pages: target };
    } finally {
      output.free();
    }
  } catch {
    // Keep the verified binary on any disagreement.
  } finally {
    alternate?.free();
  }
}
