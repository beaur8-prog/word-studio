import type { HwpDocument } from '@rhwp/core';
import { validCellInk, type HwpCellInk } from '../hwp-cell-ink';
import { hwpWrapFingerprint, normalizeHwpWrapText, type HwpSourceWrap } from '../hwp-text-advances';
import type { NativeCellInkRun } from './source-caption-cell-line';
import type { HwpPaintedLine } from './paragraph-layout';

type Box = { x: number; y: number; w: number; h: number; pageIndex: number };
type Paint = NativeCellInkRun & { charX?: number[] };

/** Source line metrics can survive even when a cell crosses sheets. Require
 * the complete text, every stored cut and its actual ink inside the same grid. */
export function sourceCellInk(doc: HwpDocument, address: [number, number, number, number, number], boxes: readonly Box[],
  visible: readonly HwpPaintedLine[], pad: number, indent: number, read: (page: number) => readonly Paint[],
  continuation?: { nextPage: number; pitch: number; bottomPadding: number }): HwpSourceWrap | undefined {
  if (!boxes.length || !visible.length || visible.length > 16 || indent > 0) return;
  const [section,paragraph,control,cell,index] = address;
  const path = JSON.stringify([{ controlIndex: control, cellIndex: cell, cellParaIndex: index }]);
  const text = doc.getTextInCellByPath(section,paragraph,path,0,0xffffffff);
  if (text.length < 2 || text.length > 512 || /[\u0000-\u001f\ufffc]/u.test(text) || [...text].length !== text.length) return;
  const stored = JSON.parse(doc.getParagraphLineMetrics(section,paragraph,path));
  if (!stored.stored || stored.controlCount || stored.lines?.length !== visible.length) return;
  const first = boxes[0], width = first.w - 2 * pad;
  if (!(width > -indent) || boxes.some(box => Math.abs(box.x-first.x) > .16 || Math.abs(box.w-first.w) > .16)) return;
  const ink: HwpCellInk = { outer: first.w, textWidth: width, scale: 0, indent, fonts: [], lines: [], styles: [], words: [] };
  let at = 0;
  for (const [i,line] of visible.entries()) {
    const box = boxes.find(b => b.pageIndex === line.page);
    const stop = i+1 < visible.length ? stored.lines[i+1].textStart : text.length;
    if (!box || stored.lines[i].textStart !== at || !(stop > at && stop <= text.length) ||
        !(line.h > 0 && line.y >= box.y-.2 && line.y + line.h <= box.y+box.h+.2)) return;
    const runs = read(line.page).filter(run => run.secIdx === section && run.parentParaIdx === paragraph &&
      run.cellPath?.length === 1 && run.cellPath[0].controlIndex === control && run.cellPath[0].cellIndex === cell &&
      run.cellPath[0].cellParaIndex === index && run.text && run.charStart! >= at && run.charStart! < stop &&
      Math.abs(run.y-line.y) <= line.h * .35);
    if (!runs.length || runs[0].x < box.x-.16 || runs.at(-1)!.x+runs.at(-1)!.w > box.x+box.w+.16) return;
    for (const [j,run] of runs.entries()) {
      const literal = run.text!, xs = run.charX, face = run.fontFamily;
      if (run.charStart !== at || text.slice(at,at+literal.length) !== literal || !face || run.bold || run.italic ||
          !xs || xs.length !== literal.length+1 || !xs.every(Number.isFinite) || Math.abs(xs[0]) > .16 ||
          !run.ratio || !(run.ratio >= .5 && run.ratio < 1) || ink.scale && Math.abs(run.ratio*100-ink.scale) > .01 ||
          !(run.h > 0 && run.w > 0) || !run.fontSize || !Number.isFinite(run.letterSpacing)) return;
      ink.scale = Math.round(run.ratio*100);
      if (!ink.fonts.includes(face)) ink.fonts.push(face);
      const style: HwpCellInk['styles'][number] = [at+literal.length, ink.fonts.indexOf(face),
        Math.round(run.fontSize*1.5),Math.round(run.letterSpacing!*15)];
      const prior = ink.styles.at(-1);
      if (prior && prior[1]===style[1] && prior[2]===style[2] && prior[3]===style[3]) prior[0]=style[0];
      else ink.styles.push(style);
      const end = j+1 < runs.length ? runs[j+1].x-run.x : run.w;
      for (const group of literal.matchAll(/ +|[^ ]+/gu)) {
        const start = group.index!, tail = start+group[0].length;
        const dx = (tail===literal.length ? end : xs[tail])-xs[start];
        if (!(dx > 0) || xs.slice(start+1,tail).some((x,k) => x < xs[start+k])) return;
        ink.words.push([at+tail,Math.round(dx*10)]);
      }
      at += literal.length;
    }
    if (at!==stop) return;
    ink.lines.push(at);
  }
  const ends = ink.lines.map(offset => normalizeHwpWrapText(text.slice(0,offset)).length);
  if (at!==text.length || !ends.every((end,i) => end>(ends[i-1]||0)) || !validCellInk(ink,ends.at(-1)!)) return;
  if (continuation && boxes.length === 2 && visible.length > 1 && boxes[1].pageIndex === first.pageIndex + 1 &&
      continuation.nextPage === boxes[1].pageIndex && visible.every(line => line.page === first.pageIndex)) {
    const last = visible.at(-1)!;
    const remaining = first.y + first.h - continuation.bottomPadding - last.y - last.h;
    if (remaining >= -.16 && remaining < continuation.pitch - last.h + .16) ink.endsOnSplit = true;
  }
  const proof = { fingerprint:hwpWrapFingerprint(text), ends, cellInk:ink };
  if (JSON.stringify(proof).length <= 1600) return proof;
}
