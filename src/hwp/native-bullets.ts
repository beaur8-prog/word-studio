import type { HwpDocument } from '@rhwp/core';
import { strFromU8, strToU8, zipSync } from 'fflate';
import { hwpWrapFingerprint } from '../hwp-text-advances';
import type { PrintBullet } from './print-bullets';
import { elementRanges } from './markup-ranges';
import {
  attributes,
  bodyLines,
  lineArray,
  linkOffsets,
  metrics,
  paragraphText,
  readParts,
} from './native-column-lines';
import { flowShape, shapes } from './native-flow-grid';
import { nativeBodyRuns, nativePaintedControls } from './export-binary-pages';

type Target = { id: number; left: number; ordinal: number };
const ref = (tag: string) => Number(/\bparaPrIDRef="(\d+)"/.exec(tag)?.[1]);
const normalize = (s: string) => s.replace(/[\u00a0\u2007]/g, ' ');

function paintedLists(doc: HwpDocument, targets: Map<string, Target>, original: boolean) {
  const owners = new Map<string, string>(),
    objects: string[] = [];
  const seen = new Set<string>();
  const labels = new Map<string, number>();
  const rows = new Map<string, number[]>();
  const add = (pg: number, y: number, n: number, label: string) => {
    const key = pg + '/' + Math.round(y) + '/' + label;
    labels.set(key, (labels.get(key) ?? 0) + n);
  };
  let drift = 0;
  for (let pg = 0; pg < doc.pageCount(); pg++) {
    const sheet = JSON.parse(doc.getPageInfo(pg));
    const first = new Set<string>();
    for (const r of nativeBodyRuns(doc, pg)) {
      if (!Number.isInteger(r.paraIdx) && /^(?:•|\d+\.)$/.test(r.text)) {
        add(pg, r.y, 1, r.text);
        continue;
      }
      const owner = r.secIdx + '/' + r.paraIdx;
      const target = !r.cellPath?.length && targets.get(owner);
      // The native marker reserves its true advance. A word can move
      // to the next line within the same item; require the exact text
      // on that sheet and every line at its former baseline.
      const key = JSON.stringify([pg, owner, r.parentParaIdx, r.cellPath, target ? null : r.y]);
      let text = r.text;
      if (target && !first.has(owner)) {
        if (!text.trim()) continue;
        const left = sheet.marginLeft + target.left / 75;
        if (original) {
          if (!text.startsWith('• ')) return;
          add(pg, r.y, 1, target.ordinal ? target.ordinal + '.' : '•');
          text = text.slice(2);
        } else {
          const style = JSON.parse(doc.getParaPropertiesAt(r.secIdx, r.paraIdx));
          if (
            style.headType !== (target.ordinal ? 'Number' : 'Bullet') ||
            style.numberingId !== target.id ||
            Math.abs(r.x - left) > 1.25
          )
            return;
        }
        drift += Math.abs(r.x + (original ? (r.charX?.[2] ?? 0) : 0) - left);
        first.add(owner);
        seen.add(owner);
      }
      if (text && target) {
        const baselines = rows.get(key) ?? [];
        if (baselines.at(-1) !== r.y) baselines.push(r.y);
        rows.set(key, baselines);
      }
      if (text) owners.set(key, (owners.get(key) ?? '') + text);
    }
    for (const c of nativePaintedControls(doc, pg))
      objects.push(JSON.stringify([pg, c.secIdx, c.paraIdx, c.type, c.controlIdx, c.cellPath, c.x, c.y, c.w, c.h]));
  }
  if (seen.size !== targets.size) return;
  return { drift, rows, payload: JSON.stringify([[...owners].sort(), [...labels].sort(), objects]) };
}

/** Turn a paste-generated marker into a real Hancom bullet. The label
 * advance is one em plus the native percentage offset. Do not turn an
 * authored paragraph that happens to begin with a bullet into a list. */
export function restoreNativeBullets(
  Core: typeof HwpDocument,
  doc: HwpDocument,
  format: 'hwpx' | 'hwp',
  items?: readonly PrintBullet[],
) {
  if (!items?.length || items.length > 4096 || doc.pageCount() > 640) return doc;
  const byText = new Map<string, PrintBullet[]>(),
    counts = new Map<number, number>();
  for (const item of items) {
    const rows = byText.get(item[0]) ?? [];
    rows.push(item);
    byText.set(item[0], rows);
    if (item[3]) counts.set(item[3], (counts.get(item[3]) ?? 0) + 1);
  }
  let next: HwpDocument | undefined;
  try {
    const files = readParts(doc),
      header = 'Contents/header.xml';
    const xml = strFromU8(files[header]),
      definitions = shapes(xml);
    if (xml.includes('<hh:bullets') || !xml.includes('<hh:paraProperties ')) return doc;
    const bullets = new Map<number, number>(),
      updated = new Map<string, number>(),
      extra: string[] = [];
    const numbers = elementRanges(xml, 'hh:numbering');
    const sequences = new Map<
      number,
      { id: number; offset: number; next: number; section: number; paragraph: number }
    >();
    const targets = new Map<string, Target>();
    for (let s = 0; s < doc.getSectionCount(); s++) {
      const file = 'Contents/section' + s + '.xml',
        source = strFromU8(files[file]);
      const owners = elementRanges(source, 'hp:p');
      if (owners.length !== doc.getParagraphCount(s)) continue;
      let value = '',
        at = 0;
      for (const [i, p] of owners.entries()) {
        if (
          !p.inner.includes('<hp:t>• ') ||
          !bodyLines.test(p.inner) ||
          (/<hp:(?!run\b|t\b|lineBreak\b|linesegarray\b|lineseg\b)/.test(p.inner) && !linkOffsets(p.inner))
        )
          continue;
        const original = paragraphText(p.inner);
        if (!original.startsWith('• ')) continue;
        const key = hwpWrapFingerprint(normalize(original.slice(2)));
        const item = byText.get(key)?.shift();
        if (!item) continue;
        const [, marker, gap, sequence, ordinal] = item;
        const shape = definitions.get(ref(p.open));
        if (!shape || !shape.includes('type="NONE"') || !/horizontal="(?:LEFT|JUSTIFY)"/.test(shape)) continue;
        const [indent, left, right] = flowShape(shape);
        const lines = metrics(p.inner)[2],
          limit = original.length + 8 * (linkOffsets(p.inner)?.length ?? 0);
        if (
          Math.abs(left - marker) > 5 ||
          Math.abs(indent + gap) > 5 ||
          right ||
          !lines.length ||
          lines[0][0] ||
          !lines[0][2] ||
          lines.some((l, n) => n && (l[0] <= 2 || l[0] >= limit))
        )
          continue;
        const offset = Math.round(100 * (gap / lines[0][2] - (sequence ? 0.75 : 1)));
        if (offset < 0 || offset > 500) continue;
        let id = bullets.get(offset) ?? bullets.size + 1;
        if (sequence) {
          if (!numbers.length || sequences.size > 128) return doc;
          const group = sequences.get(sequence) ?? {
            id: numbers.length + sequences.size + 1,
            offset,
            next: 1,
            section: s,
            paragraph: i - 1,
          };
          if (ordinal !== group.next || group.section !== s || group.paragraph !== i - 1 || group.offset !== offset)
            return doc;
          id = group.id;
          group.next++;
          group.paragraph = i;
          sequences.set(sequence, group);
        } else {
          if (id > 128) return doc;
          bullets.set(offset, id);
        }
        const styleKey = ref(p.open) + '/' + id + '/' + !!sequence;
        let style = updated.get(styleKey);
        if (style === undefined) {
          style = definitions.size + extra.length;
          if (style > 65534) return doc;
          const definition = shape
            .replace(/<hh:paraPr\b[^>]*>/, (tag) => attributes(tag, { id: style! }))
            .replace(/<hh:align\b[^>]*>/, (tag) => attributes(tag, { horizontal: 'LEFT' }))
            .replace(/<hh:heading\b[^>]*>/, (tag) =>
              attributes(tag, { type: sequence ? 'NUMBER' : 'BULLET', idRef: id, level: 0 }),
            )
            .replace(/<hc:intent\b[^>]*>/g, (tag) => attributes(tag, { value: 0 }));
          extra.push(definition);
          updated.set(styleKey, style);
        }
        for (const l of lines.slice(1)) {
          l[0] -= 2;
          l[6] = lines[0][6];
          l[7] = lines[0][7];
        }
        const body = p.inner.replace(bodyLines, '').replace('<hp:t>• ', '<hp:t>');
        if (paragraphText(body) !== original.slice(2)) return doc;
        value +=
          source.slice(at, p.start) + attributes(p.open, { paraPrIDRef: style }) + body + lineArray(lines) + '</hp:p>';
        targets.set(s + '/' + i, { id, left: left + gap, ordinal });
        at = p.end;
      }
      if (at) files[file] = strToU8(value + source.slice(at));
    }
    if (!targets.size) return doc;
    const list = Array.from(
      bullets,
      ([offset, id]) =>
        '<hh:bullet id="' +
        id +
        '" char="•" useImage="0"><hh:paraHead level="0" align="LEFT" useInstWidth="0" autoIndent="1" widthAdjust="0" textOffsetType="PERCENT" textOffset="' +
        offset +
        '" numFormat="DIGIT" charPrIDRef="0" checkable="0"/></hh:bullet>',
    );
    let definitionsXml = xml;
    if (sequences.size) {
      const entries: string[] = [];
      for (const [sequence, group] of sequences) {
        if (counts.get(sequence) !== group.next - 1) return doc;
        const def = numbers[0];
        const opening = attributes(def.open, { id: group.id, start: 0 });
        const body = def.inner.replace(
          /<hh:paraHead\b[^>]*>[\s\S]*?<\/hh:paraHead>/,
          '<hh:paraHead start="1" level="1" align="LEFT" useInstWidth="0" autoIndent="1" widthAdjust="0" textOffsetType="PERCENT" textOffset="' +
            group.offset +
            '" numFormat="DIGIT" charPrIDRef="4294967295" checkable="0">^1.</hh:paraHead>',
        );
        entries.push(opening + body + '</hh:numbering>');
      }
      definitionsXml = xml
        .replace(/<hh:numberings\b[^>]*>/, (tag) => attributes(tag, { itemCnt: numbers.length + entries.length }))
        .replace('</hh:numberings>', () => entries.join('') + '</hh:numberings>');
    }
    files[header] = strToU8(
      definitionsXml
        .replace(
          /<hh:paraProperties\b[^>]*>/,
          (tag) =>
            (list.length ? '<hh:bullets itemCnt="' + list.length + '">' + list.join('') + '</hh:bullets>' : '') +
            attributes(tag, { itemCnt: definitions.size + extra.length }),
        )
        .replace('</hh:paraProperties>', () => extra.join('') + '</hh:paraProperties>'),
    );
    next = new Core(zipSync(files, { level: 1 }));
    const reopen = (d: HwpDocument) => new Core(format === 'hwp' ? d.exportHwp() : d.exportHwpx());
    const baseline = reopen(doc);
    try {
      const check = reopen(next);
      try {
        if (check.pageCount() !== baseline.pageCount() || check.getSectionCount() !== baseline.getSectionCount())
          return doc;
        const stored = JSON.parse(check.getBulletList());
        if (stored.length !== bullets.size || stored.some((b: { char: string }) => b.char !== '•')) return doc;
        const before = paintedLists(baseline, targets, true),
          after = paintedLists(check, targets, false);
        if (!before || !after || before.payload !== after.payload || after.drift >= before.drift) return doc;
        for (const [key, ys] of before.rows) {
          const actual = after.rows.get(key);
          if (!actual || actual.length !== ys.length || actual.some((y, i) => Math.abs(y - ys[i]) > 0.5)) return doc;
        }
        const out = next;
        next = undefined;
        return out;
      } finally {
        check.free();
      }
    } finally {
      baseline.free();
    }
  } catch {
    return doc;
  } finally {
    next?.free();
  }
}
