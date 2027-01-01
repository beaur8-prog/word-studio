import type { HwpDocument } from '@rhwp/core';
import { strFromU8, strToU8, zipSync } from 'fflate';
import { flowLineAttribute, parseFlowLine, type FlowLine } from '../hwp-flow-line';
import { hwpWrapFingerprint } from '../hwp-text-advances';
import { attributes, bodyLines, metrics, paragraphText, readParts, restoreParagraph } from './native-column-lines';
import { elementRanges } from './markup-ranges';
import { layoutSource, paper, flowShape, editSpacings, binaryProfile, restoreFlowGrids } from './native-flow-grid';
import { nativeBodyRuns, nativePaintedControls } from './export-binary-pages';

type Owner = ReturnType<typeof elementRanges>[number];
const shapeId = (tag: string) => Number(/\bparaPrIDRef="(\d+)"/.exec(tag)?.[1]);
const breakBefore = (shape: string) => /<hh:breakSetting\b[^>]*\bpageBreakBefore="1"/.test(shape);
function plain(inner: string) {
  // Joining across a control, field or note would change its owner.
  return !/<hp:(?!(?:run|t|tab|fwSpace|nbSpace|lineBreak|linesegarray|lineseg)\b)/.test(inner);
}
// A header or footer may be owned by the final run of a body paragraph.
// It has its own paragraphs and line records. Leave those controls attached
// to the story writer and count only body text before the first one here.
function withoutTrailingStories(inner: string) {
  if (!inner.includes('<hp:ctrl>')) return inner;
  const controls = elementRanges(inner, 'hp:ctrl');
  if (!controls.length) return inner;
  let end = inner.length;
  for (let i = controls.length - 1; i >= 0; i--) {
    const c = controls[i];
    const rest = inner.slice(c.end, end).replace(bodyLines, '');
    if (!/^<hp:(?:header|footer)\b/.test(c.inner) || rest.replace(/<\/?hp:run\b[^>]*>/g, '')) return inner;
    end = c.start;
  }
  return inner.slice(0, end) + (bodyLines.exec(inner)?.[0] ?? '');
}

// Word can turn a change of first-page furniture into a section break.
// An HWP section definition and each leading control occupy eight UTF-16
// positions, but none of them belongs to the paragraph's visible string.
function firstBody(inner: string) {
  if (!inner.includes('<hp:secPr ')) return;
  const controls = elementRanges(inner, 'hp:ctrl');
  if (!controls.length || controls.some((c) => !/^<hp:(?:colPr|header|footer)\b/.test(c.inner))) return;
  const end = controls.at(-1)!.end;
  const prefix = inner.slice(0, end);
  let outside = '',
    at = 0;
  for (const c of controls) {
    outside += inner.slice(at, c.start);
    at = c.end;
  }
  const section = /<hp:secPr\b[^>]*>[\s\S]*?<\/hp:secPr>/;
  if (!section.test(outside) || outside.replace(section, '').replace(/<\/?hp:run\b[^>]*>/g, '')) return;
  const body = inner.slice(end);
  if (!plain(body) || !paragraphText(body).trim()) return;
  return { prefix, body, units: (controls.length + 1) * 8 };
}

export function readFlowLines(doc: HwpDocument, source = layoutSource(doc)) {
  let bytes = 0;
  const pages = doc.pageCount();
  return (section: number, index: number) => {
    if (pages < 2 || pages > 10000 || bytes > 4 * 1024 * 1024) return '';
    const record = source(section, index);
    if (!record) return '';
    const { owner, definitions, size } = record;
    if (!bodyLines.test(owner.inner)) return '';
    const first = index === 0 && firstBody(owner.inner);
    const inner = first ? first.body : withoutTrailingStories(owner.inner);
    if (!plain(inner)) return '';
    const shape = definitions.get(shapeId(owner.open));
    if (!shape) return '';
    const hard = owner.open.includes(' pageBreak="1"') || breakBefore(shape);
    const line = metrics(inner);
    if (first) {
      for (const entry of line[2])
        if (entry[0]) {
          if (entry[0] <= first.units) return '';
          entry[0] -= first.units;
        }
    }
    const proof: FlowLine = [
      ...size,
      pages,
      section,
      index,
      paragraphText(inner).length,
      +hard,
      line,
      flowShape(shape),
    ];
    const value = JSON.stringify(proof);
    if (!parseFlowLine(value)) return '';
    bytes += value.length;
    return ' ' + flowLineAttribute + '="' + value.replaceAll('"', '&quot;') + '"';
  };
}

type Match = { from: number; to: number; proof: FlowLine };
const keyOf = (s: string) => hwpWrapFingerprint(s.replace(/[\u00a0\u2007]/g, ' '));
function matchLines(owners: Owner[], samples: FlowLine[], hard: (p: Owner) => boolean) {
  // Match unique nonempty paragraphs first, then extend in both directions
  // to account for repeated list labels and empty lines. Never search for
  // an empty paragraph without an already matched, adjacent owner.
  const keys = new Map<string, FlowLine | null>();
  const positions = new Map<number, FlowLine>();
  const strings = owners.map((p) => (plain(p.inner) ? paragraphText(p.inner) : undefined));
  let longest = 0;
  for (const sample of samples) {
    const key = sample[7][0];
    keys.set(key, keys.has(key) ? null : sample);
    positions.set(sample[4], sample);
    longest = Math.max(longest, sample[5]);
  }
  const anchors = new Map<string, Match | null>();
  for (let i = 0; i < owners.length; i++) {
    let text = strings[i];
    if (!text?.trim()) continue;
    for (let j = i; j < Math.min(i + 10, owners.length); j++) {
      if (j > i) {
        if (!hard(owners[j]) || !strings[j]?.trim()) break;
        text += strings[j];
      }
      if (text.length > longest) break;
      const key = keyOf(text);
      const proof = keys.get(key);
      if (proof && proof[5] === text.length) anchors.set(key, anchors.has(key) ? null : { from: i, to: j, proof });
    }
  }
  const matched = new Map<number, Match>(),
    claimed = new Set<number>(),
    used = new Set<number>();
  const include = (match: Match) => {
    const { from, to, proof } = match;
    if (used.has(proof[4])) return false;
    for (let i = from; i <= to; i++) if (claimed.has(i)) return false;
    for (let i = from; i <= to; i++) claimed.add(i);
    matched.set(from, match);
    used.add(proof[4]);
    return true;
  };
  const unique = [...anchors.values()].filter((m): m is Match => !!m).sort((a, b) => a.from - b.from);
  let last = -1;
  for (const match of unique) {
    if (match.proof[4] <= last) continue;
    if (include(match)) last = match.proof[4];
  }
  for (const match of [...matched.values()]) {
    for (const step of [-1, 1]) {
      let i = step === -1 ? match.from - 1 : match.to + 1;
      let p = match.proof[4] + step;
      while (i >= 0 && i < owners.length && !claimed.has(i)) {
        const proof = positions.get(p),
          text = strings[i];
        if (
          !proof ||
          text === undefined ||
          proof[5] !== text.length ||
          proof[7][0] !== keyOf(text) ||
          !include({ from: i, to: i, proof })
        )
          break;
        p += step;
        i += step;
      }
    }
  }
  return matched;
}

type Change = { section: number; removed: number[] };
function applyLines(
  source: string,
  samples: FlowLine[],
  styles: ReturnType<typeof editSpacings>,
  section: number,
  count: number,
) {
  const owners = elementRanges(source, 'hp:p');
  if (owners.length !== count) return;
  const first = owners.length ? firstBody(owners[0].inner) : undefined;
  if (first) owners[0].inner = first.body;
  const matches = matchLines(owners, samples, styles.hard);
  if (matches.size < 2) return;
  const removed: number[] = [];
  let last = -1;
  let at = 0,
    xml = '';
  for (let i = 0; i < owners.length; i++) {
    const match = matches.get(i);
    if (!match) continue;
    const { proof, to } = match;
    if (proof[4] <= last) continue;
    const p = owners[i];
    let body = p.inner.replace(bodyLines, '');
    for (let k = i + 1; k <= to; k++) body += owners[k].inner.replace(bodyLines, '');
    const head = i === 0 && first;
    // Never combine the section carrier with a following paragraph.
    if (head && to !== i) continue;
    let edited = restoreParagraph(body, proof[7]);
    if (!edited) continue;
    if (head) {
      edited =
        head.prefix +
        edited.replace(
          /(<hp:lineseg\b[^>]*\btextpos=")([1-9]\d*)"/g,
          (_, tag, position) => tag + (+position + head.units) + '"',
        );
    }
    const shape = proof[8];
    const open = styles.apply(p.open, shape[3], shape[4], shape.slice(0, 3), {
      hard: head ? Number(styles.hard(p)) : proof[6],
      kind: shape[5],
      value: shape[6],
    });
    xml += source.slice(at, p.start) + open + edited + '</hp:p>';
    last = proof[4];
    at = owners[to].end;
    for (let k = i + 1; k <= to; k++) removed.push(k);
    i = to;
  }
  if (at) return { xml: xml + source.slice(at), change: { section, removed }, last };
}

// Use the renderer as well as the XML. Compare what was printed by
// section, including the cell text and the set of visible controls.
function observe(doc: HwpDocument, changes: Change[]) {
  const normalized = new Map<number, number[]>();
  for (const { section, removed } of changes) {
    const units: number[] = [];
    let j = 0;
    for (let p = 0; p < doc.getParagraphCount(section); p++) {
      if (removed[j] === p) j++;
      units.push(p - j);
    }
    normalized.set(section, units);
  }
  const texts = new Map<string, string>(),
    objects = new Set<string>();
  let overflow = 0;
  for (let page = 0; page < doc.pageCount(); page++) {
    const info = JSON.parse(doc.getPageInfo(page)),
      bottom = info.height - info.marginBottom - info.marginFooter;
    for (const r of nativeBodyRuns(doc, page)) {
      const text = r.text.replace(/\s/gu, '');
      if (!text) continue;
      const owner = r.parentParaIdx ?? r.paraIdx;
      const index = normalized.get(r.secIdx)?.[owner] ?? owner;
      const key = r.secIdx + '/' + index + '/' + (r.cellPath?.length ? JSON.stringify(r.cellPath) : 'p');
      texts.set(key, (texts.get(key) ?? '') + text);
      if (!r.cellPath?.length && r.y + r.h > bottom + 2) overflow += text.length;
    }
    for (const item of nativePaintedControls(doc, page)) {
      const ix = normalized.get(item.secIdx)?.[item.paraIdx] ?? item.paraIdx;
      objects.add([item.secIdx, ix, item.type, item.controlIdx].join('/'));
    }
  }
  return { texts: JSON.stringify([...texts].sort()), objects: [...objects].sort().join(','), overflow };
}
export function restoreFlowLines(
  Core: typeof HwpDocument,
  doc: HwpDocument,
  samples: readonly FlowLine[] | undefined,
  format: 'hwp' | 'hwpx',
  pageCeiling = doc.pageCount(),
) {
  if (!samples?.length || doc.pageCount() > 512) return doc;
  const target = samples[0][2];
  if (doc.pageCount() <= target || samples.some((x) => x[2] !== target)) return doc;
  let candidate: HwpDocument | undefined;
  try {
    const files = readParts(doc),
      header = 'Contents/header.xml';
    const styles = editSpacings(strFromU8(files[header]));
    const changes: Change[] = [];
    // A single original story can be split when the first header changes.
    // Across generated sections claim each original paragraph at most once,
    // in order. Never mix samples from separate source sections.
    const split = doc.getSectionCount() > 1 && samples.every((x) => x[3] === 0);
    let last = -1;
    for (let s = 0; s < doc.getSectionCount(); s++) {
      const [width, height] = paper(doc, s);
      const valid = samples.filter(
        (x) => (split ? x[4] > last : x[3] === s) && Math.abs(x[0] - width) <= 12 && Math.abs(x[1] - height) <= 12,
      );
      if (!valid.length || JSON.parse(doc.getColumnDef(s)).columnCount !== 1) continue;
      const key = 'Contents/section' + s + '.xml';
      const result = applyLines(strFromU8(files[key]), valid, styles, s, doc.getParagraphCount(s));
      if (!result) continue;
      files[key] = strToU8(result.xml);
      changes.push(result.change);
      last = result.last;
    }
    if (!changes.length) return doc;
    files[header] = strToU8(styles.finish());
    candidate = new Core(zipSync(files, { level: 1 }));
    const bytes = format === 'hwp' ? candidate.exportHwp() : candidate.exportHwpx();
    let before: ReturnType<typeof observe> | undefined;
    const acceptable = (actual: HwpDocument) => {
      if (
        actual.pageCount() < target ||
        actual.pageCount() >= Math.min(doc.pageCount(), pageCeiling) ||
        actual.getSectionCount() !== doc.getSectionCount()
      )
        return false;
      before ??= observe(doc, changes);
      const after = observe(actual, []);
      return after.texts === before.texts && after.objects === before.objects && after.overflow <= before.overflow;
    };
    const check = new Core(bytes);
    try {
      const ok = acceptable(check);
      if (format === 'hwp' && (!ok || check.pageCount() > target)) {
        const better = binaryProfile(
          Core,
          bytes,
          (next) => (!ok || next.pageCount() < check.pageCount()) && acceptable(next),
        );
        if (better) return better;
      }
      if (!ok) return doc;
      const result = candidate;
      candidate = undefined;
      return result;
    } finally {
      check.free();
    }
  } catch {
    // Measurements never replace live content or prevent saving.
    return doc;
  } finally {
    candidate?.free();
  }
}

/**
 * Grid height and paragraph spacing interact at a page edge. Measure
 * short inline tables separately, so a bad fit can never discard the
 * verified split rows or the body-only correction. A neutral first step
 * can make the line restoration possible, but keep only a net improvement.
 */
export function fitSingleGrids(
  Core: typeof HwpDocument,
  doc: HwpDocument,
  html: string,
  samples: readonly FlowLine[] | undefined,
  format: 'hwp' | 'hwpx',
  retryLines: boolean,
) {
  if (!samples?.length || doc.pageCount() > 512 || !html.includes('data-hwp-flow-grid=')) return doc;
  const target = samples[0][2],
    current = doc.pageCount();
  if (current < target || samples.some((x) => x[2] !== target)) return doc;
  if (current === target && (!html.includes('data-hwp-native-grid=') || !html.includes('colspan='))) return doc;
  let before: ReturnType<typeof observe> | undefined;
  let verifiedPages = 0,
    corrected = false;
  const tables = restoreFlowGrids(Core, doc, html, format, {
    scope: 'single',
    overflowOnly: current === target,
    verify(actual, widthFixed) {
      const pages = actual.pageCount();
      if (pages < target || (current === target && !widthFixed) || (!retryLines && !widthFixed && pages >= current))
        return false;
      before ??= observe(doc, []);
      const after = observe(actual, []);
      if (after.texts !== before.texts || after.objects !== before.objects || after.overflow > before.overflow)
        return false;
      verifiedPages = pages;
      corrected = widthFixed;
      return true;
    },
  });
  if (tables === doc) return doc;

  if (retryLines && verifiedPages > target && tables.pageCount() === verifiedPages) {
    const result = restoreFlowLines(Core, tables, samples, format, current);
    if (result !== tables) {
      tables.free();
      return result;
    }
  }
  if (verifiedPages < current || corrected) return tables;
  tables.free();
  return doc;
}
