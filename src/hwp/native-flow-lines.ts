import type { HwpDocument } from '@rhwp/core';
import { strFromU8, strToU8, zipSync } from 'fflate';
import { flowFootnote, flowLineAttribute, parseFlowLine, type FlowLine } from '../hwp-flow-line';
import { hwpWrapFingerprint } from '../hwp-text-advances';
import { attributes, bodyLines, lineArray, linkOffsets, metrics, paragraphText, readParts, restoreParagraph } from './native-column-lines';
import { elementRanges } from './markup-ranges';
import { entities } from './cell-content';
import { circledComposition } from './circled-composition';
import { layoutSource, paper, flowShape, editSpacings, binaryProfile, restoreFlowGrids, pictureFollowingGrid, type RepeatedGrid } from './native-flow-grid';
import { restoreNativeBullets } from './native-bullets';
import type { PrintBullet } from './print-bullets';
import { printedBody, nativeBodyRuns, nativePaintedControls, type NativeBodyRun } from './export-binary-pages';

type Owner = ReturnType<typeof elementRanges>[number];
const shapeId = (tag: string) => Number(/\bparaPrIDRef="(\d+)"/.exec(tag)?.[1]);
const breakBefore = (shape: string) => /<hh:breakSetting\b[^>]*\bpageBreakBefore="1"/.test(shape);
function plain(inner: string) {
  // Joining across a control, field or note would change its owner.
  return !/<hp:(?!(?:run|t|tab|fwSpace|nbSpace|lineBreak|linesegarray|lineseg)\b)/.test(inner);
}
// Measure just the main story. A footnote has a nested paragraph and
// its own line array, and must stay attached to its live run on save.
function footnoteHost(inner: string) {
  if (!inner.includes('<hp:footNote ') || inner.includes(flowFootnote)) return;
  const ctrls = elementRanges(inner, 'hp:ctrl');
  if (ctrls.length !== 1 || !ctrls[0].inner.startsWith('<hp:footNote ')) return;
  const {start,end} = ctrls[0];
  const proxy = inner.slice(0,start) + '<hp:t>' + flowFootnote + '</hp:t>' + inner.slice(end);
  if (!plain(proxy) || /<hp:(?:lineBreak|tab)\b/.test(proxy)) return;
  const text = paragraphText(proxy);
  const offset = text.indexOf(flowFootnote);
  if (offset < 0 || !text.replace(flowFootnote, '').trim()) return;
  return {proxy, offset};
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
  if (!controls.length || controls.some((c) => !/^<hp:(?:(?:colPr|header|footer|pageHiding)\b|newNum\b[^>]*\bnumType="PAGE")/.test(c.inner))) return;
  const end = controls.at(-1)!.end;
  const prefix = inner.slice(0, end);
  let outside = '',
    at = 0;
  for (const c of controls) {
    outside += inner.slice(at, c.start);
    at = c.end;
  }
  const section = /<hp:secPr\b[^>]*>[\s\S]*?<\/hp:secPr>/;
  if (!section.test(outside) || outside.replace(section, '').replace(/<hp:t\s*(?:\/>|><\/hp:t>)/g, '').replace(/<\/?hp:run\b[^>]*>/g, '')) return;
  const body = inner.slice(end);
  if (!plain(body) || !paragraphText(body).trim()) return;
  return { prefix, body, units: (controls.length + 1) * 8 };
}

// A box or circle is projected as one editable character. Only a
// single measured line is independent of the original control offsets.
// Fingerprint that same character so edits to the number invalidate it.
function projectedLabel(inner: string) {
  if (!inner.includes('<hp:compose ') || inner.match(/<hp:lineseg\b/g)?.length !== 1) return inner;
  return inner.replace(/<hp:compose\b[^>]*>(?:<hp:charPr\b[^>]*\/>)*<\/hp:compose>/g, tag => {
    if (!tag.includes('composeType="SPREAD"') || !tag.includes('charSz="-3"')) return tag;
    const text = entities(/\bcomposeText="([^"]*)"/.exec(tag)?.[1] ?? '');
    const digit = tag.includes('circleType="SHAPE_RECTANGLE"') && /^\d$/.test(text) ? text
      : tag.includes('circleType="SHAPE_CIRCLE"') ? circledComposition(text) : undefined;
    return digit ? '<hp:t>' + digit + '</hp:t>' : tag;
  });
}

// Word can project a whole heading bookmark into a single point at
// the beginning of the line. Neither form advances the text. Keep the
// live control and never join a bookmark to another paragraph or reuse
// character offsets from the paired field for a second line.
function headingBookmark(inner: string) {
  if (!inner.includes('<hp:bookmark ') && !inner.includes('type="BOOKMARK"')) return false;
  const controls = elementRanges(inner, 'hp:ctrl');
  if (!controls.length || controls.length > 2) return false;
  const [first, last] = controls;
  const prefix = inner.slice(0, first.start);
  if (!plain(prefix) || paragraphText(prefix)) return false;
  const body = inner.slice(first.end, last?.start);
  if (!plain(body) || !paragraphText(body).trim()) return false;
  if (!last) return /^<hp:bookmark\b[^>]*\/>$/.test(first.inner);
  const begin = /^<hp:fieldBegin\b[^>]*\btype="BOOKMARK"[^>]*>/.exec(first.inner)?.[0];
  const id = begin && /\bid="(\d+)"/.exec(begin)?.[1];
  const suffix = inner.slice(last.end);
  return !!id && !/<hp:(?:t|run|ctrl|p)\b/.test(first.inner) &&
    /^<hp:fieldEnd\b[^>]*\/>$/.test(last.inner) && last.inner.includes('beginIDRef="' + id + '"') &&
    plain(suffix) && !paragraphText(suffix);
}

export function readFlowLines(doc: HwpDocument, source = layoutSource(doc)) {
  let bytes = 0;
  const pages = doc.pageCount();
  return (section: number, index: number) => {
    if (pages < 1 || pages > 10000 || bytes > 4 * 1024 * 1024) return '';
    const record = source(section, index);
    if (!record) return '';
    const { owner, definitions, size } = record;
    if (!bodyLines.test(owner.inner)) return '';
    const first = index === 0 && firstBody(owner.inner);
    const content = first ? first.body : withoutTrailingStories(owner.inner);
    const inner = footnoteHost(content)?.proxy ?? projectedLabel(content);
    const links = linkOffsets(inner);
    const bookmark = !links && !plain(inner) && headingBookmark(inner);
    if (!plain(inner) && !links && !bookmark) return '';
    const shape = definitions.get(shapeId(owner.open));
    if (!shape) return '';
    const hard = owner.open.includes(' pageBreak="1"') || breakBefore(shape);
    const line = metrics(inner);
    if (bookmark && (line[2].length !== 1 || line[1].length || line[2][0][0] !== 0)) return '';
    // A short single-page label has no wrap to restore. A longer line
    // may itself become two at a fractional column boundary. Only retain
    // it when even one em per character would consume the full measure.
    const bullet = /<hh:heading\b[^>]*\btype="(BULLET|NUMBER)"[^>]*\bidRef="(\d+)"[^>]*\blevel="0"/.exec(shape);
    const numberId = bullet?.[1]==='NUMBER' ? Number(bullet[2]) : 0;
    const offset = numberId ? record.numberOffsets.get(numberId) : bullet && record.bulletOffsets.get(Number(bullet[2]));
    const gap = typeof offset === 'number' && line[2].length && !line[1].length
      ? Math.round(line[2][0][2] * ((numberId ? .75 : 1) + offset / 100)) : 0;
    if (pages === 1 && !gap) {
      const [row] = line[2];
      if (!row || line[1].length || inner.includes('<hp:lineBreak') ||
          (line[2].length === 1 && row[3] * paragraphText(inner).length < row[7])) return '';
    }
    if (first) {
      for (const entry of line[2])
        if (entry[0]) {
          if (entry[0] <= first.units) return '';
          entry[0] -= first.units;
        }
    }
    if (links) {
      for (const row of line[2]) {
        for (const position of links) {
          if (row[0] <= position) break;
          if (row[0] < position + 8) return '';
          row[0] -= 8;
        }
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
    const label = gap && !proof[8][0] && !proof[8][2] && proof[8][1] >= 0 &&
      line[2].every(l => l[6] === proof[8][1] && Math.abs(l[7] - (size[0] - l[6])) <= 5 && gap < l[7])
      ? ' data-hwp-bullet-gap="' + gap + (numberId ? '/'+numberId : '') + '"' : '';
    return ' ' + flowLineAttribute + '="' + value.replaceAll('"', '&quot;') + '"' + label;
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
  const strings = owners.map((p) => {
    const body = plain(p.inner) || linkOffsets(p.inner) || headingBookmark(p.inner) ? p.inner : footnoteHost(p.inner)?.proxy;
    return body === undefined ? undefined : paragraphText(body);
  });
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
        if (!hard(owners[j]) || !strings[j]?.trim() || text.includes(flowFootnote) || strings[j]?.includes(flowFootnote)) break;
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

type PageImage = { index: number; width: number; height: number; table?: boolean };
type Change = { section: number; removed: number[]; images: PageImage[] };

// A hard page break followed by one inline picture can have no line
// record at all after Word paste. Use the size of the live picture and
// the next verified baseline. Do not move or scale an existing line.
function pageImage(p: Owner, width: number, nextTop: number) {
  if (!p.inner.includes('<hp:pic ') || bodyLines.test(p.inner) ||
      p.open.includes('columnBreak="1"') || p.inner.match(/<hp:pic\b/g)?.length !== 1 ||
      /<hp:(?:ctrl|secPr|tbl|container|rect|caption|equation|lineBreak)\b/.test(p.inner) ||
      paragraphText(p.inner).trim() || !/<hp:pos\b[^>]*\btreatAsChar="1"/.test(p.inner)) return;
  const box = /<hp:sz\b[^>]*>/.exec(p.inner)?.[0] ?? '';
  const w = Number(/\bwidth="(\d+)"/.exec(box)?.[1]);
  const h = Number(/\bheight="(\d+)"/.exec(box)?.[1]);
  const gap = nextTop - h;
  if (!(w > 0 && w <= width + 75 && h > 0 && gap >= 0 && gap <= 1800)) return;
  const record = lineArray([[0,0,h,h,Math.round(h*.85),gap,0,width,393216]]);
  return { width:w, height:h, record };
}
// A one-row title table followed by a measured empty line can lose
// only the host's line array. The empty line must account exactly for
// one table and its line spacing. Keep all live cells and dimensions,
// and require the engine to paint the entire row at the top on readback.
function pageTitle(p: Owner, proof: FlowLine) {
  if (!p.inner.includes('<hp:tbl ') || proof[5] || proof[7][2].length !== 1 ||
      p.open.includes('columnBreak="1"') || bodyLines.test(p.inner) ||
      p.inner.match(/<hp:tbl\b/g)?.length !== 1 || /<hp:(?:ctrl|pic|secPr|container|rect|caption|equation)\b/.test(p.inner)) return;
  const [table] = elementRanges(p.inner, 'hp:tbl');
  if (!table || !table.open.includes('rowCnt="1"') ||
      !/<hp:pos\b[^>]*\btreatAsChar="1"/.test(table.inner) ||
      paragraphText(p.inner.slice(0, table.start) + p.inner.slice(table.end))) return;
  const size = /<hp:sz\b[^>]*>/.exec(table.inner)?.[0] ?? '';
  const width = Number(/\bwidth="(\d+)"/.exec(size)?.[1]);
  const height = Number(/\bheight="(\d+)"/.exec(size)?.[1]);
  const [[,top,,, ,gap]] = proof[7][2];
  if (!(width > 0 && width <= proof[0] + 75 && height > 0 && gap > 0 && gap <= 1800 && height + gap === top)) return;
  return {width, height, record:lineArray([[0,0,height,height,Math.round(height*.85),gap,0,proof[0],393216]])};
}
type WrapTargets = Map<string, string[]>;
type FlowOptions = {
  skip?: Map<number, number>;
  preserve?: true | Map<string, number>;
  fitted?: boolean;
  exclude?: Set<string>;
};
// During paste the logical line count can still be one while the
// renderer has moved the last word onto another line. Inspect the
// actual baselines once, only when a single-line proof needs it.
function expandedBody(doc: HwpDocument) {
  const expanded = new Set<string>();
  for (let page = 0; page < doc.pageCount(); page++) {
    const first = new Map<string, number>();
    for (const r of nativeBodyRuns(doc, page)) {
      if (r.parentParaIdx !== undefined || r.cellPath?.length || !r.text.trim()) continue;
      const key = r.secIdx + '/' + r.paraIdx + '/p';
      const y = first.get(key);
      if (y === undefined) first.set(key, r.y);
      else if (Math.abs(y - r.y) > r.h * .48) expanded.add(key);
    }
  }
  return expanded;
}

function applyLines(
  source: string,
  samples: FlowLine[],
  styles: ReturnType<typeof editSpacings>,
  section: number,
  count: number,
  wraps?: WrapTargets,
  preserve?: true | Map<string, number>,
  bullets?: ReadonlySet<string>,
  options?: FlowOptions,
  expanded?: (key: string) => boolean,
) {
  const owners = elementRanges(source, 'hp:p');
  if (owners.length !== count) return;
  const first = owners.length ? firstBody(owners[0].inner) : undefined;
  if (first) owners[0].inner = first.body;
  const matches = matchLines(owners, samples, styles.hard);
  if (matches.size < (wraps ? 1 : 2)) return;
  const removed: number[] = [];
  const images: PageImage[] = [];
  let last = -1;
  let at = 0,
    xml = '';
  for (let i = 0; i < owners.length; i++) {
    const match = matches.get(i);
    const key = section + '/' + i + '/p';
    if (!match || options?.exclude?.has(key)) continue;
    const { proof, to } = match;
    if (proof[4] <= last) continue;
    const p = owners[i];
    if (preserve && (to !== i || (preserve !== true &&
        (preserve.get(section + '/' + i + '/p') ?? 0) <= proof[7][2].length))) continue;
    let body = p.inner.replace(bodyLines, '');
    for (let k = i + 1; k <= to; k++) body += owners[k].inner.replace(bodyLines, '');
    const head = i === 0 && first;
    // Never combine the section carrier with a following paragraph.
    if (head && to !== i) continue;
    const bulletText = wraps && bullets && proof[8][0] < 0 && paragraphText(body);
    const bullet = bulletText && bulletText.startsWith('• ') && bullets?.has(hwpWrapFingerprint(bulletText.slice(2)));
    // Page count can already be correct while ordinary soft lines drift.
    // In that case keep the live paragraph, breaks, style and tab stops.
    // Require the visible lines to improve after reopening the actual bytes.
    if (wraps && to !== i) continue;
    // The table pass already changed pagination. Restore the verified
    // spacing of all untouched neighbors, including single-line gaps.
    // Otherwise those lines disappear from the next editable round trip.
    if (wraps && !options?.fitted && (proof[7][1].length ||
        (!bullet && proof[7][2].length < 2 && proof[2] !== 1 && !owners[i+1]?.inner.includes('<hp:pic ') &&
         !(proof[5] && proof[8][5] === 0 && proof[7][2][0]?.[7] === proof[0] && expanded?.(key))) ||
        body.includes('<hp:lineBreak') || styles.hard(p) !== !!proof[6])) continue;
    const note = footnoteHost(body);
    if (note && (wraps || to !== i || proof[7][1].length || proof[7][2].some(([start]) =>
        start > note.offset && start < note.offset + flowFootnote.length))) continue;
    const links=linkOffsets(body);
    if (links && (i!==to || proof[7][1].length)) continue;
    if (!links && !note && !plain(body) && (!headingBookmark(body) || to !== i ||
        proof[7][1].length || proof[7][2].length !== 1 || proof[7][2][0][0] !== 0)) continue;
    let edited = restoreParagraph(note?.proxy ?? body, proof[7]);
    if (!edited) continue;
    if (note) edited = body + lineArray(proof[7][2]);
    if (links) edited = body + lineArray(proof[7][2].map(row => {
      const copy: typeof row = [...row];
      copy[0]+=8 * links.filter(pos=>pos<row[0]).length;
      return copy;
    }));
    if (head) {
      edited =
        head.prefix +
        edited.replace(
          /(<hp:lineseg\b[^>]*\btextpos=")([1-9]\d*)"/g,
          (_, tag, position) => tag + (+position + head.units) + '"',
        );
    }
    if (wraps && !proof[7][1].length && !body.includes('<hp:lineBreak')) {
      const text = paragraphText(body);
      const lines = proof[7][2].map(([start], k, entries) =>
        text.slice(start, entries[k + 1]?.[0]).replace(/\s/gu, ''));
      if (lines.some(line => !line) && !(options?.fitted && lines.length === 1)) continue;
      wraps.set(key, lines);
    }
    const shape = proof[8];
    const open = (wraps && !options?.fitted && !bullet) || preserve ? p.open : styles.apply(p.open, shape[3], shape[4], shape.slice(0, 3), {
      hard: head ? Number(styles.hard(p)) : proof[6],
      kind: shape[5],
      value: shape[6],
    });
    const prev = owners[i-1];
    const top = proof[7][2][0]?.[1];
    if ((!wraps || options?.fitted) && !preserve && !proof[6] && top && top <= proof[1]/4 &&
        prev && prev.start >= at) {
      const table = pageTitle(prev, proof);
      const picture = table ?? (styles.hard(prev) ? pageImage(prev, proof[0], top) : undefined);
      if (picture) {
        xml += source.slice(at, prev.start) + prev.open + prev.inner + picture.record + '</hp:p>';
        at = prev.end;
        images.push({index:i-1-removed.length, width:picture.width,height:picture.height, table:!!table});
      }
    }
    xml += source.slice(at, p.start) + open + edited + '</hp:p>';
    last = proof[4];
    at = owners[to].end;
    // A generated inline picture can acquire an otherwise valid line
    // with a zero y origin. After a restored paragraph the renderer can
    // interpret that zero as a new page, leaving just the picture on it.
    const next = owners[to + 1];
    const tail = proof[7][2].at(-1);
    if (!preserve && tail && next?.inner.includes('<hp:pic ') && !styles.hard(next) &&
        !next.open.includes('columnBreak="1"')) {
      const gap = Math.max(shape[4],styles.spaceBefore(next.open) ?? 0);
      const updated = pictureFollowingGrid(next.inner, tail[1] + tail[2] + tail[5] + gap, proof[1]);
      if (updated !== undefined) {
        xml += source.slice(at, next.start) + next.open + updated + '</hp:p>';
        at = next.end;
      }
    }
    for (let k = i + 1; k <= to; k++) removed.push(k);
    i = to;
  }
  if (at) return { xml: xml + source.slice(at), change: { section, removed, images }, last };
}

// Selection offsets describe the stored HWP characters. A legacy symbol
// can paint as a different glyph (e.g. a middle dot) and move every
// following glyph. Consult the print layer only for a potential spill,
// and only on an unambiguous run with the same original text and origin.
function rightEdgeCheck(doc: HwpDocument, page: number, right: number) {
  type Glyphs = {
    text: string; bbox: { x: number; y: number }; positions: number[]; displayPositions: number[];
  };
  let visible: Map<string, Glyphs | null> | undefined;
  return (run: NativeBodyRun) => {
    const end = Array.from(run.text.trimEnd()).length;
    const edge = run.x + (run.charX?.[end] ?? run.w);
    if (edge <= right || !run.charX || run.cellPath?.length || run.parentParaIdx !== undefined) return edge > right;
    if (!visible) {
      const data = new Map<string, Glyphs | null>();
      try {
        const tree = JSON.parse(doc.getPageLayerTreeWithProfile(page, 'print', true, true));
        const visit = (node: any, depth = 0) => {
          if (!node || depth > 40) return;
          for (const op of node.ops ?? []) {
            const key = op.source?.stableSourceKey;
            if (!key || op.type !== 'textRun') continue;
            const plain = !op.rotation && !op.isVertical && op.bbox && Array.isArray(op.positions) &&
              Array.isArray(op.displayPositions) && op.positions.length === op.displayPositions.length;
            data.set(key, plain && !data.has(key) ? op : null);
          }
          for (const child of node.children ?? []) visit(child, depth + 1);
          if (node.child) visit(node.child, depth + 1);
        };
        if (tree.schemaVersion === 1 && tree.unit === 'px' && tree.coordinateSystem === 'page-top-left-y-down')
          visit(tree.root);
      } catch {
        data.clear();
      }
      visible = data;
    }
    const op = visible.get('section:' + run.secIdx + '/para:' + run.paraIdx + '/char:' + run.charStart);
    return !op || op.text !== run.text || Math.abs(op.bbox.x - run.x) > .1 || Math.abs(op.bbox.y - run.y) > .1 ||
      !(Math.abs(op.positions[end] - run.charX[end]) < .1) ||
      !(op.displayPositions[end] > 0 && op.bbox.x + op.displayPositions[end] <= right);
  };
}

// Use the renderer as well as the XML. Compare what was printed by
// section, including the cell text and the set of visible controls.
function observe(
  doc: HwpDocument, changes: Change[], wraps?: WrapTargets, wrappers?: ReadonlySet<string>, pinPages = !!wraps,
  paintedCells?: Map<string, Map<number, string>>,
  cellOwners?: Map<string, number>,
  movingTables?: ReadonlySet<string>,
) {
  const drawn = new Map<string, string[]>();
  const exact = new Set<string>();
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
  const limits = Array.from({length:doc.getSectionCount()}, (_,s) => doc.getParagraphCount(s));
  const repeats = new Map<string, string>();
  const splits = new Map<string, number>();
  // Require the saved image on its original owner, even when the
  // intermediate document did not paint the missing line at all.
  for (const {section,images} of changes)
    for (const image of images) if (!image.table) objects.add([section,image.index,'image',0].join('/'));
  const pictures = new Map<string,{width:number;height:number}>();
  const clipped = new Set<string>();
  const titles:string[]=[];
  let previous: { section: number; owner: number; page: number; start: number; text: string; y:number; lines:number } | undefined;
  let overflow = 0;
  for (let page = 0; page < doc.pageCount(); page++) {
    const info = JSON.parse(doc.getPageInfo(page)),
      bottom = info.height - info.marginBottom - info.marginFooter;
    const row = new Map<string, number>();
    const overMargin = rightEdgeCheck(doc, page, info.width - info.marginRight + 1.5);
    for (const r of printedBody(doc, page, info, titles)) {
      const text = r.text.replace(/\s/gu, '');
      if (!text) continue;
      const owner = r.parentParaIdx ?? r.paraIdx;
      const index = normalized.get(r.secIdx)?.[owner] ?? owner;
      // The renderer elides the sole framing cell when the inner grid
      // fills it. Only compare child paths this way for measured 1x1
      // wrappers with an exact cell, span and paragraph match.
      let path = r.cellPath;
      if (path?.length === 2 && wrappers?.has(r.secIdx+'/'+index)) {
        const parent = path[0] as {controlIndex:number; cellIndex:number; cellParaIndex:number};
        if (parent.controlIndex === 0 && parent.cellIndex === 0 && parent.cellParaIndex === 0) path = path.slice(1);
      }
      const key = r.secIdx + '/' + index + '/' + (path?.length ? JSON.stringify(path) : 'p');
      const moving = path?.length && movingTables?.has(r.secIdx + '/' + index);
      const location = pinPages && !moving ? page + '/' + key : key;
      // A split at a page boundary may paint the final run twice. Only
      // discount the second copy when both native offsets identify the
      // same suffix and the first page already contains the full text.
      // Count repeats separately so a new one can never pass readback.
      if (!pinPages && !r.cellPath?.length && r.parentParaIdx === undefined && owner < limits[r.secIdx]) {
        const adjacent = previous && previous.section === r.secIdx && previous.owner === owner ? previous : undefined;
        const across = adjacent && adjacent.page + 1 === page;
        const lines:number = !adjacent ? 1 : adjacent.lines + Number(across || Math.abs(adjacent.y - r.y) > r.h * .48);
        if (across || splits.has(key)) splits.set(key, lines);
        if (across && adjacent.start === r.charStart && adjacent.text === r.text &&
            !repeats.has(key)) {
          const live = doc.getTextRange(r.secIdx, owner, 0, 0xffffffff);
          if (live.slice(r.charStart) === r.text && live.replace(/\s/gu, '') === texts.get(key)) {
            repeats.set(key, r.text);
            splits.set(key, Infinity);
            previous = undefined;
            continue;
          }
        }
        previous = { section:r.secIdx, owner, page, start:r.charStart, text:r.text, y:r.y, lines };
      }
      if (paintedCells && path?.length === 1) {
        const pages = paintedCells.get(key) ?? new Map<number, string>();
        pages.set(page, (pages.get(page) ?? '') + text);
        paintedCells.set(key, pages);
        cellOwners?.set(key, owner);
      }
      texts.set(location, (texts.get(location) ?? '') + text);
      if (wraps?.has(key)) {
        const lines = drawn.get(key) ?? [];
        const y = row.get(key);
        if (y === undefined || Math.abs(r.y - y) > r.h * 0.48) {
          lines.push('');
          row.set(key, r.y);
        }
        lines[lines.length - 1] += text;
        drawn.set(key, lines);
        if (overMargin(r)) {
          overflow += text.length;
          clipped.add(key);
        }
      }
      if (!r.cellPath?.length && r.y + r.h > bottom + 2) {
        overflow += text.length;
        clipped.add(key);
      }
    }
    for (const item of nativePaintedControls(doc, page)) {
      const ix = normalized.get(item.secIdx)?.[item.paraIdx] ?? item.paraIdx;
      const object = [item.secIdx, ix, item.type, item.controlIdx].join('/');
      if (!wraps && !item.cellPath?.length && item.y + item.h <= bottom + 2 &&
          (item.type==='image' || (item.type==='table' && Math.abs(item.y-info.marginTop-info.marginHeader)<1)))
        pictures.set(object,{width:item.w*75,height:item.h*75});
      // A verified continuation may change the row cut, but not the
      // pages carrying the table, or any unrelated text or drawings.
      const moving = item.type === 'table' && movingTables?.has(item.secIdx + '/' + ix);
      objects.add(!pinPages ? object : moving ? page + '/' + object : [page, object, item.rowStart, item.rowEnd].join('/'));
    }
  }
  if (wraps) for (const [key, target] of wraps) {
    const lines = drawn.get(key);
    if (lines?.length === target.length && lines.every((s, i) => s === target[i])) exact.add(key);
  }
  return { exact, repeats, splits, pictures, clipped, texts: JSON.stringify([...texts].sort()), objects: JSON.stringify([[...objects].sort(),titles]), overflow };
}
function unchangedInk(before:ReturnType<typeof observe>, after:ReturnType<typeof observe>) {
  return after.texts === before.texts && after.objects === before.objects &&
    after.overflow <= before.overflow &&
    [...after.clipped].every(key => before.clipped.has(key)) &&
    [...after.repeats].every(([key, text]) => before.repeats.get(key) === text);
}

export function sameInkAcrossTableCuts(before: HwpDocument, after: HwpDocument, moving: ReadonlySet<string>) {
  const ink = (doc: HwpDocument) => observe(doc, [], undefined, undefined, true, undefined, undefined, moving);
  return unchangedInk(ink(before), ink(after));
}

function restoredCellsOnly(
  before: ReturnType<typeof observe>, after: ReturnType<typeof observe>, wrappers: ReadonlySet<string>,
  confirm?: (host:string,path:string,text:string)=>boolean,
) {
  if (before.objects !== after.objects || before.texts === after.texts) return false;
  const added = new Map<string, string>(JSON.parse(after.texts));
  for (const [key, text] of JSON.parse(before.texts)) {
    if (added.get(key) !== text) return false;
    added.delete(key);
  }
  if (!added.size || [...added].some(([key, text]) => {
    const split = key.indexOf('/[');
    const host = key.slice(0,split);
    return split < 0 || !wrappers.has(host) || (confirm && !confirm(host, key.slice(split+1), text));
  })) return false;
  return unchangedInk({ ...before, texts: after.texts }, after);
}

export function restoreFlowLines(
  Core: typeof HwpDocument,
  doc: HwpDocument,
  samples: readonly FlowLine[] | undefined,
  format: 'hwp' | 'hwpx',
  pageCeiling = doc.pageCount(),
  bullets?: ReadonlySet<string>,
  retry?: FlowOptions,
  gridHtml?: string,
  lists?: readonly PrintBullet[],
): HwpDocument {
  if (!samples?.length || doc.pageCount() > 512) return doc;
  const target = samples[0][2];
  if (doc.pageCount() < target || samples.some((x) => x[2] !== target)) return doc;
  const wraps: WrapTargets | undefined = doc.pageCount() === target ? new Map() : undefined;
  if (wraps && target > 1 && !samples.some(x => x[7][2].length > 1)) return doc;
  let candidate: HwpDocument | undefined;
  try {
    const files = readParts(doc),
      header = 'Contents/header.xml';
    const styles = editSpacings(strFromU8(files[header]));
    const changes: Change[] = [];
    let expanded: Set<string> | undefined;
    const wrapped = (key: string) => (expanded ??= expandedBody(doc)).has(key);
    const clippedSections = new Map<number, number>();
    const exclude = new Set<string>();
    const lastOwner = new Map<number, number>();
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
      if (retry?.skip?.has(s)) {
        if (split) last = retry.skip.get(s)!;
        continue;
      }
      if (!valid.length || JSON.parse(doc.getColumnDef(s)).columnCount !== 1) continue;
      const key = 'Contents/section' + s + '.xml';
      const result = applyLines(strFromU8(files[key]), valid, styles, s, doc.getParagraphCount(s), wraps, retry?.preserve, bullets, retry, wrapped);
      if (!result) continue;
      files[key] = strToU8(result.xml);
      changes.push(result.change);
      last = result.last;
      lastOwner.set(s, last);
    }
    if (!changes.length) return doc;
    files[header] = strToU8(styles.finish());
    candidate = new Core(zipSync(files, { level: 1 }));
    const bytes = format === 'hwp' ? candidate.exportHwp() : candidate.exportHwpx();
    let before: ReturnType<typeof observe> | undefined;
    let retryLists = false;
    const acceptable = (actual: HwpDocument, temporary = false) => {
      if (
        actual.pageCount() < target ||
        (wraps ? actual.pageCount() !== target : !temporary && actual.pageCount() >= Math.min(doc.pageCount(), pageCeiling)) ||
        actual.getSectionCount() !== doc.getSectionCount()
      )
        return false;
      // Binary serialization can still be a sheet longer than the
      // transient HWPX after resizing tables. Freeze page assignments
      // whenever the actual on-disk format already has the right count.
      const pin = !!wraps && (!retry?.fitted || pageCeiling === target);
      before ??= observe(doc, changes, wraps, undefined, pin);
      const after = observe(actual, [], wraps, undefined, pin);
      for (const key of after.clipped) {
        if (!before.clipped.has(key)) exclude.add(key);
        const section = Number(key.split('/')[0]);
        const owner = lastOwner.get(section);
        if (!before.clipped.has(key) && owner !== undefined) clippedSections.set(section, owner);
      }
      for (const {section,images} of changes) for (const image of images) {
        const box = after.pictures.get([section,image.index,image.table?'table':'image',0].join('/'));
        if (!box || Math.abs(box.width-image.width)>75 || Math.abs(box.height-image.height)>75) return false;
      }
      if (wraps) {
        for (const key of before.exact) if (!after.exact.has(key)) exclude.add(key);
        if (after.exact.size <= before.exact.size) return false;
        if (exclude.size) {
          retryLists = !!lists?.length && before.texts === after.texts && before.objects === after.objects &&
            [...exclude].every(k => after.exact.has(k) && after.clipped.has(k) && wraps.get(k)?.[0].startsWith('•'));
          return false;
        }
      }
      return unchangedInk(before, after);
    };
    const check = new Core(bytes);
    try {
      const ok = acceptable(check);
      if (!wraps && format === 'hwp' && (!ok || check.pageCount() > target)) {
        const better = binaryProfile(
          Core,
          bytes,
          (next) => (!ok || next.pageCount() < check.pageCount()) && acceptable(next),
        );
        if (better) return better;
      }
      // A paste marker is still part of the first line here. When it
      // alone would cross the margin, try the actual list before giving
      // up its lines. The list writer checks the text, marker, baselines
      // and objects. Also verify all wraps and margins on the final bytes.
      if (!ok && retryLists && before && wraps) {
        const listed = restoreNativeBullets(Core, candidate, format, lists);
        if (listed !== candidate) {
          let accepted = false;
          try {
            const saved = new Core(format === 'hwp' ? listed.exportHwp() : listed.exportHwpx());
            try {
              const expected = new Map(wraps);
              for (const [key, lines] of wraps) {
                if (!lines[0]?.startsWith('•')) continue;
                const [s, p] = key.split('/').map(Number);
                const { headType } = JSON.parse(saved.getParaPropertiesAt(s,p));
                if (headType === 'Number' || headType === 'Bullet')
                  expected.set(key, [lines[0].slice(1), ...lines.slice(1)]);
              }
              const actual = observe(saved, [], expected);
              accepted = saved.pageCount() === target && actual.overflow <= before.overflow &&
                [...actual.clipped].every(k => before!.clipped.has(k)) &&
                [...before.exact, ...exclude].every(k => actual.exact.has(k)) &&
                [...exclude].every(k => expected.get(k) !== wraps.get(k)) && actual.exact.size > before.exact.size;
              if (accepted) return listed;
            } finally { saved.free(); }
          } finally { if (!accepted) listed.free(); }
        }
      }
      // The last line and its following grid can overflow together.
      // A neutral line pass is only provisional. Keep it iff the table
      // pass verifies the exact source length on disk with no ink loss.
      if (
        !ok && !wraps && !retry && gridHtml?.includes('data-hwp-flow-grid=') &&
        pageCeiling === doc.pageCount() && check.pageCount() === pageCeiling &&
        candidate.pageCount() === pageCeiling && acceptable(check, true)
      ) {
        const both = fitSingleGrids(Core, candidate, gridHtml, samples, format, false, true);
        if (both !== candidate) return both;
      }
      // Leave individual unsafe lines to the live typesetter. Reopen
      // once more and require the same page, text and wrap checks.
      if (!ok && wraps && !retry?.exclude && exclude.size && exclude.size < wraps.size)
        return restoreFlowLines(Core, doc, samples, format, pageCeiling, bullets, { ...retry, exclude });
      if (!ok && !wraps && !retry && check.pageCount() < doc.pageCount()) {
        // Sections can reflow independently. A failed paragraph near
        // one footer must not discard verified sections on other sheets.
        // Reuse the original owner order when a story was split.
        if (clippedSections.size && clippedSections.size < changes.length)
          return restoreFlowLines(Core, doc, samples, format, pageCeiling, bullets, {skip:clippedSections});
        // Keep live paragraph styles and hard breaks when restoring every
        // gap would push text outside the paper. If that undershoots the
        // original length, repair only duplicate or extra lines spanning
        // two pages. The retry cannot rejoin or restyle paragraphs.
        const source = observe(doc, []);
        if (source.repeats.size) {
          const only = check.pageCount() < target ? source.splits : true;
          return restoreFlowLines(Core, doc, samples, format, pageCeiling, bullets, {preserve: only});
        }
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

// Restoring a missing sheet of a split table also restores one more
// printed heading. Only discount a repeat when each measured first-row
// box contains that cell's entire current text exactly once on its page.
function observeGridPages(doc: HwpDocument, joined = new Map<number,number[]>()) {
  const cells = new Map<string, Map<number, string>>();
  const owners = new Map<string, number>();
  const changes = Array.from(joined, ([section, removed]) => ({ section, removed, images: [] }));
  const ink = observe(doc, changes, undefined, undefined, false, cells, owners);
  const headers = new Map<string, Map<number, Set<number>>>();
  const texts: [string, string][] = JSON.parse(ink.texts);
  for (const item of texts) {
    const pages = cells.get(item[0]);
    if (!pages || pages.size < 2) continue;
    const [section, paragraph, path] = item[0].split('/');
    const [{ controlIndex, cellIndex }] = JSON.parse(path);
    // The comparison key refers to the joined paragraph. Native cell
    // properties still live at the original table's address.
    const address = [+section, owners.get(item[0]) ?? +paragraph, controlIndex] as const;
    if (!JSON.parse(doc.getCellProperties(...address, cellIndex)).isHeader) continue;
    const id = address.join('/');
    let boxes = headers.get(id);
    if (!boxes) {
      boxes = new Map<number, Set<number>>();
      headers.set(id, boxes);
      if (!JSON.parse(doc.getTableProperties(...address)).repeatHeader) continue;
      for (const box of JSON.parse(doc.getTableCellBboxes(...address))) {
        if (box.row !== 0) continue;
        const seen = boxes.get(box.cellIdx) ?? new Set<number>();
        seen.add(box.pageIndex);
        boxes.set(box.cellIdx, seen);
      }
    }
    const sheets = boxes.get(cellIndex);
    if (!sheets || sheets.size !== pages.size) continue;
    const text = doc.getTextInCellByPath(address[0], address[1], path, 0, 0xffffffff).replace(/\s/gu, '');
    if (text && [...sheets].every(sheet => pages.get(sheet) === text)) item[1] = text;
  }
  return { ...ink, texts: JSON.stringify(texts) };
}

// A table that restores a missing fragment and lines that remove excess
// sheets must be evaluated together. Neither intermediate file is saved.
// Compare the final text and drawings against the unmodified paste too.
export function restoreGridsWithParagraphs(
  Core: typeof HwpDocument, doc: HwpDocument, html: string, samples: readonly FlowLine[] | undefined,
  format: 'hwp' | 'hwpx', bullets?: ReadonlySet<string>, confirmed?: RepeatedGrid[],
): HwpDocument {
  return restoreFlowGrids(Core, doc, html, format, {
    confirmed,
    target: samples?.[0]?.[2],
    fitParagraphs(provisional, verify, joined, nested) {
      const combined = restoreFlowLines(Core, provisional, samples, format, doc.pageCount(), bullets);
      if (combined === provisional) return;
      let keep = false;
      try {
        const actual = new Core(format === 'hwp' ? combined.exportHwp() : combined.exportHwpx());
        try {
          if (!verify(actual)) return;
          const before = observeGridPages(doc, joined), after = observeGridPages(actual);
          // A clipped nested paragraph may reappear after the outer
          // row fits. Accept only the exact, previously unpainted text
          // at the same nested address in *both* editable documents.
          if (unchangedInk(before, after) || (nested?.size &&
              restoredCellsOnly(before, after, new Set(nested.keys()), (host,path,text) => {
                const [section, paragraph] = host.split('/').map(Number);
                const original = nested.get(host);
                return original !== undefined && JSON.parse(path).length > 1 &&
                  doc.getTextInCellByPath(section,original,path,0,0xffffffff).replace(/\s/gu,'') === text &&
                  actual.getTextInCellByPath(section,paragraph,path,0,0xffffffff).replace(/\s/gu,'') === text;
              }))) {
            keep = true;
            return combined;
          }
        } finally { actual.free(); }
      } finally {
        if (!keep) combined.free();
      }
    },
  });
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
  exactOnly = false,
): HwpDocument {
  if (!samples?.length || doc.pageCount() > 512 || !html.includes('data-hwp-flow-grid=')) return doc;
  const target = samples[0][2],
    current = doc.pageCount();
  if (current < target || samples.some((x) => x[2] !== target)) return doc;
  const sameLength = current === target;
  const merged = html.includes('data-hwp-native-grid=') && html.includes('colspan=');
  const retainCellLines = () => {
    if (!sameLength || !html.includes('data-hwp-inline-table-top=')) return doc;
    // Never trade a correct page or a visible cell for a line hint.
    // Pin every body run and control to its original page on readback.
    return restoreFlowGrids(Core, doc, html, format, {
      scope: 'single',
      cellLinesOnly: true,
      verify(actual, _width, joined) {
        const changes = Array.from(joined, ([section, removed]) => ({ section, removed, images: [] }));
        return actual.pageCount() === target &&
          unchangedInk(observe(doc, changes, undefined, undefined, true), observe(actual, [], undefined, undefined, true));
      },
    });
  };
  if (sameLength && !merged) return retainCellLines();
  let verifiedPages = 0,
    corrected = false;
  const tables = restoreFlowGrids(Core, doc, html, format, {
    scope: 'single',
    overflowOnly: current === target,
    verify(actual, widthFixed, joined, wrappers, unsafe) {
      const pages = actual.pageCount();
      if ((exactOnly && pages !== target) || pages < target || (current === target && !widthFixed) || (!retryLines && !widthFixed && pages >= current))
        return false;
      const changes = Array.from(joined, ([section, removed]) => ({ section, removed, images: [] }));
      const before = observe(doc, changes, undefined, wrappers);
      const after = observe(actual, [], undefined, wrappers);
      if (!unchangedInk(before, after)) {
        if (unsafe) {
          for (const key of after.clipped)
            if (!before.clipped.has(key)) unsafe.add(Number(key.split('/')[0]));
        }
        // The transient binary view can omit a cell in a nested grid
        // that fills its 1x1 wrapper. Accept only recovered cells, verified
        // against the unmodified live document after reopening as HWPX.
        if (format !== 'hwp' || !wrappers.size || !restoredCellsOnly(before, after, wrappers)) return false;
        const live = new Core(doc.exportHwpx());
        try {
          if (!unchangedInk(observe(live, changes, undefined, wrappers), after)) return false;
        } finally {
          live.free();
        }
      }
      verifiedPages = pages;
      corrected = widthFixed;
      return true;
    },
  });
  if (tables === doc) return retainCellLines();

  // Binary page counts can differ from the intermediate HWPX. A grid
  // alone may not settle at the same boundary in each renderer. Try the
  // line pass when both remain over budget, and require its own readback
  // to improve on both counts.
  if (retryLines && current > target && verifiedPages >= target && tables.pageCount() >= target) {
    const result = restoreFlowLines(Core, tables, samples, format, Math.min(current, verifiedPages), undefined,
      tables.pageCount() === target ? { fitted: true } : undefined);
    if (result !== tables) {
      tables.free();
      return result;
    }
  }
  if (verifiedPages < current || corrected) return tables;
  tables.free();
  return doc;
}
