import type { JSONContent } from '@tiptap/core';
import type { StudioDocument } from './types';
import { type Format, encodeFormat, nodeFormat, paragraphFormat, paperFormat } from './comparison-format';

export type ParagraphSnapshot = { label: string; kind: string; text: string; format: string; pictures?: string[] };
export type DiffRow = {
  kind: 'insert' | 'delete' | 'replace' | 'format';
  before?: ParagraphSnapshot;
  after?: ParagraphSnapshot;
  picturesChanged?: boolean;
};
type Match = [number, number];

// Exact LCS for small gaps. Long books use increasing unique-line anchors,
// with a bounded ordered fallback for repeated boilerplate. No N*M allocation
// across the full documents and no fuzzy equality that hides changed text.
function matches(left: string[], right: string[]) {
  const found: Match[] = [];
  let budget = 2_000_000;
  function gap(a: number, b: number, c: number, d: number, depth: number) {
    while (a < b && c < d && left[a] === right[c]) found.push([a++, c++]);
    const last = b;
    while (a < b && c < d && left[b - 1] === right[d - 1]) {
      b--;
      d--;
    }
    const n = b - a,
      m = d - c;
    if (n && m && n * m <= Math.min(200_000, budget)) {
      budget -= n * m;
      const stride = m + 1,
        dp = new Uint32Array((n + 1) * stride);
      for (let i = n - 1; i >= 0; i--)
        for (let j = m - 1; j >= 0; j--) {
          const k = i * stride + j;
          dp[k] = left[a + i] === right[c + j] ? dp[k + stride + 1] + 1 : Math.max(dp[k + 1], dp[k + stride]);
        }
      let i = 0,
        j = 0;
      while (i < n && j < m) {
        if (left[a + i] === right[c + j]) found.push([a + i++, c + j++]);
        else if (dp[i * stride + j + 1] > dp[(i + 1) * stride + j]) j++;
        else i++;
      }
    } else if (n && m) {
      const occurrences = new Map<string, number[]>(),
        seen = new Set<string>(),
        duplicate = new Set<string>();
      for (let j = c; j < d; j++) {
        const key = right[j],
          entries = occurrences.get(key) ?? [];
        entries.push(j);
        occurrences.set(key, entries);
      }
      for (let i = a; i < b; i++) {
        if (seen.has(left[i])) duplicate.add(left[i]);
        seen.add(left[i]);
      }
      const pairs: Match[] = [],
        tails: number[] = [],
        previous: number[] = [];
      if (depth < 5)
        for (let i = a; i < b; i++) {
          const key = left[i],
            targets = occurrences.get(key);
          if (duplicate.has(key) || targets?.length !== 1) continue;
          const j = targets[0];
          let lo = 0,
            hi = tails.length;
          while (lo < hi) {
            const mid = (lo + hi) >>> 1;
            if (pairs[tails[mid]][1] < j) lo = mid + 1;
            else hi = mid;
          }
          previous.push(lo ? tails[lo - 1] : -1);
          tails[lo] = pairs.length;
          pairs.push([i, j]);
        }
      if (tails.length) {
        const anchors: Match[] = [];
        for (let k = tails.at(-1)!; k >= 0; k = previous[k]) anchors.push(pairs[k]);
        for (const [i, j] of anchors.reverse()) {
          gap(a, i, c, j, depth + 1);
          found.push([i, j]);
          a = i + 1;
          c = j + 1;
        }
        gap(a, b, c, d, depth + 1);
      } else {
        const cursor = new Map<string, number>();
        for (let i = a; i < b; i++) {
          const key = left[i],
            targets = occurrences.get(key);
          if (!targets) continue;
          let idx = cursor.get(key) ?? 0;
          while (idx < targets.length && targets[idx] < c) idx++;
          if (idx < targets.length) {
            found.push([i, targets[idx]]);
            c = targets[idx] + 1;
          }
          cursor.set(key, idx);
        }
      }
    }
    for (let i = b; i < last; i++) found.push([i, d + i - b]);
  }
  gap(0, left.length, 0, right.length, 0);
  return found;
}

function visible(node: JSONContent): string {
  switch (node.type) {
    case 'deletedText':
    case 'documentBookmark':
      return '';
    case 'text':
      return node.text || '';
    case 'documentTab':
      return '\t';
    case 'hardBreak':
      return '\n';
    case 'inlineImage':
    case 'image':
      return '〔그림 ' + (node.attrs?.alt || '') + '〕';
    case 'noteReference':
      return '〔' + (node.attrs?.label || '주') + '〕';
    default:
      return node.attrs?.display || node.attrs?.glyph || node.attrs?.value || node.attrs?.kind || '';
  }
}
export function snapshotParagraphs(document: StudioDocument, includeFormat = true): ParagraphSnapshot[] {
  const out: ParagraphSnapshot[] = [];
  let para = 0,
    table = 0,
    section = 1;
  function put(label: string, kind: string, text: string, format = '', pictures?: string[]) {
    out.push({ label, kind, text, format, ...(pictures?.length ? { pictures } : {}) });
  }
  function walk(node: JSONContent, place = '', scope: Format = {}, depth = 0) {
    const type = node.type || '';
    if (type === 'sectionBreak') {
      let format = '';
      if (includeFormat)
        try {
          format = paperFormat(JSON.parse(node.attrs!.page));
        } catch {
          /* unsupported section */
        }
      put('구역 ' + ++section, type, '구역 나누기', format);
      return;
    }
    if (type === 'pageBreak' || type === 'columnBreak' || type === 'image') {
      put(
        place || '본문',
        type,
        type === 'pageBreak' ? '쪽 나누기' : type === 'columnBreak' ? '단 나누기' : visible(node),
        includeFormat ? encodeFormat(nodeFormat(node, scope)) : '',
        type === 'image' ? [String(node.attrs?.src || '')] : undefined,
      );
      return;
    }
    if (type === 'table') {
      const name = place + '표 ' + ++table;
      const taken: number[] = [];
      const tableProps = includeFormat ? nodeFormat(node, scope, depth + 1) : scope;
      const span = (value: unknown) =>
        Number.isInteger(value) && Number(value) > 0 ? Math.min(1000, Number(value)) : 1;
      node.content?.forEach((r, i) => {
        let col = 0;
        const props = includeFormat ? nodeFormat(r, tableProps, depth + 1) : scope;
        r.content?.forEach((cell) => {
          while ((taken[col] ?? 0) > i) col++;
          const first = col;
          const bottom = i + span(cell.attrs?.rowspan);
          const end = col + span(cell.attrs?.colspan);
          // Cap malformed spans. Valid editor tables have at most 1,000 columns.
          for (; col < end && col < 1000; col++) taken[col] = bottom;
          col = end;
          walk(cell, name + ' · ' + (i + 1) + '행 ' + (first + 1) + '열 ', props, depth + 1);
        });
      });
      return;
    }
    if (['paragraph', 'heading', 'codeBlock'].includes(type)) {
      let text = '',
        length = 0;
      const ends: number[] = [],
        pictures: string[] = [];
      for (const child of node.content ?? []) {
        if (child.type === 'inlineImage' || child.type === 'image') pictures.push(String(child.attrs?.src || ''));
        const content = String(visible(child));
        text += content;
        if (includeFormat) {
          // Show user-visible character positions without counting UTF-16
          // surrogate pairs as two individual letters.
          length += /[\ud800-\udbff]/.test(content) ? Array.from(content).length : content.length;
          ends.push(length);
        }
      }
      put(
        place + '문단 ' + ++para,
        'paragraph',
        text,
        includeFormat ? paragraphFormat(node, scope, ends) : '',
        pictures,
      );
      return;
    }
    if (type === 'documentNote')
      place = (node.attrs?.kind === 'endnote' ? '미주 ' : '각주 ') + (node.attrs?.label || '') + ' · ';
    if (type === 'documentTextBox') place += '텍스트 상자 · ';
    const next =
      includeFormat && type !== 'doc' && type !== 'sectionContent' ? nodeFormat(node, scope, depth) : scope;
    node.content?.forEach((n) => walk(n, place, next, depth));
  }
  put('첫 구역', 'paper', '쪽 설정 및 머리글·바닥글', includeFormat ? paperFormat(document.page) : '');
  walk(document.content);
  return out;
}

// Compare local image sources by exact equality. Do not insert image bytes
// into text, LCS keys, the result shown to the user or exported data.
function changedPictures(a: ParagraphSnapshot, b: ParagraphSnapshot) {
  return (
    (a.pictures?.length ?? 0) !== (b.pictures?.length ?? 0) || !!a.pictures?.some((v, i) => v !== b.pictures?.[i])
  );
}

export function compareParagraphs(before: ParagraphSnapshot[], after: ParagraphSnapshot[], format: boolean) {
  const key = (p: ParagraphSnapshot) => p.kind + '\0' + p.text;
  const pairs = matches(before.map(key), after.map(key)),
    changes: DiffRow[] = [];
  let a = 0,
    b = 0,
    equal = 0;
  for (const [i, j] of [...pairs, [before.length, after.length]]) {
    while (a < i && b < j && before[a].kind === after[b].kind) {
      const left = before[a++],
        right = after[b++];
      changes.push({ kind: 'replace', before: left, after: right, picturesChanged: changedPictures(left, right) });
    }
    while (a < i) changes.push({ kind: 'delete', before: before[a++] });
    while (b < j) changes.push({ kind: 'insert', after: after[b++] });
    if (i < before.length) {
      if (changedPictures(before[i], after[j]))
        changes.push({ kind: 'replace', before: before[i], after: after[j], picturesChanged: true });
      else if (format && before[i].format !== after[j].format)
        changes.push({ kind: 'format', before: before[i], after: after[j] });
      else equal++;
      a++;
      b++;
    }
  }
  return { changes, equal };
}

export function inlineDifferences(left: string, right: string) {
  const tokens = (value: string) =>
    value.length > 5000 ? [value] : (value.match(/[\p{Script=Latin}\p{Number}]+|[ \t]+|./gsu) ?? []);
  const before = tokens(left),
    after = tokens(right);
  const pairs = matches(before, after);
  function paint(words: string[], side: number) {
    const indices = new Set(pairs.map((p) => p[side]));
    const groups: { text: string; changed: boolean }[] = [];
    words.forEach((w, i) => {
      const changed = !indices.has(i),
        last = groups.at(-1);
      if (last && last.changed === changed) last.text += w;
      else groups.push({ text: w, changed });
    });
    return groups;
  }
  return [paint(before, 0), paint(after, 1)];
}
