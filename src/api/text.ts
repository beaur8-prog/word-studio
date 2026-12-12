import type { Node as DocumentNode } from '@tiptap/pm/model';

/** Positions are local to the editor snapshot, for UI navigation only. */
export interface TextMatch {
  readonly from: number;
  readonly to: number;
  readonly text: string;
  readonly preview: string;
}

export type SearchResults = readonly TextMatch[];

export type TextEdit =
  | { op: 'word.replaceText'; results: SearchResults; index: number; expectedText: string; text: string }
  | { op: 'word.replaceMatches'; results: SearchResults; expectedCount: number; text: string };

export interface TextChange {
  readonly match: TextMatch;
  readonly after: string;
}

const graphemes = new Intl.Segmenter(undefined, { granularity: 'grapheme' });

export function findText(doc: DocumentNode, query: string): SearchResults {
  const results: TextMatch[] = [];
  // Leaf nodes occupy one position. Never let a text query consume an image or field.
  if (!query || query.includes('\ufffc')) return Object.freeze(results);
  // Match on the original string. Lowercasing can change its UTF-16 length.
  const pattern = new RegExp(query.replace(/[.*+?^${}()|[\]\\]/g, '\\$&'), 'giu');
  doc.descendants((node, pos) => {
    if (!node.isTextblock) return;
    const preview = node.textBetween(0, node.content.size, '\n', '\ufffc');
    let segments: Intl.Segments | undefined;
    for (const match of preview.matchAll(pattern)) {
      const start = match.index!;
      const end = start + match[0].length;
      segments ??= graphemes.segment(preview);
      if (segments.containing(start)?.index !== start ||
          (end < preview.length && segments.containing(end)?.index !== end)) continue;
      results.push(Object.freeze({
        from: pos + 1 + start, to: pos + 1 + end, text: match[0], preview,
      }));
    }
    return false;
  });
  return Object.freeze(results);
}
