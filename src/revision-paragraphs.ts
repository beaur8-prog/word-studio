import type { JSONContent } from '@tiptap/core';
import { readRevision } from './revision-data';

export const insertedBreak = 'data-word-inserted-break';
export const deletedBreak = 'data-word-deleted-break';
export const deletedParagraph = 'data-word-deleted-paragraph';
const blocks = new Set(['paragraph', 'heading']);

// A deleted paragraph mark is invisible in the final view. Keep the
// following paragraph's own portable text formatting on the anchor. Avoid
// retaining stale layout proofs, images, arbitrary JSON or executable CSS.
const properties = new Set([
  'level',
  'textAlign',
  'indent',
  'firstLineIndent',
  'rightIndent',
  'spaceBefore',
  'spaceAfter',
  'lineSpacing',
  'paragraphFont',
  'paragraphSize',
  'paragraphColor',
  'wordBreak',
  'wordContextualSpacing',
  'wordKeepNext',
  'wordKeepLines',
  'wordParagraphStyle',
  'wordParagraphStyleName',
  'wordParagraphStyleKind',
  'wordOutlineLevel',
  'wordTextAlignment',
  'wordAutoSpaceDE',
  'wordAutoSpaceDN',
  'wordLineRule',
]);
function property(key: string, value: unknown) {
  if (!properties.has(key)) return false;
  if (typeof value === 'boolean' || (typeof value === 'number' && Number.isFinite(value) && Math.abs(value) < 1e6))
    return true;
  if (typeof value !== 'string' || !value.length || value.length > 1000 || /[\u0000-\u001f\u007f]/.test(value))
    return false;
  return key.startsWith('wordParagraphStyle') || !/[;{}\\]|(?:url|expression)\s*\(/i.test(value);
}

export function paragraphSnapshot(type: string, attrs: Record<string, unknown> = {}) {
  const values = Object.entries(attrs).filter(([key, value]) => property(key, value));
  const stored = JSON.stringify({ type, attrs: Object.fromEntries(values) });
  return stored.length <= 8192 ? stored : JSON.stringify({ type, attrs: {} });
}

export function readParagraphSnapshot(raw: unknown): JSONContent | undefined {
  if (typeof raw !== 'string' || raw.length > 8192) return;
  try {
    const { type, attrs } = JSON.parse(raw);
    if (
      blocks.has(type) &&
      attrs &&
      typeof attrs === 'object' &&
      !Array.isArray(attrs) &&
      Object.entries(attrs).every(([k, v]) => property(k, v))
    )
      return { type, attrs };
  } catch {
    /* Ignore malformed clipboard metadata. */
  }
}

// After Word styles, comments and run revisions have been imported, join
// only adjacent paragraphs inside the SAME story/list item/cell. A section
// boundary or a table can never be crossed by a deleted paragraph mark.
export function joinReviewedParagraphs(doc: JSONContent) {
  function visit(parent: JSONContent) {
    if (!parent.content || blocks.has(parent.type!)) return;
    const out: JSONContent[] = [];
    for (let i = 0; i < parent.content.length; i++) {
      let node = parent.content[i];
      if (!blocks.has(node.type!)) {
        visit(node);
        out.push(node);
        continue;
      }
      while (readRevision(node.attrs?.wordDeletedBreak)) {
        const next = parent.content[i + 1];
        const info = node.attrs!.wordDeletedBreak;
        node.attrs!.wordDeletedBreak = null;
        if (!next || !blocks.has(next.type!) || node.attrs!.wordInsertedBreak) break;
        const anchor: JSONContent = {
          type: 'deletedText',
          attrs: { info, value: '\n', boundary: paragraphSnapshot(next.type!, next.attrs) },
        };
        node.content ??= [];
        node.content.push(anchor);
        for (const part of next.content ?? []) node.content.push(part);
        node.attrs!.wordInsertedBreak = next.attrs?.wordInsertedBreak ?? null;
        node.attrs!.wordDeletedBreak = next.attrs?.wordDeletedBreak ?? null;
        i++;
      }
      out.push(node);
    }
    parent.content = out;
  }
  visit(doc);
  return doc;
}

// Projection for the DOCX writer only. In Word a deleted mark belongs to
// w:pPr/w:rPr of the left paragraph. There is no literal newline run.
export function wordRevisionBlocks(nodes: JSONContent[]) {
  const expanded: JSONContent[] = [];
  for (const node of nodes) {
    if (
      !blocks.has(node.type!) ||
      !node.content?.some((run) => run.type === 'deletedText' && run.attrs?.boundary)
    ) {
      expanded.push(node);
      continue;
    }
    let current = node,
      start = 0;
    for (const [i, run] of node.content.entries()) {
      if (run.type !== 'deletedText' || !run.attrs?.boundary) continue;
      const next = readParagraphSnapshot(run.attrs.boundary);
      if (!next || !readRevision(run.attrs.info)) throw Error('삭제한 문단의 변경 이력을 확인하세요.');
      expanded.push({
        ...current,
        attrs: { ...current.attrs, wordInsertedBreak: null, wordDeletedBreak: run.attrs.info },
        content: node.content.slice(start, i),
      });
      current = next;
      start = i + 1;
    }
    expanded.push({
      ...current,
      attrs: { ...current.attrs, wordInsertedBreak: node.attrs?.wordInsertedBreak ?? null },
      content: node.content.slice(start),
    });
  }
  return expanded;
}
