import patterns from './assets/hyph-en-us.tex?raw';
import { wordFallbackLineHeight } from './word-font-fallbacks';
import { nativeWordAutoHeight } from './word-native-metrics';

// Liang's algorithm, using the hyph-utf8 American English dictionary.
// Keep the patterns data-only, with its copyright and notice in the source.
function dictionary() {
  const data = patterns.replace(/%.*/g, '');
  const entries = (name: string) => data.split('\\' + name + '{')[1].split('}')[0].trim().split(/\s+/);
  const rules = new Map<string, number[]>(), exceptions = new Map<string, number[]>();
  let longest = 0;
  for (const entry of entries('patterns')) {
    const letters = entry.replace(/\d/g, '');
    const scores = [0];
    for (const ch of entry) {
      if (/\d/.test(ch)) scores[scores.length - 1] = Number(ch);
      else scores.push(0);
    }
    rules.set(letters, scores);
    longest = Math.max(longest, letters.length);
  }
  for (const word of entries('hyphenation')) {
    let length = 0;
    const offsets: number[] = [];
    for (const ch of word) {
      if (ch === '-') offsets.push(length);
      else length++;
    }
    exceptions.set(word.replaceAll('-', ''), offsets);
  }
  return { rules, longest, exceptions };
}
let english: ReturnType<typeof dictionary> | undefined;
export function englishBreaks(value: string): number[] {
  if (!/^[A-Za-z]{5,64}$/.test(value) || /^[A-Z]+$/.test(value)) return [];
  const { rules, longest, exceptions } = english ??= dictionary();
  const key = value.toLowerCase(), exception = exceptions.get(key);
  if (exception) return exception;
  const word = '.' + key + '.', best = new Uint8Array(word.length + 1);
  for (let start = 0; start < word.length; start++) {
    const limit = Math.min(start + longest, word.length);
    for (let end = start + 1; end <= limit; end++) {
      const scores = rules.get(word.slice(start, end));
      if (scores) scores.forEach((score, i) => { best[start + i] = Math.max(best[start + i], score); });
    }
  }
  const offsets: number[] = [];
  // The dictionary's minimum prefix and suffix lengths are two and three.
  for (let i = 2; i <= value.length - 3; i++) if (best[i + 1] % 2) offsets.push(i);
  return offsets;
}

export type WordJustification = { space: number; hyphen?: number };

// Exclude unmeasured documents before asking the flow planner to clone
// their pages. Run this on the full paragraph before print fragments it.
export function wordJustificationCandidate(p: HTMLElement) {
  if (p.style.textAlign !== 'justify' || p.dataset.wordLineRule !== 'auto' ||
      !/^(calibri|century gothic)$/i.test(p.style.fontFamily.replace(/["']/g, '')) ||
      p.matches('[data-hwp-source-spaces],[data-hwp-source-wrap],[data-hwp-body-line],[data-hwp-cell-line]')) return false;
  const text = p.textContent;
  return !!text && text.length <= 4096 && text.includes(' ') && !/[^\x20-\x7e\u2016-\u201f]|  |^ /.test(text);
}

// Limit the fitter to horizontal prose with one verified family and a
// uniform pitch. Manual spacing, fields, lists, HWP and mixed scripts use
// their existing layout. No word or break character is added to the model.
export function wordJustification(p: HTMLElement, css: CSSStyleDeclaration) {
  if (!p.dataset.wordJustify || !p.matches('p[data-word-paragraph-style][data-word-line-rule="auto"]') ||
      css.textAlign !== 'justify' || css.textAlignLast !== 'auto' || css.textTransform !== 'none' ||
      css.writingMode !== 'horizontal-tb' || css.direction !== 'ltr' || css.fontWeight !== '400' ||
      css.fontStyle !== 'normal' || parseFloat(css.fontSize) >= 14 * 4 / 3 || css.letterSpacing !== 'normal' ||
      p.style.wordSpacing || p.style.letterSpacing || p.closest('[data-hwp-source-wrap],[data-hwp-body-line],[data-hwp-cell-line]') ||
      p.querySelector(':not(span,em,br.ProseMirror-trailingBreak),[data-docx-tab],[data-document-field],[data-symbol-font],[data-word-overlap],[lang],[style*="letter-spacing"],[style*="word-spacing"]'))
    return null;
  const text = p.textContent || '';
  if (!wordJustificationCandidate(p)) return null;
  const family = css.fontFamily.replace(/["']/g, '').toLowerCase();
  const us = p.dataset.wordJustify === 'en-US';
  const fallback = us && family === 'century gothic' && wordFallbackLineHeight(css, text, true) !== null;
  if (!fallback && (family !== 'calibri' || nativeWordAutoHeight(p, css) === null)) return null;
  for (const run of p.querySelectorAll('span,em')) {
    const style = getComputedStyle(run);
    if (css.fontFamily !== style.fontFamily || css.fontSize !== style.fontSize || style.fontWeight !== css.fontWeight ||
        style.fontStyle !== 'normal' && !(fallback && style.fontStyle === 'italic' && wordFallbackLineHeight(style, 'Ag', true)) ||
        style.transform !== 'none' || style.verticalAlign !== 'baseline') return null;
  }
  return measureSpaces(css, text, us);
}

export function measureSpaces(css: CSSStyleDeclaration, text: string, hyphenate = false) {
  const canvas = document.createElement('canvas').getContext('2d');
  if (!canvas) return null;
  canvas.font = css.fontSize + ' ' + css.fontFamily;
  canvas.fontKerning = 'none';
  return { space: canvas.measureText(' ').width, hyphen: hyphenate ? canvas.measureText('-').width : undefined,
    measure: (start: number, end: number) => canvas.measureText(text.slice(start, end)).width };
}

export type WordSpaceRun = { from: number; to: number; spacing: number };
export function applySpaceRuns(p: HTMLElement, runs: WordSpaceRun[], key: 'wordSpaceRun' | 'hwpFlowSpaceRun') {
  if (!runs.length) return;
  const walker = document.createTreeWalker(p, NodeFilter.SHOW_TEXT);
  const nodes: Text[] = [];
  while (walker.nextNode()) nodes.push(walker.currentNode as Text);
  let offset = 0;
  for (const node of nodes) {
    const end = offset + node.length;
    // Work from the right so each remaining offset still addresses the
    // original text node. Keep the enclosing italic and other source marks.
    for (let i = runs.length - 1; i >= 0; i--) {
      const run = runs[i];
      if (run.from >= end) continue;
      if (run.to <= offset) break;
      if (run.to < end) node.splitText(run.to - offset);
      const target = run.from > offset ? node.splitText(run.from - offset) : node;
      const span = document.createElement('span');
      span.dataset[key] = '';
      span.style.wordSpacing = String(run.spacing) + 'px';
      target.replaceWith(span);
      span.append(target);
    }
    offset = end;
  }
}

export type JustifiedLine = { next: number; hyphen: boolean; spaceRun?: WordSpaceRun };

/** Choose between stretching the current line and shrinking its spaces to
 * fit one more word. A narrow slot beside a picture uses the same policy
 * as the rest of the paragraph. Never break at a quote inside a word. */
export function justifiedLine(
  text: string, start: number, available: number, profile: WordJustification,
  measure: (from: number, to: number) => number, manual: boolean,
): JustifiedLine | undefined {
  const boundary = (at: number) => {
    const index = text.indexOf(' ', at);
    return index === -1 ? text.length : index;
  };
  let end = boundary(start);
  if (end <= start || measure(start, end) > available) return;
  let spaces = 0, width = measure(start, end), hyphen = false;
  while (end < text.length - 1) {
    const next = boundary(end + 1);
    const trial = measure(start, next);
    const stretch = (available - width) / Math.max(1, spaces);
    // Limit compression to one quarter of a measured word space. Prefer
    // expansion to equal compression. Allow one twip for very loose lines.
    const limit = Math.min(stretch / 2, profile.space / 4 + (stretch > profile.space ? 1 / 15 : 0));
    if (trial <= available || (trial - available) / (spaces + 1) <= limit) {
      width = trial;
      spaces++;
      end = next;
      if (width > available) break;
      continue;
    }
    if (profile.hyphen && stretch >= profile.space / 4) {
      const word = text.slice(end + 1, next).replace(/[.,;:!?]+$/, '');
      for (const offset of englishBreaks(word).slice().reverse()) {
        const candidate = end + 1 + offset;
        const w = measure(start, candidate) + profile.hyphen;
        if ((w - available) / (spaces + 1) > limit) continue;
        end = candidate;
        width = w;
        spaces++;
        hyphen = true;
        break;
      }
    }
    break;
  }
  const next = hyphen ? end : Math.min(text.length, end + 1);
  const expand = (manual || hyphen) && next < text.length;
  if (spaces && (expand || width > available)) {
    // Leave a pixel per line for differences between canvas and inline
    // rounding, plus one Chromium layout unit per adjusted word space.
    const spacing = (available - width - 1) / spaces - 1 / 64;
    if (profile.space + spacing < profile.space / 2) return;
    return { next, hyphen, spaceRun: { from: start, to: end, spacing } };
  }
  return { next, hyphen };
}
