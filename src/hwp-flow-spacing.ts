import { applySpaceRuns, justifiedLine, measureSpaces, type WordSpaceRun } from './word-justification';
import { parseFlowLine } from './hwp-flow-line';
import { hwpWrapFingerprint } from './hwp-text-advances';
import { paragraphLineOffsets } from './paragraph-fragments';

// A space at the right margin may hang in Word but consume a whole
// position in break-spaces. Reuse the live HWP line starts to decide
// locally. These choices only affect layout, never the stored runs.
type Spacing = {
  mode: 'word' | 'hang' | 'latin' | 'latin-hang' | 'loose' | 'tight';
  runs?: WordSpaceRun[];
  hyphens?: number[];
};

function measuredStarts(p: HTMLElement) {
  const proof = parseFlowLine(p.dataset.hwpFlowLine);
  if (
    !proof ||
    proof[5] > 1200 ||
    proof[5] < 24 ||
    proof[7][1].length > 1 ||
    proof[7][2].length < 2 ||
    proof[7][2].length > 10 ||
    proof[7][2][0][0] ||
    p.closest('td,th,[data-column-count],[data-document-textbox],[data-document-note]') ||
    p.matches('[data-hwp-source-wrap],[data-word-spacing-fit]') ||
    p.querySelector(
      'img,svg,br:not(.ProseMirror-trailingBreak),[data-note-reference],[data-document-field],[data-flow-widget]',
    )
  )
    return;
  const text = (p.textContent || '').replace(/[\u00a0\u2007]/g, ' ');
  if (
    text.length !== proof[5] ||
    !/\p{Script=Latin}{3}/u.test(text) ||
    /[^\p{Script=Latin}\p{M}\p{Script=Common}\p{N}]/u.test(text) ||
    hwpWrapFingerprint(text) !== proof[7][0]
  )
    return;
  const tab = text.indexOf('\t');
  if (text.lastIndexOf('\t') !== tab || proof[7][1].length !== +(tab >= 0)) return;
  const starts: number[] = [];
  for (const line of proof[7][2].slice(1)) {
    // Each tab occupies eight offsets in the file, one in HTML.
    const at = line[0] - (tab >= 0 && line[0] > tab ? 7 : 0);
    if (
      at <= (starts.at(-1) ?? 0) ||
      at >= text.length ||
      text[at] === ' ' ||
      (text[at - 1] !== ' ' && !/^[a-z]{2}$/i.test(text.slice(at - 1, at + 1)))
    )
      return;
    starts.push(at);
  }
  return { text, starts, adjusted: !!proof[9] };
}

// Word can justify a line by squeezing its spaces while the following
// line uses their natural width. The imported source offsets give us the
// individual lines. Never force a break or change character advances.
function justifiedSpaces(p: HTMLElement, text: string, starts: number[]) {
  const css = getComputedStyle(p);
  if (
    css.textAlign !== 'justify' ||
    css.direction !== 'ltr' ||
    css.writingMode !== 'horizontal-tb' ||
    css.textTransform !== 'none' ||
    css.fontStyle !== 'normal' ||
    css.fontWeight !== '400' ||
    css.letterSpacing !== 'normal' ||
    p.style.wordSpacing ||
    /  |^ |\t/.test(text) ||
    p.querySelector(':not(span,br.ProseMirror-trailingBreak),[style*="letter-spacing"],[style*="word-spacing"]')
  )
    return;
  for (const run of p.querySelectorAll('span')) {
    const s = getComputedStyle(run);
    if (
      s.fontFamily !== css.fontFamily ||
      s.fontSize !== css.fontSize ||
      s.fontStyle !== css.fontStyle ||
      s.fontWeight !== css.fontWeight ||
      s.transform !== 'none'
    )
      return;
  }
  const profile = measureSpaces(css, text);
  if (!profile || !profile.space) return;
  const runs: WordSpaceRun[] = [];
  let from = 0;
  for (const start of starts) {
    const to = start - 1;
    const room = parseFloat(css.width) - (from ? 0 : parseFloat(css.textIndent) || 0);
    const extra = profile.measure(from, to) - room;
    if (extra > 0) {
      const count = text.slice(from, to).split(' ').length - 1;
      if (!count || extra / count > profile.space / 4) return;
      const spacing = -(extra + 1) / count - 1 / 64;
      if (spacing < -profile.space / 2) return;
      runs.push({ from, to, spacing });
    }
    from = start;
  }
  return runs.length ? runs : undefined;
}

// A line ending inside a word is only a possible discretionary break.
// Require the dictionary, natural advances and available width to
// reproduce *every* recorded start, then check the actual painted lines.
function justifiedHyphens(p: HTMLElement, text: string, starts: number[]) {
  const css = getComputedStyle(p);
  if (
    !/^[\x20-\x7e\u2016-\u201f]+$/.test(text) ||
    /  |^ /.test(text) ||
    css.textAlign !== 'justify' ||
    css.direction !== 'ltr' ||
    css.writingMode !== 'horizontal-tb' ||
    css.textTransform !== 'none' ||
    css.fontStyle !== 'normal' ||
    css.fontWeight !== '400' ||
    css.letterSpacing !== 'normal' ||
    p.style.wordSpacing ||
    p.querySelector(
      ':not(span,em,br.ProseMirror-trailingBreak),[lang],[style*="letter-spacing"],[style*="word-spacing"]',
    )
  )
    return;
  for (const span of p.querySelectorAll('span,em')) {
    const run = getComputedStyle(span);
    if (
      run.fontSize !== css.fontSize ||
      run.fontFamily !== css.fontFamily ||
      run.fontWeight !== css.fontWeight ||
      run.transform !== 'none'
    )
      return;
  }
  const profile = measureSpaces(css, text, true);
  if (!profile?.space || !profile.hyphen) return;
  const runs: WordSpaceRun[] = [],
    hyphens: number[] = [];
  let from = 0;
  for (const to of [...starts, text.length]) {
    const room = parseFloat(css.width) - (from ? 0 : parseFloat(css.textIndent) || 0);
    const line = justifiedLine(text, from, room, profile, profile.measure, false);
    if (!line || line.next !== to) return;
    if (line.hyphen) hyphens.push(to);
    if (line.spaceRun) runs.push(line.spaceRun);
    from = to;
  }
  if (hyphens.length) return { runs, hyphens };
}

export function flowHyphen() {
  const widget = document.createElement('span');
  widget.dataset.hwpFlowHyphen = '';
  widget.contentEditable = 'false';
  widget.setAttribute('aria-hidden', 'true');
  return widget;
}

function displayHyphens(p: HTMLElement, breaks: number[]) {
  const walker = document.createTreeWalker(p, NodeFilter.SHOW_TEXT);
  let at = 0;
  for (const stop of breaks) {
    let current: Text | undefined;
    while (walker.nextNode()) {
      current = walker.currentNode as Text;
      if (at + current.length >= stop) break;
      at += current.length;
      current = undefined;
    }
    if (!current) return;
    if (at + current.length > stop) current.splitText(stop - at);
    current.after(flowHyphen());
    at = stop;
  }
}

function clearSpaces(p: HTMLElement) {
  for (const mark of p.querySelectorAll('[data-hwp-flow-hyphen]')) mark.remove();
  for (const run of p.querySelectorAll('[data-hwp-flow-space-run]')) run.replaceWith(...run.childNodes);
}

function matchSpacing(
  p: HTMLElement,
  { text, starts, adjusted }: NonNullable<ReturnType<typeof measuredStarts>>,
): Spacing | undefined {
  function matches() {
    const live = paragraphLineOffsets(p);
    return (
      live.length === starts.length &&
      live.every((n, i) => {
        while (text[n] === ' ') n++;
        return starts[i] === n;
      })
    );
  }
  clearSpaces(p);
  delete p.dataset.hwpFlowSpacing;
  if (starts.some((at) => text[at - 1] !== ' ')) {
    const fit = justifiedHyphens(p, text, starts);
    if (!fit) return;
    p.dataset.hwpFlowSpacing = 'word';
    applySpaceRuns(p, fit.runs, 'hwpFlowSpaceRun');
    displayHyphens(p, fit.hyphens);
    if (matches()) return { mode: 'word', ...fit };
    clearSpaces(p);
    delete p.dataset.hwpFlowSpacing;
    return;
  }
  if (!adjusted && matches()) return;
  // HWP doesn't always retain a document language. With a missing
  // Latin font, the browser can then inherit a Korean fallback from
  // the application. Try a script-only locale on the display copy,
  // without declaring an authoring language or substituting a face.
  for (const mode of ['word', 'hang', 'latin', 'latin-hang', 'loose', 'tight'] as const) {
    if (mode.startsWith('latin') && (p.lang || p.querySelector('[lang]'))) continue;
    p.dataset.hwpFlowSpacing = mode;
    if (matches()) return { mode };
  }
  p.dataset.hwpFlowSpacing = 'word';
  const runs = justifiedSpaces(p, text, starts);
  if (runs) {
    applySpaceRuns(p, runs, 'hwpFlowSpaceRun');
    if (matches()) return { mode: 'word', runs };
    clearSpaces(p);
  }
  delete p.dataset.hwpFlowSpacing;
}

export function printFlowSpacing(root: HTMLElement) {
  let budget = 48000;
  if (!root.querySelector('p[data-hwp-flow-line]')) return;
  const seen = new WeakSet<HTMLElement>();
  return (sheet: HTMLElement) => {
    if (budget <= 0) return;
    for (const p of sheet.querySelectorAll<HTMLElement>('p[data-hwp-flow-line]')) {
      if (seen.has(p)) continue;
      seen.add(p);
      const target = measuredStarts(p);
      if (!target) continue;
      if ((budget -= target.text.length) < 0) break;
      matchSpacing(p, target);
    }
  };
}

// Never modify a live contenteditable node while measuring. The editor
// owns the decoration and discards it on the first edit, including IME.
export function editorFlowSpacing() {
  const cache = new WeakMap<object, { width: number; mode?: Spacing }>();
  return (owner: object, p: HTMLElement) => {
    const width = p.clientWidth;
    const known = cache.get(owner);
    if (known && width === known.width) return known.mode;
    const result: { width: number; mode?: Spacing } = { width };
    if (width < 40 || width > 2400) return;
    cache.set(owner, result);
    const target = measuredStarts(p);
    if (!target) return;
    const host = document.createElement('div');
    host.className = 'tiptap';
    host.style.cssText =
      'position:fixed;visibility:hidden;pointer-events:none;left:-10000px;top:0;margin:0;padding:0;min-height:0';
    const copy = p.cloneNode(true) as HTMLElement;
    const css = getComputedStyle(p);
    copy.style.width = css.width;
    copy.style.textIndent = css.textIndent;
    copy.querySelectorAll('.ProseMirror-widget,.ProseMirror-trailingBreak').forEach((n) => n.remove());
    if (copy.textContent !== p.textContent) return;
    host.append(copy);
    document.body.append(host);
    try {
      result.mode = matchSpacing(copy, target);
      return result.mode;
    } finally {
      host.remove();
    }
  };
}
