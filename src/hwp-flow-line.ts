import { validParagraphLines, type ParagraphLines } from './hwp-column-lines';
import { hwpWrapFingerprint } from './hwp-text-advances';

// Keep the measured line starts with the editable paragraph. Apart from a
// key for the live text, these are bounded integers. They cannot be used
// to recover text, formatting runs, links, images or other source payloads.
export const nativeSpacingKinds = ['PERCENT', 'FIXED', 'BETWEEN_LINES', 'AT_LEAST'] as const;
export type FlowShape = [
  indent: number,
  left: number,
  right: number,
  before: number,
  after: number,
  kind: number,
  value: number,
];
export type FlowLine = [
  width: number,
  height: number,
  pages: number,
  section: number,
  paragraph: number,
  length: number,
  pageBreak: number,
  lines: ParagraphLines,
  spacing: FlowShape,
  tracking?: [twips: number, runKey: string],
];
export const flowLineAttribute = 'data-hwp-flow-line';
// HWP records a footnote reference as one eight-unit inline control.
// Only its position is relevant to the body. Never encode the note text.
export const flowFootnote = '\ufffc'.repeat(8);
export function parseFlowLine(raw: unknown): FlowLine | undefined {
  if (typeof raw !== 'string' || raw.length > 8192 || !/^\[[0-9a-f"\[\],-]+\]$/.test(raw)) return;
  try {
    const value: unknown = JSON.parse(raw);
    if (!Array.isArray(value) || (value.length !== 9 && value.length !== 10)) return;
    const delta = value[9];
    if (
      value.length === 10 &&
      (!Array.isArray(delta) ||
        delta.length !== 2 ||
        !Number.isSafeInteger(delta[0]) ||
        delta[0] === 0 ||
        delta[0] < -8 ||
        delta[0] > 60 ||
        typeof delta[1] !== 'string' ||
        !/^[a-f0-9]{16}$/.test(delta[1]))
    )
      return;
    const [width, height, pages, s, p, n, hard, metrics, spacing] = value;
    if (
      !Array.isArray(spacing) ||
      spacing.length !== 7 ||
      !spacing.every(Number.isSafeInteger) ||
      spacing.slice(0, 3).some((n) => Math.abs(n) > width) ||
      spacing.slice(3, 5).some((n) => n < 0 || n > height) ||
      spacing[5] < 0 ||
      spacing[5] >= nativeSpacingKinds.length ||
      spacing[6] < 0 ||
      spacing[6] > (spacing[5] === 0 ? 1000 : height)
    )
      return;
    if (
      ![width, height, pages, s, p, n, hard].every(Number.isSafeInteger) ||
      width < 1 ||
      width > 400000 ||
      height < 1 ||
      height > 400000 ||
      pages < 1 ||
      pages > 10000 ||
      s < 0 ||
      s > 4095 ||
      p < 0 ||
      p > 1000000 ||
      n < 0 ||
      n > 1000000 ||
      hard < 0 ||
      hard > 1 ||
      !validParagraphLines(metrics) ||
      metrics[2].length > 128 ||
      (delta?.[0] > 24 && (metrics[2].length !== 1 || metrics[1].length !== 0)) ||
      metrics[2].some(
        (l) => l[0] > n + 7 * metrics[1].length || l[2] > height || l[1] > height + 750 || l[7] > width + 750,
      )
    )
      return;
    return value as FlowLine;
  } catch {
    return;
  }
}
// Word can keep extension attributes when the paragraph is edited by
// another application. Compare standard OOXML lengths before reusing them.
export function projectedFlowKey(read: (name: string, key: string) => unknown) {
  const fields = [
    [
      'spacing',
      'before',
      'after',
      'line',
      'lineRule',
      'beforeLines',
      'afterLines',
      'beforeAutospacing',
      'afterAutospacing',
    ],
    [
      'ind',
      'left',
      'right',
      'start',
      'end',
      'firstLine',
      'hanging',
      'leftChars',
      'rightChars',
      'firstLineChars',
      'hangingChars',
    ],
    ['pStyle', 'val'],
    ['jc', 'val'],
    ['pageBreakBefore', 'val'],
  ];
  return hwpWrapFingerprint(
    JSON.stringify(fields.flatMap(([name, ...attrs]) => attrs.map((k) => String(read(name, k) ?? '')))),
  );
}
export const flowLineFormat = {
  default: null,
  keepOnSplit: false,
  parseHTML: (p: HTMLElement) => {
    const raw = p.getAttribute(flowLineAttribute);
    return parseFlowLine(raw) ? raw : null;
  },
  renderHTML: (attrs: Record<string, unknown>) =>
    parseFlowLine(attrs.hwpFlowLine) ? { [flowLineAttribute]: String(attrs.hwpFlowLine) } : {},
};

// A measured cut is still a normal Word page break. Remember which ones
// Studio added at an otherwise natural boundary, so that an empty terminal
// line falling onto the next sheet does not create *another* page in HWP.
// Nothing inferred about a paragraph alone makes a user break optional.
export function terminalGuide(prev?: Element | null, next?: Element | null) {
  if (!prev?.matches('p:empty') || !next?.matches('p')) return;
  const left = parseFlowLine(prev.getAttribute(flowLineAttribute));
  const right = parseFlowLine(next.getAttribute(flowLineAttribute));
  if (
    !left ||
    !right ||
    left[5] ||
    left[6] ||
    right[6] ||
    !right[5] ||
    right[7][1].length ||
    !left.slice(0, 4).every((v, i) => v === right[i]) ||
    left[4] + 1 !== right[4] ||
    left[7][2].length !== 1 ||
    !right[7][2].length
  )
    return;
  const tail = left[7][2][0],
    head = right[7][2][0];
  const free = left[1] - tail[1] - tail[2];
  if (free < -10 || free > tail[2] || head[1] > head[2] + right[8][3]) return;
  return hwpWrapFingerprint(JSON.stringify([left.slice(0, 5), right[7][0], tail, head]));
}
export function measuredCut(value: unknown) {
  return typeof value === 'string' && /^[0-9a-f]{16}$/.test(value) ? value : undefined;
}
export function captureFlowLines(root: HTMLElement, soft?: string[],
    projectList?: (element: HTMLElement, line: FlowLine, text: string) => void) {
  if (!root.hasAttribute(flowLineAttribute) && !root.querySelector('[' + flowLineAttribute + ']')) return;
  const samples: FlowLine[] = [];
  let total = 0;
  for (const p of root.querySelectorAll<HTMLElement>('[' + flowLineAttribute + ']')) {
    if (
      p.closest('table,[data-column-count],[data-document-textbox],[data-document-note]') ||
      p.querySelector('img,svg,[data-word-deletion]')
    )
      continue;
    const raw = p.getAttribute(flowLineAttribute);
    const proof = parseFlowLine(raw);
    if (!proof) continue;
    let value = p;
    const note = p.querySelector('[data-note-reference]');
    if (note && (note.getAttribute('data-note-kind') !== 'footnote' || proof[7][1].length ||
        p.querySelectorAll('[data-note-reference]').length !== 1)) continue;
    if (note || p.querySelector('br')) {
      value = p.cloneNode(true) as HTMLElement;
      for (const line of value.querySelectorAll('br')) line.replaceWith('\n');
      value.querySelector('[data-note-reference]')?.replaceWith(flowFootnote);
    }
    const text = (value.textContent ?? '').replace(/[\u00a0\u2007]/g, ' ');
    if (!proof[7][1].length && (text.length !== proof[5] || hwpWrapFingerprint(text) !== proof[7][0])) continue;
    // An explicit editor break is part of the document. The print pass
    // below also emits breaks, including between pieces of one paragraph.
    const prior = p.previousElementSibling;
    if (prior?.hasAttribute('data-page-break')) {
      const key = measuredCut(prior.getAttribute('data-hwp-measured-cut'));
      if (key && soft && key === terminalGuide(prior.previousElementSibling, p)) soft.push(proof[7][0]);
      proof[6] = 1;
    } else if (prior?.hasAttribute('data-section-page')) {
      // Continuous sections can update the footer halfway down a page.
      // They do not introduce a physical break before this paragraph.
      try {
        if (JSON.parse(prior.getAttribute('data-section-page')!).breakType !== 'continuous') proof[6] = 1;
      } catch {
        continue;
      }
    }
    if ((total += raw!.length) > 4 * 1024 * 1024) break;
    if (p.parentElement?.tagName === 'LI') projectList?.(p,proof,text);
    samples.push(proof);
  }
  return samples.length ? samples : undefined;
}
