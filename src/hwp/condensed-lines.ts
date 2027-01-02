import { parseFlowLine } from '../hwp-flow-line';
import { hwpWrapFingerprint } from '../hwp-text-advances';
import type { HwpFlowBox } from './measured-flow';

// A Latin fallback and negative HWP tracking can together fit an extra
// phrase on every line. Only measure complete text sheets: a continuation
// from a table or a wrap-around picture has a different width budget.
export function markCondensedLines(blocks: HTMLElement[], boxes: (HwpFlowBox | undefined)[]) {
  const prose = new Set<number>();
  const blocked = new Set<number>();
  if (!blocks.some((p) => p.dataset.hwpFlowLine)) return;
  for (let i = 0; i < boxes.length; i++) {
    const b = boxes[i],
      p = blocks[i];
    if (!b) continue;
    if (p.tagName !== 'P' || p.querySelector('img,svg,table')) blocked.add(b.page);
    else if (b.y >= b.top - 0.2 && b.y <= b.top + b.height) prose.add(b.page);
  }
  // Each candidate costs a sequence of detached line measurements.
  // Keep that extra work bounded even for a book-length input.
  let budget = 24000;
  for (let i = 0; i < boxes.length && budget > 0; i++) {
    const b = boxes[i],
      p = blocks[i];
    if (
      !b ||
      !prose.has(b.page) ||
      blocked.has(b.page) ||
      b.lines < 2 ||
      b.lines > 10 ||
      !p.dataset.hwpFlowLine ||
      p.dataset.hwpSourceWrap ||
      p.dataset.hwpFitLine ||
      p.style.textAlign !== 'justify' ||
      !p.style.lineHeight.endsWith('px') ||
      p.querySelector('br,a,sub,sup,[data-hwp-source-tracking]')
    )
      continue;
    const text = p.textContent || '';
    if (
      text.length < 80 ||
      text.length > 1000 ||
      /[\t\n]/.test(text) ||
      !/\p{Script=Latin}{3}/u.test(text) ||
      /[^\p{Script=Latin}\p{M}\p{Script=Common}\p{N}]/u.test(text) ||
      !p.querySelector('span[style*="letter-spacing"]')
    )
      continue;
    const pitch = parseFloat(p.style.lineHeight),
      width = b.body - (parseFloat(p.style.marginLeft) || 0) - (parseFloat(p.style.marginRight) || 0);
    if (!(b.y + (b.lines - 1) * pitch + b.height <= b.bottom + 0.5 && width > b.body * 0.65)) continue;
    p.dataset.hwpFitLine = [width, b.lines, 'condensed'].join(' ');
    budget -= text.length;
  }
}

function slots(p: HTMLElement) {
  const result: { span: HTMLElement; twips: number; length: number }[] = [];
  for (const span of p.querySelectorAll<HTMLElement>('span[style*="letter-spacing"],span[style*="font-size"]')) {
    if (span.querySelector('span[style*="letter-spacing"]')) return;
    const value = span.style.letterSpacing;
    if (value && !/^-?(?:\d+\.?\d*|\.\d+)(px|pt)$/.test(value)) return;
    // HWP clipboard positions are rounded to tenths of a pixel. A
    // negative half twip is counted away from zero, including at -1%.
    const distance = (parseFloat(value) || 0) * (value.endsWith('px') ? 15 : 20);
    if (!Number.isFinite(distance) || Math.abs(distance) > 240) return;
    const twips = Math.sign(distance) * Math.round(Math.abs(distance));
    const length = span.textContent?.length ?? 0;
    if (length) result.push({ span, twips, length });
  }
  const total = result.reduce((a, b) => a + b.length, 0);
  if (total !== p.textContent?.length || result.length > 60 || !total) return;
  return result;
}

function signature(runs: NonNullable<ReturnType<typeof slots>>, extra = 0) {
  return hwpWrapFingerprint(
    runs.map((k) => String.fromCharCode(32768 + k.twips + extra).repeat(k.length)).join(''),
  );
}
function read(p: HTMLElement, proof = parseFlowLine(p.dataset.hwpFlowLine)) {
  const text = (p.textContent || '').replace(/[\u00a0\u2007]/g, ' ');
  if (
    !proof ||
    text.length > 1000 ||
    proof[5] !== text.length ||
    proof[7][1].length ||
    proof[7][0] !== hwpWrapFingerprint(text)
  )
    return;
  return { proof, text };
}

/** Save the extra advance used by a fallback face on a centred title.
 * The live text, span widths and original one-line measure must all match.
 * Otherwise the projected tracking is an ordinary edit. */
export function fitHeadingTracking(p: HTMLElement, spans: HTMLElement[], gap: number, tight: boolean) {
  const record = read(p);
  if (!record || record.proof[9] || record.proof[7][2].length !== 1 ||
      p.style.textAlign !== 'center' || p.closest('td,th') || p.querySelector('br,img,svg,a,sub,sup')) return false;
  const runs = slots(p);
  if (!runs || runs.length !== spans.length || runs.some((item, i) => item.span !== spans[i])) return false;
  const delta = tight ? Math.floor(gap * 15 + .001) : Math.round(gap * 15);
  if (!(delta > 0) || runs.some(item => item.twips < 0 || item.twips + delta > 240)) return false;
  record.proof[9] = [delta, signature(runs, delta)];
  const raw = JSON.stringify(record.proof);
  if (!parseFlowLine(raw)) return false;
  p.dataset.hwpFlowLine = raw;
  for (const item of runs) item.span.style.letterSpacing = (item.twips + delta) / 15 + 'px';
  return true;
}

export function restoreCondensedLines(root: HTMLElement) {
  for (const p of root.querySelectorAll<HTMLElement>('p[data-hwp-flow-line]')) {
    const proof = parseFlowLine(p.dataset.hwpFlowLine);
    const right = proof?.[9];
    if (!right || !read(p, proof)) continue;
    if (proof[7][2].length === 1 && (p.style.textAlign !== 'center' || p.closest('td,th') ||
        p.querySelector('br,img,svg,a,sub,sup'))) continue;
    const runs = slots(p);
    if (!runs || signature(runs) !== right[1]) continue;
    for (const k of runs) k.span.style.letterSpacing = (k.twips - right[0]) / 15 + 'px';
  }
}

// Some Word faces become slightly wider after moving a measured
// paragraph through native line records. Only tighten a complete, simple
// Latin story with unchanged advances and a known usable width.
export function markExpandedLines(root: HTMLElement) {
  let budget = 24000;
  for (const p of root.querySelectorAll<HTMLElement>(':scope > p[data-hwp-flow-line]:not([data-hwp-source-wrap],[data-hwp-fit-line])')) {
    if (budget <= 0) break;
    if (p.style.textAlign !== 'justify' || !p.style.lineHeight.endsWith('px') ||
        p.querySelector('br,a,sub,sup,img,svg,[data-hwp-source-tracking],[style*="letter-spacing"]')) continue;
    const record = read(p);
    if (!record || record.proof[9] || record.text.length < 70 ||
        !/\p{Script=Latin}{3}/u.test(record.text) ||
        /[^\p{Script=Latin}\p{M}\p{Script=Common}\p{N}]/u.test(record.text)) continue;
    const {proof,text} = record;
    const [indent,left,right] = proof[8], lines=proof[7][2];
    if (indent || left < 0 || right < 0 || lines.length < 2 || lines.length > 10 ||
        lines.some(l=>l[6]!==left || l[7]!==proof[0]-left-right) ||
        Math.abs((parseFloat(p.style.marginLeft)||0)-left/75)>.1 ||
        Math.abs((parseFloat(p.style.marginRight)||0)-right/75)>.1) continue;
    p.dataset.hwpFitLine = [lines[0][7]/75,lines.length,'expanded'].join(' ');
    budget -= text.length;
  }
}

// Read the position on either side of each stored word break. We never
// insert manual breaks or pad the text with spaces. Use whole twips so
// the result can survive the first DOCX save.
export function fitCondensedLines(
  p: HTMLElement,
  copy: HTMLElement,
  probe: HTMLElement,
  width: number,
  count: number,
  expanded = false,
) {
  if (
    !(count >= 2 && count <= 10 && Number.isInteger(count)) ||
    !p.dataset.hwpFlowLine ||
    p.closest('td,th') ||
    p.querySelector('br,img,table,a,sub,sup,svg') ||
    copy.textContent !== p.textContent
  )
    return;
  const record = read(p),
    src = slots(p),
    dst = slots(copy);
  if (!record || record.proof[9] || !src || !dst || src.length !== dst.length || !(width > 40 && width <= 2400))
    return;
  const { proof, text } = record,
    lines = proof[7][2];
  if (
    (!expanded && !src.some((q) => q.twips < 0)) ||
    lines.length !== count ||
    lines[0][0] !== 0 ||
    lines.some(
      (l, i) =>
        Math.abs(l[7] / 75 - width - Math.max(0, -proof[8][0]) / 75) > 0.35 ||
        (i > 0 && (text[l[0] - 1] !== ' ' || !text[l[0]] || text[l[0]] === ' ' || l[1] <= lines[i - 1][1])),
    )
  )
    return;
  copy.style.cssText +=
    ';margin:0;white-space:break-spaces;overflow-wrap:break-word;line-height:64px;font-variant-ligatures:none;width:' +
    width +
    'px';
  for (const el of copy.querySelectorAll<HTMLElement>('span')) el.style.lineHeight = '64px';
  probe.replaceChildren(copy);
  if (!expanded && copy.offsetHeight > count * 64 + 10) return;
  const compact = copy.offsetHeight <= (count - 1) * 64 + 10;
  const nodes: { node: Node; offset: number }[] = [];
  let total = 0;
  const range = copy.ownerDocument.createRange();
  const it = copy.ownerDocument.createTreeWalker(copy, NodeFilter.SHOW_TEXT);
  for (let node = it.nextNode(); node; node = it.nextNode()) {
    nodes.push({ node, offset: total });
    total += node.textContent!.length;
  }
  if (total !== text.length) return;
  const top = (i: number) => {
    let j = nodes.length - 1;
    while (j > 0 && nodes[j].offset > i) j--;
    const pos = nodes[j];
    range.setStart(pos.node, i - pos.offset);
    range.setEnd(pos.node, i - pos.offset + 1);
    return range.getBoundingClientRect().top;
  };
  const em = parseFloat(getComputedStyle(copy).fontSize);
  const cap = expanded ? Math.min(8,Math.floor(em*.55)) : Math.min(24,Math.floor(em*1.6));
  let best = Infinity,
    delta = 0;
  for (let i = 0; i <= cap; i++) {
    const step = expanded ? -i : i;
    for (const k of dst) k.span.style.letterSpacing = (k.twips + step) / 15 + 'px';
    const size = copy.offsetHeight;
    if (expanded && size > count * 64 + 10) continue;
    if (size > count * 64 + 10 || expanded && size < count * 64) break;
    if (size < count * 64) continue;
    const y = top(0);
    const number = (offset: number) => Math.round((top(offset) - y) / 64);
    let score = 0;
    for (let i = 1; i < count; i++) {
      const index = lines[i][0];
      let left = index - 1;
      while (left > 0 && text[left] === ' ') left--;
      if (number(left) === i - 1 && number(index) === i) continue;
      let lo = 0,
        hi = text.length - 1;
      while (lo < hi) {
        const mid = (lo + hi) >>> 1;
        if (number(mid) < i) lo = mid + 1;
        else hi = mid;
      }
      while (lo < text.length && text[lo] === ' ') lo++;
      score += 10 + Math.abs(index - lo);
    }
    if (score < best) {
      best = score;
      delta = step;
    }
    if (!score) break;
  }
  // When the existing line count already fits, require every cut to
  // match. Otherwise cap deviations around word boundaries.
  if (!delta || ((expanded || !compact) && best !== 0) || best > (count - 1) * 17) return;
  proof[9] = [delta, signature(src, delta)];
  const raw = JSON.stringify(proof);
  if (!parseFlowLine(raw)) return;
  p.dataset.hwpFlowLine = raw;
  for (const k of src) k.span.style.letterSpacing = (k.twips + delta) / 15 + 'px';
}
