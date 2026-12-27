import { setHwpPrintMeasureScale } from './hwp/layout-platform';
import { lineOpportunities, sourceLineBoundaries } from './hwp-source-cell-lines';
import { hwpSourceAdvanceParagraph, hwpSourceAdvanceRun, layoutHwpSourceAdvances, matchesStoredWrap } from './hwp-text-advance-layout';
import { hwpWrapFingerprint, normalizeHwpWrapText, parseHwpSourceWrap } from './hwp-text-advances';

type Candidate = { paragraph: HTMLElement; copy: HTMLElement; text: string; ends: number[] };

/** Keep the unadjusted runs. A display can choose different advance
 * corrections, or no correction, even for the same two printed lines.
 * This applies only to plain HWP body paragraphs using the Korean serif
 * fallback. A leading Latin number can own the paragraph's main face. */
export function hwpPrintBodyCandidates(root: HTMLElement) {
  const result: Candidate[] = [];
  const selector = '.print-content > p[data-hwp-source-spaces="true"][data-exact-line-height]';
  for (const paragraph of root.querySelectorAll<HTMLElement>(selector)) {
    if (!hwpSourceAdvanceParagraph(paragraph) || paragraph.querySelector(':not(span,strong,b,em,i,u),[id],[data-comment-ids]') ||
        paragraph.matches('[data-print-soft-end],[data-print-paragraph-fragment]')) continue;
    const text = paragraph.textContent || '';
    if (!/[가-힣]/.test(text) || text.length > 1000) continue;
    const proof = parseHwpSourceWrap(paragraph.dataset.hwpSourceWrap);
    if (paragraph.hasAttribute('data-hwp-source-wrap') && (!proof?.bodyWidth || proof.ends.length !== 2 ||
        proof.fingerprint !== hwpWrapFingerprint(text) ||
        Math.abs(paragraph.parentElement!.getBoundingClientRect().width - proof.bodyWidth) > .05 + 1 / 15 + 2 / 64)) continue;
    const usesSerif = (run: HTMLElement) => /^["']?휴먼명조["']?(?:,|$)/.test(getComputedStyle(run).fontFamily);
    if (!usesSerif(paragraph) && ![...paragraph.querySelectorAll<HTMLElement>('span[style]')].some(usesSerif)) continue;
    result.push({ paragraph, text, copy: paragraph.cloneNode(true) as HTMLElement,
      ends: proof?.ends ?? [normalizeHwpWrapText(text).length] });
  }
  return result;
}

type Projection = { paragraph: HTMLElement; text: string; screen: ChildNode[]; print: ChildNode[] };

// Chromium lays out native PDF and printer jobs at one CSS pixel per
// device pixel. Use the same font probes and recorded line checks in
// that coordinate system. Never resize the visible sheet or model.
export async function prepareHwpPrintBodies(root: HTMLElement, candidates: Candidate[], signal?: AbortSignal) {
  const sample = root.cloneNode(false) as HTMLElement;
  sample.setAttribute('aria-hidden', 'true');
  document.body.append(sample);
  const ready: Projection[] = [];
  try {
    const zoom = setHwpPrintMeasureScale(sample);
    if (zoom === 1) return;
    const pending: Candidate[] = [];
    for (const item of candidates) {
      const { paragraph, text, copy, ends } = item;
      const page = paragraph.closest('.print-page');
      if (!page || paragraph.textContent !== text || !matchesStoredWrap(paragraph, text, ends) ||
          ends.length === 1 && !paragraph.querySelector(`[${hwpSourceAdvanceRun}]`)) continue;
      const sheet = page.cloneNode(false), body = paragraph.parentElement!.cloneNode(false);
      for (const run of copy.querySelectorAll(`[${hwpSourceAdvanceRun}]`)) run.replaceWith(...run.childNodes);
      copy.normalize();
      body.appendChild(copy);
      sheet.appendChild(body);
      sample.append(sheet);
      pending.push(item);
    }
    if (!pending.length) return;
    const original = pending.map(({ copy }) => copy.getBoundingClientRect());
    await layoutHwpSourceAdvances(sample, undefined, zoom);
    signal?.throwIfAborted();
    const range = document.createRange();
    for (const [index, { paragraph, copy, text, ends }] of pending.entries()) {
      if (ends.length === 2 && !matchesStoredWrap(copy, text, ends)) {
        const boundaries = sourceLineBoundaries(copy, ends.slice(0, -1));
        if (boundaries) copy.replaceChildren(lineOpportunities(copy, boundaries, range));
      }
      const box = copy.getBoundingClientRect(), before = original[index];
      if (copy.textContent !== text || !matchesStoredWrap(copy, text, ends) ||
          box.height !== before.height || box.width !== before.width || box.top !== before.top) continue;
      const page = copy.closest('.print-page')!.getBoundingClientRect();
      range.selectNodeContents(copy);
      if ([...range.getClientRects()].some(r => r.width > 0 && r.height > 0 &&
          (r.left < page.left || r.right > page.right || r.top < page.top || r.bottom > page.bottom))) continue;
      ready.push({ paragraph, text, screen: [...paragraph.childNodes], print: [...copy.childNodes] });
    }
  } finally { sample.remove(); }
  if (!ready.length) return;
  // Use Chromium's print lifecycle for both PDF and physical printing.
  // Leave one copy of the text on the sheet, including through cancel,
  // repeated print commands, and disposal while a print job is active.
  const active = new Set<Projection>();
  const beforePrint = () => {
    if (!root.isConnected || active.size) return;
    for (const item of ready) {
      const { paragraph, text, screen, print } = item;
      if (paragraph.textContent !== text || paragraph.childNodes.length !== screen.length ||
          !screen.every((node, i) => paragraph.childNodes[i] === node)) continue;
      paragraph.replaceChildren(...print);
      active.add(item);
    }
  };
  const afterPrint = () => {
    for (const { paragraph, screen } of active) paragraph.replaceChildren(...screen);
    active.clear();
  };
  window.addEventListener('beforeprint', beforePrint);
  window.addEventListener('afterprint', afterPrint);
  return () => {
    window.removeEventListener('beforeprint', beforePrint);
    window.removeEventListener('afterprint', afterPrint);
    afterPrint();
  };
}
