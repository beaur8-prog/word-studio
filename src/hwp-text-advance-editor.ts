import { fixedLabelTracking, fixedFaceSelector, narrowCellTracking, missingFixedCellCandidate, prepareFixedCellFace, projectFixedCell } from './hwp-fixed-cell-fallback';
import { familyName } from './hwp/source-fonts';
import { editorPaperRects } from './editor-visible-pages';
import { fitWindowsSplitInk, windowsSplitInkCandidate } from './hwp-cell-ink-layout';
import { dispatchLayoutDecorations } from './editor-layout-decorations';
import { hwpBodyLineMetricsKey } from './hwp-body-line-metrics';
import { unwrapHwpCellPrefixes } from './hwp-cell-terminal';
import { measureHwpColumnRuns, justifiedCellRunWidth, fitJustifiedCellRuns } from './hwp-column-run-layout';
import { Extension } from '@tiptap/core';
import type { Node as ModelNode } from '@tiptap/pm/model';
import { Plugin, PluginKey } from '@tiptap/pm/state';
import { columnResizingPluginKey } from '@tiptap/pm/tables';
import { Mapping } from '@tiptap/pm/transform';
import { Decoration, DecorationSet, type EditorView } from '@tiptap/pm/view';
import { documentScale } from './document-scale';
import { editorLayoutResume, editorLayoutSuspended, layoutCheckpoint } from './editor-layout-task';
import { editorHwpIntactTail, editorHwpSingleCellLine, hwpEditorIntactTail, hwpEditorSingleLine } from './hwp-source-cell-lines';
import { parseHwpSourceWrap } from './hwp-text-advances';
import { hasUnchangedSourceWrap, hwpSourceAdvanceParagraph, hwpSourceAdvanceRun, mixedHwpCellRunParagraph, planHwpSourceAdvanceDecorations, shortHwpCellInkFits, shortHwpCellWidthParagraph, sourceCellWidthAdjustment, sourceContainerText, sourceFlowAllowance, type HwpCellWidthAdjustment, type HwpFlowAllowance, type HwpSourceAdvancePlan } from './hwp-text-advance-layout';

const key = new PluginKey<DecorationSet>('hwpSourceAdvances');
const measuredStyles = ['width','boxSizing','paddingLeft','paddingRight','paddingTop','paddingBottom','borderLeftWidth','borderRightWidth',
  'fontFamily','fontSize','fontWeight','fontStyle','lineHeight','minHeight','letterSpacing','wordSpacing',
  'whiteSpace','overflowWrap','wordBreak','lineBreak','textAlign','textIndent','direction','writingMode'] as const;

const sourceFlowDecoration = 'data-hwp-source-flow-base-height';
const sourceWidthDecoration = 'data-hwp-source-width-delta';
type CachedAdvance = { signature: string; width: number; plan: HwpSourceAdvancePlan };
type EditorAdvanceProbe = {
  paragraph: HTMLElement; node: ModelNode; start: number; width: number; height: number;
  marginRight: number; signature: string; lang: string;
  styles: readonly (readonly [typeof measuredStyles[number], string])[];
  fixed: boolean; mixed: boolean; splitInk?: boolean; column?: boolean; justifiedWidth?: number; allowance?: HwpFlowAllowance; widthAdjustment?: HwpCellWidthAdjustment;
  hasCellGap?: boolean;
};
const probesPerBatch = 64;
const abandonedProbe = Symbol();

async function editorAdvances(view: EditorView, cache: WeakMap<ModelNode, CachedAdvance>, isCurrent: () => boolean) {
  const checkpoint = layoutCheckpoint(() => { if (!isCurrent()) throw abandonedProbe; });
  const host = document.createElement('div');
  host.className = 'tiptap';
  host.style.cssText = 'position:fixed;left:-100000px;top:0;visibility:hidden;pointer-events:none';
  host.setAttribute('aria-hidden', 'true');
  const probes: EditorAdvanceProbe[] = [];
  const decorations: Decoration[] = [];
  const stack = view.dom.closest<HTMLElement>('.document-stack');
  let papers: DOMRect[] | undefined, scale: number | undefined;
  const append = (node: ModelNode, start: number, plan: HwpSourceAdvancePlan, marginRight: number) => {
    if (plan.baseHeight || plan.widthDelta) {
      const attributes: Record<string, string> = {};
      if (plan.baseHeight) attributes[sourceFlowDecoration] = String(plan.baseHeight);
      if (plan.terminalStart) attributes['data-hwp-measured-terminal'] = String(plan.terminalStart);
      if (plan.widthDelta) {
        attributes[sourceWidthDecoration] = String(plan.widthDelta);
        const proof = parseHwpSourceWrap(node.attrs.hwpSourceWrap);
        const cellRuns = proof?.authoredCellRuns;
        attributes.style = cellRuns ? `--hwp-cell-run-extra:${plan.widthDelta * 100 / cellRuns.scale}px` :
          `margin-right:${marginRight - plan.widthDelta}px`;
        if (cellRuns?.leftInset !== undefined && proof?.cellWidth)
          attributes.style += `;translate:${(proof.cellWidth.text - cellRuns.width) / 2}px`;
      }
      decorations.push(Decoration.node(start - 1, start - 1 + node.nodeSize, attributes,
        { style: JSON.stringify(attributes) }));
    }
    for (const { from, to, style } of plan.runs)
      decorations.push(Decoration.inline(start + from, start + to,
        { nodeName: 'span', [hwpSourceAdvanceRun]: 'true', style }, { style }));
  };
  const missing = await prepareFixedCellFace(view.dom.querySelectorAll<HTMLElement>(
    fixedFaceSelector));
  if (!isCurrent()) return;
  view.state.doc.descendants((node, pos) => {
    if (node.type.name !== 'paragraph' || !node.attrs.hwpSourceWrap && node.attrs.hwpSourceSpaces !== true ||
        node.content.content.some(child => !child.isText && child.type.name !== 'hardBreak')) return;
    const actual = view.nodeDOM(pos);
    if (!(actual instanceof HTMLElement)) return;
    if (actual.dataset.hwpSourceWrap?.includes('"intactRow"') && editorHwpIntactTail(actual, scale ??= documentScale(stack ?? view.dom))) {
      decorations.push(Decoration.node(pos, pos + node.nodeSize, { [hwpEditorIntactTail]: 'true' }, { style: hwpEditorIntactTail }));
      return;
    }
    if (actual.dataset.hwpSourceWrap?.includes('"singleCellLine"') || actual.dataset.hwpSourceWrap?.includes('"singleHeaderLine"')) {
      const indent = editorHwpSingleCellLine(actual, scale ??= documentScale(stack ?? view.dom));
      if (indent !== undefined) {
        const style = `--hwp-editor-single-line-indent:${indent}px`;
        decorations.push(Decoration.node(pos, pos + node.nodeSize, { [hwpEditorSingleLine]: 'true', style }, { style }));
        return;
      }
    }
    // A terminal prefix blocks a fresh width trial. Its compact line boxes
    // can coexist with an already accepted advance on the unchanged model.
    const approved = actual.dataset.hwpCellTerminal === 'true' && actual.hasAttribute(sourceFlowDecoration)
      ? cache.get(node) : undefined;
    const cell = actual.parentElement;
    if (approved?.plan.baseHeight && !approved.plan.widthDelta && approved.plan.runs.length &&
        cell instanceof HTMLTableCellElement && cell.tagName === 'TD' && cell.rowSpan === 1 && cell.colSpan === 1) {
      const css = getComputedStyle(actual), bounds = cell.getBoundingClientRect();
      const range = document.createRange(); range.selectNodeContents(actual);
      if (Math.abs(parseFloat(css.width) - approved.width) <= 1 / 64 && hasUnchangedSourceWrap(actual) &&
          [...range.getClientRects()].every(box => !(box.width > 0 && box.height > 0) ||
            box.left >= bounds.left - .5 && box.right <= bounds.right + .5 &&
            box.top >= bounds.top - .5 && box.bottom <= bounds.bottom + .5)) {
        append(node, pos + 1, approved.plan, parseFloat(css.marginRight) || 0);
        return;
      }
    }
    if (missing.has('굴림체') && node.childCount === 1 && node.firstChild?.isText) {
      const pitch = fixedLabelTracking(actual, scale ??= documentScale(stack ?? view.dom));
      if (pitch) {
        append(node, pos + 1, { runs: [{ from: 0, to: node.content.size, style: 'letter-spacing:' + pitch }] }, 0);
        return;
      }
    }
    if (missing.has('malgun gothic') && actual.style.textAlign === 'center' && node.childCount === 1 && node.firstChild?.isText) {
      const style = narrowCellTracking(actual, scale ??= documentScale(stack ?? view.dom));
      if (style) {
        append(node, pos + 1, { runs: [{ from: 0, to: node.content.size, style }] }, 0);
        return;
      }
    }
    const fixed = missing.size > 0 && missing.has(familyName(actual.style.fontFamily)) &&
      missingFixedCellCandidate(actual, scale ??= documentScale(stack ?? view.dom));
    if (!fixed && node.content.content.some(child => !child.isText)) return;
    const short = shortHwpCellWidthParagraph(actual);
    const mixed = actual.hasAttribute('data-hwp-source-wrap') &&
      mixedHwpCellRunParagraph(actual, scale ??= documentScale(stack ?? view.dom));
    const column = actual.dataset.hwpSourceWrap?.includes('"authoredColumnRuns"') === true &&
      actual.parentElement?.dataset.columnCount === '2' && !actual.closest('li,td,th,[data-document-textbox],[data-document-note]');
    const activeWidth = Number(actual.getAttribute(sourceWidthDecoration)) || 0;
    const justifiedWidth = actual.dataset.hwpSourceWrap?.includes('"authoredCellRuns"')
      ? justifiedCellRunWidth(actual, scale ??= documentScale(stack ?? view.dom), activeWidth) : undefined;
    const splitInk = actual.dataset.hwpSourceWrap?.includes('"cellInk"') === true &&
      windowsSplitInkCandidate(actual, scale ??= documentScale(stack ?? view.dom));
    if (!fixed && !splitInk && justifiedWidth === undefined && !column && !short && !mixed && !hwpSourceAdvanceParagraph(actual)) return;
    const css = getComputedStyle(actual);
    const marginRight = (parseFloat(css.marginRight) || 0) + activeWidth;
    const factor = justifiedWidth === undefined ? 1 : new DOMMatrixReadOnly(css.transform).a;
    let width = parseFloat(css.width) - activeWidth / factor;
    const height = Number(actual.getAttribute(sourceFlowDecoration)) || parseFloat(css.height);
    if (!(width > 0 && height > 0)) return;
    const lang = actual.closest<HTMLElement>('[lang]')?.lang || '';
    let allowance: HwpFlowAllowance | undefined, widthAdjustment: HwpCellWidthAdjustment | undefined;
    if (!splitInk && !column && actual.hasAttribute('data-hwp-source-wrap')) {
      scale ??= documentScale(stack ?? view.dom);
      if (actual.parentElement instanceof HTMLTableCellElement) widthAdjustment = sourceCellWidthAdjustment(actual, scale, activeWidth);
      let paper;
      if (stack && !actual.closest('td,th')) {
        papers ??= editorPaperRects(stack);
        const y = actual.getBoundingClientRect().top;
        const at = papers.findIndex(box => y >= box.top - .05 && y < box.bottom);
        if (at >= 0) {
          const context = actual.closest<HTMLElement>('[data-bottom-margin]');
          const margin = Number(context?.dataset.bottomMargin);
          if (Number.isFinite(margin)) paper = { index: at + 1, box: papers[at], bottom: papers[at].bottom - margin * scale,
            scale, liveEditor: true, topMargin: Number(context?.dataset.margin) };
        }
      }
      allowance = actual.parentElement instanceof HTMLTableCellElement && sourceContainerText(actual, scale)
        ? 'container' : sourceFlowAllowance(actual, paper);
      // Computed CSS rounds 605.078125px to 605.078px. Assigning that
      // string to the probe can lose a whole layout unit (605.0625px).
      // Reuse the unscaled width only if the boxes already agree.
      if (allowance && !activeWidth) {
        const measured = actual.getBoundingClientRect().width / scale;
        if (measured > width && measured - width < .001) width = measured;
      }
    }
    // A restored one-line decoration already owns the proved width. Its
    // current run strut may differ from the unadjusted clone during undo.
    // Keep the live result while the current cell and painted line still fit.
    if (short && activeWidth && widthAdjustment && Math.abs(activeWidth - widthAdjustment.delta) <= .05 &&
        shortHwpCellInkFits(actual)) {
      append(node, pos + 1, { runs: [], baseHeight: height, widthDelta: activeWidth }, marginRight);
      return;
    }
    // Restoring text may restore the terminal-space mark one frame later.
    // It selects a different fallback font, even when the model is unchanged.
    const columnTail = column && actual.querySelector('[data-hwp-column-tail]') !== null;
    const signature = [lang, fixed, mixed, splitInk, justifiedWidth, splitInk || column ? columnTail : justifiedWidth === undefined ? height : null, width, widthAdjustment?.delta ?? 0, allowance || 0,
      ...measuredStyles.slice(1).map(property => css[property])].join('|');
    const previous = cache.get(node);
    if (previous?.signature === signature) { append(node, pos + 1, previous.plan, marginRight); return; }
    probes.push({ paragraph: actual, node, start: pos + 1, width, height, marginRight, signature, lang,
      fixed, styles: measuredStyles.map(property => [property, css[property]] as const), mixed, splitInk, column, justifiedWidth, allowance, widthAdjustment });
  });
  // The editor probes are independent, absolutely positioned paragraphs. They
  // can be measured in bounded batches without changing their context or the
  // order in which the finished decorations are applied.
  for (let offset = 0; offset < probes.length; offset += probesPerBatch) {
    if (offset > 0) await new Promise<void>(resolve => setTimeout(resolve, 0));
    if (!isCurrent()) return;
    const addresses = new Map<HTMLElement, EditorAdvanceProbe>();
    const allowances = new Map<HTMLElement, HwpFlowAllowance>();
    const widths = new Map<HTMLElement, HwpCellWidthAdjustment>();
    const mixedRuns = new Set<HTMLElement>();
    for (const measurement of probes.slice(offset, offset + probesPerBatch)) {
      const { paragraph, node, width, styles, lang, mixed, allowance, widthAdjustment } = measurement;
      const probe = paragraph.cloneNode(true) as HTMLElement;
      // A recovered line may itself cause a page cut. Do not include the
      // editor's page gutter in a measurement of the unbroken source.
      // Otherwise the next pass can retract the line, lose the gutter,
      // and repeat. The live widget and every authored break stay in place.
      if (allowance === 'container' || measurement.splitInk || measurement.fixed) {
        for (const gap of probe.querySelectorAll('span.pagination-cell-gap.ProseMirror-widget')) {
          measurement.hasCellGap = true;
          gap.remove();
        }
      }
      for (const span of probe.querySelectorAll('[' + hwpSourceAdvanceRun + ']')) span.replaceWith(...span.childNodes);
      // Undo can restore the two source runs after the terminal-line painter
      // has already marked the former line break. Measure the authored runs
      // on the clone. The live editor keeps those marks until the line fits.
      if ((measurement.fixed || measurement.splitInk || measurement.justifiedWidth !== undefined || widthAdjustment) && probe.dataset.hwpCellTerminal === 'true')
        unwrapHwpCellPrefixes(probe);
      // Match the live two-column fallback even in this offscreen host.
      if (measurement.column) probe.dataset.hwpColumnSerifPrint = 'true';
      probe.normalize();
      if (node.textContent !== probe.textContent) continue;
      for (const [property, value] of styles) probe.style[property] = value;
      probe.style.width = width + 'px';
      probe.style.maxWidth = 'none';
      probe.style.position = 'absolute';
      probe.style.top = '0';
      probe.lang = lang;
      addresses.set(probe, measurement);
      if (mixed) mixedRuns.add(probe);
      if (allowance) allowances.set(probe, allowance);
      if (widthAdjustment) widths.set(probe, widthAdjustment);
      host.append(probe);
    }
    if (!addresses.size) continue;
    document.body.append(host);
    try {
      for (const [probe, { node, start, width, height, signature, fixed, splitInk, column, justifiedWidth, marginRight, hasCellGap }] of addresses) {
        if (fixed && Math.abs(probe.getBoundingClientRect().width - width) <= 1 / 64) {
          const plan = projectFixedCell(probe);
          if (plan) {
            cache.set(node, { signature, width, plan });
            append(node, start, plan, marginRight);
            addresses.delete(probe);
            probe.remove();
            continue;
          }
        }
        if (splitInk || column || justifiedWidth !== undefined) {
          const tracking = splitInk ? fitWindowsSplitInk(probe) : justifiedWidth === undefined ? measureHwpColumnRuns(probe) : fitJustifiedCellRuns(probe, justifiedWidth);
          let from = 0;
          const runs = tracking ? Array.from(probe.children).map((span, i) => {
            const to = from + (span.textContent ?? '').length;
            const run = { from, to, style: `letter-spacing:${tracking[i]}px` };
            from = to;
            return run;
          }) : [];
          const plan = { runs, widthDelta: tracking ? justifiedWidth : undefined };
          cache.set(node, { signature, width, plan });
          append(node, start, plan, marginRight);
          addresses.delete(probe);
          probe.remove();
          continue;
        }
        const css = getComputedStyle(probe);
        if ((!mixedRuns.has(probe) && !hasCellGap && Math.abs(parseFloat(css.height) - height) > 1 / 64) ||
            Math.abs(parseFloat(css.width) - width) > 1 / 64) {
          cache.set(node, { signature, width, plan: { runs: [] } });
          allowances.delete(probe);
          widths.delete(probe);
          mixedRuns.delete(probe);
          addresses.delete(probe);
          probe.remove();
        }
      }
      const approved = await planHwpSourceAdvanceDecorations(host, allowances, widths, mixedRuns, checkpoint);
      if (!isCurrent()) return;
      for (const [paragraph, { node, start, width, signature, marginRight }] of addresses) {
        const plan = paragraph.textContent === node.textContent ? approved.get(paragraph) : undefined;
        const value = plan ?? { runs: [] };
        cache.set(node, { signature, width, plan: value });
        append(node, start, value, marginRight);
      }
    } catch (error) {
      if (error !== abandonedProbe) throw error;
      return;
    } finally { host.remove(); host.replaceChildren(); }
  }
  return decorations.sort((a, b) => a.from - b.from || a.to - b.to);
}

function captionTextAtPointer(view: EditorView, event: MouseEvent): boolean {
  if (!view.editable || !(event.target instanceof HTMLElement)) return false;
  const paragraph = event.target.closest(`p[${hwpEditorSingleLine}]`);
  if (!paragraph) return false;
  const resize = columnResizingPluginKey.getState(view.state);
  if (!resize || resize.dragging) return false;
  const range = document.createRange();
  range.selectNodeContents(paragraph);
  const overText = [...range.getClientRects()].some(box => box.width > 0 && box.height > 0 &&
    event.clientX >= box.left && event.clientX < box.right && event.clientY >= box.top && event.clientY < box.bottom);
  if (overText && resize.activeHandle >= 0)
    view.dispatch(view.state.tr.setMeta(columnResizingPluginKey, { setHandle: -1 }));
  return overText;
}

export const HwpSourceAdvanceEditor = Extension.create({
  name: 'hwpSourceAdvanceEditor',
  priority: 101,
  addProseMirrorPlugins: () => [new Plugin({
    key,
    state: { init: () => DecorationSet.empty, apply: (tr, before) => tr.getMeta(key) ?? before.map(tr.mapping, tr.doc) },
    props: {
      decorations: state => key.getState(state),
      handleDOMEvents: {
        // Only the text itself takes precedence over the column handle.
        // The cell border and any resize that has begun keep working.
        mousemove: captionTextAtPointer,
        mousedown(view, event) { captionTextAtPointer(view, event); return false; },
      },
    },
    appendTransaction(transactions, previous, current) {
      if (!transactions.some(transaction => transaction.docChanged)) return null;
      const from = previous.doc.content.findDiffStart(current.doc.content);
      if (from === null || from >= current.doc.content.size) return null;
      const end = previous.doc.content.findDiffEnd(current.doc.content);
      const to = Math.max(from + 1, end?.b ?? current.doc.content.size);
      const mapping = new Mapping();
      for (const transaction of transactions) mapping.appendMapping(transaction.mapping);
      const oldPositions = mapping.invert();
      const change = current.tr;
      current.doc.nodesBetween(from, to, (paragraph, position) => {
        // Retire a column's native metrics on content, grid or style edits.
        // Undo restores the proof along with the original editable owner.
        if (paragraph.attrs.hwpFlowLine || paragraph.attrs.hwpColumnLines || paragraph.attrs.hwpFlowGrid) {
          const before = previous.doc.nodeAt(oldPositions.map(position, -1));
          if (before?.type === paragraph.type && !before.eq(paragraph)) {
            for (const attr of ['hwpFlowLine', 'hwpColumnLines', 'hwpFlowGrid'])
              if (paragraph.attrs[attr] && before.attrs[attr] === paragraph.attrs[attr])
                change.setNodeAttribute(position, attr, null);
          }
        }
        if (paragraph.type.name === 'tableRow' && paragraph.attrs.hwpRowReserve?.startsWith('5 ')) {
          const row = previous.doc.nodeAt(oldPositions.map(position, -1));
          if (row?.type === paragraph.type && row.attrs.hwpRowReserve === paragraph.attrs.hwpRowReserve &&
              !row.eq(paragraph)) {
            change.setNodeMarkup(position, undefined, { ...paragraph.attrs, hwpRowReserve: null });
          }
        }
        if (paragraph.type.name !== 'paragraph') return;
        const source = paragraph.attrs.hwpSourceWrap;
        const reference = parseHwpSourceWrap(source);
        if (!reference || !reference.cellWidth && !reference.nestedMeasure && !reference.bodyWidth && !reference.origin &&
            reference.columnWidth === undefined && !reference.cellInk && !reference.authoredBodyLines && !reference.authoredColumnRuns) return false;
        const original = previous.doc.nodeAt(oldPositions.map(position, -1));
        if (original?.type === paragraph.type && original.attrs.hwpSourceWrap === source &&
          (reference.nestedMeasure?.fit || original.textContent === paragraph.textContent) && !original.eq(paragraph)) {
          // An unchanged string can reflow after formatting. The same history
          // event retires the saved visual lines and restores them on undo.
          change.setNodeAttribute(position, 'hwpSourceWrap', null);
        }
        return false;
      });
      return change.docChanged ? change.setStoredMarks(current.storedMarks) : null;
    },
    view(view) {
      let frame = 0, pending = false, requested = false, destroyed = false;
      let cache = new WeakMap<ModelNode, CachedAdvance>();
      const update = () => {
        if (destroyed || frame) return;
        if (pending) { requested = true; return; }
        frame = requestAnimationFrame(async () => {
          frame = 0;
          if (destroyed || view.composing || editorLayoutSuspended() || !view.dom.isConnected) return;
          if (!view.dom.querySelector('[data-hwp-source-spaces="true"],[data-hwp-source-wrap]') && key.getState(view.state) === DecorationSet.empty) return;
          const current = view.state.doc, measurements = cache;
          const isCurrent = () => !destroyed && !view.composing && !editorLayoutSuspended() &&
            current === view.state.doc && measurements === cache;
          pending = true;
          try {
            const decorations = await editorAdvances(view, measurements, isCurrent);
            if (!decorations || !isCurrent()) return;
            const existing = key.getState(view.state)?.find() || [];
            const same = existing.length === decorations.length && decorations.every((item, index) => {
              const previous = existing[index];
              return item.from === previous.from && item.to === previous.to && item.spec.style === previous.spec.style;
            });
            if (!same)
              dispatchLayoutDecorations(view, key, DecorationSet.create(current, decorations));
          } finally {
            pending = false;
            const retry = requested || current !== view.state.doc || measurements !== cache;
            requested = false;
            if (retry) update();
          }
        });
      };
      const fontsChanged = () => { cache = new WeakMap<ModelNode, CachedAdvance>(); update(); };
      const resize = new ResizeObserver(update);
      resize.observe(view.dom);
      view.dom.addEventListener('compositionend', update);
      document.fonts.addEventListener('loadingdone', fontsChanged);
      document.addEventListener(editorLayoutResume, update);
      update();
      return {
        update(next, previous) {
          if (next.state.doc !== previous.doc || hwpBodyLineMetricsKey.getState(next.state) !== hwpBodyLineMetricsKey.getState(previous) &&
              next.dom.querySelector('p[data-hwp-source-wrap*="authoredColumnRuns"]')) update();
        },
        destroy() {
          destroyed = true;
          cancelAnimationFrame(frame);
          resize.disconnect();
          view.dom.removeEventListener('compositionend', update);
          document.fonts.removeEventListener('loadingdone', fontsChanged);
          document.removeEventListener(editorLayoutResume, update);
        },
      };
    },
  })],
});
