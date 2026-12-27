import { layoutStoryRule } from './word-story-rule';
import { layoutTabs, parseTabStops } from './document-tabs';
import { characterScaleProperty, parseCharacterScale } from './character-scale';
import {inlineDrawingAnchor,prepareDrawingGroupAnchors} from './drawing-group';
import {prepareStaticTextBoxes,layoutTextBoxes} from './textbox-frame';
import { imageFloating } from './image-floating';
import { nativeWordAutoHeight } from './word-native-metrics';
import { documentScale } from './document-scale';
import { editorLayoutResume } from './editor-layout-task';
import { hasUniformTablePageBody, type PageSettings } from './types';

// The single auto-spaced header already includes leading on both sides
// of the baseline. Spacing in a complex story still uses its safety gap.
export function storyExtraSpace(story: HTMLElement) {
  return story.hasAttribute('data-word-measured-header') ? 0 : 2;
}

function measureWordHeader(story: HTMLElement) {
  const p = story.firstElementChild;
  const ruled = p?.matches('p[data-word-story-rule][data-tab-stops]') && !!p.querySelector('[data-docx-tab]');
  const valid = (ruled || story.matches('.paper-header,.section-header,.print-header')) &&
    story.childElementCount === 1 && p instanceof HTMLParagraphElement &&
    p.matches('[data-word-paragraph-style][data-word-line-rule="auto"]') &&
    !p.querySelector('br,img:not([data-image-floating]),svg,[data-document-textbox]') && (ruled || !p.querySelector('[data-page-number]')) &&
    !!p.textContent?.trim() && (p.style.lineHeight === '1' || p.hasAttribute('data-word-auto-header'));
  const height = valid ? nativeWordAutoHeight(p, getComputedStyle(p), true) : null;
  if (height != null && p instanceof HTMLParagraphElement) {
    if (p.style.lineHeight !== `${height}px`) p.style.lineHeight = `${height}px`;
    p.toggleAttribute('data-word-auto-header', true);
  } else if (p instanceof HTMLParagraphElement && p.hasAttribute('data-word-auto-header')) {
    p.style.lineHeight = '1';
    p.removeAttribute('data-word-auto-header');
  }
  story.toggleAttribute('data-word-measured-header', height != null);
}

export function tableStoryExtent(story: HTMLElement, side: 'top' | 'bottom') {
  if (!story.textContent?.trim()) return 0;
  const paper = story.closest<HTMLElement>('.paper,.section-paper,.print-page');
  if (!paper) return Infinity;
  const sheet = paper.getBoundingClientRect(), box = story.getBoundingClientRect(), scale = documentScale(story);
  const range = document.createRange();
  range.selectNodeContents(story);
  const ink = range.getBoundingClientRect();
  const occupied = side === 'top' ? Math.max(box.bottom, ink.bottom) - sheet.top : sheet.bottom - Math.min(box.top, ink.top);
  return occupied / scale + storyExtraSpace(story);
}

/** The eligibility can change after furniture renders even without resizing
 * the editor, so schedule a fresh pagination pass. */
export function updateUniformTablePageBody(sheet: HTMLElement, page: PageSettings, occupied?: { top: number; bottom: number }) {
  if (occupied) {
    let { top, bottom } = occupied;
    const section = sheet.classList.contains('document-section-content');
    for (const header of sheet.querySelectorAll<HTMLElement>(section ? '.section-header' : '.paper-header'))
      top = Math.max(top, tableStoryExtent(header, 'top'));
    for (const footer of sheet.querySelectorAll<HTMLElement>(section ? '.section-footer' : '.paper-footer'))
      bottom = Math.max(bottom, tableStoryExtent(footer, 'bottom'));
    occupied = { top, bottom };
  }
  const value = String(hasUniformTablePageBody(page, occupied));
  if (value === sheet.dataset.uniformTablePageBody) return;
  sheet.dataset.uniformTablePageBody = value;
  if (sheet.isConnected) document.dispatchEvent(new Event(editorLayoutResume));
}

/** A leading tab in a centred Word story can still have an absolute right
 * stop on the text margin. Measure from the start of the line before the
 * browser distributes the residual space on either side. */
export function layoutStoryTabs(story: HTMLElement) {
  const p = story.firstElementChild;
  if (!(p instanceof HTMLParagraphElement) || story.childElementCount !== 1 ||
      !p.matches('[data-word-paragraph-style][data-tab-stops]') ||
      p.querySelector('br,svg,[data-document-textbox],img:not([data-image-floating])')) return layoutTabs(story);
  const tabs = [...p.querySelectorAll<HTMLElement>('[data-docx-tab]')];
  const stops = parseTabStops(p.dataset.tabStops);
  const css = getComputedStyle(p), last = stops.at(-1);
  if (!tabs.length || tabs.length !== stops.length || last?.type !== 'right' ||
      Math.abs(last.position - parseFloat(css.width)) > .5 || css.direction !== 'ltr' ||
      css.writingMode !== 'horizontal-tb' || parseFloat(css.textIndent) || parseFloat(css.marginLeft)) return layoutTabs(story);
  const range = document.createRange();
  range.selectNodeContents(p);
  range.setEndBefore(tabs[0]);
  if (range.toString().trim()) return layoutTabs(story);
  // An isolated scaled title has two widths. CSS transforms change its
  // ink but not its tab advance. Reserve the displayed width for both.
  if (tabs.length === 1) {
    const run = p.querySelector<HTMLElement>('span[style*="--word-character-scale"]:not([data-docx-tab])');
    const ratio = run && parseCharacterScale(run.style.getPropertyValue(characterScaleProperty));
    if (run && ratio && ratio < 100 && !run.childElementCount && run.textContent?.trim() === p.textContent?.trim() &&
        (tabs[0].compareDocumentPosition(run) & Node.DOCUMENT_POSITION_FOLLOWING)) {
      const before = run.style.cssText;
      const letter = run.style.getPropertyValue('--story-title-tracking') || getComputedStyle(run).letterSpacing;
      Object.assign(run.style, { display: 'inline-block', whiteSpace: 'pre', textAlign: 'left', width: 'max-content', marginRight: '0',
        transform: 'none', transformOrigin: 'left center' });
      // Word applies explicit tracking in points after text scaling.
      if (parseFloat(letter)) {
        run.style.setProperty('--story-title-tracking', letter);
        run.style.letterSpacing = parseFloat(letter) * 100 / ratio + 'px';
      }
      const natural = run.getBoundingClientRect().width / documentScale(p), width = natural * ratio / 100;
      if (width > 0 && width < last.position)
        Object.assign(run.style, { marginRight: (width - natural) + 'px', transform: 'scaleX(' + ratio / 100 + ')' });
      else run.style.cssText = before;
    }
  }
  if (css.textAlign !== 'center') return layoutTabs(story);
  const alignment = p.style.textAlign;
  p.style.textAlign = 'left';
  try { layoutTabs(story); }
  finally { p.style.textAlign = alignment; }
  // A fractional display scale can round the isolated run down and its
  // inline boxes up. Only shorten a margin tab if one Word twip is enough
  // to reunite the page fields. Never force the story to stay on one line.
  const tab = tabs[tabs.length - 1];
  const fields = p.querySelectorAll<HTMLElement>('[data-page-number]');
  if (fields.length < 2 || !(tab.compareDocumentPosition(fields[0]) & Node.DOCUMENT_POSITION_FOLLOWING)) return;
  const width = tab.style.width, twip = 1 / 15;
  if (!(parseFloat(width) > twip)) return;
  const sameLine = () => {
    const a = fields[0].getBoundingClientRect(), b = fields[fields.length - 1].getBoundingClientRect();
    return Math.min(a.bottom, b.bottom) - Math.max(a.top, b.top) > Math.min(a.height, b.height) / 2;
  };
  if (!sameLine()) {
    tab.style.width = (parseFloat(width) - twip) + 'px';
    if (!sameLine()) tab.style.width = width;
  }
}

/** Materialize an unambiguous source grid before table-layout:fixed runs.
 * Raw rich stories have colwidth attributes rather than editor TableViews;
 * otherwise a framed header gets equal columns and can enlarge the body inset.
 * The source HTML and authored relative/ambiguous widths remain unchanged. */
function materializeFurnitureTableGrids(paper: HTMLElement) {
  for (const table of paper.querySelectorAll<HTMLTableElement>('.document-furniture table[data-word-table-layout="fixed"]')) {
    if (table.querySelector(':scope > colgroup')) continue;
    const first = table.rows[0]; if (!first) continue;
    const columns = [...first.cells].map(cell => {
      const widths = (cell.getAttribute('colwidth') || '').split(',').map(Number);
      return widths.length === cell.colSpan && widths.every(width => Number.isFinite(width) && width > 0 && width < 10000) ? widths : null;
    });
    if (!columns.length || columns.some(widths => !widths)) continue;
    const widths = columns.flat() as number[], total = widths.reduce((sum, width) => sum + width, 0);
    if (widths.length > 1000 || total > 50000 || table.style.width &&
        (!/^\d+(?:\.\d+)?px$/.test(table.style.width) || Math.abs(parseFloat(table.style.width) - total) > .5)) continue;
    const group = document.createElement('colgroup');
    for (const width of widths) { const col = document.createElement('col'); col.style.width = `${width}px`; group.append(col); }
    table.prepend(group);
    if (!table.style.width) table.style.width = `${total}px`;
  }
}

/** Header/footer drawings are anchored to their paper, independently of the
 * story's text flow. Keep margin-spanning rules from enlarging the body inset. */
export function layoutFurnitureImages(paper: HTMLElement) {
  materializeFurnitureTableGrids(paper);
  prepareDrawingGroupAnchors(paper);
  prepareStaticTextBoxes(paper);
  positionFloatingImages(paper);
  // Source tabs can separate a floating logo from its title or page fields.
  // Resolve them after drawings leave the text flow, in every paper/story.
  for (const story of paper.querySelectorAll<HTMLElement>('.document-furniture')) {
    measureWordHeader(story);
    layoutStoryTabs(story);
    layoutStoryRule(story);
  }
  layoutTextBoxes(paper);
}

function positionFloatingImages(paper: HTMLElement) {
  const images = paper.querySelectorAll<HTMLImageElement>('.document-furniture img[data-image-floating]');
  // Avoid forcing a document layout on every page for a text-only story.
  if (!images.length) return;
  const scale = documentScale(paper), sheet = paper.getBoundingClientRect();
  for (const image of images) {
    const geometry = imageFloating(image.dataset.imageFloating); if (!geometry) continue;
    const x = geometry.horizontalPosition, y = geometry.verticalPosition;
    image.style.position = 'absolute'; image.style.margin = '0'; image.style.maxWidth = 'none';
    const parent = image.offsetParent as HTMLElement | null; if (!parent) continue;
    const rect = parent.getBoundingClientRect();
    const inline=geometry.drawingGroup?.position==='inline' && inlineDrawingAnchor(paper,geometry.drawingGroup.id)?.getBoundingClientRect();
    if(inline){image.style.left=`${(inline.left-rect.left)/scale+(x.offset||0)/9525-geometry.drawingGroup!.x}px`;image.style.top=`${(inline.top-rect.top)/scale+(y.offset||0)/9525-geometry.drawingGroup!.y}px`;continue;}
    if (x.relative === 'page' && x.offset !== undefined) image.style.left = `${x.offset / 9525 - (rect.left - sheet.left) / scale}px`;
    if (y.relative === 'page' && y.offset !== undefined) image.style.top = `${y.offset / 9525 - (rect.top - sheet.top) / scale}px`;
    else if (y.relative === 'paragraph' && y.offset !== undefined) image.style.top = `${y.offset / 9525}px`;
  }
}
