import type { HwpDocument } from '@rhwp/core';
import { characterScaleProperty } from './character-scale';
import { documentScale } from './document-scale';
import type { HwpLayoutMetadata } from './hwp/layout-metadata';
import { hwpWrapFingerprint } from './hwp-text-advances';
import { paragraphLineOffsets } from './paragraph-fragments';

/** Native geometry of a mixed-size pair bounded by measured column ends. */
export type HwpQuestionPair = {
  width: number;
  hanging: number;
  endFont: number;
  endPitch: number;
  afterTwips: number;
  fingerprint: string;
  typography?: string;
};
type StoredLine = { textStart: number; width: number; baseline: number; textHeight: number;
  height: number; spacing: number; verticalPosition: number };
type Cursor = { pageIndex: number; x: number; y: number; height: number };
type Column = { x: number; width: number };
type Page = { marginTop: number; marginHeader: number; columns: Column[]; footerArea?: { y: number } };
const near = (a: number, b: number, tolerance = .16) => Number.isFinite(a) && Number.isFinite(b) && Math.abs(a-b) <= tolerance;

const breaksBySection = new WeakMap<HwpLayoutMetadata, Map<number, number[]>>();
function sectionBreaks(metadata: HwpLayoutMetadata, section: number) {
  let sections = breaksBySection.get(metadata);
  if (!sections) {
    sections = new Map();
    for (const [key, value] of Object.entries(metadata.paragraphs)) {
      if (!value.columnBreak && !value.pageBreak && !value.columns) continue;
      const [sec, paragraph] = key.split(':').map(Number);
      const breaks = sections.get(sec) ?? [];
      breaks.push(paragraph);
      sections.set(sec, breaks);
    }
    for (const breaks of sections.values()) breaks.sort((a,b) => a-b);
    breaksBySection.set(metadata, sections);
  }
  return sections.get(section) ?? [];
}

function storedLines(doc: HwpDocument, section: number, paragraph: number): StoredLine[] {
  const metrics = JSON.parse(doc.getParagraphLineMetrics(section, paragraph, '[]'));
  return metrics.stored && metrics.controlCount === 0 && Array.isArray(metrics.lines) ? metrics.lines : [];
}
function cursor(doc: HwpDocument, section: number, paragraph: number, offset = 0): Cursor {
  return JSON.parse(doc.getCursorRect(section, paragraph, offset));
}

function tightColumnTail(doc: HwpDocument, section: number, tail: number, page: Page, pageIndex: number, lane: Column) {
  const at = cursor(doc, section, tail), lines = storedLines(doc, section, tail), line = lines[0];
  const footer = page.footerArea?.y;
  return footer !== undefined && at.pageIndex === pageIndex && at.x >= lane.x-.16 && at.x < lane.x+lane.width &&
    lines.length === 1 && !line.textStart && near(at.height,line.height) && near(line.height,line.textHeight) &&
    near(at.y, page.marginTop+page.marginHeader+line.verticalPosition) &&
    footer-at.y >= line.height-.16 && footer-at.y < line.height+line.spacing-.16;
}

/** In either supported flow both authored boundaries have room for their last
 * glyph but not its full trailing leading. Verify which columns the native
 * cursor actually reached, including after an explicit page or column break. */
function crowdedColumn(doc: HwpDocument, section: number, para: number, metadata: HwpLayoutMetadata, page: Page, here: Cursor) {
  if (page.columns?.length !== 2 || !page.footerArea) return false;
  const [left,right] = page.columns;
  if (right.x < left.x+left.width) return false;
  const breaks = sectionBreaks(metadata, section);
  const next = breaks.findIndex(n => n > para);
  if (next < 1) return false;
  const start = breaks[next-1], end = breaks[next];
  if (!start) return false;
  const entrance = metadata.paragraphs[section+':'+start], exit = metadata.paragraphs[section+':'+end];
  const following = cursor(doc,section,end);
  if (near(here.x,right.x)) {
    const head = cursor(doc,section,start);
    if (!entrance.columnBreak || !(exit.columnBreak || exit.pageBreak) || head.pageIndex !== here.pageIndex ||
        following.pageIndex !== here.pageIndex+1 || !near(head.x,right.x) ||
        !(head.y > page.marginTop+page.marginHeader+head.height)) return false;
    const followingPage: Page = JSON.parse(doc.getPageInfo(following.pageIndex));
    return followingPage.columns?.length === 2 && near(following.x,followingPage.columns[0].x) &&
      Math.abs(following.y-followingPage.marginTop-followingPage.marginHeader) <= following.height/2 &&
      tightColumnTail(doc,section,start-1,page,here.pageIndex,left) && tightColumnTail(doc,section,end-1,page,here.pageIndex,right);
  }
  // At a new sheet, only the first paragraph of its first column qualifies.
  // An intervening control (for example a table at the left column end) has
  // a different vertical budget and does not provide this proof.
  if (para !== start || !(entrance.pageBreak || entrance.columnBreak) || !exit.columnBreak || exit.pageBreak ||
      !near(here.x,left.x) || here.pageIndex < 1 || following.pageIndex !== here.pageIndex ||
      !near(following.x,right.x) || Math.abs(here.y-page.marginTop-page.marginHeader) > here.height/2 ||
      Math.abs(following.y-page.marginTop-page.marginHeader) > following.height/2 ||
      !tightColumnTail(doc,section,end-1,page,here.pageIndex,left)) return false;
  const previousPage: Page = JSON.parse(doc.getPageInfo(here.pageIndex-1));
  return previousPage.columns?.length === 2 &&
    tightColumnTail(doc,section,start-1,previousPage,here.pageIndex-1,previousPage.columns[1]);
}

export function sourceHwpQuestionPair(doc: HwpDocument, section: number, para: number, metadata: HwpLayoutMetadata | undefined,
  projectedText: string, base: number): HwpQuestionPair | undefined {
  if (!metadata || !projectedText.trim() || projectedText.length > 2000 || /[\u0000-\u001f\ud800-\udfff\ufffc]/u.test(projectedText)) return;
  try {
    const lines = storedLines(doc, section, para);
    if (lines.length !== 2) return;
    const [first,last] = lines, pitch = first.height+first.spacing, endPitch = last.height+last.spacing;
    if (!(first.textStart === 0 && last.textStart > 0 && last.textStart < projectedText.length &&
        first.height > last.height && first.baseline > last.baseline && last.baseline > 0 &&
        first.baseline <= first.height && last.baseline <= last.height && pitch > endPitch && endPitch > first.height &&
        near(pitch,base,.20) && near(last.verticalPosition-first.verticalPosition,pitch,.06) &&
        near(first.textHeight,first.height) && near(last.textHeight,last.height) && near(first.width,last.width))) return;
    const props = JSON.parse(doc.getParaPropertiesAt(section, para));
    if (!(props.lineSpacingType === 'Percent' && !props.fontLineHeight && !props.keepWithNext && !props.keepLines &&
        !props.widowOrphan && props.alignment === 'justify' && props.marginRight === 0 && props.marginLeft === 0 &&
        props.indent < 0 && props.spacingBefore === 0 && props.spacingAfter > 0 &&
        near(first.height*props.lineSpacing/100,pitch,.06) && near(last.height*props.lineSpacing/100,endPitch,.06))) return;
    // A caret exactly at a wrap belongs to the previous line. The next caret lies after
    // the first glyph of the continuation, inside the hanging column.
    const here = cursor(doc, section, para), lastAt = cursor(doc, section, para, last.textStart + 1);
    const page: Page = JSON.parse(doc.getPageInfo(here.pageIndex));
    if (!crowdedColumn(doc,section,para,metadata,page,here) || lastAt.pageIndex !== here.pageIndex ||
        !near(here.height,first.height) || !near(lastAt.height,last.height) || !page.columns.some(lane => near(lane.x,here.x) && near(lane.width,first.width)) ||
        !(lastAt.x >= here.x-props.indent-.16 && lastAt.x <= here.x-props.indent+last.height*2 &&
        near(lastAt.y-here.y,pitch,1))) return;
    const native = doc.getTextRange(section,para,0,0xffffffff);
    if (native.length !== projectedText.length ||
        ![...native].every((c,i) => c === projectedText[i] || (c === '\u2007' && projectedText[i] === '\u2005'))) return;
    return { width:first.width, hanging:-props.indent, endFont:last.height, endPitch,
      afterTwips:Math.round(props.spacingAfter*7.5), fingerprint:hwpWrapFingerprint(projectedText) };
  } catch { return; }
}

export function projectedHwpQuestionSpacing(proof: HwpQuestionPair, base: number, beforeTwips: number,
  afterTwips: number, lineTwips: number): { line: number; after: number } | undefined {
  if (beforeTwips !== 0 || afterTwips !== proof.afterTwips || lineTwips !== Math.round(base*15)) return;
  const line = Math.round(proof.endPitch*15);
  return line > 0 && line < lineTwips ? { line, after:afterTwips+lineTwips-line } : undefined;
}

function designLength(value: string, twipsPerPoint: number) {
  if (!value || value === 'normal') return 0;
  const match = /^(-?[\d.]+)(px|pt)$/.exec(value);
  return match ? Math.round(Number(match[1]) * (match[2] === 'px' ? .75 : 1) * twipsPerPoint) : NaN;
}

/** Bind geometry-bearing inline formatting across nested spans and DOCX run
 * divisions. Quantize sizes and tracking into their ordinary Word units. */
export function questionPairTypography(paragraph: HTMLElement): string | undefined {
  if (paragraph.tagName !== 'P' || paragraph.querySelector('img,table,a,br,svg,sup,sub,math,[contenteditable="false"]')) return;
  const runs: { length: number; style: string }[] = [];
  const walker = paragraph.ownerDocument.createTreeWalker(paragraph, NodeFilter.SHOW_TEXT);
  while (walker.nextNode()) {
    const text = walker.currentNode.textContent || '';
    if (!text) continue;
    let family = '', size = '', tracking = '', scale = '', weight = '', italic = '';
    for (let node = walker.currentNode.parentElement; node; node = node.parentElement) {
      const css = node.style;
      family ||= css.fontFamily;
      size ||= css.fontSize;
      tracking ||= css.letterSpacing;
      scale ||= css.getPropertyValue(characterScaleProperty).trim();
      weight ||= css.fontWeight || (/^(B|STRONG)$/.test(node.tagName) ? 'bold' : '');
      italic ||= css.fontStyle || (/^(I|EM)$/.test(node.tagName) ? 'italic' : '');
      if (node === paragraph) break;
    }
    const halfPoints = designLength(size,2), spacing = designLength(tracking,20);
    if (!family || !Number.isFinite(halfPoints) || !Number.isFinite(spacing) || halfPoints <= 0) return;
    const face = family.split(',')[0].replace(/^\s*(['"])(.*)\1\s*$/, '$2').trim().toLowerCase();
    const signature = JSON.stringify([face, halfPoints, spacing, Number(scale || 100),
      weight === 'bold' || Number(weight) >= 600, italic === 'italic' || italic === 'oblique']);
    const previous = runs.at(-1);
    if (previous?.style === signature) previous.length += text.length;
    else runs.push({ length:text.length, style:signature });
  }
  if (runs.length) return hwpWrapFingerprint(JSON.stringify(runs));
}

export function measureHwpQuestionPair(paragraph: HTMLElement, proof: HwpQuestionPair): boolean {
  if (!paragraph.parentElement?.matches('[data-column-count="2"]') ||
      paragraph.closest('td,th,li,[data-document-textbox]') ||
      paragraph.matches('[data-print-paragraph-fragment],[data-print-soft-end]') || !proof.typography ||
      hwpWrapFingerprint(paragraph.textContent || '') !== proof.fingerprint ||
      questionPairTypography(paragraph) !== proof.typography) return false;
  const style = getComputedStyle(paragraph), indent = parseFloat(style.textIndent);
  const scale = documentScale(paragraph), box = paragraph.getBoundingClientRect();
  return style.textAlign === 'justify' && style.direction === 'ltr' && style.writingMode === 'horizontal-tb' &&
    near(-indent,proof.hanging) && near(box.width/scale-indent,proof.width,.24) && paragraphLineOffsets(paragraph).length === 1;
}
