import type { HwpDocument } from '@rhwp/core';
import { tableAnchor } from '../table-anchor-data';
import { sourceCellBoundsTolerance as tolerance } from './paragraph-layout';

type InlinePosition = { type: string; page: number; x: number; y: number; w: number; h: number };
type CellBox = { cellIdx: number; pageIndex: number; x: number; y: number; w: number; h: number };
const close = (a: number, b: number) => Math.abs(a - b) <= tolerance;

/** An inline Word table occupies a block. Float the first grid only when both
 * complete native grids are painted side by side on one stored object line. */
export function hwpSideBySideTableAnchor(doc: HwpDocument, section: number, paragraph: number,
  controls: readonly [number, number], positions: readonly [InlinePosition, InlinePosition]) {
  const [left, right] = positions;
  const gap = right.x - left.x - left.w;
  if (left.page !== right.page || !close(left.y, right.y) || !(gap > tolerance)) return;
  const page = JSON.parse(doc.getPageInfo(left.page));
  const metrics = JSON.parse(doc.getParagraphLineMetrics(section, paragraph, '[]'));
  const bodyTop = page.marginTop + page.marginHeader;
  if (page.columns?.length !== 1 || !metrics.stored || metrics.lines?.length !== 1 ||
      metrics.controlCount !== controls[1] + 1 || controls[1] !== controls[0] + 1 ||
      !close(metrics.lines[0].width, page.bodyRight - page.bodyLeft)) return;
  for (const [index, pos] of positions.entries()) {
    const address = [section, paragraph, controls[index]] as const;
    const props = JSON.parse(doc.getTableProperties(...address));
    const dims = JSON.parse(doc.getTableDimensions(...address));
    // Some inline labels retain the old floating object's overlap flags.
    // The stored line and both painted cell grids must independently agree.
    const label = props.textWrap === 'InFrontOfText' && props.pageBreak === 0 &&
      close(metrics.lines[0].height, Math.max(left.h, right.h) + (props.outerTop + props.outerBottom) / 75);
    const top = bodyTop + (label ? metrics.lines[0].verticalPosition : 0);
    if (pos.type !== 'table' || !props.treatAsChar || props.hasCaption || !props.restrictInPage ||
        (!label && (props.allowOverlap || props.textWrap !== 'TopAndBottom')) || props.vertRelTo !== 'Para' || props.vertAlign !== 'Top' ||
        props.horzRelTo !== 'Para' || props.horzAlign !== 'Left' || props.vertOffset || props.horzOffset ||
        dims.colCount < 2 || dims.rowCount < 2 || !close(pos.y, top + props.outerTop / 75) ||
        !(pos.x >= page.bodyLeft && pos.x + pos.w <= page.bodyRight + tolerance &&
          pos.y + pos.h <= page.footerArea?.y + tolerance)) return;
    const boxes: CellBox[] = JSON.parse(doc.getTableCellBboxes(...address));
    if (!boxes.length || boxes.length !== dims.cellCount || new Set(boxes.map(b => b.cellIdx)).size !== dims.cellCount) return;
    let x = Infinity, y = Infinity, endX = -Infinity, endY = -Infinity;
    for (const box of boxes) {
      if (box.pageIndex !== pos.page || !(box.w > 0 && box.h > 0)) return;
      x = Math.min(x, box.x); y = Math.min(y, box.y);
      endX = Math.max(endX, box.x + box.w); endY = Math.max(endY, box.y + box.h);
    }
    if (!close(x, pos.x) || !close(y, pos.y) || !close(endX, pos.x + pos.w) || !close(endY, pos.y + pos.h)) return;
  }
  const px = (value: number) => Math.round(value * 100) / 100;
  return tableAnchor({ x: px(left.x - page.bodyLeft), y: 0, bottom: 0, reference: 'paragraph',
    horizontal: 'margin', wrap: 'right', right: px(gap) });
}

export function hwpMarginCenteredTableAnchor(doc: HwpDocument, properties: Record<string, any>,
  position: { page: number; x: number; y: number; w: number; h: number }) {
  if (properties.horzRelTo !== 'Page' || properties.horzAlign !== 'Center' || properties.horzOffset !== 0 ||
      properties.vertRelTo !== 'Paper' || properties.vertAlign !== 'Top' || properties.textWrap !== 'TopAndBottom' ||
      properties.hasCaption || properties.treatAsChar || properties.allowOverlap ||
      ![position.x, position.y, position.w, position.h].every(Number.isFinite) || position.w <= 0 || position.h <= 0) return;
  const page = JSON.parse(doc.getPageInfo(position.page));
  const y = (Number(properties.vertOffset) + Number(properties.outerTop)) / 75;
  const x = page.bodyLeft + Math.max(0, (page.bodyRight - page.bodyLeft - position.w) / 2);
  // Native page coordinates are rounded to a tenth of a pixel. Verify that
  // the authored alignment accounts for the observed object position.
  if (![x, y, page.width, page.height].every(Number.isFinite) ||
      Math.abs(position.x - x) > .15 || Math.abs(position.y - y) > .15 ||
      position.x + position.w > page.width + .15 || position.y + position.h > page.height + .15) return;
  return tableAnchor({ x: 0, y, bottom: Number(properties.outerBottom) / 75, horizontal: 'margin', horizontalAlign: 'center' });
}

/** A page-relative table that clears text can use the bottom edge of a
 * column only when the reader actually painted the table there by itself. */
export function hwpBottomColumnTableAnchor(doc: HwpDocument, style: Record<string, any>,
  section: number, paragraph: number, control: number,
  position: {page: number; x: number; y: number; w: number; h: number}) {
  if (style.textWrap !== 'TopAndBottom' || style.treatAsChar || style.hasCaption || style.allowOverlap ||
      !style.restrictInPage || style.vertRelTo !== 'Page' || style.vertAlign !== 'Bottom' ||
      style.horzRelTo !== 'Page' || style.horzAlign !== 'Left' || style.pageBreak !== 0) return;
  const grid = JSON.parse(doc.getTableCellBboxes(section, paragraph, control));
  if (grid.length !== 1 || grid[0].pageIndex !== position.page || grid[0].rowSpan !== 1 || grid[0].colSpan !== 1) return;
  const page = JSON.parse(doc.getPageInfo(position.page));
  const gap = (style.vertOffset + style.outerBottom) / 75;
  const x = page.bodyLeft + (style.horzOffset + style.outerLeft) / 75;
  const bottom = page.height - page.marginBottom - page.marginFooter;
  const near = (a: number, b: number) => Math.abs(a-b) <= .2;
  if (!Array.isArray(page.columns) || page.columns.length < 2 || !near(x, position.x) ||
      !near(position.y + position.h, bottom - gap) || !near(position.w, style.tableWidth / 75) ||
      !near(position.h, style.tableHeight / 75) || !(position.h > 0 && position.w > 0) ||
      position.x < page.bodyLeft || position.x + position.w > page.bodyRight + .2) return;
  type Box = {x: number; y: number; w: number; h: number};
  const overlaps = (b: Box) => b.x < position.x + position.w && b.x + b.w > position.x &&
    b.y < position.y + position.h && b.y + b.h > position.y;
  const controls = JSON.parse(doc.getPageControlLayout(position.page)).controls;
  const others = controls.some((c: Box & {secIdx: number; paraIdx: number; controlIdx: number}) =>
    overlaps(c) && !(c.secIdx === section && c.paraIdx === paragraph && c.controlIdx === control));
  if (others) return;
  const runs = JSON.parse(doc.getPageTextLayout(position.page)).runs.filter((r: Box & {text: string}) => r.text.trim() && overlaps(r));
  if (!runs.length || !runs.every((r: {secIdx: number; parentParaIdx: number; controlIdx: number; cellIdx: number}) =>
    r.secIdx === section && r.parentParaIdx === paragraph && r.controlIdx === control && r.cellIdx === grid[0].cellIdx)) return;
  return tableAnchor({x: position.x, y: gap, bottom: 0, overlay: 'page-bottom', avoidText: true});
}

/** The stored next line position records both paragraphs' half-unit gaps.
 * Apply them once between paragraphs, after checking the previous line. */
export function bottomTableParagraphGaps(doc: HwpDocument, section: number, paragraph: number, control: number) {
  const count = doc.getCellParagraphCount(section, paragraph, control, 0);
  if (count < 2) return;
  const before: number[] = [];
  let previousEnd = 0, previousAfter = 0;
  for (let i = 0; i < count; i++) {
    const props = JSON.parse(doc.getCellParaPropertiesAt(section, paragraph, control, 0, i));
    const path = JSON.stringify([{controlIndex:control, cellIndex:0, cellParaIndex:i}]);
    const metrics = JSON.parse(doc.getParagraphLineMetrics(section, paragraph, path));
    if (!metrics.stored || metrics.controlCount || !metrics.lines.length || props.lineSpacingType !== 'Percent' ||
        ![props.spacingBefore, props.spacingAfter].every(n => Number.isFinite(n) && n >= 0)) return;
    const gap = (previousAfter + props.spacingBefore) / 2;
    if (!Number.isFinite(metrics.lines[0].verticalPosition) || Math.abs(metrics.lines[0].verticalPosition - previousEnd - gap) > .15) return;
    before.push(gap);
    const last = metrics.lines.at(-1);
    previousEnd = last.verticalPosition + last.height + last.spacing;
    if (!Number.isFinite(previousEnd)) return;
    previousAfter = props.spacingAfter;
  }
  return before;
}
