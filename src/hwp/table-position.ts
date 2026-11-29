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
  if (page.columns?.length !== 1 || !metrics.stored || metrics.lines?.length !== 1 || metrics.controlCount !== 2 ||
      !close(metrics.lines[0].width, page.bodyRight - page.bodyLeft)) return;
  for (const [index, pos] of positions.entries()) {
    const address = [section, paragraph, controls[index]] as const;
    const props = JSON.parse(doc.getTableProperties(...address));
    const dims = JSON.parse(doc.getTableDimensions(...address));
    if (pos.type !== 'table' || !props.treatAsChar || props.allowOverlap || props.hasCaption || !props.restrictInPage ||
        props.textWrap !== 'TopAndBottom' || props.vertRelTo !== 'Para' || props.vertAlign !== 'Top' ||
        props.horzRelTo !== 'Para' || props.horzAlign !== 'Left' || props.vertOffset || props.horzOffset ||
        dims.colCount < 2 || dims.rowCount < 2 || !close(pos.y, bodyTop + props.outerTop / 75) ||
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
