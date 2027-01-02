import type { HwpDocument } from '@rhwp/core';
import { tableAnchor } from '../table-anchor-data';
import { sourceCellBoundsTolerance as tolerance } from './paragraph-layout';

type ControlBox = { type: string; secIdx: number; paraIdx: number; controlIdx: number; x: number; y: number; w: number; h: number };
type InlinePosition = { type: string; page: number; x: number; y: number; w: number; h: number };
type CellBox = { cellIdx: number; pageIndex: number; x: number; y: number; w: number; h: number };
const close = (a: number, b: number) => Math.abs(a - b) <= tolerance;

// A measured inline pair cannot overlap on a single stored line if
// both grids forbid overlap. Trust the spacing only if the sheets on
// both sides independently agree on the same template and separator.
function repeatedInlineGap(doc: HwpDocument, section: number, paragraph: number,
  positions: readonly [InlinePosition, InlinePosition], width: number) {
  const [left, right] = positions;
  if (!paragraph || !left.page || !(right.x > left.x && right.x < left.x + left.w) ||
      !positions.every(p => p.w > width * .4 && p.w < width / 2)) return;
  try {
    const spaces = doc.getTextRange(section, paragraph, 0, 0xffffffff);
    if (!/^ +$/.test(spaces)) return;
    const [before, after] = [-1, 1].map(offset => {
      const page = left.page + offset, para = paragraph + offset;
      const controls: ControlBox[] = JSON.parse(doc.getPageControlLayout(page)).controls;
      const siblings = controls.filter(c => c.type === 'table' && c.secIdx === section && c.paraIdx === para);
      if (siblings.length !== 2 || !siblings.every((c, i) => c.controlIdx === i &&
          close(c.y, left.y) && Math.abs(c.w - positions[i].w) <= 2 && Math.abs(c.h - positions[i].h) <= 10) ||
          !close(siblings[0].x, left.x) || doc.getTextRange(section, para, 0, 0xffffffff) !== spaces) return;
      const metrics = JSON.parse(doc.getParagraphLineMetrics(section, para, '[]'));
      if (!metrics.stored || metrics.lines?.length !== 1 || !close(metrics.lines[0].width, width) ||
          metrics.tables?.length !== 2 || !metrics.tables.every((t: { inline: boolean }) => t.inline)) return;
      return siblings[1].x - siblings[0].x - siblings[0].w;
    });
    if (before !== undefined && after !== undefined && before > tolerance && close(before, after) &&
        Math.abs(right.x - left.x - (left.w + before) / 2) <= .5) return before;
  } catch { /* Either neighbour can be absent. Keep ordinary table flow. */ }
}

// HWPX does not always reconstruct the binary page restriction bit.
// For a full-height pair, require the single saved object line and the
// two complete physical frames instead. A genuine overlap still needs
// independent matching measurements on both neighboring sheets.
export function hwpxFullHeightPair(doc: HwpDocument, section: number, paragraph: number,
  controls: readonly [number, number], positions: readonly [InlinePosition, InlinePosition]) {
  if (doc.getSourceFormat?.() !== 'hwpx') return false;
  const [left, right] = positions;
  if (left.page !== right.page || !close(left.y, right.y) || controls[1] !== controls[0] + 1) return false;
  const page = JSON.parse(doc.getPageInfo(left.page));
  const top = page.marginTop + page.marginHeader;
  const metrics = JSON.parse(doc.getParagraphLineMetrics(section, paragraph, '[]'));
  if (page.columns?.length !== 1 || !metrics.stored || metrics.lines?.length !== 1 ||
      metrics.lines[0].verticalPosition !== 0 || !close(metrics.lines[0].width, page.bodyRight - page.bodyLeft) ||
      metrics.controlCount !== controls[1] + 1 || metrics.tables?.length !== 2 ||
      !metrics.tables.every((table: { inline: boolean }) => table.inline)) return false;
  const extent = positions.map((pos,i) => {
    const props = JSON.parse(doc.getTableProperties(section, paragraph, controls[i]));
    if (!props.treatAsChar || props.hasCaption || props.allowOverlap || props.textWrap !== 'TopAndBottom' ||
        !close(pos.y, top + props.outerTop / 75) || pos.h < (page.footerArea?.y - top) * .8 ||
        pos.y + pos.h > page.footerArea?.y + tolerance) return NaN;
    return pos.h + (props.outerTop + props.outerBottom) / 75;
  });
  return close(metrics.lines[0].height, Math.max(...extent));
}

/** An inline Word table occupies a block. Float the first grid only when both
 * complete native grids are painted side by side on one stored object line. */
export function hwpSideBySideTableAnchor(doc: HwpDocument, section: number, paragraph: number,
  controls: readonly [number, number], positions: readonly [InlinePosition, InlinePosition]) {
  const [left, right] = positions;
  let gap = right.x - left.x - left.w;
  if (left.page !== right.page || !close(left.y, right.y)) return;
  const page = JSON.parse(doc.getPageInfo(left.page));
  const metrics = JSON.parse(doc.getParagraphLineMetrics(section, paragraph, '[]'));
  const bodyTop = page.marginTop + page.marginHeader;
  if (page.columns?.length !== 1 || !metrics.stored || metrics.lines?.length !== 1 ||
      metrics.controlCount !== controls[1] + 1 || controls[1] !== controls[0] + 1 ||
      !close(metrics.lines[0].width, page.bodyRight - page.bodyLeft)) return;
  const fullLine = hwpxFullHeightPair(doc, section, paragraph, controls, positions);
  const overlaps = gap < 0;
  if (overlaps && controls[0] === 0 && metrics.tables?.length === 2 && metrics.tables.every((t: { inline: boolean }) => t.inline))
    gap = repeatedInlineGap(doc, section, paragraph, positions, metrics.lines[0].width) ?? gap;
  if (!(gap > tolerance) || left.x + left.w + gap + right.w > page.bodyRight + tolerance) return;
  for (const [index, pos] of positions.entries()) {
    const address = [section, paragraph, controls[index]] as const;
    const props = JSON.parse(doc.getTableProperties(...address));
    const dims = JSON.parse(doc.getTableDimensions(...address));
    // Some inline labels retain the old floating object's overlap flags.
    // The stored line and both painted cell grids must independently agree.
    const label = props.textWrap === 'InFrontOfText' && props.pageBreak === 0 &&
      close(metrics.lines[0].height, Math.max(left.h, right.h) + (props.outerTop + props.outerBottom) / 75);
    // Ordinary paired grids may also occur mid-page. Require matching
    // sizes and a single stored line accounting for their entire height.
    const alignedPair = close(left.w, right.w) && close(left.h, right.h) &&
      close(metrics.lines[0].height, pos.h + (props.outerTop + props.outerBottom) / 75) &&
      metrics.lines[0].verticalPosition > 0;
    const top = bodyTop + (label || alignedPair ? metrics.lines[0].verticalPosition : 0);
    // HWPX can omit the page restriction on inline objects. For a matched
    // pair the stored line and the two complete, in-bounds cell grids give
    // us a stronger test than this flag.
    if (overlaps && (label || props.allowOverlap || (!props.restrictInPage && !fullLine))) return;
    if (pos.type !== 'table' || !props.treatAsChar || props.hasCaption || (!props.restrictInPage && !alignedPair && !fullLine) ||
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

/** A form designer may put the only content grid in front of the page,
 * surrounded by independently placed labels. Word has no non-wrapping
 * table float, so require an otherwise empty body on that sheet. Preserve
 * all authored rows even when the source viewer clipped trailing rows. */
export function hwpPaperFormAnchor(doc: HwpDocument, properties: Record<string, any>,
  position: InlinePosition & { stableIndex?: number[] }) {
  if (properties.treatAsChar || properties.hasCaption ||
      !['InFrontOfText', 'TopAndBottom'].includes(properties.textWrap) ||
      properties.horzRelTo !== 'Paper' || properties.vertRelTo !== 'Paper' ||
      properties.horzAlign !== 'Left' || properties.vertAlign !== 'Top' ||
      position.type !== 'table' || position.stableIndex?.length !== 3) return;
  const x = Number(properties.horzOffset) / 75, y = Number(properties.vertOffset) / 75;
  const w = Number(properties.tableWidth) / 75, h = Number(properties.tableHeight) / 75;
  const bottom = Number(properties.outerBottom || 0) / 75;
  if (!(x >= 0 && y >= 0 && w > 0 && h > 0 && bottom >= 0 && close(position.x, x) &&
      close(position.y, y) && close(position.w, w) && position.h > 0 && position.h <= h + tolerance)) return;
  const page = JSON.parse(doc.getPageInfo(position.page));
  if (!(x >= page.bodyLeft - tolerance && x + w <= page.bodyRight + tolerance &&
      y >= page.marginTop + page.marginHeader - tolerance && y + h + bottom <= page.footerArea?.y + tolerance)) return;
  const controls = JSON.parse(doc.getPageControlLayout(position.page)).controls;
  if (controls.filter((c: any) => !c.headerFooter && c.type === 'table' && c.stableIndex?.length === 3).length !== 1) return;
  const runs = JSON.parse(doc.getPageTextLayout(position.page)).runs;
  if (runs.some((r: any) => !r.headerFooter && r.parentParaIdx === undefined && r.text?.trim())) return;
  return tableAnchor({ x, y, bottom });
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

/** A small square-wrapped grid at the left edge of a column can be
 * attached to the first line of the same paragraph in Word. Require both
 * the painted positions and the reduced line width stored in the HWP. */
export function hwpColumnLabel(doc: HwpDocument, section: number, paragraph: number, control: number,
  style: Record<string, any>, position: {page: number; x: number; y: number; w: number; h: number},
  host: {page: number; y: number; left: number; right: number; indent: number}) {
  const columnRelative = style.horzRelTo === 'Column';
  if (style.textWrap !== 'Square' || style.vertRelTo !== 'Para' || !columnRelative && style.horzRelTo !== 'Para' ||
      style.vertAlign !== 'Top' || style.horzAlign !== 'Left' || style.hasCaption || style.treatAsChar ||
      !style.restrictInPage && !(columnRelative && doc.getSourceFormat?.() === 'hwpx') ||
      style.allowOverlap || host.page !== position.page ||
      ![host.left, host.right, host.indent, style.horzOffset, style.vertOffset, style.outerLeft,
        style.outerRight, style.outerTop, style.outerBottom].every(n => Number.isFinite(n) && n >= 0) ||
      !(position.h > position.w && position.w > 0) ||
      !close(position.w, style.tableWidth / 75) || !close(position.h, style.tableHeight / 75)) return;
  const page = JSON.parse(doc.getPageInfo(position.page));
  const column = page.columns?.length === 2 && page.columns.find((c: {x: number; width: number}) =>
    c.x <= position.x && position.x + position.w <= c.x + c.width);
  const offset = (style.horzOffset + style.outerLeft) / 75;
  const x = columnRelative ? offset : host.left + host.indent + offset, y = (style.vertOffset + style.outerTop) / 75;
  if (!column || !close(column.x + x, position.x) || !close(host.y + y, position.y) ||
      !(position.y + position.h <= page.footerArea?.y + .2) || position.w + x > column.width / 3) return;
  const native = JSON.parse(doc.getParagraphLineMetrics(section, paragraph, '[]'));
  if (native.controlCount !== 1) return;
  const band = offset + position.w + style.outerRight / 75;
  const width = column.width - host.left - host.right - band;
  const lines = native.lines;
  if (columnRelative) {
    // After a DOCX round trip the offset can be relative to a column
    // instead of its paragraph. The writer need not store line caches.
    // Require the live paragraph to clear the entire label on this page.
    const runs = JSON.parse(doc.getPageTextLayout(position.page)).runs.filter((r: {secIdx:number;paraIdx:number;
      cellPath?:unknown[];headerFooter?:unknown;parentParaIdx?:number;text:string}) =>
      r.secIdx===section && r.paraIdx===paragraph && !r.headerFooter && !r.cellPath?.length &&
      r.parentParaIdx===undefined && r.text.trim());
    if (runs.length < 2 || !close(runs[0].y, host.y) || y >= runs[0].h ||
        Math.abs(runs[0].x - position.x - position.w - style.outerRight/75) > .5 ||
        host.y + position.h > runs.at(-1).y + 2*runs.at(-1).h ||
        runs.some((r:{x:number;y:number}) => r.x < position.x + position.w - .2 ||
          r.x > column.x + column.width || r.y < host.y - .2 || r.y > page.footerArea.y) ||
        runs.map((r:{text:string})=>r.text).join('').replace(/\s/gu,'') !==
          doc.getTextRange(section,paragraph,0,0xffffffff).replace(/\s/gu,'')) return;
  } else if (!native.stored || !(lines?.length >= 2) || lines[0].textStart !== 0 ||
      !(y < lines[0].height) || !lines.every((l: {width: number}) => close(l.width, width)) ||
      position.h > lines.at(-1).verticalPosition - lines[0].verticalPosition + 2 * lines[0].height) return;
  const cells: Array<CellBox & { rowSpan: number }> = JSON.parse(doc.getTableCellBboxes(section, paragraph, control));
  if (!cells.length || cells.some(c => c.pageIndex !== position.page || c.rowSpan !== 1 ||
      !(c.h > 0 && c.w > 0 && c.x >= position.x - .2 && c.x + c.w <= position.x + position.w + .2))) return;
  const rows: number[] = [];
  let top = position.y;
  for (const c of cells) {
    if (close(c.y, top)) { rows.push(c.h); top = c.y + c.h; }
    else if (!close(c.y + c.h, top) || !close(c.h, rows.at(-1)!)) return;
  }
  if (!close(top, position.y + position.h)) return;
  // CSS floats already consume the initial indent. Never move the text
  // inside the border even when the original right inset is smaller.
  const anchor = tableAnchor({ x, y, bottom: style.outerBottom / 75, reference: 'paragraph',
    horizontal: 'column', wrap: 'right', right: Math.max(0, style.outerRight / 75 - (columnRelative ? 0 : host.indent)) });
  return anchor && { anchor, rows };
}

/** A page-relative table that clears text can use the bottom edge of a
 * column only when the reader actually painted the table there by itself. */
export function hwpBottomColumnTableAnchor(doc: HwpDocument, style: Record<string, any>,
  section: number, paragraph: number, control: number,
  position: {page: number; x: number; y: number; w: number; h: number}) {
  const paper = style.vertRelTo === 'Paper' && style.horzRelTo === 'Paper' && style.horzAlign === 'Center' &&
    style.horzOffset === 0 && style.outerLeft === style.outerRight;
  if (style.textWrap !== 'TopAndBottom' || style.treatAsChar || style.hasCaption || style.allowOverlap ||
      !style.restrictInPage || style.vertAlign !== 'Bottom' || style.pageBreak !== 0 ||
      !paper && (style.vertRelTo !== 'Page' || style.horzRelTo !== 'Page' || style.horzAlign !== 'Left')) return;
  const grid = JSON.parse(doc.getTableCellBboxes(section, paragraph, control));
  if (grid.length !== 1 || grid[0].pageIndex !== position.page || grid[0].rowSpan !== 1 || grid[0].colSpan !== 1) return;
  const page = JSON.parse(doc.getPageInfo(position.page));
  const gap = (style.vertOffset + style.outerBottom) / 75;
  const x = paper ? (page.width - position.w) / 2 : page.bodyLeft + (style.horzOffset + style.outerLeft) / 75;
  const bottom = paper ? page.height : page.height - page.marginBottom - page.marginFooter;
  if (paper && !(position.y >= page.footerArea?.y && position.y + position.h <= page.height - page.marginBottom + .2)) return;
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
  return tableAnchor({x: position.x, y: gap, bottom: 0, overlay: paper ? 'paper-bottom' : 'page-bottom', avoidText: true});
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

// A leading form can have a paragraph-relative label on the same
// paragraph as a table. The renderer may report the shape on the last
// sheet of that table. Preserve the offset from the painted title when
// both anchors independently identify the same left edge.
export function formCoverGuide(doc: HwpDocument, section: number, para: number, control: number,
  pos: InlinePosition, labelIndex?: number, origin?: InlinePosition, y?: number) {
  if (pos.page !== 0 || section !== 0 || para > 10 || pos.h <= 150) return '';
  try {
    const page = JSON.parse(doc.getPageInfo(0));
    const inset = pos.x - page.bodyLeft;
    if (!(pos.w >= (page.bodyRight - page.bodyLeft) * .9 && inset >= 0 && pos.x + pos.w <= page.bodyRight + 1)) return '';
    let label = -1, outer = 0;
    if (labelIndex !== undefined && y !== undefined && y < pos.y && origin?.type === 'shape' &&
        origin.page > pos.page && Math.abs(origin.x - pos.x) <= 3) {
      const shape = JSON.parse(doc.getShapeProperties(section, para, labelIndex));
      const grid = JSON.parse(doc.getTableProperties(section, para, control));
      if (!shape.treatAsChar && shape.vertRelTo === 'Para' && shape.vertAlign === 'Top' &&
          shape.textWrap === 'Square' && shape.horzRelTo === 'Column' && shape.vertOffset > 0 &&
          grid.vertRelTo === 'Para' && grid.vertAlign === 'Top' && grid.textWrap === 'TopAndBottom' &&
          Math.abs(pos.y - y - grid.vertOffset / 75) < .2) {
        label = y + shape.vertOffset / 75 - pos.y;
        outer = Math.max(0, grid.outerTop / 75);
      }
    }
    return ` data-hwp-cover="${inset} ${label} ${outer} ${origin?.h ?? 0}"`;
  } catch { return ''; }
}
