import { all, child, val, W } from './docx-format';
import { hwpSourceSpacesNamespace } from './hwp-text-advances';
import { hwpInlineTableTop, paragraphTableNamespace } from './table-anchor-data';

const mc = 'http://schemas.openxmlformats.org/markup-compatibility/2006';
const xmlns = 'http://www.w3.org/2000/xmlns/';

// In a collapsed nested grid Chromium reserves one print pixel (0.75 pt)
// even for a 0.25 or 0.375 pt rule. Word reserves the physical rule.
// Split the missing space over adjacent cells. The rule stays the same.
function halfRuleTwips(edge: Element | undefined) {
  if (val(edge, 'val') === 'nil') return 0;
  if (!['single', 'dotted'].includes(val(edge, 'val'))) return;
  const size = Number(val(edge, 'sz'));
  // w:sz uses eighths of a point. One twip is 1/20 point.
  if (size === 2 || size === 3) return Math.round((6 - size) * 20 / 16);
}

function gridPlan(table: Element, original?: number) {
  const layout = child(table, 'tblPr');
  const frame = table.parentElement?.parentElement?.parentElement;
  if (table.parentElement?.localName !== 'tc' || frame?.localName !== 'tbl' ||
      hwpInlineTableTop(frame.getAttributeNS(paragraphTableNamespace, 'inlineOuterTop')) === undefined ||
      frame.parentElement?.localName !== 'body' ||
      val(child(layout, 'tblLayout'), 'type') !== 'fixed' || child(layout, 'tblCellSpacing') || child(layout, 'tblStyle') ||
      table.getElementsByTagNameNS(W, 'tbl').length) return;
  const rows = all(table, 'tr');
  if (rows.length < 2 || rows.length > 128) return;
  const changes: [Element, number][] = [];
  let witnessed = false, base = original;
  for (const row of rows) {
    const start = changes.length;
    const pr = child(row, 'trPr'), fixed = child(pr, 'cantSplit');
    if (!fixed || val(fixed) || val(child(pr, 'trHeight'), 'hRule') !== 'atLeast' || child(pr, 'tblHeader')) return;
    for (const cell of all(row, 'tc')) {
      const props = child(cell, 'tcPr'), borders = child(props, 'tcBorders'), margins = child(props, 'tcMar');
      if (!margins && val(child(props, 'vMerge')) === 'continue') continue;
      if (!margins || !borders || child(props, 'textDirection') || val(child(props, 'tcW'), 'type') !== 'dxa') return;
      const paragraphs = all(cell, 'p');
      if (!paragraphs.length) return;
      for (const p of paragraphs) {
        if (val(child(child(p, 'pPr'), 'spacing'), 'lineRule') !== 'exact') return;
        if (p.getAttributeNS(hwpSourceSpacesNamespace, 'fixed') === '1') witnessed = true;
      }
      for (const side of ['top', 'bottom']) {
        const edge = child(margins, side), add = halfRuleTwips(child(borders, side));
        if (!edge || (side === 'top' && add === 0) || add === undefined || val(edge, 'type') !== 'dxa') return;
        const width = Number(val(edge, 'w'));
        base ??= width;
        if (base <= 0 || base > 720 || !Number.isInteger(base) || width !== base + (original ? add : 0)) return;
        if (add) changes.push([edge, original ?? width + add]);
      }
    }
    if (start === changes.length) return;
  }
  if (witnessed && base && changes.length) return { base, changes };
}

// A Word user can edit the margins directly. Never restore part of a grid
// or compensate it twice. Only a single shared, positive inset qualifies.
export function projectHwpGridInsets(body: Document) {
  for (const table of all(body, 'tbl')) {
    if (table.attributes.length) continue;
    const result = gridPlan(table);
    if (!result) continue;
    table.setAttributeNS(xmlns, 'xmlns:ws', paragraphTableNamespace);
    table.setAttributeNS(xmlns, 'xmlns:mc', mc);
    table.setAttributeNS(mc, 'mc:Ignorable', 'ws');
    table.setAttributeNS(mc, 'mc:PreserveAttributes', 'ws:innerPadding');
    table.setAttributeNS(paragraphTableNamespace, 'ws:innerPadding', String(result.base));
    for (const [edge, width] of result.changes) edge.setAttributeNS(W, 'w:w', String(width));
  }
}

export function restoreHwpGridInsets(body: Document) {
  for (const table of all(body, 'tbl')) {
    const original = table.getAttributeNS(paragraphTableNamespace, 'innerPadding');
    if (!original || !/^[1-9]\d{0,2}$/.test(original)) continue;
    const result = gridPlan(table, Number(original));
    if (result) for (const [edge, width] of result.changes) edge.setAttributeNS(W, 'w:w', String(width));
  }
}
