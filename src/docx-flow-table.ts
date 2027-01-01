import { all, W } from './docx-format';
import { hwpWrapFingerprint } from './hwp-text-advances';
import { paragraphTableNamespace as ws } from './table-anchor-data';

const mc = 'http://schemas.openxmlformats.org/markup-compatibility/2006';
const projection = 'tableProjection';
const measured = ['flowGrid', 'columnLines'];

// Word can retain ignorable attributes after a third-party edit. The
// viewer's cell measurements only describe the exact Word projection
// emitted by this save. Respect standard indentation, cell margins, row
// split policies, character/paragraph formats and text on the next read.
// Namespace prefixes, attribute order and Word session IDs don't matter.
function projectionOf(table: Element) {
  const walker = table.ownerDocument.createTreeWalker(table, NodeFilter.SHOW_ELEMENT);
  const blocks: string[] = [];
  let fragment = '';
  do {
    const item = walker.currentNode as Element;
    if (item.namespaceURI !== W || item.localName === 'proofErr') continue;
    const attrs: [string, string][] = [];
    for (const attr of item.attributes)
      if (attr.namespaceURI === W && !attr.localName.startsWith('rsid')) attrs.push([attr.localName, attr.value]);
    if (attrs.length > 1) attrs.sort(([a], [b]) => (a < b ? -1 : a > b ? 1 : 0));
    const text = /^(?:t|delText|instrText)$/.test(item.localName) ? item.textContent : '';
    fragment += JSON.stringify([item.localName, attrs, text]);
    // A multi-page table can be much larger than a paragraph. Keep
    // scratch memory bounded and never copy text into the marker.
    if (fragment.length >= 32768) {
      blocks.push(hwpWrapFingerprint(fragment));
      fragment = '';
    }
  } while (walker.nextNode());
  blocks.push(hwpWrapFingerprint(fragment));
  return '1.' + hwpWrapFingerprint(blocks.join(''));
}

export function recordTableProjections(body: Document) {
  for (const table of all(body, 'tbl')) {
    if (!measured.some((name) => table.hasAttributeNS(ws, name))) continue;
    const keep = table.getAttributeNS(mc, 'PreserveAttributes') ?? '';
    table.setAttributeNS(ws, 'ws:' + projection, projectionOf(table));
    table.setAttributeNS(mc, 'mc:PreserveAttributes', (keep + ' ws:' + projection).trim());
  }
}

export function retireChangedTableMeasurements(body: Document) {
  for (const table of all(body, 'tbl')) {
    const key = table.getAttributeNS(ws, projection);
    // Older documents have no projection. Their geometry, row and
    // content checks continue to run before any measurement is used.
    if (key === null || !measured.some((name) => table.hasAttributeNS(ws, name))) continue;
    if (/^1\.[0-9a-f]{16}$/.test(key) && key === projectionOf(table)) continue;
    for (const name of [...measured, 'continuation', 'relatedLayout', 'measuredGrid'])
      table.removeAttributeNS(ws, name);
  }
}
