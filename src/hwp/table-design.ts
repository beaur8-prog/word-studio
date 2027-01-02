import { tableAnchor } from '../table-anchor-data';
import { parseFlowGrid } from '../hwp-flow-grid';
import { entities } from './cell-content';
import type { HwpDocument } from '@rhwp/core';
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';
import documentLimits from '../../electron/document-limits.json';
import { parseCellDiagonal } from '../cell-diagonals';
import { hwpBorderWidthsMillimeters as widths } from './cell-borders';

// The first paragraph can start with section and column definitions.
// Strip only that generated settings run. Text, notes and other objects
// mean this paragraph has its own inset that must not be overwritten.
function emptyCarrierPrefix(before: string) {
  const content = before.replace(/^<hp:run\b[^>]*><hp:secPr\b[^>]*>[\s\S]*?<\/hp:secPr>(?:<hp:ctrl><hp:colPr\b[^>]*\/><\/hp:ctrl>)?<\/hp:run>/, '');
  return /^<hp:run\b[^>]*>\s*$/.test(content);
}

const sides = ['left', 'right', 'top', 'bottom'];
const closest = (mm: number) => widths.reduce((best, w, i) =>
  Math.abs(mm - w) < Math.abs(mm - widths[best]) ? i : best, 0);
const types: Record<string, string> = {
  solid: 'SOLID', double: 'DOUBLE_SLIM', dashed: 'DASH', dotted: 'DOT', hidden: 'NONE', none: 'NONE',
};

/** CSSOM can combine unrelated sides into three shorthands. Record the
 * specified sides before the clipboard importer drops the border styles. */
export function recordCellStrokes(cell: HTMLTableCellElement) {
  const values = sides.map(side => {
    const css = (key: string) => cell.style.getPropertyValue('border-' + side + '-' + key);
    const color = /^rgb\((\d+),\s*(\d+),\s*(\d+)\)$/.exec(css('color'));
    const size = /^([\d.]+)(px|pt|mm|cm)$/.exec(css('width'));
    const type = types[css('style')];
    if (!type || (!size && type !== 'NONE')) return '';
    const hex = color ? color.slice(1).map(n => (+n).toString(16).padStart(2, '0')).join('') : '000000';
    const w = size ? +size[1] * (size[2] === 'mm' ? 1 : size[2] === 'cm' ? 10 : 25.4 / (size[2] === 'pt' ? 72 : 96)) : 0;
    return [w > 0 ? type : 'NONE', closest(w), hex].join(' ');
  });
  if (values.some(Boolean)) cell.dataset.exportStrokes = values.join(',');
}

function attrs(tag: string, values: Record<string, string | number>) {
  return tag.replace(/ ([\w:]+)="[^"]*"/g, (field, key) =>
    Object.hasOwn(values, key) ? ' ' + key + '="' + values[key] + '"' : field);
}
const number = (tag: string, key: string) => Number(new RegExp(' ' + key + '="(\\d+)"').exec(tag)?.[1]);
const diagonal = (tag: string, name: string) =>
  parseCellDiagonal(new RegExp(' data-cell-' + name + '="([^"]+)"').exec(tag)?.[1]);
function border(source: string, tag: string) {
  const values = / data-export-strokes="([^"]+)"/.exec(tag)?.[1].split(',') ?? [];
  for (const [i, value] of values.entries()) {
    const item = /^(SOLID|DOUBLE_SLIM|DASH|DOT|NONE) (\d+) ([a-f\d]{6})$/.exec(value);
    if (!item || widths[+item[2]] === undefined || !sides[i]) continue;
    source = source.replace(new RegExp('<hh:' + sides[i] + 'Border\\b[^>]*>'), edge =>
      attrs(edge, { type: item[1], width: widths[+item[2]] + ' mm', color: '#' + item[3].toUpperCase() }));
  }
  const down = diagonal(tag, 'tl2br'), up = diagonal(tag, 'tr2bl'), stroke = down ?? up;
  if (!stroke) return source;
  if (down) source = source.replace(/<hh:backSlash\b[^>]*>/, line => attrs(line, { type: 'CENTER' }));
  if (up) source = source.replace(/<hh:slash\b[^>]*>/, line => attrs(line, { type: 'CENTER' }));
  const pen = '<hh:diagonal type="SOLID" width="' + widths[closest(stroke.size * 25.4 / 576)] +
    ' mm" color="#' + (stroke.color === 'auto' ? '000000' : stroke.color.toUpperCase()) + '"/>';
  return source.replace(/<hh:diagonal\b[^>]*\/>/g, '').replace(/<hh:bottomBorder\b[^>]*\/>/, match => match + pen);
}

// A wide flowing grid acquires a paragraph-relative margin anchor when
// read back from Hancom. Its size alone must not turn a second save into
// independent per-page grids. Retain calibrated and wrapping anchors.
function flowAnchor(raw?:string, continued = false, measured = continued) {
  const anchor=tableAnchor(raw);
  return anchor?.reference==='paragraph' && anchor.horizontal==='margin' && !anchor.wrap &&
    (!anchor.nativeFirstFragment || continued) && (!anchor.y || measured && anchor.y > 0 && anchor.y <= 12) &&
    anchor.x*75<=32767 && anchor.bottom*75<=32767?anchor:undefined;
}

type Grid = { rows: string[][]; allow: boolean; nested: boolean; repeat: boolean; flowing: boolean;
  left: number; top: number; bottom: number; anchored: boolean; continued: boolean; measured?: boolean; skip: boolean; inlineInsets: boolean; tail?: number };
function tables(html: string) {
  const grids: Grid[] = [], stack: Grid[] = [];
  for (const [tag] of html.matchAll(/<\/?table\b[^>]*>|<t(?:h|d|r)\b[^>]*>/gi)) {
    if (tag.startsWith('</')) { stack.pop(); continue; }
    if (tag.startsWith('<table')) {
      const pixels = (field: string) => {
        const px = Number(new RegExp(field + ':\\s*(-?[\\d.]+)px').exec(tag)?.[1] ?? 0);
        return Number.isFinite(px) ? Math.max(0, Math.min(32767, Math.round(px * 75))) : 0;
      };
      const raw=/\sdata-table-anchor="([^"]+)"/.exec(tag)?.[1];
      const continued = tag.includes('data-export-flow-grid=');
      const anchor=flowAnchor(raw&&entities(raw), continued, true);
      const grid: Grid = { rows: [], allow: false, nested: stack.length > 0, repeat: false, flowing: false,
        anchored: !!anchor, continued, top: anchor ? Math.round(anchor.y * 75) : 0,
        tail: !stack.length && !raw ? Number(/\bdata-export-table-tail="(\d{1,3})"/.exec(tag)?.[1]) || undefined : undefined,
        inlineInsets: !raw && !/data-hwp-(?:table-continuation|centered-borders|native-grid)/.test(tag) &&
          (stack.length > 0 || /data-hwp-inline-table-(?:top|bottom)=/.test(tag)) &&
          /margin-bottom:\s*[\d.]+px/.test(tag),
        left: anchor?Math.round(anchor.x*75):pixels('margin-left'), bottom: anchor?Math.round(anchor.bottom*75):pixels('margin-bottom'),
        // Centered borders describe stroke ownership, not page breaks.
        // A measured, unsplit table can still span several Hancom pages.
        skip: (!!raw&&!anchor) || /data-hwp-(?:inline-table|native-grid)/.test(tag) ||
          (!continued && tag.includes('data-hwp-centered-borders=')) ||
          tag.includes('data-hwp-table-continuation=') && !tag.includes('data-export-flow-grid=') };
      grids.push(grid); stack.push(grid);
    } else {
      const grid = stack.at(-1);
      if (!grid) continue;
      if (tag.startsWith('<tr')) {
        const allow = /data-(?:word-)?row-split="allow"/.test(tag);
        // Some rows grow to fit their contents and carry an explicit
        // split policy and height instead of a grid measurement. Do not
        // lose the paragraph anchor of an otherwise measured table.
        if (tag.includes('data-hwp-grid-row=')) grid.measured = true;
        else if (grid.top && !grid.continued && !(allow && /\bheight:\s*[\d.]+px/.test(tag))) grid.skip = true;
        grid.rows.push([]);
        if (allow) grid.allow = true;
      } else {
        if (/data-cell-split="allow"/.test(tag)) grid.allow = true;
        grid.rows.at(-1)?.push(tag);
      }
    }
  }
  for (const grid of grids) {
    if (grid.top && !grid.continued && !grid.measured) grid.skip = true;
    grid.repeat = !!grid.rows[0]?.length && grid.rows[0].every(tag => tag.startsWith('<th'));
    // A DOCX round trip materializes the editor's default 18px table
    // gap. It is not an anchor for an otherwise inline, unsplittable row.
    const reserve = grid.bottom > 0 && (grid.anchored || grid.bottom !== 18 * 75);
    grid.flowing = !grid.nested && !grid.skip && (grid.allow || grid.rows.length > 1 || grid.left > 0 || reserve);
  }
  return grids;
}

/** Apply native, editable grid properties to the generated Hancom package.
 * Require a one-to-one match at every nesting level; never guess a cell from
 * text or from a flat table index after the engine changed its structure. */
export function planTableDesigns(html: string) {
  const plans = tables(html);
  return (Core: typeof HwpDocument, doc: HwpDocument, warnings: string[]) => {
    if (!plans.length) return doc;
    let size = 0;
    const files = unzipSync(doc.exportHwpx(), { filter(file) {
      if ((size += file.originalSize) > documentLimits.documentInflatedBytes) throw Error('표 서식 데이터가 너무 큽니다.');
      return true;
    } });
    let header = strFromU8(files['Contents/header.xml']);
    // Paste supplies a synthetic paragraph with a 20px indent and 160%
    // leading. A body or nested inline grid already includes those distances
    // in its measured margins. Give its empty carrier a separate paragraph
    // format, without changing Normal or any user-authored paragraph.
    const plain = /<hh:paraPr\b[^>]*\bid="0"[^>]*>[\s\S]*?<\/hh:paraPr>/.exec(header)?.[0];
    const shapeCount = Number(/<hh:paraProperties\b[^>]*\bitemCnt="(\d+)"/.exec(header)?.[1]);
    // Paste can copy the default shape to represent a page break. Only
    // accept exact copies of the two synthetic defaults, including their
    // indentation and tabs, modulo the new id and the break itself.
    const breakCarriers = new Set<number>();
    if (plans.some(plan => plan.inlineInsets && !plan.nested)) {
      const base = new Set<string>();
      const withoutId = (shape: string) => shape.replace(/\bid="\d+"/, 'id=""');
      for (const [shape] of header.matchAll(/<hh:paraPr\b[^>]*>[\s\S]*?<\/hh:paraPr>/g)) {
        const id = number(shape, 'id');
        if (id === 0 || id === 1) base.add(withoutId(shape));
        else if (shape.includes('pageBreakBefore="1"') &&
            base.has(withoutId(shape).replace('pageBreakBefore="1"', 'pageBreakBefore="0"')))
          breakCarriers.add(id);
      }
    }
    const addedCarriers: string[] = [];
    const carrierIds = new Map<string, number>();
    function inlineCarrier(leading: number, pageBreak: boolean) {
      const key = leading + '/' + Number(pageBreak);
      const existing = carrierIds.get(key);
      if (existing !== undefined) return existing;
      const id = shapeCount + addedCarriers.length;
      if (!plain || !(shapeCount > 0 && id < 65535) || !/<hh:lineSpacing\b[^>]*\btype="PERCENT"/.test(plain)) return;
      const spacing = leading > 0 ? { type:'BETWEEN_LINES', value:leading } : { type:'PERCENT', value:100 };
      if (pageBreak && !plain.includes('pageBreakBefore="0"')) return;
      const shape = pageBreak ? plain.replace('pageBreakBefore="0"', 'pageBreakBefore="1"') : plain;
      addedCarriers.push(shape.replace(/^<hh:paraPr\b[^>]*>/, tag => attrs(tag, { id }))
        .replace(/<hh:lineSpacing\b[^>]*>/g, tag => attrs(tag, spacing)));
      carrierIds.set(key, id);
      return id;
    }
    const fills = new Map<number, string>();
    for (const [item] of header.matchAll(/<hh:borderFill\b[^>]*>[\s\S]*?<\/hh:borderFill>/g))
      fills.set(number(item, 'id'), item);
    const known = new Map<string, number>(), added: string[] = [];
    let mismatched = false, sharedPen = false, keptLabel = false, next = 0;
    type Tag = { offset: number; value: string };
    type Frame = { plan: Grid; row: number; cell: number; keep?: boolean; carrier?: Tag; margin?: Tag };
    const stack: Frame[] = [];
    let host: number | undefined;
    for (const path of Object.keys(files).filter(name => /^Contents\/section\d+\.xml$/.test(name)).sort((a,b) => a.localeCompare(b, 'en', {numeric:true}))) {
      const xml = strFromU8(files[path]);
      if (!xml.includes('<hp:tbl ')) continue;
      const edits = new Map<number, string>();
      const parents: Tag[] = [];
      let depth = 0;
      for (const m of xml.matchAll(/<\/?hp:(?:tbl|tr|p)\b[^>]*>|<hp:(?:tc|pos|outMargin|subList)\b[^>]*>/g)) {
        const tag = m[0];
        if (tag.startsWith('<hp:p ')) {
          parents.push({offset:m.index!,value:tag});
          if (depth++ === 0) host = m.index;
          continue;
        }
        if (tag === '</hp:p>') { parents.pop(); depth--; continue; }
        if (tag.startsWith('<hp:tbl ')) {
          const plan = plans[next++];
          if (!plan || plan.rows.length !== number(tag, 'rowCnt') || plan.nested !== !!stack.length) {
            mismatched = true; break;
          }
          const frame: Frame = { plan, row:-1, cell:0 };
          stack.push(frame);
          const parent = parents.at(-1);
          if (plan.inlineInsets && !plan.flowing && parent &&
              ([0,1].includes(number(parent.value,'paraPrIDRef')) ||
                (!plan.nested && breakCarriers.has(number(parent.value,'paraPrIDRef')))) &&
              emptyCarrierPrefix(xml.slice(parent.offset + parent.value.length, m.index!))) {
            frame.carrier = parent;
          }
          if (plan.flowing) {
            edits.set(m.index!, attrs(tag, { pageBreak: plan.allow ? 'CELL' : 'TABLE',
              repeatHeader: Number(plan.repeat), textWrap: 'TOP_AND_BOTTOM' }));
            // An empty HTML paste carrier inherits Body's 20px left margin.
            // The actual table owns the offset. Do not touch text paragraphs.
            if (host !== undefined && depth === 1) {
              const before = xml.slice(host, m.index!);
              const open = /^<hp:p\b[^>]*>/.exec(before)?.[0];
              if (open && number(open, 'paraPrIDRef') === 1 && !/<hp:t\b|<hp:tbl\b/.test(before))
                edits.set(host, attrs(open, { paraPrIDRef: 0 }));
            }
          }
          continue;
        }
        const current = stack.at(-1);
        if (!current) continue;
        const { plan, row } = current;
        if (tag === '</hp:tbl>') {
          stack.pop();
          if (row + 1 !== plan.rows.length) mismatched = true;
          if (current.carrier && current.margin &&
              /^<\/hp:run>\s*<\/hp:p>/.test(xml.slice(m.index!+tag.length,m.index!+tag.length+64))) {
            // The printed gap also includes the line leading of an inline
            // control. Preserve authored outer margins as separate properties.
            const bottom = plan.nested ? plan.bottom : number(current.margin.value, 'bottom');
            const paraPrIDRef = inlineCarrier(Math.max(0, plan.bottom - bottom),
              breakCarriers.has(number(current.carrier.value, 'paraPrIDRef')));
            if (paraPrIDRef !== undefined) {
              edits.set(current.carrier.offset, attrs(current.carrier.value, { paraPrIDRef }));
              // Native inline tables can own trailing text on their last
              // line. Only join the exact generated space run. Preserve the
              // run itself, including its character style. No user break,
              // field, bookmark or additional paragraph may be consumed.
              if (plan.tail) {
                const start = m.index! + tag.length;
                const suffix = /^(<\/hp:run>)<\/hp:p>(<hp:p\b[^>]*>)<hp:run charPrIDRef="\d+"><hp:t>( {1,256})<\/hp:t><\/hp:run><\/hp:p>/.exec(xml.slice(start, start + 1024));
                if (suffix && suffix[3].length === plan.tail && !/\b(?:columnBreak|pageBreak)="1"/.test(suffix[2])) {
                  const close = start + suffix[1].length;
                  edits.set(close, '');
                  edits.set(close + '</hp:p>'.length, '');
                }
              }
              edits.set(current.margin.offset, attrs(current.margin.value, {
                left:plan.left, right:0, top:plan.nested ? 0 : number(current.margin.value,'top'), bottom,
              }));
            }
          }
        }
        else if (tag.startsWith('<hp:tr')) { current.row++; current.cell = 0; }
        else if (tag === '</hp:tr>') { if (plan.rows[row]?.length !== current.cell) mismatched = true; }
        else if (row < 0 && current.carrier && tag.startsWith('<hp:pos ')) {
          if (!/\btreatAsChar="1"/.test(tag)) current.carrier = undefined;
        }
        else if (row < 0 && current.carrier && tag.startsWith('<hp:outMargin ')) {
          current.margin = {offset:m.index!, value:tag};
        }
        else if (row < 0 && plan.flowing && tag.startsWith('<hp:pos '))
          edits.set(m.index!, attrs(tag, { treatAsChar: 0, flowWithText: 1, allowOverlap: 0, horzRelTo: 'COLUMN',
            vertRelTo: 'PARA', horzAlign: 'LEFT', vertAlign: 'TOP', horzOffset: plan.left, vertOffset: plan.top }));
        else if (row < 0 && plan.flowing && tag.startsWith('<hp:outMargin '))
          edits.set(m.index!, attrs(tag, { left: 0, right: 0, top: 0, bottom: plan.bottom }));
        else if (tag.startsWith('<hp:subList ') && current.keep) {
          current.keep = false;
          edits.set(m.index!, attrs(tag, {lineWrap:'KEEP'}));
          keptLabel = true;
        }
        else if (tag.startsWith('<hp:tc ')) {
          const cell = plan.rows[row]?.[current.cell++];
          const original = fills.get(number(tag, 'borderFillIDRef'));
          if (!cell || !original) { mismatched = true; break; }
          current.keep = /\bdata-word-no-wrap-dxa="[1-9]\d{0,4}"/.test(cell) && /white-space:\s*nowrap\b/.test(cell);
          const down = diagonal(cell, 'tl2br'), up = diagonal(cell, 'tr2bl');
          if (down && up && (down.color !== up.color || down.size !== up.size)) sharedPen = true;
          const item = border(original, cell);
          if (item === original) continue;
          const key = item.replace(/ id="\d+"/, '');
          let id = known.get(key);
          if (!id) {
            id = fills.size + added.length + 1;
            if (id > 65535) throw Error('한글 표 테두리 종류 한도를 초과했습니다.');
            known.set(key, id);
            added.push(item.replace(/ id="\d+"/, ' id="' + id + '"'));
          }
          edits.set(m.index!, attrs(tag, { borderFillIDRef: id }));
        }
      }
      if (edits.size) files[path] = strToU8(xml.replace(/<\/hp:p>|<hp:(?:tbl|p|tc|pos|outMargin|subList)\b[^>]*>/g,
        (tag, offset) => edits.get(offset) ?? tag).replace(/<hp:linesegarray\b[^>]*>[\s\S]*?<\/hp:linesegarray>/g, ''));
    }
    if (mismatched || stack.length || next !== plans.length) {
      warnings.push('표 구조를 정확히 대조할 수 없어 일부 표의 테두리와 쪽 나눔에 기본값을 사용했습니다.');
      return doc;
    }
    if (sharedPen) warnings.push('한글은 한 셀의 두 대각선이 한 가지 색과 굵기를 공유합니다.');
    if (addedCarriers.length) header = header.replace(/(<hh:paraProperties\b[^>]*\bitemCnt=")\d+"/,
      (_, start) => start + (shapeCount + addedCarriers.length) + '"').replace('</hh:paraProperties>', () => addedCarriers.join('') + '</hh:paraProperties>');
    if (added.length) header = header.replace(/(<hh:borderFills\b[^>]*\bitemCnt=")\d+"/,
      (_, start) => start + (fills.size + added.length) + '"').replace('</hh:borderFills>', () => added.join('') + '</hh:borderFills>');
    if (added.length || addedCarriers.length) files['Contents/header.xml'] = strToU8(header);
    if (!added.length && !addedCarriers.length && !keptLabel && !plans.some(plan => plan.flowing)) return doc;
    return new Core(zipSync(files, { level: 1 }));
  };
}

/** A printed table may contain header copies and two halves of one cell.
 * Save its unsplit rows once and let the Hancom table paginate. A genuine
 * section break, an anchor or intervening content must never be removed. */
export function captureNativeTables(wordBody = false) {
  const snapshots: HTMLTableElement[] = [];
  return {
    capture(table: HTMLTableElement) {
      const measured = table.dataset.hwpFlowGrid && parseFlowGrid(table.dataset.hwpFlowGrid);
      const continued = !!measured && !measured[7] && measured[6].some(cut => cut[3] > 0);
      // A single inline grid may split into two adjacent print fragments
      // while its original native row and nested table fit on one sheet.
      // Capture the live, unsplit DOM before the print-only split.
      const inline = !!measured && measured[7]?.[13] !== undefined && !measured[8] &&
        measured[3][0][0] === table.rows.length && table.rows.length > 1 &&
        measured[6].every(cell => cell[3] === 0);
      if (table.closest('td,th,[data-column-count],[data-document-textbox]') ||
          (table.hasAttribute('data-table-anchor') && !flowAnchor(table.dataset.tableAnchor, continued)) ||
          (!inline && table.matches('[data-hwp-inline-table-top],[data-hwp-native-grid]')) ||
          table.querySelector('[data-image-floating],[data-note-reference],[data-section-page],[data-page-break]')) return;
      const copy = table.cloneNode(true) as HTMLTableElement;
      // The measurements belong to the whole grid. Do not clone them into
      // every page or attach them to a copy of the repeating header.
      if (copy.dataset.hwpTableContinuation || continued) {
        copy.dataset.exportFlowGrid = 'true';
        delete table.dataset.hwpFlowGrid;
      }
      table.dataset.exportGrid = String(snapshots.length);
      snapshots.push(copy);
      if (inline) return;
      // Identify an automatically sized, splittable body row before the
      // paginator clones it. Header copies must never count as continuations.
      for (const [index, row] of Array.from(table.rows).entries()) {
        if (row.style.height || row.style.minHeight || row.dataset.rowSplit === 'avoid' ||
            !row.cells.length || [...row.cells].some(cell => cell.tagName === 'TH' || cell.rowSpan !== 1 ||
              cell.style.height || cell.style.minHeight || cell.querySelector(wordBody ? 'table,svg' : 'table,img,svg'))) continue;
        // The image itself is not reflowable text. Track its row for the
        // Word print comparison without imposing a fragment height on it.
        if (wordBody && row.querySelector('img')) row.dataset.exportPictureRow = String(index);
        else row.dataset.exportAutoRow = String(index);
      }
    },
    measure(layout: HTMLElement) {
      // A continuous CSS row includes the final line leading once. Hancom
      // also reserves the top/bottom margins on each piece. Passing the
      // unpaginated height as a fixed minimum can place the bottom rule
      // through the final lines. Supply the largest *single* printed piece
      // as a minimum and let the native cell grow around its editable text.
      for (const row of layout.querySelectorAll<HTMLTableRowElement>('tr[data-export-picture-row]'))
        delete row.dataset.exportPictureRow;
      const pieces = new Map<HTMLTableRowElement, { table: Element; height: number }>();
      for (const row of layout.querySelectorAll<HTMLTableRowElement>('tr[data-export-auto-row]')) {
        const table = row.closest('table');
        const source = snapshots[Number(table?.dataset.exportGrid)]?.rows[Number(row.dataset.exportAutoRow)];
        delete row.dataset.exportAutoRow;
        if (!table || !source || source.cells.length !== row.cells.length) continue;
        const height = row.getBoundingClientRect().height;
        if (!(height > 0)) continue;
        const previous = pieces.get(source);
        if (!previous) pieces.set(source, { table, height });
        else if (previous.table !== table) {
          previous.height = Math.max(previous.height, height);
          source.style.height = previous.height + 'px';
        }
      }
    },
    restore(root: HTMLElement, warnings: string[]) {
      const parts = new Map<number, HTMLTableElement[]>();
      for (const grid of root.querySelectorAll<HTMLTableElement>('table[data-export-grid]')) {
        const index = Number(grid.dataset.exportGrid);
        delete grid.dataset.exportGrid;
        if (!parts.has(index)) parts.set(index, []);
        parts.get(index)!.push(grid);
      }
      for (const [index, grids] of parts) {
        if (grids.length < 2 || !snapshots[index]) continue;
        const adjacent = grids.slice(1).every((grid, i) => {
          const marker = grid.previousElementSibling;
          return marker?.matches('div[data-page-break]') && marker.previousElementSibling === grids[i] &&
            !marker.textContent && marker.childElementCount === 0;
        });
        if (!adjacent) {
          warnings.push('구역이나 다른 본문이 사이에 있는 표는 인쇄 쪽별로 저장했습니다.');
          continue;
        }
        for (const grid of grids.slice(1)) { grid.previousElementSibling!.remove(); grid.remove(); }
        grids[0].replaceWith(snapshots[index]);
      }
      snapshots.length = 0;
    },
  };
}
