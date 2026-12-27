import { compoundCellBorder } from './cell-compound-borders';
import { cellDiagonals, parseCellDiagonal } from './cell-diagonals';
import { paragraphTextAlignment } from './paragraph-text-alignment';
import { isWordNumberingTabPosition, normalizeWordNumberingTabs } from './document-tabs';
import type JSZip from 'jszip';
import { wordNumberText } from './word-numbering';
import { parseWordParagraphBottomBorder } from './word-paragraph-border';
import { parseParagraphBorderBox, type ParagraphBorderBox } from './paragraph-border-box';
import { characterScaleProperty, parseCharacterScale } from './character-scale';
import { wordLanguageTag } from './types';

export const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
export const all = (root: Element | Document, tag: string) => Array.from(root.getElementsByTagNameNS(W, tag));
export const val = (el: Element | undefined, key = 'val') => el?.getAttributeNS(W, key) ?? '';
// Reading the run and cell properties of a large converted HWP performs
// many direct lookups on the same XML nodes. Stop at the first match
// without copying every sibling into a new array for each property.
export function child(root: Element | undefined, name: string): Element | undefined {
  for (let el = root?.firstElementChild; el; el = el.nextElementSibling)
    if (el.localName === name) return el;
}
export const hex = (value: string) => /^[\da-f]{6}$/i.test(value) ? `#${value}` : '';
export function ancestor(element: Element, name: string): Element | null {
  let parent = element.parentElement;
  while (parent && parent.localName !== name) parent = parent.parentElement;
  return parent;
}
const on = (el: Element) => !['0', 'false', 'off'].includes(val(el));

// Word flattens table style regions in this order, with the cell's own
// formatting last (MS-OI29500, tblStylePr). Use the XML grid so a merged
// cell, a nested table, or a repeated header on a new page cannot shift it.
function tableStyleRegions(cell: Element, table: Element, properties: (Element | undefined)[]) {
  const row = cell.parentElement!;
  if (row.localName !== 'tr' || row.parentElement !== table) return [];
  const rows = Array.from(table.children).filter(el => el.localName === 'tr');
  const y = rows.indexOf(row), x = tableCellGridOffset(cell);
  const span = (c: Element) => Number(val(child(child(c, 'tcPr'), 'gridSpan'))) || 1;
  const columns = child(table, 'tblGrid')?.childElementCount ||
    Array.from(row.children).filter(c => c.localName === 'tc').reduce((n, c) => n + span(c), 0) +
      (Number(val(child(child(row, 'trPr'), 'gridBefore'))) || 0) + (Number(val(child(child(row, 'trPr'), 'gridAfter'))) || 0);
  const setting = (name: string) => properties.map(pr => child(pr, name)).filter(Boolean).at(-1);
  const look = child(child(row, 'tblPrEx'), 'tblLook') ?? setting('tblLook');
  const mask = parseInt(val(look), 16) || 0;
  const enabled = (name: string, flag: number) => {
    const value = val(look, name);
    return value ? ['1', 'on', 'true'].includes(value) : !!(mask & flag);
  };
  const firstRow = enabled('firstRow', 0x20), lastRow = enabled('lastRow', 0x40);
  const firstCol = enabled('firstColumn', 0x80), lastCol = enabled('lastColumn', 0x100);
  const top = firstRow && y === 0, bottom = lastRow && y === rows.length - 1;
  const left = firstCol && x === 0, right = lastCol && x + span(cell) === columns;
  const band = (pos: number, name: string) => Math.floor(pos / Math.max(1, Number(val(setting(name))) || 1)) % 2 ? 'band2' : 'band1';
  const regions: string[] = [];
  if (!enabled('noHBand', 0x200) && !top && !bottom)
    regions.push(band(y - Number(firstRow), 'tblStyleRowBandSize') + 'Horz');
  if (!enabled('noVBand', 0x400) && !left && !right)
    regions.push(band(x - Number(firstCol), 'tblStyleColBandSize') + 'Vert');
  if (left) regions.push('firstCol');
  if (right) regions.push('lastCol');
  if (top) regions.push('firstRow');
  if (bottom) regions.push('lastRow');
  if (top && left) regions.push('nwCell');
  if (top && right) regions.push('neCell');
  if (bottom && left) regions.push('swCell');
  if (bottom && right) regions.push('seCell');
  return regions;
}

/** Resolve property-by-property: direct formatting overrides character/paragraph
 * styles, basedOn ancestors, then document defaults. Paragraph-mark rPr belongs
 * to the empty paragraph/line box; it must never become a table-cell default. */
export async function docxFormat(zip: JSZip) {
  const file = zip.file('word/styles.xml');
  const styles = new DOMParser().parseFromString(file ? await file.async('string') : '<styles/>', 'application/xml');
  const byId = new Map(all(styles, 'style').map(s => [val(s, 'styleId'), s]));
  // Older Studio packages omitted wordWrap when a paragraph already
  // allowed Korean character breaks. Their table carrier styles predate
  // the explicit flag and must not change existing HWP pagination.
  const studioDefaults = byId.has('WordStudioTableGap') && byId.has('WordStudioTableAnchor');
  const normal = all(styles, 'style').find(s => val(s, 'type') === 'paragraph' && ['1', 'true', 'on'].includes(val(s, 'default')));
  const normalTable = all(styles, 'style').filter(s => val(s, 'type') === 'table' && ['1', 'true', 'on'].includes(val(s, 'default'))).at(-1);
  const defaults = all(styles, 'docDefaults')[0];
  const language = child(child(child(defaults, 'rPrDefault'), 'rPr'), 'lang');
  const wordDefaultLanguage = language?.namespaceURI === W ? {
    value: val(language), eastAsia: val(language, 'eastAsia'), bidirectional: val(language, 'bidi'),
  } : undefined;
  const numberingFile = zip.file('word/numbering.xml');
  const numberingXml = numberingFile ? new DOMParser().parseFromString(await numberingFile.async('string'), 'application/xml') : undefined;
  const counters = new Map<string, number[]>();
  const numberCache = new WeakMap<Element, { id: string; level: number; value: number; format: string; pattern: string; label: string; suffix: string; font: string; start: number } | null>();
  const themeFile = zip.file('word/theme/theme1.xml');
  const theme = themeFile ? new DOMParser().parseFromString(await themeFile.async('string'), 'application/xml') : undefined;
  const settingsFile = zip.file('word/settings.xml');
  const settings = settingsFile ? new DOMParser().parseFromString(await settingsFile.async('string'), 'application/xml') : undefined;
  const balanceWidths = settings && all(settings, 'balanceSingleByteDoubleByteWidth')[0];
  const themeLanguage = settings && val(all(settings, 'themeFontLang')[0], 'eastAsia');
  const borderColorMapping = settings && all(settings, 'clrSchemeMapping')[0];
  const themeColors = theme?.getElementsByTagNameNS('*', 'clrScheme')[0];
  function paragraphBorderColor(border: Element) {
    const themeColor = val(border, 'themeColor'), fallback = val(border, 'color');
    // Word writes the resolved RGB alongside tint/shade. With a transformed
    // theme color and no usable fallback, keep the unsupported color out.
    if (themeColor && (val(border, 'themeTint') || val(border, 'themeShade')))
      return hex(fallback) ? fallback : null;
    const aliases: Record<string, string> = {
      dark1: 'dk1', dark2: 'dk2', light1: 'lt1', light2: 'lt2', text1: 'dk1', text2: 'dk2',
      background1: 'lt1', background2: 'lt2', hyperlink: 'hlink', followedHyperlink: 'folHlink',
    };
    const mappedKeys: Record<string, string> = {
      text1: 't1', text2: 't2', background1: 'bg1', background2: 'bg2',
      hyperlink: 'hyperlink', followedHyperlink: 'followedHyperlink',
    };
    const mapped = val(borderColorMapping, mappedKeys[themeColor] || themeColor) || themeColor;
    const value = child(themeColors, aliases[mapped] || mapped)?.firstElementChild;
    return [value?.getAttribute('val'), value?.getAttribute('lastClr'), fallback]
      .find(color => color && hex(color)) || (fallback === 'auto' ? fallback : undefined);
  }
  function paragraphBorderLine(side: Element | undefined) {
    if (!side) return null;
    const style = val(side);
    if (style === 'none' || style === 'nil') return { style } as const;
    if (style !== 'single' || ['shadow', 'frame'].some(flag => !['', 'false', '0', 'off'].includes(val(side, flag)))) return null;
    const rawSize = val(side, 'sz').trim();
    const rawSpace = side.getAttributeNS(W, 'space')?.trim();
    if (!/^\+?\d+$/.test(rawSize) || (rawSpace !== undefined && !/^\+?\d+$/.test(rawSpace))) return null;
    const color = paragraphBorderColor(side);
    if (color === null) return null;
    return parseWordParagraphBottomBorder(JSON.stringify({ style, size: Number(rawSize),
      ...(rawSpace !== undefined ? { space: Number(rawSpace) } : {}), ...(color ? { color } : {}) }));
  }
  function themeFont(value: string, language: string) {
    const group = theme?.getElementsByTagNameNS('*', value.startsWith('major') ? 'majorFont' : 'minorFont')[0];
    if (!group || !/^(major|minor)(Ascii|HAnsi|EastAsia|Bidi)$/.test(value)) return '';
    const type = value.endsWith('EastAsia') ? 'ea' : value.endsWith('Bidi') ? 'cs' : 'latin';
    const direct = child(group, type)?.getAttribute('typeface');
    if (direct) return direct;
    const script = /^ko/i.test(language) ? 'Hang' : /^ja/i.test(language) ? 'Jpan'
      : /^zh-(TW|HK|MO|Hant)/i.test(language) ? 'Hant' : /^zh/i.test(language) ? 'Hans' : '';
    return Array.from(group.children).find(el => el.localName === 'font' && el.getAttribute('script') === script)?.getAttribute('typeface') || '';
  }
  function chain(id: string, seen = new Set<string>()): Element[] {
    if (seen.has(id) || seen.size > 30) return [];
    seen.add(id);
    const style = byId.get(id);
    return style ? [...chain(val(child(style, 'basedOn')), seen), style] : [];
  }
  function paragraphStyles(p: Element) {
    return chain(val(child(child(p, 'pPr'), 'pStyle')) || val(normal, 'styleId'));
  }
  const tableStyles = new WeakMap<Element, {
    layers: Element[];
    properties: (Element | undefined)[];
    paragraphs: (Element | undefined)[];
    regions: Map<string, Element[]>;
  }>();
  function tableStyle(table: Element) {
    const cached = tableStyles.get(table);
    if (cached) return cached;
    const direct = child(table, 'tblPr');
    const layers = chain(val(child(direct, 'tblStyle')) || val(normalTable, 'styleId'));
    const regions = new Map<string, Element[]>();
    function add(key: string, source: Element) {
      if (!child(source, 'rPr') && !child(child(source, 'tcPr'), 'shd')) return;
      const list = regions.get(key) ?? [];
      list.push(source);
      regions.set(key, list);
    }
    for (const layer of layers) {
      add('wholeTable', layer);
      for (const entry of layer.children)
        if (entry.namespaceURI === W && entry.localName === 'tblStylePr') add(val(entry, 'type'), entry);
    }
    const style = { layers, properties: layers.map(s => child(s, 'tblPr')),
      paragraphs: layers.map(s => child(s, 'pPr')), regions };
    tableStyles.set(table, style);
    return style;
  }

  type CellStyle = { runs: Element[]; shading?: Element };
  const cellStyles = new WeakMap<Element, CellStyle>();
  function cellStyle(cell: Element): CellStyle {
    const cached = cellStyles.get(cell);
    if (cached) return cached;
    const result: CellStyle = { runs: [] };
    const table = ancestor(cell, 'tbl');
    if (table) {
      const { regions, properties } = tableStyle(table);
      const keys = regions.size && (regions.size > 1 || !regions.has('wholeTable')) ?
        tableStyleRegions(cell, table, [...properties, child(table, 'tblPr')]) : [];
      for (const key of ['wholeTable', ...keys]) for (const part of regions.get(key) ?? []) {
        result.shading = child(child(part, 'tcPr'), 'shd') ?? result.shading;
        const run = child(part, 'rPr');
        if (run) result.runs.push(run);
      }
    }
    cellStyles.set(cell, result);
    return result;
  }

  function paragraphCell(p: Element) {
    // A textbox is a separate story. A nested table uses its own style.
    for (let parent = p.parentElement; parent; parent = parent.parentElement) {
      if (parent.localName === 'txbxContent') break;
      if (parent.localName === 'tc') return parent;
    }
    return null;
  }
  function tableParagraphProperties(p: Element) {
    const cell = paragraphCell(p);
    const table = cell && ancestor(cell, 'tbl');
    return table ? tableStyle(table).paragraphs : [];
  }
  function paragraphProperties(p: Element) {
    return [child(child(defaults, 'pPrDefault'), 'pPr'), ...tableParagraphProperties(p),
      ...paragraphStyles(p).map(s => child(s, 'pPr')), child(numberingLevel(p).definition, 'pPr'), child(p, 'pPr')];
  }
  function partialParagraphBorder(p: Element) {
    if (p.namespaceURI !== W || p.localName !== 'p') return;
    const direct = child(p, 'pPr');
    const border = child(direct, 'pBdr');
    if (border?.namespaceURI !== W) return;
    const sides = new Map<string, Element>();
    for (const side of border.children) {
      if (side.namespaceURI !== W || !['top', 'left', 'right', 'bottom'].includes(side.localName) || sides.has(side.localName) ||
          [...side.attributes].some(attr => attr.namespaceURI !== W || !['val', 'sz', 'space', 'color'].includes(attr.localName))) return;
      sides.set(side.localName, side);
    }
    const top = sides.has('top'), bottom = sides.has('bottom');
    if (top && bottom) return;
    const left = paragraphBorderLine(sides.get('left')), right = paragraphBorderLine(sides.get('right'));
    if (left?.style !== 'single' || right?.style !== 'single' || left.size !== right.size || left.color !== right.color) return;
    if (top || bottom) {
      const cap = paragraphBorderLine(sides.get(top ? 'top' : 'bottom'));
      if (cap?.style !== 'single' || cap.size !== left.size || cap.color !== left.color || (cap.space ?? 0) !== 0) return;
    }
    // Only ordinary text in direct body paragraphs can share these bounds.
    if (![...p.children].every(element => element.namespaceURI === W && (element.localName === 'pPr' ||
        element.localName === 'r' && [...element.children].every(run => run.namespaceURI === W && ['rPr', 't'].includes(run.localName)))) ||
        !all(p, 't').some(text => text.textContent?.trim()) || all(p, 't').some(text => /[\r\n\t]/.test(text.textContent ?? ''))) return;
    const margins = [0, 0], spacing = [0, 0];
    for (const props of paragraphProperties(p)) {
      if ((props !== direct && child(props, 'pBdr')) || ['sectPr', 'framePr', 'numPr'].some(name => child(props, name)) ||
          ['pageBreakBefore', 'mirrorIndents', 'bidi'].some(name => { const option = child(props, name); return option && on(option); })) return;
      const indent = child(props, 'ind');
      if ([...indent?.attributes ?? []].some(attr => /^(?:left|right|start|end)Chars$/.test(attr.localName))) return;
      for (const [index, [alternate, physical]] of [['start', 'left'], ['end', 'right']].entries()) {
        const value = val(indent, alternate) || val(indent, physical);
        if (value === '') continue;
        if (!/^\+?\d+$/.test(value) || !Number.isSafeInteger(Number(value))) return;
        margins[index] = Number(value);
      }
      const vertical = child(props, 'spacing');
      if (['beforeLines', 'afterLines', 'beforeAutospacing', 'afterAutospacing'].some(name => val(vertical, name))) return;
      for (const [index, name] of ['before', 'after'].entries()) {
        const value = val(vertical, name);
        if (value !== '') spacing[index] = Number(value);
      }
    }
    // The existing box painter does not draw through inter-paragraph spacing.
    if (spacing.some(value => value !== 0)) return;
    const box = parseParagraphBorderBox(JSON.stringify({ size: left.size, color: left.color ?? 'auto',
      leftSpace: left.space ?? 0, rightSpace: right.space ?? 0 }));
    return box ? { box, geometry: JSON.stringify([box, margins]), position: top ? 'open' : bottom ? 'close' : 'middle' } : undefined;
  }
  function numberingLevel(p: Element, selectedLevel?: number) {
    let id = '', level = 0;
    for (const props of [...paragraphStyles(p).map(s => child(s, 'pPr')), child(p, 'pPr')]) {
      const num = child(props, 'numPr');
      if (child(num, 'numId')) id = val(child(num, 'numId'));
      if (child(num, 'ilvl')) level = Number(val(child(num, 'ilvl'))) || 0;
    }
    if (selectedLevel !== undefined) level = selectedLevel;
    const num = numberingXml && all(numberingXml, 'num').find(n => val(n, 'numId') === id);
    const abstract = numberingXml && all(numberingXml, 'abstractNum').find(n => val(n, 'abstractNumId') === val(child(num || undefined, 'abstractNumId')));
    const override = num && Array.from(num.children).find(n => n.localName === 'lvlOverride' && Number(val(n, 'ilvl')) === level);
    const definition = child(override, 'lvl') || abstract && Array.from(abstract.children).find(n => n.localName === 'lvl' && Number(val(n, 'ilvl')) === level);
    return { id, level, definition, start: Number(val(child(override, 'startOverride')) || val(child(definition, 'start'))) || 1 };
  }
  function runLayers(p: Element, run?: Element) {
    const cell = paragraphCell(p);
    return [child(child(defaults, 'rPrDefault'), 'rPr'), ...(cell ? cellStyle(cell).runs : []),
      ...paragraphStyles(p).map(s => child(s, 'rPr')),
      ...(run ? chain(val(child(child(run, 'rPr'), 'rStyle'))).map(s => child(s, 'rPr')) : []),
      run ? child(run, 'rPr') : undefined];
  }
  function runCss(layers: (Element | undefined)[], script: 'ascii' | 'eastAsia' = 'ascii') {
    const style = document.createElement('span').style;
    // With no size anywhere in the hierarchy, use Word's consumer fallback.
    // Authored document/style/run sizes below retain their normal precedence.
    style.fontSize = '10pt'; style.color = '#000000';
    const resolved: Record<string, string> = {};
    let language = themeLanguage || '';
    let underline = '', strike = '', decorationStyle = '';
    for (const props of layers) {
      if (!props) continue;
      language = val(child(props, 'lang'), 'eastAsia') || language;
      const fonts = child(props, 'rFonts');
      for (const key of ['ascii', 'hAnsi', 'eastAsia', 'cs']) {
        const family = themeFont(val(fonts, `${key}Theme`), language) || val(fonts, key);
        if (family) resolved[key] = family;
      }
      const size = Number(val(child(props, 'sz')));
      if (size > 0) style.fontSize = `${size / 2}pt`;
      const color = child(props, 'color');
      if (color) {
        const scheme = theme?.getElementsByTagNameNS('*', 'clrScheme')[0];
        const aliases: Record<string, string> = { dark1: 'dk1', dark2: 'dk2', light1: 'lt1', light2: 'lt2', text1: 'dk1', text2: 'dk2', background1: 'lt1', background2: 'lt2', hyperlink: 'hlink', followedHyperlink: 'folHlink' };
        const key = val(color, 'themeColor');
        const slot = child(scheme, aliases[key] || key)?.firstElementChild;
        let resolved = hex(slot?.getAttribute('val') || slot?.getAttribute('lastClr') || '') || hex(val(color)) || '#000000';
        for (const [attribute, tint] of [['themeTint', true], ['themeShade', false]] as const) {
          const amount = val(color, attribute);
          if (/^[\da-f]{2}$/i.test(amount)) resolved = '#' + [1, 3, 5].map(i => {
            const component = parseInt(resolved.slice(i, i + 2), 16), ratio = parseInt(amount, 16) / 255;
            return Math.round(tint ? component + (255 - component) * (1 - ratio) : component * ratio).toString(16).padStart(2, '0');
          }).join('');
        }
        style.color = resolved;
      }
      const spacing = child(props, 'spacing');
      // Word's legacy fullwidth balancing applies tracking twice to CJK
      // characters. Flatten the compatibility setting into run formatting.
      if (spacing) style.letterSpacing = `${Number(val(spacing)) / 20 *
        (script === 'eastAsia' && balanceWidths && on(balanceWidths) ? 2 : 1)}pt`;
      const scale = parseCharacterScale(val(child(props, 'w')));
      if (scale !== null) style.setProperty(characterScaleProperty, String(scale));
      for (const [tag, property, enabled, disabled] of [
        ['b', 'font-weight', 'bold', '400'], ['i', 'font-style', 'italic', 'normal'],
      ]) {
        const setting = child(props, tag);
        // Tiptap's bold parser clears an inherited mark for numeric 400.
        // CSS normal alone can leave a surrounding heading/strong mark active.
        if (setting) style.setProperty(property, on(setting) ? enabled : disabled);
      }
      const u = child(props, 'u');
      if (u) { underline = ['none', '0', 'false'].includes(val(u)) ? '' : 'underline'; decorationStyle = val(u) === 'double' ? 'double' : val(u) === 'dotted' ? 'dotted' : /dash/i.test(val(u)) ? 'dashed' : 'solid'; }
      for (const tag of ['strike', 'dstrike']) {
        const setting = child(props, tag);
        if (setting) { strike = on(setting) ? 'line-through' : ''; if (tag === 'dstrike' && on(setting)) decorationStyle = 'double'; }
      }
      if (u || child(props, 'strike') || child(props, 'dstrike')) {
        style.textDecoration = [underline, strike].filter(Boolean).join(' ') || 'none';
        style.textDecorationStyle = decorationStyle || 'solid';
      }
      const vertical = child(props, 'vertAlign');
      if (vertical) style.verticalAlign = val(vertical) === 'superscript' ? 'super' : val(vertical) === 'subscript' ? 'sub' : 'baseline';
      const caps = child(props, 'caps'), smallCaps = child(props, 'smallCaps');
      if (caps) style.textTransform = on(caps) ? 'uppercase' : 'none';
      if (smallCaps) style.fontVariantCaps = on(smallCaps) ? 'small-caps' : 'normal';
      const highlight = val(child(props, 'highlight'));
      if (highlight) style.backgroundColor = highlight === 'none' ? 'transparent' : highlight;
      const shading = hex(val(child(props, 'shd'), 'fill'));
      if (shading) style.backgroundColor = shading;
    }
    const family = resolved[script] || resolved.ascii || resolved.hAnsi || resolved.eastAsia;
    if (family) {
      style.fontFamily = family;
      // Preserve valid font lists. A literal OOXML font name may contain
      // a numeric segment that CSS only accepts in a quoted string.
      if (!style.fontFamily) {
        const escaped = family.replace(/["\\\n\r\f]/g, character => `\\${character.charCodeAt(0).toString(16)} `);
        style.fontFamily = `"${escaped}"`;
      }
    }
    if (style.getPropertyValue(characterScaleProperty) === '100') style.removeProperty(characterScaleProperty);
    return style.cssText;
  }
  return {
    wordDefaultLanguage: wordDefaultLanguage && Object.values(wordDefaultLanguage).some(wordLanguageTag) ? {
      value: wordLanguageTag(wordDefaultLanguage.value) ? wordDefaultLanguage.value : undefined,
      eastAsia: wordLanguageTag(wordDefaultLanguage.eastAsia) ? wordDefaultLanguage.eastAsia : undefined,
      bidirectional: wordLanguageTag(wordDefaultLanguage.bidirectional) ? wordDefaultLanguage.bidirectional : undefined,
    } : undefined,
    paragraphStyle(p: Element) {
      return val(child(child(p, 'pPr'), 'pStyle')) || val(normal, 'styleId') || 'Normal';
    },
    paragraphStyleName(p: Element) {
      const id = val(child(child(p, 'pPr'), 'pStyle')) || val(normal, 'styleId') || 'Normal';
      return val(child(byId.get(id), 'name')) || id;
    },
    textAlignment(p: Element): string | null {
      let result: string | null = null;
      for (const props of paragraphProperties(p)) {
        const setting = child(props, 'textAlignment');
        if (setting) result = paragraphTextAlignment(val(setting));
      }
      return result;
    },
    plainTableOffset(p: Element) {
      const direct = child(p, 'pPr'), style = byId.get(val(child(direct, 'pStyle'))), spacing = child(direct, 'spacing');
      const before = Number(val(spacing, 'before')), line = Number(val(spacing, 'line'));
      const smallMark = (run: Element | undefined) => Array.from(run?.children || []).every(el =>
        el.namespaceURI === W && ['sz', 'szCs'].includes(el.localName) && val(el) === '2');
      return !!style && before > 0 && Number.isSafeInteger(before) && line > 0 && Number.isSafeInteger(line) &&
        Number(val(spacing, 'after')) === 0 && Array.from(spacing?.attributes || []).every(attr =>
          attr.namespaceURI === W && ['before', 'after', 'line', 'lineRule'].includes(attr.localName)) &&
        paragraphProperties(p).every(props => Array.from(props?.children || []).every(el =>
        el.namespaceURI === W && ['pStyle', 'spacing', 'rPr'].includes(el.localName))) &&
        smallMark(child(direct, 'rPr')) && chain(val(style, 'styleId')).every(layer => smallMark(child(layer, 'rPr')));
    },
    contextualSpacing(p: Element): boolean | null {
      let enabled: boolean | null = null;
      for (const props of paragraphProperties(p)) {
        const setting = child(props, 'contextualSpacing');
        if (setting) enabled = on(setting);
      }
      return enabled;
    },
    paragraphBorders(p: Element) {
      if (p.parentElement?.localName !== 'body') return {};
      // Resolve each side. Direct formatting for one edge still inherits the
      // other edges from a style or the document defaults.
      const sides = new Map<string, Element>();
      for (const properties of paragraphProperties(p)) {
        const border = child(properties, 'pBdr');
        if (border) for (const side of border.children) if (side.namespaceURI === W) sides.set(side.localName, side);
      }
      const read = (edge: string) => paragraphBorderLine(sides.get(edge));
      const bottom = read('bottom');
      if (!bottom) return {};
      if (sides.size === 1) return { bottom };
      const opposite = sides.size === 2 && read('top');
      if (opposite && opposite.style === 'single' && bottom.style === 'single' &&
          opposite.size === bottom.size && (opposite.space ?? 0) === (bottom.space ?? 0) &&
          (opposite.color ?? 'auto') === (bottom.color ?? 'auto'))
        return { bottom: { ...bottom, paired: true as const } };
      if (bottom.style !== 'single' || (bottom.space ?? 0) ||
          [...sides.keys()].some(edge => !['top', 'left', 'bottom', 'right', 'between'].includes(edge)) ||
          (sides.has('between') && !['none', 'nil'].includes(val(sides.get('between'))))) return {};
      const top = read('top'), left = read('left'), right = read('right');
      if (top?.style !== 'single' || left?.style !== 'single' || right?.style !== 'single' || (top.space ?? 0) ||
          [top, left, right].some(edge => edge.size !== bottom.size || (edge.color ?? 'auto') !== (bottom.color ?? 'auto'))) return {};
      const box = parseParagraphBorderBox(JSON.stringify({ size: bottom.size, color: bottom.color ?? 'auto',
        leftSpace: left.space ?? 0, rightSpace: right.space ?? 0 }));
      return box ? { box } : {};
    },
    connectedBodyBorders(document: Document) {
      const children = [...(all(document, 'body')[0]?.children ?? [])];
      const parts = children.map(partialParagraphBorder);
      const boxes = new WeakMap<Element, ParagraphBorderBox>();
      const hasBorder = (p: Element | undefined) => p?.namespaceURI === W && p.localName === 'p' &&
        paragraphProperties(p).some(props => child(props, 'pBdr'));
      for (let i = 0; i < parts.length; i++) {
        const start = parts[i];
        if (start?.position !== 'open') continue;
        let end = i + 1;
        while (parts[end]?.position === 'middle' && parts[end]?.geometry === start.geometry) end++;
        const close = parts[end];
        if (close?.position !== 'close' || close.geometry !== start.geometry) continue;
        // An already bordered adjacent paragraph could fuse two separately
        // drawn outlines when represented by the same continuous box model.
        if (!hasBorder(children[i - 1]) && !hasBorder(children[end + 1])) {
          for (let index = i; index <= end; index++) boxes.set(children[index], start.box);
        }
        i = end;
      }
      return boxes;
    },
    headingMarks(p: Element) {
      // Typing defaults belong to the source paragraph style/mark, separately
      // from the actual text runs and their explicit formatting overrides.
      const style = document.createElement('span').style;
      style.cssText = runCss([...runLayers(p), child(child(p, 'pPr'), 'rPr')]);
      return JSON.stringify({ bold: style.fontWeight === 'bold' || Number(style.fontWeight) >= 600,
        italic: style.fontStyle === 'italic' || style.fontStyle === 'oblique',
        underline: style.textDecorationLine.includes('underline'), strike: style.textDecorationLine.includes('line-through') });
    },
    numbering(p: Element) {
      if (numberCache.has(p)) return numberCache.get(p);
      const { id, level, definition, start } = numberingLevel(p);
      if (!id || id === '0' || !definition) { numberCache.set(p, null); return null; }
      const values = counters.get(id) || [];
      values[level] = values[level] === undefined ? start : values[level] + 1;
      values.length = level + 1; counters.set(id, values);
      const format = val(child(definition, 'numFmt')) || 'decimal';
      const pattern = val(child(definition, 'lvlText')) || `%${level + 1}.`;
      const suffix = val(child(definition, 'suff'));
      const fonts = child(child(definition, 'rPr'), 'rFonts');
      const font = themeFont(val(fonts, 'asciiTheme'), themeLanguage || '') || val(fonts, 'ascii') ||
        themeFont(val(fonts, 'hAnsiTheme'), themeLanguage || '') || val(fonts, 'hAnsi') || val(fonts, 'eastAsia');
      const info = { id, level, value: values[level], start, format, pattern, font, suffix: ['space', 'nothing'].includes(suffix) ? suffix : 'tab',
        label: pattern.replace(/%([1-9])/g, (_, n) => {
          const ancestor = numberingLevel(p, Number(n) - 1);
          return wordNumberText(values[Number(n) - 1] ?? ancestor.start, val(child(ancestor.definition, 'numFmt')) || format);
        }) };
      numberCache.set(p, info); return info;
    },
    cell(cell: HTMLElement, source: Element) {
      const table = ancestor(source, 'tbl')!;
      decorateCell(cell, source, tableStyle(table).properties, cellStyle(source).shading, themeColors);
    },
    tableRowSplit(table: Element): 'allow' | 'avoid' | null {
      const { layers } = tableStyle(table);
      // Conditional row styles need their own applicability/precedence pass.
      // Keep the previous atomic fallback until that policy is resolved;
      // direct cantSplit still takes precedence in the importer.
      if (layers.some(style => Array.from(style.children).some(part => part.localName === 'tblStylePr' && child(child(part, 'trPr'), 'cantSplit')))) return null;
      let policy: 'allow' | 'avoid' = 'allow';
      for (const style of layers) {
        const setting = child(child(style, 'trPr'), 'cantSplit');
        if (setting) policy = on(setting) ? 'avoid' : 'allow';
      }
      return policy;
    },
    tableLayout(table: Element): 'fixed' | 'autofit' {
      const direct = child(table, 'tblPr');
      const layers = tableStyle(table).properties;
      let layout: 'fixed' | 'autofit' = 'autofit';
      for (const props of [...layers, direct]) {
        const value = val(child(props, 'tblLayout'), 'type');
        if (value === 'fixed' || value === 'autofit') layout = value;
      }
      return layout;
    },
    autoSpacing(p: Element) {
      // Resolve each standard property independently, including explicit false.
      const result = { de: true, dn: true };
      for (const props of paragraphProperties(p)) {
        const de = child(props, 'autoSpaceDE'), dn = child(props, 'autoSpaceDN');
        if (de) result.de = on(de);
        if (dn) result.dn = on(dn);
      }
      return result;
    },
    outlineLevel(p: Element) {
      let level: number | null = null;
      for (const props of paragraphProperties(p)) {
        const value = val(child(props, 'outlineLvl'));
        if (/^[0-9]$/.test(value)) level = Number(value);
      }
      return level;
    },
    paragraphKeeps(p: Element) {
      const result: { next: boolean | null; lines: boolean | null } = { next: null, lines: null };
      for (const props of paragraphProperties(p)) {
        const next = child(props, 'keepNext'), lines = child(props, 'keepLines');
        if (next) result.next = on(next);
        if (lines) result.lines = on(lines);
      }
      return result;
    },
    lineRule(p: Element) {
      let rule = 'auto';
      for (const props of paragraphProperties(p)) {
        const spacing = child(props, 'spacing');
        if (val(spacing, 'line')) rule = val(spacing, 'lineRule') || 'auto';
      }
      return rule;
    },
    run(run: Element, script: 'ascii' | 'eastAsia' = 'ascii') { return runCss(runLayers(ancestor(run, 'p')!, run), script); },
    tabs(p: Element) {
      const stops = new Map<number, { type: string; leader: string }>();
      for (const props of paragraphProperties(p)) {
        for (const tab of Array.from(child(props, 'tabs')?.children ?? [])) {
          const sourcePosition = val(tab, 'pos').trim(), type = val(tab);
          const position = Number(sourcePosition);
          if (!sourcePosition || !Number.isFinite(position)) continue;
          // A tab stop of either kind can replace or clear a lower-layer stop.
          if (type === 'clear') stops.delete(position);
          else if (['left', 'right', 'center', 'decimal'].includes(type) ||
            (type === 'num' && /^[+-]?\d+$/.test(sourcePosition) && isWordNumberingTabPosition(position)))
            stops.set(position, { type, leader: val(tab, 'leader') });
        }
      }
      const ordinary = [], numbering = [];
      for (const [position, stop] of stops) {
        if (stop.type === 'num') numbering.push(position);
        else ordinary.push({ position: position / 15, ...stop });
      }
      return { ordinary, numbering: normalizeWordNumberingTabs(numbering) };
    },
    paragraph(p: Element) {
      const style = document.createElement('p').style;
      const empty = !all(p, 't').some(t => t.textContent);
      const paragraphMark = child(child(p, 'pPr'), 'rPr');
      style.cssText = runCss([...runLayers(p), ...(empty ? [paragraphMark] : [])]);
      // Keep the paragraph mark's color when a heading is emptied and retyped.
      // Actual runs still resolve their own colors; an unused mark font/size
      // must not enlarge the nonempty paragraph's line strut.
      if (!empty && child(paragraphMark, 'color')) {
        const markStyle = document.createElement('span').style;
        markStyle.cssText = runCss([...runLayers(p), paragraphMark]);
        style.color = markStyle.color;
      }
      // A non-empty paragraph's line strut follows its text. An unused style
      // font (often a missing legacy font) must not enlarge every line box.
      if (!empty) {
        let largest = 0;
        for (const run of all(p, 'r').filter(r => all(r, 't').some(t => t.textContent))) {
          const actual = document.createElement('span').style;
          actual.cssText = runCss(runLayers(p, run), /[\u1100-\u11ff\u2e80-\ua4cf\uac00-\ud7af]/u.test(run.textContent || '') ? 'eastAsia' : 'ascii');
          const size = parseFloat(actual.fontSize);
          if (size > largest) { largest = size; style.fontSize = actual.fontSize; style.fontFamily = actual.fontFamily; }
        }
      }
      style.marginTop = '0px'; style.marginBottom = '0px'; style.lineHeight = 'normal';
      // In the absence of w:wordWrap Word keeps Korean words together.
      // Leave Latin and other East Asian line-breaking policies untouched.
      const korean = !empty && /[가-힣]/u.test(p.textContent ?? '');
      if (korean && !studioDefaults) style.wordBreak = 'keep-all';
      style.widows = '2'; style.orphans = '2';
      for (const props of paragraphProperties(p)) {
        if (!props) continue;
        const wrap = child(props, 'wordWrap');
        if (wrap?.namespaceURI === W) style.wordBreak = on(wrap) ? 'keep-all' : 'normal';
        const widow = child(props, 'widowControl');
        if (widow) { style.widows = on(widow) ? '2' : '1'; style.orphans = style.widows; }
        const alignment = val(child(props, 'jc'));
        if (['left', 'right', 'center', 'both', 'distribute'].includes(alignment)) style.textAlign = ['both', 'distribute'].includes(alignment) ? 'justify' : alignment;
        const spacing = child(props, 'spacing');
        for (const [attr, property] of [['before', 'margin-top'], ['after', 'margin-bottom']]) {
          if (val(spacing, attr) !== '') style.setProperty(property, `${Number(val(spacing, attr)) / 15}px`);
        }
        const line = Number(val(spacing, 'line')), rule = val(spacing, 'lineRule');
        if (line > 0) style.lineHeight = !rule || rule === 'auto' ? String(line / 240) : `${line / 20}pt`;
        const indent = child(props, 'ind');
        for (const [attr, alternate, property] of [['left', 'start', 'margin-left'], ['right', 'end', 'margin-right']]) {
          const value = val(indent, alternate) || val(indent, attr);
          if (value !== '') style.setProperty(property, `${Number(value) / 15}px`);
        }
        if (val(indent, 'hanging')) style.textIndent = `${-Number(val(indent, 'hanging')) / 15}px`;
        else if (val(indent, 'firstLine')) style.textIndent = `${Number(val(indent, 'firstLine')) / 15}px`;
      }
      return style.cssText;
    },
  };
}

/** Source grid position includes omitted leading columns and merge continuation
 * cells, which are no longer separate cells in the HTML row. */
export function tableCellGridOffset(source: Element): number {
  const row = source.parentElement!, cells = Array.from(row.children).filter(el => el.localName === 'tc');
  return cells.slice(0, cells.indexOf(source)).reduce((n, cell) => n + (Number(val(child(child(cell, 'tcPr'), 'gridSpan'))) || 1),
    Number(val(child(child(row, 'trPr'), 'gridBefore'))) || 0);
}

export function decorateCell(cell: HTMLElement, source: Element, tableLayers: (Element | undefined)[] = [],
  styleShading?: Element, themeColors?: Element) {
  const props = child(source, 'tcPr');
  const noWrap = child(props, 'noWrap');
  if (noWrap && !['0', 'false', 'off'].includes(val(noWrap))) cell.style.whiteSpace = 'nowrap';
  const table = ancestor(source, 'tbl')!, tableProps = child(table, 'tblPr');
  const inherited = (group: string, side: string) => [...tableLayers, tableProps].map(p => child(child(p, group), side)).filter(Boolean).at(-1);
  const row = source.parentElement!;
  const rows = Array.from(table.children).filter(el => el.localName === 'tr');
  const rowIndex = rows.indexOf(row);
  const grid = Array.from(child(table, 'tblGrid')?.children ?? []).map(col => Number(val(col, 'w')) / 15);
  const span = (c: Element) => Number(val(child(child(c, 'tcPr'), 'gridSpan'))) || 1;
  const offset = tableCellGridOffset(source);
  const widths = grid.slice(offset, offset + span(source));
  if (widths.length === span(source) && widths.every(n => n > 0)) cell.setAttribute('colwidth', widths.map(n => Math.max(1, Math.round(n))).join(','));
  // An explicit clear/auto or nil cancels inherited shading. Word stores
  // the resolved RGB for transformed theme fills alongside the theme slot.
  const shading = child(props, 'shd') ?? styleShading;
  let fill = hex(val(shading, 'fill'));
  const themeFill = val(shading, 'themeFill');
  if (themeFill && !val(shading, 'themeFillTint') && !val(shading, 'themeFillShade')) {
    const slot = child(themeColors, themeFill)?.firstElementChild;
    fill = hex(slot?.getAttribute('val') || '') || hex(slot?.getAttribute('lastClr') || '') || fill;
  }
  if (val(shading) === 'nil') fill = '';
  const percentage = val(shading).match(/^pct(\d+(?:\.\d+)?)$/);
  if (percentage) {
    const foreground = hex(val(shading, 'color')) || '#000000', background = fill || '#ffffff';
    const ratio = Math.min(100, Number(percentage[1])) / 100;
    fill = '#' + [1, 3, 5].map(i => Math.round(parseInt(foreground.slice(i, i + 2), 16) * ratio +
      parseInt(background.slice(i, i + 2), 16) * (1 - ratio)).toString(16).padStart(2, '0')).join('');
  }
  cell.style.backgroundColor = fill || 'transparent';
  const vertical = val(child(props, 'vAlign'));
  cell.style.verticalAlign = vertical === 'center' ? 'middle' : vertical === 'bottom' ? 'bottom' : 'top';
  const borders = child(props, 'tcBorders');
  for (const {edge, attribute} of cellDiagonals) {
    const line = child(borders, edge);
    const value = val(line, 'sz') + ' ' + (val(line, 'color') || 'auto');
    if (val(line) === 'single' && parseCellDiagonal(value)) cell.setAttribute(attribute, value);
  }
  const margins = child(props, 'tcMar');
  for (const side of ['top', 'right', 'bottom', 'left']) {
    const edge = side === 'top' ? rowIndex === 0 : side === 'bottom' ? rowIndex + (Number(cell.getAttribute('rowspan')) || 1) >= rows.length : side === 'left' ? offset === 0 : offset + span(source) >= grid.length;
    const border = child(borders, side) ?? child(borders, side === 'left' ? 'start' : side === 'right' ? 'end' : side)
      ?? inherited('tblBorders', edge ? side : ['top', 'bottom'].includes(side) ? 'insideH' : 'insideV');
    const styles: Record<string, string> = { single: 'solid', dashed: 'dashed', dashSmallGap: 'dashed', dotted: 'dotted', double: 'double', nil: 'none', none: 'none' };
    const compound = compoundCellBorder(val(border));
    if (compound) cell.setAttribute('data-word-compound-' + side, compound);
    const kind = compound ? 'double' : border ? styles[val(border)] ?? 'solid' : 'none';
    // OOXML double sz describes each stroke; CSS includes both strokes and
    // the intervening gap in its total border width.
    const width = (Number(val(border, 'sz')) / 8 || .75) * (compound ? 2 : kind === 'double' ? 3 : 1);
    cell.style.setProperty(`border-${side}`, `${kind === 'none' ? 0 : width}pt ${kind} ${hex(val(border, 'color')) || '#000000'}`);
    const alternate = side === 'left' ? 'start' : side === 'right' ? 'end' : side;
    const margin = child(margins, side) ?? child(margins, alternate) ?? inherited('tblCellMar', side) ?? inherited('tblCellMar', alternate);
    const padding = margin ? Number(val(margin, 'w')) / 15 : ['left', 'right'].includes(side) ? 7.2 : 0;
    cell.style.setProperty(`padding-${side}`, `${padding}px`);
  }
}
