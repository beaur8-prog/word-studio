import { ImportedXmlComponent, type Paragraph } from 'docx';
import { parseStoryRule, storyRuleAttribute, type StoryRule } from './word-story-rule';

const wp = 'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing';
const wps = 'http://schemas.microsoft.com/office/word/2010/wordprocessingShape';
const a = 'http://schemas.openxmlformats.org/drawingml/2006/main';
const direct = (parent: Element | undefined, name: string) =>
  parent && [...parent.children].find(el => el.localName === name);
const coordinate = (parent: Element | undefined, attr?: string) => {
  const text = attr ? parent?.getAttribute(attr) : parent?.textContent;
  return text && /^-?\d+$/.test(text) ? Number(text) : NaN;
};

/** A single bare horizontal connector in a header/footer. Other anchors,
 * text boxes, transforms and decorative strokes have different geometry. */
export function decorateStoryRule(source: Element, html: string, color: (n: Element) => string | undefined) {
  if (!['hdr', 'ftr'].includes(source.localName) || source.childElementCount !== 1 ||
      source.firstElementChild?.localName !== 'p') return html;
  const anchors = source.getElementsByTagNameNS(wp, 'anchor');
  if (anchors.length !== 1) return html;
  const anchor = anchors[0];
  const x = direct(anchor, 'positionH'), y = direct(anchor, 'positionV'), extent = direct(anchor, 'extent');
  const shape = direct(direct(direct(anchor, 'graphic'), 'graphicData'), 'wsp');
  const props = direct(shape, 'spPr'), transform = direct(props, 'xfrm'), line = direct(props, 'ln');
  const width = coordinate(extent, 'cx');
  if (x?.getAttribute('relativeFrom') !== 'column' || y?.getAttribute('relativeFrom') !== 'paragraph' ||
      coordinate(extent, 'cy') !== 0 || shape?.namespaceURI !== wps || direct(shape, 'txbx') ||
      direct(props, 'prstGeom')?.getAttribute('prst') !== 'line' || !line || transform?.attributes.length ||
      direct(line, 'headEnd') || direct(line, 'tailEnd') || direct(line, 'prstDash') || direct(line, 'custDash') ||
      line.getAttribute('cmpd') && line.getAttribute('cmpd') !== 'sng') return html;
  const gradient = direct(line, 'gradFill'), solid = direct(line, 'solidFill')?.firstElementChild;
  const stopList = direct(gradient, 'gsLst');
  const stops = solid ? [{ pos: 0, color: color(solid) }] :
    [...(stopList?.children || [])].map(s => ({ pos: coordinate(s, 'pos'), color: s.firstElementChild && color(s.firstElementChild) }));
  const r = parseStoryRule(JSON.stringify({
    x: coordinate(direct(x, 'posOffset')), y: coordinate(direct(y, 'posOffset')), width,
    stroke: coordinate(line, 'w'), behind: ['true', '1'].includes(anchor.getAttribute('behindDoc') || ''),
    wrap: direct(anchor, 'wrapTight') ? 'tight' : direct(anchor, 'wrapSquare') ? 'square' : direct(anchor, 'wrapNone') ? 'none' : null,
    angle: solid ? 0 : coordinate(direct(gradient, 'lin'), 'ang'), stops,
  }));
  if (!r) return html;
  const template = document.createElement('template');
  template.innerHTML = html;
  const p = template.content.firstElementChild;
  if (template.content.childElementCount !== 1 || p?.tagName !== 'P' || p.querySelector('img,svg,[data-document-textbox]')) return html;
  p.setAttribute(storyRuleAttribute, JSON.stringify(r));
  return template.innerHTML;
}

function part(name: string, attrs: Record<string, number | string> = {}, ...children: (ImportedXmlComponent | string)[]) {
  const element = new ImportedXmlComponent(name, attrs);
  for (const child of children) element.push(child);
  return element;
}

/** Emit a real DrawingML rule. Theme colours have been resolved against the
 * source theme. A new DOCX may use an entirely different theme. */
export function appendStoryRule(p: Paragraph, r: StoryRule, id: number) {
  const rgb = (color: string) => part('a:srgbClr', { val: color.slice(1).toUpperCase() });
  const fill = r.stops.length === 1 ? part('a:solidFill', {}, rgb(r.stops[0].color)) :
    part('a:gradFill', {},
      part('a:gsLst', {}, ...r.stops.map(s => part('a:gs', { pos: s.pos }, rgb(s.color)))),
      part('a:lin', { ang: r.angle, scaled: 1 }));
  const wrap = r.wrap === 'tight' ? part('wp:wrapTight', { wrapText: 'bothSides' },
    part('wp:wrapPolygon', { edited: 0 }, part('wp:start', { x: 0, y: -1 }),
      part('wp:lineTo', { x: 21600, y: -1 }), part('wp:lineTo', { x: 0, y: -1 }))) :
    r.wrap === 'square' ? part('wp:wrapSquare', { wrapText: 'bothSides' }) : part('wp:wrapNone');
  const shape = part('wps:wsp', {}, part('wps:cNvCnPr'), part('wps:spPr', {},
    part('a:xfrm', {}, part('a:off', { x: 0, y: 0 }), part('a:ext', { cx: r.width, cy: 0 })),
    part('a:prstGeom', { prst: 'line' }, part('a:avLst')), part('a:ln', { w: r.stroke }, fill)),
    part('wps:bodyPr'));
  const anchor = part('wp:anchor', { simplePos: 0, relativeHeight: id, behindDoc: Number(r.behind),
    locked: 0, layoutInCell: 1, allowOverlap: 1, distT: 0, distB: 0, distL: 0, distR: 0 },
    part('wp:simplePos', { x: 0, y: 0 }),
    part('wp:positionH', { relativeFrom: 'column' }, part('wp:posOffset', {}, String(r.x))),
    part('wp:positionV', { relativeFrom: 'paragraph' }, part('wp:posOffset', {}, String(r.y))),
    part('wp:extent', { cx: r.width, cy: 0 }), wrap,
    part('wp:docPr', { id, name: 'Horizontal rule ' + id }),
    part('a:graphic', {}, part('a:graphicData', { uri: wps }, shape)));
  p.addChildElement(part('w:r', {}, part('w:drawing', { 'xmlns:wp': wp, 'xmlns:wps': wps, 'xmlns:a': a }, anchor)));
}
