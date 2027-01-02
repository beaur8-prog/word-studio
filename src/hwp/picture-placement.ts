import type { ImageFloating } from '../image-floating';

const emuPerPixel = 9525;
const emuPerHwpUnit = 127;
const close = (a: number, b: number) => Math.abs(a - b) <= 0.55;

function offset(align: string | undefined, value = 0, before = 0, after = 0) {
  // Hancom positions the outer box. Word positions the picture itself.
  // Right/bottom offsets are measured inward from the opposite edge.
  if (align === 'center') return (after - before) / 2;
  if (align === 'right' || align === 'bottom') return -after;
  return value - before;
}

export function hancomPosition(g: ImageFloating) {
  const h = g.horizontalPosition,
    v = g.verticalPosition,
    m = g.margins;
  const horizontal =
    h.relative === 'page'
      ? 'PAPER'
      : h.relative === 'margin'
        ? 'PAGE'
        : h.relative === 'column'
          ? 'COLUMN'
          : 'PARA';
  const vertical = v.relative === 'page' ? 'PAPER' : v.relative === 'margin' ? 'PAGE' : 'PARA';
  return {
    treatAsChar: 0,
    affectLSpacing: 0,
    flowWithText: 0,
    allowOverlap: Number(g.allowOverlap !== false),
    holdAnchorAndSO: 0,
    vertRelTo: vertical,
    horzRelTo: horizontal,
    vertAlign: (v.align || 'top').toUpperCase(),
    horzAlign: (h.align || 'left').toUpperCase(),
    vertOffset: Math.round(offset(v.align, v.offset, m?.top, m?.bottom) / emuPerHwpUnit),
    horzOffset: Math.round(offset(h.align, h.offset, m?.left, m?.right) / emuPerHwpUnit),
  };
}

function location(start: number, end: number, size: number, at: { align?: string; offset?: number }) {
  if (at.align === 'center') return (start + end - size) / 2;
  if (at.align === 'right' || at.align === 'bottom') return end - size;
  return start + (at.offset ?? 0) / emuPerPixel;
}

/** Keep an editable origin on each axis independently if it actually
 * explains the printed box. Cropped paper overlays, cells, split groups
 * and clamped pictures must keep their resolved coordinates. */
export function measuredPicturePosition(image: HTMLElement, g: ImageFloating, paper: DOMRect) {
  const box = image.getBoundingClientRect();
  const result: ImageFloating = {
    ...g,
    horizontalPosition: { relative: 'page', offset: Math.round((box.left - paper.left) * emuPerPixel) },
    verticalPosition: { relative: 'page', offset: Math.round((box.top - paper.top) * emuPerPixel) },
  };
  const content = image.closest('.print-content');
  if (
    !content ||
    image.closest('td,th,[data-text-box]') ||
    g.drawingGroup ||
    g.hwpBodyFlow ||
    g.hwpPaperDrawing ||
    (g.wrap?.type !== 1 && g.wrap?.type !== 3)
  )
    return result;
  const body = content.getBoundingClientRect();
  const h = g.horizontalPosition,
    v = g.verticalPosition;
  const multiple = Number(image.closest<HTMLElement>('[data-column-count]')?.dataset.columnCount) > 1;
  const rect = h.relative === 'page' ? paper : body;
  if (
    (h.relative === 'margin' || h.relative === 'page' || (h.relative === 'column' && !multiple)) &&
    (!h.align || ['left', 'center', 'right'].includes(h.align)) &&
    close(location(rect.left, rect.right, box.width, h), box.left)
  )
    Object.assign(result, { horizontalPosition: h });
  const paragraph = image.closest('p,h1,h2,h3,h4,h5,h6');
  const area =
    v.relative === 'page'
      ? paper
      : v.relative === 'margin'
        ? body
        : v.relative === 'paragraph' &&
            !multiple &&
            paragraph &&
            (!v.align || v.align === 'top') &&
            box.top >= body.top - .1
          ? paragraph.getBoundingClientRect()
          : null;
  if (
    area &&
    (!v.align || ['top', 'center', 'bottom'].includes(v.align)) &&
    close(location(area.top, area.bottom, box.height, v), box.top)
  )
    Object.assign(result, { verticalPosition: v });
  return result;
}

type Position = { x: number; y: number; w: number; h: number };
type Sheet = {
  marginTop: number;
  marginHeader: number;
  bodyLeft: number;
  bodyRight: number;
  height: number;
  width: number;
  footerArea?: { y: number };
  columns?: Array<{ x: number; width: number }>;
};
type NativePicture = {
  rotationAngle?: number;
  horzRelTo: string;
  vertRelTo: string;
  horzAlign: string;
  vertAlign: string;
  horzOffset: number;
  vertOffset: number;
  outerMarginLeft: number;
  outerMarginRight: number;
  outerMarginTop: number;
  outerMarginBottom: number;
};
type Lines = { stored: boolean; controlCount: number; lines?: Array<{ verticalPosition: number; width:number }> };
type FirstLine = { top:number; before:number };

/** The layout API returns physical coordinates even for a flowing
 * picture. Reconstruct only origins that agree with that measurement. */
export function wordPicturePosition(p: NativePicture, box: Position, page: Sheet, getLines: () => Lines, firstLine?: () => FirstLine | undefined) {
  const result: {
    horizontalPosition?: ImageFloating['horizontalPosition'];
    verticalPosition?: ImageFloating['verticalPosition'];
  } = {};
  if (p.rotationAngle) return result;
  const column = page.columns?.length === 1 ? page.columns[0] : undefined;
  const x =
    p.horzRelTo === 'Column' && column
      ? column.x
      : p.horzRelTo === 'Page'
        ? page.bodyLeft
        : p.horzRelTo === 'Paper'
          ? 0
          : undefined;
  const right =
    column && p.horzRelTo === 'Column'
      ? column.x + column.width
      : p.horzRelTo === 'Page'
        ? page.bodyRight
        : page.width;
  if (x !== undefined) {
    const relative = p.horzRelTo === 'Column' ? 'column' : p.horzRelTo === 'Page' ? 'margin' : 'page';
    if (p.horzAlign === 'Left' && relative !== 'page') {
      const offset = (p.horzOffset + p.outerMarginLeft) * emuPerHwpUnit;
      if (close(x + offset / emuPerPixel, box.x)) result.horizontalPosition = { relative, offset };
    } else if (p.horzAlign === 'Center' || p.horzAlign === 'Right') {
      const align = p.horzAlign === 'Center' ? 'center' : 'right';
      if (close(location(x, right, box.w, { align }), box.x)) result.horizontalPosition = { relative, align };
    }
  }
  const y = page.marginTop + page.marginHeader;
  const offsetY = (p.vertOffset + p.outerMarginTop) * emuPerHwpUnit;
  if (p.vertRelTo === 'Para' && p.vertAlign === 'Top' && box.y >= y - .15 && column) {
    const lines = getLines();
    // With stored line segments we have to distinguish the ink of a
    // continued paragraph from an origin on the preceding sheet.
    const origin = box.y - offsetY / emuPerPixel;
    if (
      lines.controlCount === 1 &&
      origin >= y - 0.15 &&
      (!lines.stored || close(y + (lines.lines?.[0]?.verticalPosition ?? NaN), origin))
    )
      result.verticalPosition = { relative: 'paragraph', offset: offsetY };
    // A stored run beside an aligned square can move with the preceding
    // flow. Use its actual first glyph on this sheet only when the whole
    // paragraph fits to one side and the anchor confirms the same gap.
    if (firstLine && lines.stored && lines.controlCount===1 && lines.lines && lines.lines.length>=2 &&
        (close(box.x,column.x) || close(box.x+box.w,column.x+column.width))) {
      const gap = close(box.x,column.x) ? p.outerMarginRight : p.outerMarginLeft;
      const measure = column.width-box.w+(p.outerMarginRight-gap)/75;
      if (lines.lines.every(l=>close(l.width,measure))) {
        const first = firstLine();
        if (first && first.before>=0 && first.top>=y-.15 && close(origin,first.top-first.before) &&
            box.y+box.h>first.top)
          result.verticalPosition = {relative:'paragraph',offset:offsetY-Math.round(first.before*15)*5*emuPerHwpUnit};
      }
    }
  } else if (p.vertRelTo === 'Page' || p.vertRelTo === 'Paper') {
    const relative = p.vertRelTo === 'Page' ? 'margin' : 'page';
    const top = relative === 'margin' ? y : 0,
      bottom = relative === 'margin' ? page.footerArea?.y : page.height;
    if (p.vertAlign === 'Top' && relative === 'margin' && close(y + offsetY / emuPerPixel, box.y))
      result.verticalPosition = { relative, offset: offsetY };
    else if (bottom && (p.vertAlign === 'Bottom' || p.vertAlign === 'Center')) {
      const align = p.vertAlign === 'Bottom' ? 'bottom' : 'center';
      if (close(location(top, bottom, box.h, { align }), box.y)) result.verticalPosition = { relative, align };
    }
  }
  return result;
}
