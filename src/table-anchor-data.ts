export type AuthoredNativeTableFragment = { page: number; x: number; y: number; width: number; bodyWidth: number;
  paperHeight: number; rows: number; columns: number; top: number; bottom: number; left: number; right: number;
  fingerprint: string };
export type TableAnchor = { x: number; y: number; bottom: number; reference?: 'paragraph'; horizontal?: 'margin' | 'column'; horizontalAlign?: 'center'; overlay?: 'page-bottom' | 'paper-bottom'; avoidText?: true; wrap?: 'right'; right?: number; nativeFirstFragment?: AuthoredNativeTableFragment };
export const paragraphTableNamespace = 'urn:wordstudio:paragraph-table:1';

export function hwpTableTopGap(value: unknown, anchor?: TableAnchor): number | undefined {
  if (anchor && (anchor.reference !== 'paragraph' || anchor.wrap)) return;
  if (typeof value !== 'string' && typeof value !== 'number') return;
  const gap = Number(value);
  return Number.isFinite(gap) && gap > 0 && gap <= 1000 ? gap : undefined;
}

function nativeFirstFragment(value: unknown): AuthoredNativeTableFragment | undefined {
  if (!value || typeof value !== 'object') return;
  const { page, x, y, width, bodyWidth, paperHeight, rows, columns, top, bottom, left, right, fingerprint } = value as AuthoredNativeTableFragment;
  if (Number.isSafeInteger(page) && page > 1 && page <= 1000 &&
      [x, y, width, bodyWidth, paperHeight].every(n => Number.isFinite(n) && n >= 0 && n <= 5000) &&
      width > 0 && width <= bodyWidth && y > 0 && y < paperHeight &&
      Number.isSafeInteger(rows) && rows >= 2 && rows <= 12 && Number.isSafeInteger(columns) && columns >= 2 && columns <= 6 &&
      [top, bottom, left, right].every(n => Number.isSafeInteger(n) && n >= 0 && n <= 32767) &&
      typeof fingerprint === 'string' && /^[0-9a-f]{16}$/.test(fingerprint))
    return { page, x, y, width, bodyWidth, paperHeight, rows, columns, top, bottom, left, right, fingerprint };
}

/** Page-bottom overlays do not reserve flow height. Paragraph labels can
 * wrap text on the right; other anchors retain above/below flow semantics. */
export function tableAnchor(value: unknown): TableAnchor | undefined {
  try {
    const a = typeof value === 'string' ? JSON.parse(value) : value;
    if (a && [a.x, a.y, a.bottom].every(Number.isFinite) && a.x >= 0 && a.x <= 5000 && a.y >= 0 && a.y <= 5000 && a.bottom >= 0 && a.bottom <= 1000 &&
      (a.reference === undefined || a.reference === 'paragraph') && (a.horizontal === undefined || a.horizontal === 'margin' || a.horizontal === 'column' && a.wrap === 'right') &&
      (a.horizontalAlign === undefined || a.horizontalAlign === 'center' && a.horizontal === 'margin' && a.x === 0 && !a.reference && !a.overlay && !a.wrap) &&
      (a.overlay === undefined || ['page-bottom', 'paper-bottom'].includes(a.overlay) && !a.reference && !a.horizontal) &&
      (a.avoidText === undefined || a.avoidText === true && !!a.overlay) &&
      (a.wrap === undefined || a.wrap === 'right' && a.reference === 'paragraph' && !a.overlay &&
        (a.horizontal === 'margin' && a.y === 0 || a.horizontal === 'column' && a.y <= 32) && Number.isFinite(a.right) && a.right >= 0 && a.right <= 1000)) {
      const fragment = a.reference === 'paragraph' && a.horizontal === 'margin' && !a.wrap && nativeFirstFragment(a.nativeFirstFragment);
      return { x: a.x, y: a.y, bottom: a.bottom, ...(a.reference ? { reference: a.reference } : {}), ...(a.horizontal ? { horizontal: a.horizontal } : {}),
        ...(a.horizontalAlign ? { horizontalAlign: a.horizontalAlign } : {}), ...(a.overlay ? { overlay: a.overlay } : {}),
        ...(a.avoidText ? {avoidText:true as const} : {}), ...(a.wrap ? { wrap: a.wrap, right: a.right } : {}), ...(fragment ? { nativeFirstFragment: fragment } : {}) };
    }
  } catch { /* Unsupported floating settings retain ordinary flow. */ }
}

/** Reserve a usable text strip consistently in editor, print and DOCX. */
export function tableWrapFits(anchor: TableAnchor | undefined, width: number, bodyWidth: number): boolean {
  return !!anchor?.wrap && [width, bodyWidth].every(Number.isFinite) && width > 0 &&
    anchor.x + width + anchor.right! <= bodyWidth - 32 &&
    (anchor.horizontal !== 'column' || anchor.x + width + anchor.right! <= bodyWidth / 2);
}


/** Physical page of a witnessed, intact HWP inline table. */
export function hwpKeptTablePage(value: unknown) {
  const page = typeof value === 'number' ? value : typeof value === 'string' && /^\d{1,5}$/.test(value) ? Number(value) : NaN;
  return Number.isSafeInteger(page) && page > 1 && page <= 10000 ? page : undefined;
}

/** HWP inline object margins, in native HWPUNIT. Zero is explicit. */
export const hwpInlineTableBottomAttribute = 'data-hwp-inline-table-bottom';
export function hwpInlineTableBottom(value: unknown) {
  const margin = hwpInlineTableTop(value);
  return margin !== undefined && margin !== 283 ? margin : undefined;
}

export const hwpInlineTableTopAttribute = 'data-hwp-inline-table-top';
export function hwpInlineTableTop(value: unknown): number | undefined {
  const top = typeof value === 'number' ? value
    : typeof value === 'string' && /^\d{1,5}$/.test(value) ? Number(value) : NaN;
  return Number.isSafeInteger(top) && top >= 0 && top <= 32767 ? top : undefined;
}
