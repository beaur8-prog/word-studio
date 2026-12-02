export function compoundCellBorder(value: unknown) {
  return value === 'thinThickMediumGap' || value === 'thickThinMediumGap' ? value : undefined;
}

export const compoundBorderSides = ['top', 'right', 'bottom', 'left'] as const;

export function compoundCellAttributes() {
  return Object.fromEntries(compoundBorderSides.map(side => {
    const suffix = side[0].toUpperCase() + side.slice(1);
    const key = 'compoundBorder' + suffix, attribute = 'data-word-compound-' + side;
    return [key, {
      default: null,
      parseHTML: (cell: HTMLElement) => compoundCellBorder(cell.getAttribute(attribute)) ?? null,
      renderHTML: (attrs: Record<string, unknown>) => compoundCellBorder(attrs[key]) &&
        /\bdouble\b/.test(String(attrs['border' + suffix])) ? { [attribute]: attrs[key] } : {},
    }];
  }));
}
