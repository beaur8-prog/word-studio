export const cellDiagonals = [
  { edge: 'tl2br', attribute: 'data-cell-tl2br', direction: 'top right' },
  { edge: 'tr2bl', attribute: 'data-cell-tr2bl', direction: 'bottom right' },
] as const;

export function parseCellDiagonal(value: unknown) {
  if (typeof value !== 'string') return;
  const match = /^(\d{1,2}) (auto|[\da-f]{6})$/i.exec(value);
  if (!match) return;
  const size = Number(match[1]);
  if (size < 2 || size > 96) return;
  return { size, color: match[2].toLowerCase() };
}

export function cellDiagonalAttributes() {
  return Object.fromEntries(cellDiagonals.map(({edge, attribute, direction}) => [edge, {
    default: null,
    parseHTML: (cell: HTMLElement) => {
      const value = cell.getAttribute(attribute);
      return parseCellDiagonal(value) ? value : null;
    },
    renderHTML: (attrs: Record<string, unknown>) => {
      const border = parseCellDiagonal(attrs[edge]);
      if (!border) return {};
      const color = border.color === 'auto' ? 'currentColor' : '#' + border.color;
      const half = border.size / 12;
      const lower = 'calc(50% - ' + half + 'px)', upper = 'calc(50% + ' + half + 'px)';
      return { [attribute]: attrs[edge], style: '--cell-' + edge + ':linear-gradient(to ' + direction +
        ',transparent ' + lower + ',' + color + ' ' + lower + ',' + color + ' ' + upper + ',transparent ' + upper + ')' };
    },
  }]));
}
