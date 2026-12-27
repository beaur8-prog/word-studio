/** With Korean supplemental fonts installed, Windows can expose two
 * different DotumChe faces. The browser may use integer bitmap advances,
 * while the desktop bridge loads the local outlines without bitmap tables.
 * Check the actual full and half widths before using either profile. */
export function dotumCellMetrics(context: CanvasRenderingContext2D, size: number) {
  const em = context.measureText('가').width, space = context.measureText(' ').width;
  if (!(size > 0 && em >= size - 1 / 64 && em <= size * 1.1) || context.measureText('A').width !== space) return;
  if (Number.isInteger(space)) return em === 2 * space ? { em, space, outline: false } : undefined;
  // A fractional half advance can be rounded independently by Canvas.
  // One thousandth of a pixel covers that difference, well below one
  // CSS layout unit. Reject proportional faces and partial substitutions.
  if (Math.abs(em - size) > 1 / 64 || Math.abs(em - 2 * space) > 1 / 1024 ||
      context.measureText('힣').width !== em || context.measureText('0').width !== space) return;
  return { em, space, outline: true };
}
