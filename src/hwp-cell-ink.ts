/** The reader's painted text advances in tenths of a CSS pixel. Each end
 * is a UTF-16 offset in the original paragraph, never a DOCX hard break. */
export type HwpCellInk = {
  outer: number; textWidth: number; scale: number; indent: number; fonts: string[];
  styles: [end: number, face: number, halfPoints: number, twips: number][];
  words: [end: number, tenths: number][];
  lines: number[];
  endsOnSplit?: true;
};

export function validCellInk(value: HwpCellInk, length: number) {
  if (!value || (value.endsOnSplit !== undefined && value.endsOnSplit !== true) || !Number.isFinite(value.outer) || !Number.isFinite(value.textWidth) ||
      !(value.outer > 0 && value.outer <= 10000 && value.textWidth > 0 && value.textWidth <= value.outer) ||
      -value.indent >= value.textWidth || !Number.isInteger(value.scale) || value.scale < 50 || value.scale >= 100 ||
      !Number.isFinite(value.indent) || value.indent > 0 || value.indent < -500 ||
      !Array.isArray(value.fonts) || !value.fonts.length || value.fonts.length > 8 ||
      !value.fonts.every(face => typeof face === 'string' && face.length <= 80 && /^[\p{L}\p{N} ._()-]+$/u.test(face)) ||
      !Array.isArray(value.lines) || value.lines.length < 1 || value.lines.length > 16 ||
      !Array.isArray(value.styles) || value.styles.length < 1 || value.styles.length > 64 ||
      !Array.isArray(value.words) || !value.words.length || value.words.length > 160) return false;
  const end = value.lines.at(-1)!;
  const increasing = (offset: number, previous: number) => Number.isInteger(offset) && offset > previous && offset <= end;
  return end >= length && end <= 512 &&
    value.lines.every((v,i) => increasing(v, value.lines[i - 1] || 0)) &&
    value.styles.every((run,i) => Array.isArray(run) && run.length === 4 && increasing(run[0],value.styles[i - 1]?.[0] || 0) &&
      Number.isInteger(run[1]) && run[1] >= 0 && run[1] < value.fonts.length &&
      Number.isInteger(run[2]) && run[2] > 0 && run[2] <= 400 && Number.isInteger(run[3]) && Math.abs(run[3]) <= 400) &&
    value.words.every((word,i) => Array.isArray(word) && word.length === 2 && increasing(word[0],value.words[i - 1]?.[0] || 0) &&
      Number.isInteger(word[1]) && word[1] > 0 && word[1] <= 20000) &&
    value.styles.at(-1)![0] === end && value.words.at(-1)![0] === end &&
    [...value.lines,...value.styles.map(style => style[0])].every(at => value.words.some(word => word[0] === at));
}
