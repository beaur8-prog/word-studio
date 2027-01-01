import type { HwpDocument } from '@rhwp/core';

// w:position for an inline drawing is a *signed number of half points*.
// Retain those units through the editor and round once on the way from HWP.
export const inlinePositionAttribute = 'data-inline-picture-position';

export function picturePosition(raw: unknown) {
  if (typeof raw !== 'number' && typeof raw !== 'string') return null;
  const value = String(raw).trim();
  if (!/^[+-]?(?:\d{1,4}|\d{1,3}(?:\.\d{1,6})?pt)$/.test(value)) return null;
  const hps = value.endsWith('pt') ? Math.round(parseFloat(value) * 2) : Number(value);
  return Number.isInteger(hps) && hps && Math.abs(hps) <= 1584 ? hps : null;
}

// A Hancom inline picture can extend below the text baseline. The advance
// above and below it is already present in the source's stored line. Do
// not infer it from the bitmap, the file name or a global descent ratio.
export function sourcePicturePosition(
  doc: HwpDocument,
  section: number,
  paragraph: number,
  objectHeight: number,
  locate: () => { page: number; y: number; h: number; type: string } | undefined,
) {
  if (!Number.isFinite(objectHeight) || objectHeight <= 0) return null;
  try {
    const text = doc.getTextRange(section, paragraph, 0, 0xffffffff);
    const metrics = JSON.parse(doc.getParagraphLineMetrics(section, paragraph, '[]'));
    if (!metrics.stored || metrics.lines?.length !== 1 || metrics.controlCount !== 1) return null;
    const line = metrics.lines[0];
    if (!(line.height > line.baseline && line.baseline > 0 && Math.abs(objectHeight - line.height) < 0.5))
      return null;
    const offset = picturePosition(Math.round((line.baseline - line.height) * 1.5));
    if (!offset) return null;
    const painted = locate();
    if (painted?.type !== 'image' || Math.abs(painted.h - line.height) > 0.5) return null;
    // A solitary inline drawing has no adjacent text to verify against.
    // Reuse only a centred baseline in the measured line at its painted
    // position. Otherwise the paragraph descent can add a phantom sheet.
    if (!text.trim()) {
      if (
        text.length ||
        !(
          line.verticalPosition > 0 &&
          Math.abs(line.textHeight - line.height) < 0.5 &&
          Math.abs(line.baseline * 2 - line.height) < 0.5
        )
      )
        return null;
      const info = JSON.parse(doc.getPageInfo(painted.page));
      const origin = info.marginTop + info.marginHeader;
      return Math.abs(origin + line.verticalPosition - painted.y) < 0.7 ? offset : null;
    }
    const { runs } = JSON.parse(doc.getPageTextLayout(painted.page));
    const follows = runs.some(
      (r: {
        secIdx: number;
        paraIdx: number;
        cellPath?: unknown[];
        headerFooter?: object;
        text: string;
        y: number;
        h: number;
        fontSize: number;
      }) =>
        r.secIdx === section &&
        r.paraIdx === paragraph &&
        !r.headerFooter &&
        !r.cellPath?.length &&
        r.text?.trim() &&
        r.fontSize > 0 &&
        r.fontSize * 1.5 < line.height &&
        Math.abs(r.y - painted.y) < 0.5 &&
        Math.abs(r.h - line.height) < 0.5,
    );
    return follows ? offset : null;
  } catch {
    // Optional physical metrics must never cause an image to disappear.
    return null;
  }
}
