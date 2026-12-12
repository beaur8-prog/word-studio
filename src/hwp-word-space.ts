import { cssPoints } from './css-length';

export const hwpWordSpaceAttribute = 'data-hwp-word-space';
export const hwpWordSpaceNamespace = 'urn:wordstudio:hwp-word-space:1';
export const quarterEmSpaceFace = 'Times New Roman';

// Word represents the extra advance as character spacing on U+0020. In
// the editor it is word spacing, so typing a letter at that boundary
// inherits the surrounding letter tracking and never the space advance.
export function hwpWordSpace(value: unknown) {
  if (typeof value !== 'string' || !/^\d{1,3} -?\d{1,4} -?\d{1,4}$/.test(value)) return;
  const [halfPoints, base, expanded] = value.split(' ').map(Number);
  const delta = expanded - base;
  // The original em is rounded to a half point for Word, and the difference
  // between the original half em and the Word quarter em is rounded to a twip.
  if (halfPoints < 1 || halfPoints > 240 || Math.abs(base) > halfPoints * 5 ||
      delta <= 0 || Math.abs(delta - halfPoints * 2.5) > 3) return;
  return { value, halfPoints, base, expanded, delta };
}

export function activeHwpWordSpace(value: unknown, family: unknown, size: unknown, tracking: unknown, savedWord = false, scale?: unknown) {
  const source = hwpWordSpace(value);
  if (!source || (scale != null && scale !== '' && Number(scale) !== 100) || typeof family !== 'string' || family.split(',')[0].trim().replace(/^["']|["']$/g,'') !== quarterEmSpaceFace ||
      Math.abs((cssPoints(size) ?? 0) * 2 - source.halfPoints) > .001 || typeof tracking !== 'string') return;
  const match = /^(-?[\d.]+)(pt|px)$/.exec(tracking);
  if (match && Math.abs(Number(match[1]) * (match[2] === 'pt' ? 20 : 15) - (savedWord ? source.expanded : source.base)) < .001)
    return source;
}
