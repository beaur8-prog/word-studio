import { useWindowsHwpMetrics } from './hwp/layout-platform';
import { missingHwpSourceFace } from './hwp-text-advance-layout';

// Advances in 1/1024 em, measured at design size. Space and punctuation
// matter even when the Hangul is uniformly one em. These same values are
// used to validate a saved projection on machines without the writer's fonts.
const probes = ' 0-,(“「※’';
const metrics = {
  batang: [341, 610, 640, 299, 386, 512, 1024, 1024, 299],
  dotum: [342, 597, 604, 384, 384, 469, 1024, 1024, 299],
  malgun: [360, 564, 420, 224, 312, 388, 584.5, 819, 236.5],
  malgunBold: [360, 593.5, 423.5, 268, 366.5, 483, 584.5, 819, 286],
};
const capitals = [674, 597.5, 650, 734.5, 529.5, 510.5, 718.5, 742, 276.5, 368.5, 604.5, 491.5, 939,
  783.5, 792, 584.5, 792, 624.5, 556, 546.5, 719.5, 649.5, 976.5, 615.5, 577, 596.5];

type Face = 'mono' | 'digits' | keyof typeof metrics;
const substitutes = new Set(['휴먼명조', '필기', '한양중고딕']);

export function faceFor(name: string, bold: boolean): Face | undefined {
  if (/^(?:돋움체|DotumChe)$/i.test(name)) return 'mono';
  if (/^(?:맑은 고딕|Malgun Gothic)$/i.test(name)) return bold ? 'malgunBold' : 'malgun';
  if (/^(?:돋움|Dotum)$/i.test(name) && !bold) return 'dotum';
  if (/^(?:바탕|Batang)$/i.test(name) && !bold || substitutes.has(name)) return 'batang';
  if (name === 'Palatino Linotype' && !bold) return 'digits';
}

export function designWidth(face: Face, c: string): number | undefined {
  if (face === 'mono') return c.charCodeAt(0) < 128 ? 512 : 1024;
  if (face === 'digits') return /[0-9]/.test(c) ? 512 : undefined;
  if (/[가-힣ㄱ-ㅎ一-龥◁▷]/u.test(c)) return 1024;
  if (face === 'malgun' && /[A-Z]/.test(c)) return capitals[c.charCodeAt(0) - 65];
  const key = /[0-9]/.test(c) ? '0' : ({ '.': ',', ')': '(', '”': '“', '‘': '’', '」': '「' } as Record<string, string>)[c] ?? c;
  return metrics[face][probes.indexOf(key)];
}

// Word's Korean serif substitution is useful only when the named
// typeface is actually absent. A user-installed face always wins.
export async function verifyWordFaces(requested: Map<string, { name: string; face: Face }>) {
  const verified = new Set<string>();
  if (!useWindowsHwpMetrics() || !requested.size) return verified;
  const ctx = document.createElement('canvas').getContext('2d');
  if (!ctx) return verified;
  for (const [key, { name, face }] of requested) {
    const fallback = substitutes.has(name);
    if (fallback && !await missingHwpSourceFace(name)) continue;
    ctx.font = (face === 'malgunBold' ? '700 ' : '') + '1024px "' + (fallback ? '바탕' : name) + '"';
    const sample = face === 'digits' ? '0123456789' : '가' + probes;
    if ([...sample].every(c => ctx.measureText(c).width === designWidth(face, c))) verified.add(key);
  }
  return verified;
}
