/** Validated dimensions in DrawingML EMUs. A horizontal rule is attached to
 * its paragraph, independently of line height, margins and the body inset. */
export const storyRuleAttribute = 'data-word-story-rule';
type Stop = { pos: number; color: string };
export type StoryRule = {
  x: number; y: number; width: number; stroke: number;
  behind: boolean; wrap: 'none' | 'square' | 'tight'; angle: 0 | 10800000;
  stops: Stop[];
};

const emu = 9525;
const lengthLimit = 22 * 914400;
const inside = (n: unknown, min: number, max: number) =>
  typeof n === 'number' && Number.isInteger(n) && n >= min && n <= max;

export function parseStoryRule(value: string | null): StoryRule | undefined {
  if (!value || value.length > 2048) return;
  let r: StoryRule;
  try { r = JSON.parse(value); } catch { return; }
  if (!r || !inside(r.x, -lengthLimit, lengthLimit) || !inside(r.y, -lengthLimit, lengthLimit) ||
      !inside(r.width, 1, lengthLimit) || !inside(r.stroke, 1, 12700 * 24) || typeof r.behind !== 'boolean' ||
      !['none', 'square', 'tight'].includes(r.wrap) || ![0, 10800000].includes(r.angle) ||
      !Array.isArray(r.stops) || r.stops.length < 1 || r.stops.length > 16) return;
  const stops: Stop[] = [];
  for (const s of r.stops) {
    if (!s || !inside(s.pos, 0, 100000) || typeof s.color !== 'string' || !/^#[\da-f]{6}$/i.test(s.color)) return;
    stops.push({ pos: s.pos, color: s.color });
  }
  stops.sort((a, b) => a.pos - b.pos);
  return { x: r.x, y: r.y, width: r.width, stroke: r.stroke, behind: r.behind, wrap: r.wrap, angle: r.angle, stops };
}

export function layoutStoryRule(story: HTMLElement) {
  const p = story.firstElementChild;
  if (story.childElementCount !== 1 || !(p instanceof HTMLParagraphElement)) return;
  const r = parseStoryRule(p.getAttribute(storyRuleAttribute));
  if (!r) return;
  const fill = r.stops.length === 1 ? r.stops[0].color : 'linear-gradient(to ' +
    (r.angle ? 'left' : 'right') + ', ' + r.stops.map(s => s.color + ' ' + s.pos / 1000 + '%').join(', ') + ')';
  p.style.setProperty('--story-rule-x', r.x / emu + 'px');
  p.style.setProperty('--story-rule-y', (r.y - r.stroke / 2) / emu + 'px');
  p.style.setProperty('--story-rule-width', r.width / emu + 'px');
  p.style.setProperty('--story-rule-height', r.stroke / emu + 'px');
  p.style.setProperty('--story-rule-fill', fill);
}
