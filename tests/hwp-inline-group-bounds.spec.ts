import { expect, test } from '@playwright/test';
import { clippedShadowGroup, restoreTextFrame } from '../src/hwp/inline-group-bounds';

test('an offset text shadow wholly clipped to its inline picture uses the source frame', () => {
  const bounds = { x: 20, y: 30, width: 100, height: 50 };
  const picture = { kind: 'leaf', bounds, ops: [{ type: 'image', bbox: bounds }] };
  const text = { kind: 'leaf', bounds, ops: [{ type: 'textRun', bbox: bounds, paintStyle: { shadowType: 2 } }] };
  const label = { kind: 'clipRect', bounds, clip: { ...bounds, height: 35 }, child: text };
  const group = { kind: 'group', groupKind: { kind: 'group' }, bounds, children: [picture, label] };
  expect(clippedShadowGroup(group, 100, 50)).toBe(true);
  expect(clippedShadowGroup(group, 98, 50)).toBe(false);
  expect(clippedShadowGroup({ ...group, children: [picture, text] }, 100, 50)).toBe(false);
  expect(clippedShadowGroup({ ...group, children: [picture, { ...label, clip: { ...bounds, x: 21 } }] }, 100, 50)).toBe(false);
  const plainLabel = { ...label, child: { ...text, ops: [{ type: 'textRun', bbox: bounds }] } };
  expect(clippedShadowGroup({ ...group, children: [picture, plainLabel] }, 100, 50)).toBe(false);
  const rotated = { ...picture, ops: [{ ...picture.ops[0], transform: { rotation: 30 } }] };
  const stroke = { ...picture, ops: [{ type: 'rectangle', bbox: bounds, style: { strokeWidth: 1 } }] };
  expect(clippedShadowGroup({ ...group, children: [rotated, label] }, 100, 50)).toBe(false);
  expect(clippedShadowGroup({ ...group, children: [picture, stroke, label] }, 100, 50)).toBe(false);
});

test('a stale outline can grow to the painted text clip only within the next body baseline', () => {
  const bounds = { x: 20, y: 30, width: 550, height: 80 };
  const clip = { x: 24, y: 34, width: 542, height: 86 };
  const children = [34, 108].map(y => ({ kind: 'group', groupKind: { kind: 'textLine' }, bounds: { ...clip, y, height: 12 } }));
  for (const variant of ['fit', 'blocked', 'rotated', 'inset', 'clip', 'artwork', 'short']) {
    const text = { kind: 'group', groupKind: { kind: 'textBox' }, bounds: clip, children: structuredClone(children) };
    const content = { kind: 'clipRect', clip: { ...clip }, bounds: clip, child: text };
    const op = { type: 'rectangle', bbox: { ...bounds }, transform: { rotation: variant === 'rotated' ? 20 : 0 } };
    const frame = { kind: 'leaf', ops: [op], bounds: { ...bounds } };
    const group = { kind: 'group', bounds: { ...bounds }, children: [frame, content] };
    if (variant === 'clip') content.clip.height = 87;
    if (variant === 'artwork') text.children[1].groupKind.kind = 'shape';
    if (variant === 'short') text.children.pop();
    restoreTextFrame(group, variant === 'inset' ? 3 : 4, 4, variant === 'blocked' ? 123 : 125);
    const height = variant === 'fit' ? 94 : 80;
    expect([op.bbox.height, frame.bounds.height, group.bounds.height]).toEqual([height, height, height]);
  }
});
