import { expect, test } from '@playwright/test';
import { clippedShadowGroup } from '../src/hwp/inline-group-bounds';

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
