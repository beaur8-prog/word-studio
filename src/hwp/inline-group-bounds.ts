type Rect = { x: number; y: number; width: number; height: number };
type ShapeStyle = { strokeWidth?: number; shadowType?: number };
type Layer = {
  kind: string; bounds: Rect; clip?: Rect; groupKind?: { kind: string }; child?: Layer; children?: Layer[];
  ops?: { type: string; bbox: Rect; transform?: { rotation: number }; style?: ShapeStyle; paintStyle?: ShapeStyle }[];
};

/** A clipped offset text shadow can use its actual inline picture frame.
 * Padding such a group consumes line space even though its ink cannot bleed. */
export function clippedShadowGroup(layer: Layer, width: number, height: number) {
  const frame = layer.bounds, precision = .002; // The layer tree rounds bounds to three places.
  if (layer.kind !== 'group' || layer.groupKind?.kind !== 'group' || !frame ||
      !(frame.width > 0 && frame.height > 0) || !Number.isFinite(width + height) ||
      Math.abs(frame.width - width) > precision || Math.abs(frame.height - height) > precision) return false;
  const within = (box?: Rect) => box && box.width > 0 && box.height > 0 &&
    box.x >= frame.x - precision && box.y >= frame.y - precision &&
    box.x + box.width <= frame.x + frame.width + precision && box.y + box.height <= frame.y + frame.height + precision;
  let hasPicture = false, hasClippedShadow = false;
  const hasOffsetShadow = (node: Layer): boolean =>
    !!node.ops?.some(op => op.type === 'textRun' && (op.paintStyle ?? op.style)?.shadowType === 2) ||
    !!node.child && hasOffsetShadow(node.child) || !!node.children?.some(hasOffsetShadow);
  const contained = (node: Layer): boolean => {
    if (node.kind === 'group') return !!node.children?.length && node.children.every(contained);
    if (node.kind === 'clipRect') {
      if (!node.child || !within(node.clip)) return false;
      if (hasOffsetShadow(node.child)) hasClippedShadow = true;
      return true;
    }
    return node.kind === 'leaf' && !!node.ops?.length && node.ops.every(op => {
      if (!within(op.bbox) || op.transform?.rotation) return false;
      if (op.type === 'image') { hasPicture = true; return true; }
      return op.type === 'rectangle' && !op.style?.strokeWidth;
    });
  };
  return contained(layer) && hasPicture && hasClippedShadow;
}
