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

// A text box can retain its old outline after the author adds a line,
// even as the native clip expands. Keep the text at its original size.
// Only grow an unrotated frame on a cloned, isolated shape when the
// next body line independently confirms that there is room below it.
export function restoreTextFrame(layer: Layer, top: number, bottom: number, next: number) {
  if (layer.kind !== 'group' || layer.children?.length !== 2 ||
      !(top >= 0 && bottom >= 0) || !Number.isFinite(next)) return;
  const [frame, content] = layer.children, b = layer.bounds;
  const rect = frame.ops?.length === 1 ? frame.ops[0] : undefined;
  const lines = content.child?.children, clip = content.clip;
  if (frame.kind !== 'leaf' || rect?.type !== 'rectangle' || rect.transform?.rotation ||
      content.kind !== 'clipRect' || content.child?.groupKind?.kind !== 'textBox' ||
      !clip || !lines || lines.length < 2 || lines.some(l => l.groupKind?.kind !== 'textLine') ||
      Math.abs(b.y - rect.bbox.y) > .1 || Math.abs(b.height - rect.bbox.height) > .1 ||
      Math.abs(b.width - rect.bbox.width) > .1 || Math.abs(clip.y - b.y - top) > .1) return;
  const last = lines.at(-1)!.bounds;
  const height = clip.y - b.y + clip.height + bottom;
  if (height > b.height + 1 && height <= b.height * 1.25 && b.y + height <= next &&
      Math.abs(last.y + last.height - clip.y - clip.height) < .1)
    b.height = frame.bounds.height = rect.bbox.height = height;
}
