import { useWindowsHwpMetrics } from './layout-platform';

// A deliberately small adapter for isolated RHWP shape layer subtrees. It
// consumes drawing data only; it never executes SVG or loads document URLs.
const number = (value: unknown): number => {
  if (typeof value !== 'number' || !Number.isFinite(value) || Math.abs(value) > 1_000_000) throw Error('Invalid drawing coordinate');
  return value;
};
const color = (value: unknown): string | undefined => {
  if (value === null || value === undefined) return;
  if (typeof value !== 'string' || !/^#[a-f\d]{6}(?:[a-f\d]{2})?$/i.test(value)) throw Error('Invalid drawing color');
  return value;
};
function box(value: any) {
  const [x, y, width, height] = ['x', 'y', 'width', 'height'].map(key => number(value?.[key]));
  if (width < 0 || height < 0) throw Error('Invalid drawing bounds');
  return { x, y, width, height };
}
function font(style: any): string {
  const size = number(style.fontSize);
  if (size <= 0 || size > 2000 || typeof style.fontFamily !== 'string' || style.fontFamily.length > 200) throw Error('Invalid object font');
  const serif = /명조|바탕|serif|batang|times|georgia/i.test(style.fontFamily);
  return `${style.italic ? 'italic ' : ''}${style.bold ? 'bold ' : ''}${size}px ${JSON.stringify(style.fontFamily)}, ${serif ? '"Noto Serif KR", "AppleMyungjo", serif' : '"Noto Sans KR", "AppleGothic", sans-serif'}`;
}
function dash(ctx: CanvasRenderingContext2D, value: string | undefined, width: number) {
  const unit = Math.max(.5, width);
  const patterns: Record<string, number[]> = { solid: [], dash: [4, 2], dashed: [4, 2], dot: [1, 2], dotted: [1, 2], dashDot: [4, 2, 1, 2], dashDotDot: [4, 2, 1, 2, 1, 2] };
  if (value !== undefined && !Object.hasOwn(patterns, value)) throw Error('Unsupported object dash');
  ctx.setLineDash((patterns[value ?? 'solid']).map(n => n * unit));
}

export async function rasterizeHwpObject(raw: string, width: number, height: number, signal?: AbortSignal, source?: string): Promise<string> {
  if (raw.length > 4 * 1024 * 1024 || ![width, height].every(n => Number.isFinite(n) && n > 0 && n <= 10000)) throw Error('Object preview too large');
  const root = JSON.parse(raw), bounds = box(root.bounds), padding = number(root.previewPadding ?? 2);
  if (padding < 0 || padding > 1000 || Math.abs(width - bounds.width - padding * 2) > 1 || Math.abs(height - bounds.height - padding * 2) > 1) throw Error('Object size mismatch');
  const fonts = new Map<string, string>(), bitmaps = new Map<string, HTMLImageElement>(), pictures = new Map<any, HTMLImageElement>();
  const imageSource = (op: any) => {
    if (op.sharedPng === true) {
      const prefix = 'data:image/png;base64,';
      if (op.mime !== 'image/png' || op.effect && op.effect !== 'realPic' || op.brightness || op.contrast ||
          !source?.startsWith(prefix) || source.length > prefix.length + 8 * 1024 * 1024 ||
          !/^[A-Za-z0-9+/]+=*$/.test(source.slice(prefix.length))) throw Error('Invalid shared scan');
      const head = atob(source.slice(prefix.length, prefix.length + 32));
      if (!head.startsWith('\x89PNG\r\n\x1a\n\x00\x00\x00\rIHDR') || head.length < 24) throw Error('Invalid scan header');
      const header = new DataView(Uint8Array.from(head, ch => ch.charCodeAt(0)).buffer);
      const pixels = header.getUint32(16) * header.getUint32(20);
      if (!pixels || pixels > 32_000_000) throw Error('Invalid scan size');
      return source;
    }
    if (!/^image\/(?:png|jpeg|gif|webp|bmp)$/.test(op.mime) || typeof op.base64 !== 'string' ||
      !op.base64.length || op.base64.length > 4 * 1024 * 1024 || !/^[A-Za-z0-9+/]+=*$/.test(op.base64) ||
      op.effect && op.effect !== 'realPic' ||
      ![op.brightness ?? 0, op.contrast ?? 0].every(v => Number.isInteger(v) && Math.abs(v) <= 100)) throw Error('Unsupported object picture');
    const head = atob(op.base64.slice(0, 32));
    const signatures: Record<string, boolean> = {
      'image/png': head.startsWith('\x89PNG\r\n\x1a\n'), 'image/jpeg': head.startsWith('\xff\xd8\xff'),
      'image/gif': /^GIF8[79]a/.test(head), 'image/bmp': head.startsWith('BM'),
      'image/webp': head.startsWith('RIFF') && head.slice(8, 12) === 'WEBP',
    };
    if (!signatures[op.mime]) throw Error('Invalid object picture signature');
    return `data:${op.mime};base64,${op.base64}`;
  };
  let count = 0;
  const visit = (node: any, draw: (node: any) => void, depth = 0) => {
    if (!node || ++count > 10000 || depth > 40) throw Error('Object drawing too complex');
    draw(node);
    for (const child of node.children ?? []) visit(child, draw, depth + 1);
    if (node.child) visit(node.child, draw, depth + 1);
  };
  let characters = 0;
  visit(root, node => {
    for (const op of node.ops ?? []) {
      if (++count > 10000) throw Error('Object drawing too complex');
      if (op.type === 'image') {
        const src = imageSource(op);
        let image = bitmaps.get(src);
        if (!image) { image = new Image(); bitmaps.set(src, image); }
        pictures.set(op, image);
        if (bitmaps.size > 256) throw Error('Too many object pictures');
      }
      if (op.type === 'textRun') {
        const text = op.displayText ?? op.text ?? '', family = font(op.paintStyle ?? op.style);
        characters += text.length;
        fonts.set(family, (fonts.get(family) ?? '') + text);
        if (characters > 100000 || fonts.size > 100) throw Error('Object text too large');
      }
    }
  });
  signal?.throwIfAborted();
  let abort: (() => void) | undefined, decodedPixels = 0;
  const releasePictures = () => { for (const image of bitmaps.values()) image.src = ""; };
  try {
    // CJK fonts are split by unicode-range. Loading the default space alone
    // would not wait for the Korean glyphs needed by the actual textbox.
    await Promise.race([Promise.all([
      ...[...fonts].map(([value, text]) => document.fonts.load(value, text)),
      ...[...bitmaps].map(async ([src, image]) => {
        image.src = src; await image.decode();
        const pixels = image.naturalWidth * image.naturalHeight;
        if (!(pixels > 0) || (decodedPixels += pixels) > 32_000_000) throw Error('Object pictures too large');
      }),
    ]), new Promise((_, reject) => { if (signal) { abort = () => reject(signal.reason); signal.addEventListener('abort', abort, { once: true }); } })]);
  } catch (error) { releasePictures(); throw error; }
  finally { if (abort) signal?.removeEventListener('abort', abort); }
  signal?.throwIfAborted();
  const scale = Math.min(2, Math.sqrt(4_000_000 / (width * height)));
  const canvas = document.createElement('canvas');
  canvas.width = Math.max(1, Math.ceil(width * scale)); canvas.height = Math.max(1, Math.ceil(height * scale));
  const ctx = canvas.getContext('2d')!;
  ctx.scale(scale, scale); ctx.translate(padding - bounds.x, padding - bounds.y);
  const paintText = (op: any) => {
    if (op.rotation || op.isVertical || op.charOverlap) throw Error('Unsupported object text orientation');
    const b = box(op.bbox), s = op.paintStyle ?? op.style;
    if (s.outlineType || s.emboss || s.engrave || (s.shadowType && s.shadowType !== 2) || s.emphasisDot) throw Error('Unsupported object text effect');
    const text = op.displayText ?? op.text;
    if (typeof text !== 'string' || text.length > 32768) throw Error('Invalid object text');
    ctx.font = font(s); ctx.fillStyle = color(s.color) ?? '#000000'; ctx.textBaseline = 'alphabetic';
    const y = b.y + number(op.baseline), glyphs = Array.from(text), positions = op.displayPositions ?? op.positions;
    const draw = (target: CanvasRenderingContext2D, value: string, x: number, advance: number) => {
      if (!value.trim()) return;
      const natural = target.measureText(value).width;
      if (!(natural > 0 && advance > 0)) throw Error('Invalid object text advance');
      target.save(); target.translate(x, y); target.scale(advance / natural, 1); target.fillText(value, 0, 0); target.restore();
    };
    const drawRun = (target = ctx) => {
      if (Array.isArray(positions) && positions.length === glyphs.length + 1) {
        glyphs.forEach((glyph, i) => draw(target, glyph, b.x + number(positions[i]), number(positions[i + 1]) - number(positions[i])));
      } else draw(target, text, b.x, b.width);
    };
    if (s.shadowType === 2) {
      // The reader draws a second, offset run behind the foreground run.
      // Apply the offset in page space, before scaling individual glyphs.
      const ink = color(s.shadowColor);
      if (!ink) throw Error('Missing object shadow color');
      const dx = number(s.shadowOffsetX), dy = number(s.shadowOffsetY);
      if (useWindowsHwpMetrics() && canvas.width * canvas.height <= 1024 * 1024) {
        // Windows glyph antialiasing can vary with the fill colour. Reuse
        // the foreground alpha mask for the offset shadow.
        const surface = document.createElement('canvas');
        surface.width = canvas.width; surface.height = canvas.height;
        const mask = surface.getContext('2d')!;
        const m = ctx.getTransform();
        mask.setTransform(m);
        mask.font = ctx.font; mask.fillStyle = ctx.fillStyle; mask.textBaseline = ctx.textBaseline;
        drawRun(mask);
        mask.resetTransform();
        mask.globalCompositeOperation = 'source-in';
        mask.fillStyle = ink;
        mask.fillRect(0, 0, surface.width, surface.height);
        ctx.save();
        try {
          ctx.resetTransform();
          ctx.drawImage(surface, m.a * dx + m.c * dy, m.b * dx + m.d * dy);
        } finally { ctx.restore(); surface.width = surface.height = 0; }
      } else {
        ctx.save();
        try {
          ctx.translate(dx, dy);
          ctx.fillStyle = ink;
          drawRun();
        } finally { ctx.restore(); }
      }
    }
    drawRun();
    if (s.underline && s.underline !== 'none' || s.strikethrough) {
      ctx.strokeStyle = color(s.underline && s.underline !== 'none' ? s.underlineColor : s.strikeColor) ?? ctx.fillStyle;
      ctx.lineWidth = Math.max(.5, s.fontSize / 18); ctx.setLineDash([]);
      const dy = s.underline && s.underline !== 'none' ? s.fontSize * .12 : -s.fontSize * .3;
      ctx.beginPath(); ctx.moveTo(b.x, y + dy); ctx.lineTo(b.x + b.width, y + dy); ctx.stroke();
    }
  };
  // Match the reader's SVG linearRGB component transfer, preserving alpha.
  // Use a separate canvas because other crops can share the unmodified image.
  let adjustedPixels = 0;
  const adjusted = (image: HTMLImageElement, op: any) => {
    if (!op.brightness && !op.contrast) return image;
    const w = image.naturalWidth, h = image.naturalHeight;
    if ((adjustedPixels += w * h) > 8_000_000) throw Error('Object adjustments too large');
    const surface = document.createElement('canvas');
    surface.width = w; surface.height = h;
    const target = surface.getContext('2d')!;
    target.drawImage(image, 0, 0);
    const pixels = target.getImageData(0, 0, w, h);
    const contrast = (op.contrast ?? 0) / 100, brightness = (op.brightness ?? 0) / 100;
    const lut = new Uint8ClampedArray(256);
    for (let i = 0; i < lut.length; i++) {
      const c = i / 255, linear = c <= .04045 ? c / 12.92 : ((c + .055) / 1.055) ** 2.4;
      const y = linear * (1 + contrast) + brightness - contrast / 2;
      lut[i] = 255 * (y <= .0031308 ? 12.92 * y : 1.055 * y ** (1 / 2.4) - .055);
    }
    const data = pixels.data;
    for (let i = 0; i < data.length; i += 4) {
      data[i] = lut[data[i]]; data[i + 1] = lut[data[i + 1]]; data[i + 2] = lut[data[i + 2]];
    }
    target.putImageData(pixels, 0, 0);
    return surface;
  };
  const paint = (op: any) => {
    ctx.save();
    try {
      if (op.type === 'textRun') { paintText(op); return; }
      const b = box(op.bbox), s = op.style ?? {}, transform = op.transform;
      if (transform) {
        ctx.translate(b.x + b.width / 2, b.y + b.height / 2);
        ctx.rotate(number(transform.rotation ?? 0) * Math.PI / 180);
        ctx.scale(transform.horzFlip ? -1 : 1, transform.vertFlip ? -1 : 1);
        ctx.translate(-b.x - b.width / 2, -b.y - b.height / 2);
      }
      ctx.globalAlpha = Math.max(0, Math.min(1, number(s.opacity ?? 1)));
      if (op.type === 'image') {
        const image = pictures.get(op);
        if (!image || !(b.width > 0 && b.height > 0)) throw Error('Missing object picture');
        let crop = [0, 0, image.naturalWidth, image.naturalHeight];
        if (op.crop) {
          if (!Array.isArray(op.originalSizeHu) || op.originalSizeHu.length !== 2) throw Error('Missing picture crop size');
          const [width, height] = op.originalSizeHu.map(number), c = ['left', 'top', 'right', 'bottom'].map(key => number(op.crop[key]));
          // RHWP's layer crop stores source-region endpoints in HWPUNIT,
          // unlike the trim amounts on the general PictureProperties API.
          if (!(width > 0 && height > 0 && c[0] >= 0 && c[1] >= 0 && c[2] > c[0] && c[3] > c[1] && c[2] <= width && c[3] <= height)) throw Error('Invalid picture crop');
          crop = [c[0] / width * image.naturalWidth, c[1] / height * image.naturalHeight,
            (c[2] - c[0]) / width * image.naturalWidth, (c[3] - c[1]) / height * image.naturalHeight];
        }
        ctx.drawImage(adjusted(image, op), crop[0], crop[1], crop[2], crop[3], b.x, b.y, b.width, b.height); return;
      }
      if (op.type === 'tabLeader') {
        const size = number(op.fontSize);
        if (op.rotation || op.isVertical || op.leadersComplete !== true || !(size > 0 && size <= 2000) || !Array.isArray(op.leaders) || op.leaders.length > 1000) throw Error('Unsupported object tab leader');
        ctx.strokeStyle = color(op.color) ?? '#000000'; ctx.lineWidth = Math.max(.5, size * .12); ctx.lineCap = 'round';
        ctx.setLineDash([.1, ctx.lineWidth * 2]);
        for (const leader of op.leaders) {
          const start = number(leader.startX), end = number(leader.endX);
          // RHWP puts stops in run-local coordinates, but a right tab can
          // extend past the associated text box. Verify the physical span in
          // the isolated object; the source clip still constrains its paint.
          const left = b.x + start, right = b.x + end;
          if (leader.fillType !== 3 || start < 0 || end <= start ||
              left < bounds.x || right > bounds.x + bounds.width)
            throw Error('Unsupported object tab leader');
          ctx.beginPath(); ctx.moveTo(b.x + start, b.y + size / 2); ctx.lineTo(b.x + end, b.y + size / 2); ctx.stroke();
        }
        return;
      }
      ctx.beginPath();
      if (op.type === 'line') {
        if ((s.startArrow && s.startArrow !== 'none') || (s.endArrow && s.endArrow !== 'none'))
          throw Error('Unsupported object line');
        const x = number(op.x1), y = number(op.y1), endX = number(op.x2), endY = number(op.y2);
        const width = number(s.width ?? .5);
        ctx.strokeStyle = color(s.color) ?? '#000000';
        if (s.lineType === 'thinThickDouble' || s.lineType === 'thickThinDouble') {
          // The rule occupies one nominal width across both strokes and
          // the clear strip. Offset along its normal, even when slanted.
          const len = Math.hypot(endX - x, endY - y);
          if (!len || width <= 0 || (s.dash && s.dash !== 'solid')) throw Error('Invalid double line');
          const direction = s.lineType === 'thinThickDouble' ? 1 : -1;
          for (const [offset, weight] of [[-.4, .2], [.3, .4]]) {
            const shift = direction * offset * width / len;
            const dx = (y - endY) * shift, dy = (endX - x) * shift;
            ctx.beginPath(); ctx.moveTo(x + dx, y + dy); ctx.lineTo(endX + dx, endY + dy);
            ctx.lineWidth = width * weight; ctx.stroke();
          }
          return;
        }
        if (s.lineType && s.lineType !== 'single') throw Error('Unsupported object line');
        ctx.moveTo(x, y); ctx.lineTo(endX, endY); ctx.lineWidth = width;
        dash(ctx, s.dash, width); ctx.stroke(); return;
      }
      if (op.type === 'ellipse') ctx.ellipse(b.x + b.width / 2, b.y + b.height / 2, b.width / 2, b.height / 2, 0, 0, Math.PI * 2);
      else if (op.type === 'rectangle') ctx.roundRect(b.x, b.y, b.width, b.height, Math.max(0, Math.min(number(op.cornerRadius ?? 0), b.width / 2, b.height / 2)));
      else if (op.type === 'path') {
        if (!Array.isArray(op.commands) || op.commands.length > 10000) throw Error('Invalid object path');
        for (const command of op.commands) {
          if (command.type === 'moveTo') ctx.moveTo(number(command.x), number(command.y));
          else if (command.type === 'lineTo') ctx.lineTo(number(command.x), number(command.y));
          else if (command.type === 'curveTo') ctx.bezierCurveTo(number(command.x1), number(command.y1), number(command.x2), number(command.y2), number(command.x), number(command.y));
          else if (command.type === 'closePath') ctx.closePath();
          else throw Error('Unsupported object path command');
        }
      } else if (op.type === 'polygon') {
        if (!Array.isArray(op.points) || op.points.length < 2 || op.points.length > 10000) throw Error('Invalid object polygon');
        op.points.forEach((p: any, i: number) => i ? ctx.lineTo(number(p.x), number(p.y)) : ctx.moveTo(number(p.x), number(p.y)));
        ctx.closePath();
      } else throw Error('Unsupported object operation');
      const fill = color(s.fillColor), stroke = color(s.strokeColor);
      if (fill) { ctx.fillStyle = fill; ctx.fill(); }
      if (stroke && number(s.strokeWidth ?? 0) > 0) { ctx.strokeStyle = stroke; ctx.lineWidth = s.strokeWidth; dash(ctx, s.strokeDash, ctx.lineWidth); ctx.stroke(); }
    } finally { ctx.restore(); }
  };
  count = 0;
  const render = (node: any, depth = 0) => {
    signal?.throwIfAborted();
    if (++count > 10000 || depth > 40) throw Error('Object drawing too complex');
    ctx.save();
    try {
      if (node.kind === 'group') for (const child of node.children ?? []) render(child, depth + 1);
      else if (node.kind === 'clipRect') { const b = box(node.clip); ctx.beginPath(); ctx.rect(b.x, b.y, b.width, b.height); ctx.clip(); render(node.child, depth + 1); }
      else if (node.kind === 'leaf') for (const op of node.ops ?? []) paint(op);
      else throw Error('Unsupported object node');
    } finally { ctx.restore(); }
  };
  try { render(root); return canvas.toDataURL('image/png'); }
  finally { releasePictures(); canvas.width = canvas.height = 0; }
}
