import type { HwpDocument } from '@rhwp/core';
import { strFromU8, unzipSync } from 'fflate';
import { elementRanges } from './markup-ranges';

type PictureGeometry = {
  width: number; height: number; originalWidth: number; originalHeight: number;
  cropLeft: number; cropTop: number; cropRight: number; cropBottom: number;
};
type Crop = [number, number, number, number];
export type HwpxPictureCrops = Map<string, Crop | null>;

function cropKey(p: PictureGeometry) {
  return [p.width, p.height, p.originalWidth, p.originalHeight,
    p.cropLeft, p.cropTop, p.cropRight, p.cropBottom].join('/');
}

// HWPX clip endpoints refer to the embedded bitmap (imgDim). After
// replacing an image the shape's orgSz can still describe the old one.
// The engine reports margins relative to orgSz, clamped at zero. Match
// all eight numbers and reject conflicting clips with identical margins.
export function readHwpxPictureCrops(xml: string, crops: HwpxPictureCrops) {
  if (!xml.includes(':imgClip')) return true;
  for (const { inner } of elementRanges(xml, 'hp:pic')) {
    if (crops.size >= 10_000) return false;
    const numbers = new Map<string, number>();
    for (const tag of inner.matchAll(/<!--[\s\S]*?-->|<!\[CDATA\[[\s\S]*?\]\]>|<hp:(orgSz|sz|imgDim|imgClip)\b[^>]*>/g)) {
      if (!tag[1]) continue;
      for (const attr of tag[0].matchAll(/\s([a-z]+)\s*=\s*(["'])(\d+)\2/g)) {
        numbers.set(tag[1] + '.' + attr[1], Number(attr[3]));
      }
    }
    const n = (tag: string, name: string) => numbers.get(tag + '.' + name) ?? NaN;
    const width = n('sz', 'width'), height = n('sz', 'height');
    const originalWidth = n('orgSz', 'width'), originalHeight = n('orgSz', 'height');
    const w = n('imgDim', 'dimwidth'), h = n('imgDim', 'dimheight');
    const left = n('imgClip', 'left'), right = n('imgClip', 'right');
    const top = n('imgClip', 'top'), bottom = n('imgClip', 'bottom');
    if (![width, height, originalWidth, originalHeight, w, h].every(s => s > 0 && s <= 1_000_000) ||
        !(left < right && right <= w && top < bottom && bottom <= h)) continue;
    const key = cropKey({ width, height, originalWidth, originalHeight, cropLeft: left, cropTop: top,
      cropRight: Math.max(0, originalWidth - right), cropBottom: Math.max(0, originalHeight - bottom) });
    const clip: Crop = [left / w, top / h, (w - right) / w, (h - bottom) / h];
    const prior = crops.get(key);
    crops.set(key, prior === null || prior?.some((v, i) => v !== clip[i]) ? null : clip);
  }
  return true;
}

export function pictureCrop(p: PictureGeometry, crops?: HwpxPictureCrops): Crop {
  return crops?.get(cropKey(p)) ?? [p.cropLeft / p.originalWidth, p.cropTop / p.originalHeight,
    p.cropRight / p.originalWidth, p.cropBottom / p.originalHeight];
}

// The print layer exposes the watermark preset but omits its actual opacity.
// Only read numeric paint data from RHWP's own SVG, never render foreign markup.
export function watermarkOpacities(svg: string) {
  const candidates: { opacity: number; rect: number[]; start: number }[] = [];
  const pattern = /<g opacity="([0-9.]+)">\s*<image x="([^"]+)" y="([^"]+)" width="([^"]+)" height="([^"]+)"[^>]{0,256}?\shref="data:/g;
  for (const match of svg.matchAll(pattern)) {
    const opacity = Number(match[1]), rect = match.slice(2, 6).map(Number);
    if (opacity >= 0 && opacity <= 1 && rect.every(Number.isFinite))
      candidates.push({ opacity, rect, start: match.index! + match[0].length });
    if (candidates.length > 1024) throw Error('Too many watermark images');
  }
  return (bounds: { x: number; y: number; width: number; height: number }, mime: string, base64: string) => {
    const coords = [bounds.x, bounds.y, bounds.width, bounds.height];
    const prefix = mime + ';base64,';
    let result: number | undefined;
    for (const { rect, start, opacity } of candidates) {
      if (!coords.every((v, i) => Math.abs(v - rect[i]) < .001) || !svg.startsWith(prefix, start) ||
          !svg.startsWith(base64, start + prefix.length) || svg[start + prefix.length + base64.length] !== '"') continue;
      if (result !== undefined) return;
      result = opacity;
    }
    return result;
  };
}

/** Older binary pictures omit originalSizeHu in the drawing API. Resolve their
 * declared creation size from the normalized source, requiring exact asset
 * bytes and one unambiguous size. Never infer a size from the page bbox. */
export function objectImageSizes(doc: HwpDocument) {
  let metadataBytes = 0, imageBytes = 0;
  const parts = unzipSync(doc.exportHwpx(), { filter: file => {
    if (/^Contents\/(?:section\d+\.xml|content\.hpf)$/.test(file.name)) {
      if (file.originalSize > 32 * 1024 * 1024 || (metadataBytes += file.originalSize) > 96 * 1024 * 1024) throw Error('Object image metadata too large');
      return true;
    }
    if (!/^BinData\/[^/]+\.(?:png|jpe?g|gif|webp|bmp)$/i.test(file.name) || file.originalSize > 4 * 1024 * 1024 || imageBytes + file.originalSize > 4 * 1024 * 1024) return false;
    imageBytes += file.originalSize; return true;
  } });
  const attr = (tag: string, name: string) => tag.match(new RegExp(`\\b${name}="([^"]*)"`))?.[1] ?? '';
  const assets = new Map<string, Uint8Array>();
  for (const item of strFromU8(parts['Contents/content.hpf'] ?? new Uint8Array()).matchAll(/<opf:item\b[^>]*>/g)) {
    const href = attr(item[0], 'href');
    if (/^BinData\/[^/]+$/.test(href) && parts[href]) assets.set(attr(item[0], 'id'), parts[href]);
  }
  const pictures: { bytes: Uint8Array; size: [number, number] }[] = [];
  for (const [name, bytes] of Object.entries(parts)) if (/^Contents\/section\d+\.xml$/.test(name)) {
    for (const pic of elementRanges(strFromU8(bytes), 'hp:pic')) {
      const image = pic.inner.match(/<hc:img\b[^>]*>/)?.[0] ?? '', asset = assets.get(attr(image, 'binaryItemIDRef'));
      const dim = pic.inner.match(/<hp:imgDim\b[^>]*>/)?.[0] ?? '', org = pic.inner.match(/<hp:orgSz\b[^>]*>/)?.[0] ?? '';
      let size = [Number(attr(dim, 'dimwidth')), Number(attr(dim, 'dimheight'))];
      if (!size.every(n => Number.isFinite(n) && n > 0)) size = [Number(attr(org, 'width')), Number(attr(org, 'height'))];
      if (asset && size.every(n => Number.isFinite(n) && n > 0 && n <= 1_000_000)) pictures.push({ bytes: asset, size: size as [number, number] });
      if (pictures.length > 10000) throw Error('Too many object image sizes');
    }
  }
  return (bytes: Uint8Array): [number, number] | undefined => {
    let found: [number, number] | undefined;
    for (const pic of pictures) {
      if (pic.bytes.length !== bytes.length || !pic.bytes.every((value, i) => value === bytes[i])) continue;
      if (found && (found[0] !== pic.size[0] || found[1] !== pic.size[1])) return;
      found = pic.size;
    }
    return found;
  };
}
