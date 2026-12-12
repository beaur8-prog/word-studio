import type { HwpDocument } from '@rhwp/core';
import { strFromU8, unzipSync } from 'fflate';
import { elementRanges } from './markup-ranges';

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
