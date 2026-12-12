import { restoreMetafileGdi } from './metafile-gdi';
import type { HwpDocument } from '@rhwp/core';

const blank = 'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVQIHWP4z8DwHwAFgAI/ScLbtAAAAABJRU5ErkJggg==';
const limit = 4 * 1024 * 1024;
const attribute = (text: string) => text.replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' })[c]!);

export function renderMetafile(source: HwpDocument, bytes: Uint8Array, type: 'emf' | 'wmf'): string {
  const isolated = (source.constructor as typeof HwpDocument).createEmpty();
  try {
    isolated.createBlankDocument();
    isolated.insertPicture(0, 0, 0, '[]', bytes, 15000, 15000, 200, 200, type, type + ' asset');
    const images = [...isolated.renderPageSvgWithProfile(0, 'print').matchAll(/<image\b[^>]*>/g)];
    const embedded = images.length === 1 && images[0][0].match(/\bhref="data:image\/svg\+xml;base64,([A-Za-z0-9+/=]+)"/);
    if (!embedded || embedded[1].length > Math.ceil(limit / 3) * 4) throw Error('벡터 그림의 모양을 변환하지 못했습니다.');
    const svg = new TextDecoder().decode(Uint8Array.from(atob(embedded[1]), c => c.charCodeAt(0)));
    if (!/^<svg\b/.test(svg)) throw Error('벡터 그림의 모양을 변환하지 못했습니다.');
    return svg;
  } finally { isolated.free(); }
}

/** The native clipboard bridge labels EMF and WMF as octet-stream. Convert the asset
 * alone with the same native SVG renderer used by the reader, never a page
 * screenshot or a similarly positioned picture from the original document.
 * MS-EMF 2.3.4.2: EMR_HEADER type 1, ENHMETA_SIGNATURE at offset 40. */
export function metafilePreview(html: string, source: HwpDocument, cache: Map<string, string>): string {
  return html.replace(/<img\b[^>]*>/g, image => {
    const encoded = image.match(/\bsrc="data:(?:application\/octet-stream|image\/(?:x-)?[ew]mf);base64,([A-Za-z0-9+/=]+)"/);
    if (!encoded) return image;
    const head = Uint8Array.from(atob(encoded[1].slice(0, 128)), c => c.charCodeAt(0));
    if (head.length < 40) return image;
    const view = new DataView(head.buffer);
    // Placeable WMF has a 22-byte Aldus header before the standard METAHEADER.
    const offset = view.getUint32(0, true) === 0x9ac6cdd7 ? 22 : 0;
    const wmf = (!offset || view.getUint16(14, true) > 0) &&
      [1, 2].includes(view.getUint16(offset, true)) && view.getUint16(offset + 2, true) === 9 &&
      [0x100, 0x300].includes(view.getUint16(offset + 4, true)) && view.getUint16(offset + 16, true) === 0;
    if (!wmf && (head.length < 88 || view.getUint32(0, true) !== 1 || view.getUint32(40, true) !== 0x464d4520)) return image;
    if (encoded[1].length > Math.ceil(limit / 3) * 4) throw Error('벡터 그림이 너무 커서 안전하게 변환하지 못했습니다.');
    let svg = cache.get(encoded[1]);
    if (!svg) {
      const bytes = Uint8Array.from(atob(encoded[1]), c => c.charCodeAt(0));
      const header = view.getUint32(4, true);
      if (wmf) {
        const length = view.getUint32(offset + 6, true) * 2;
        if (length < 24 || length + offset > bytes.length) return image;
        try { svg = renderMetafile(source, bytes, 'wmf'); } catch { return image; }
      } else {
        if (header < 88 || header > bytes.length || view.getUint32(48, true) !== bytes.length) throw Error('벡터 그림의 파일 구조가 올바르지 않습니다.');
        svg = restoreMetafileGdi(renderMetafile(source, bytes, 'emf'), bytes);
      }
      if (cache.size >= 128) throw Error('벡터 그림이 너무 많습니다.');
      cache.set(encoded[1], svg);
    }
    return image.replace(encoded[0], `src="${blank}" data-hwp-metafile="${wmf ? 'wmf' : 'true'}" data-hwp-svg="${attribute(svg)}"`);
  });
}
