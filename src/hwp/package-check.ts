import { parser } from 'sax';
import type JSZip from 'jszip';
import { hwpxLayoutParts } from './layout-metadata';

type Part = JSZip.JSZipObject & { internalStream(type: 'uint8array'): JSZip.JSZipStreamHelper<Uint8Array> };

// A document with good checksums can still have an incomplete section. The
// native reader may recover its prefix. Never replace an active document
// with that partial result, and do not build a second DOM in the worker.
function checkXml(part: JSZip.JSZipObject, root: 'head' | 'package' | 'sec') {
  const bad = new Error('HWPX ' + ({head:'머리 정보', package:'파일 목록', sec:'본문 구역'})[root] + ' 손상을 확인했습니다.');
  const sax = parser(true, { strictEntities: true });
  const decoder = new TextDecoder('utf-8', { fatal: true });
  let depth = 0, opened = false;
  sax.onerror = sax.ondoctype = () => { throw bad; };
  sax.onopentag = tag => {
    if (!depth && (opened || tag.name.split(':').pop() !== root)) throw bad;
    if (++depth > 256) throw bad;
    opened = true;
  };
  sax.onclosetag = () => { if (--depth < 0) throw bad; };
  return new Promise<void>((resolve, reject) => {
    const stream = (part as Part).internalStream('uint8array');
    stream.on('data', chunk => {
      try { sax.write(decoder.decode(chunk, { stream: true })); }
      catch { stream.pause(); reject(bad); }
    });
    stream.on('error', () => reject(bad));
    stream.on('end', () => {
      try {
        sax.write(decoder.decode());
        sax.close();
        if (!opened || depth) throw bad;
        resolve();
      } catch { reject(bad); }
    });
    stream.resume();
  });
}

export async function checkHwpxParts(zip: JSZip) {
  await checkXml(zip.file('Contents/content.hpf')!, 'package');
  const parts = await hwpxLayoutParts(zip).catch(() => {
    throw new Error('HWPX 본문 구역이 없거나 파일 목록이 올바르지 않습니다.');
  });
  await checkXml(zip.file('Contents/header.xml')!, 'head');
  const seen = new Set<string>();
  for (const file of parts.sections) {
    if (seen.has(file.name)) throw new Error('HWPX의 같은 본문 구역이 중복 등록되었습니다.');
    seen.add(file.name);
    await checkXml(file, 'sec');
  }
  return parts;
}
