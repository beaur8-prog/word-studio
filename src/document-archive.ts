import JSZip from 'jszip';
import { buf as crc32 } from 'crc-32';
import limits from '../electron/document-limits.json' with { type: 'json' };

type Format = 'DOCX' | 'HWPX';
type StoredEntry = JSZip.JSZipObject & {
  _data?: { uncompressedSize?: number; crc32?: number };
  internalStream(type: 'uint8array'): JSZip.JSZipStreamHelper<Uint8Array>;
};

// JSZip returns only the last file for duplicate names, including names
// that are identical after path normalization. Reject ambiguities before
// passing the same bytes on to a second, independent reader (HWPX).
function entryCount(bytes: ArrayBuffer | Uint8Array) {
  const view = bytes instanceof Uint8Array
    ? new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength) : new DataView(bytes);
  const first = Math.max(0, view.byteLength - 22 - 0xffff);
  for (let i = view.byteLength - 22; i >= first; --i) {
    if (view.getUint32(i, true) !== 0x06054b50 || i + 22 + view.getUint16(i + 20, true) !== view.byteLength) continue;
    const count = view.getUint16(i + 10, true);
    if (count !== 0xffff || i < 20 || view.getUint32(i - 20, true) !== 0x07064b50) return count;
    const index = Number(view.getBigUint64(i - 12, true));
    if (index + 56 <= i - 20 && view.getUint32(index, true) === 0x06064b50)
      return Number(view.getBigUint64(index + 32, true));
    break;
  }
  throw Error('Invalid package directory');
}

// checkCRC32 starts inflating the whole archive at once. Only keep a
// running checksum per active part, and stop if actual bytes exceed the
// declared size. JSZip represents an empty part as an empty promise.
function checkEntry(entry: StoredEntry) {
  const size = entry._data?.uncompressedSize ?? 0;
  if (entry.dir || !size) return Promise.resolve();
  return new Promise<void>((resolve, reject) => {
    let emitted = 0, digest = 0;
    const stream = entry.internalStream('uint8array');
    stream.on('data', chunk => {
      emitted += chunk.length;
      if (emitted > size) {
        stream.pause();
        reject(Error('Document length mismatch'));
        return;
      }
      digest = crc32(chunk, digest);
    });
    stream.on('error', reject);
    stream.on('end', () => {
      if (emitted !== size || digest !== entry._data?.crc32) reject(Error('Document checksum mismatch'));
      else resolve();
    });
    stream.resume();
  });
}

export async function readDocumentArchive(bytes: ArrayBuffer | Uint8Array, format: Format) {
  let directory: JSZip, count: number;
  const tooMany = format + '에 내부 파일이 너무 많습니다.';
  try {
    count = entryCount(bytes);
    if (count > 10000) throw Error(tooMany);
    directory = await JSZip.loadAsync(bytes);
  } catch (error) {
    if (error instanceof Error && error.message === tooMany) throw error;
    if (error instanceof Error && /encrypted|password/i.test(error.message))
      throw new Error('암호화된 ' + format + ' 파일입니다. 암호를 해제한 사본을 열어 주세요.');
    throw new Error(format + ' 파일을 읽을 수 없습니다. 파일 형식이나 손상 여부를 확인하세요.');
  }
  const entries = Object.values(directory.files) as StoredEntry[];
  if (entries.length !== count) throw new Error(format + ' 내부 파일 이름이 중복되거나 목록이 손상되었습니다.');
  let total = 0;
  for (const entry of entries) {
    if ((entry.unsafeOriginalName && entry.name !== entry.unsafeOriginalName) ||
        /^(?:[a-z]:|\/)|[\\\0]|(?:^|\/)\.\.(?:\/|$)/i.test(entry.name))
      throw new Error(format + ' 내부 파일 경로가 올바르지 않습니다.');
    const size = entry._data?.uncompressedSize ?? 0;
    if (!Number.isSafeInteger(size) || size < 0) throw new Error(format + ' 내부 파일 크기가 올바르지 않습니다.');
    total += size;
    if (total > limits.documentInflatedBytes)
      throw new Error('압축을 푼 ' + format + ' 크기가 ' + limits.documentInflatedBytes / 1024 / 1024 + ' MiB를 초과합니다.');
  }
  const required = format === 'DOCX' ? ['word/document.xml', '[Content_Types].xml'] :
    ['Contents/content.hpf', 'Contents/header.xml'];
  if (!required.every(name => directory.file(name))) throw new Error('유효한 ' + format + ' 문서가 아닙니다.');
  try {
    for (let i = 0; i < entries.length; i += 4) await Promise.all(entries.slice(i, i + 4).map(checkEntry));
  } catch {
    throw new Error(format + ' 내부 데이터가 손상되었습니다. 정상 파일을 다시 열어 주세요.');
  }
  return directory;
}
