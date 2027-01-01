import JSZip from 'jszip';
import limits from '../electron/document-limits.json';

// A damaged amount can be perfectly valid XML. Validate the stored CRCs
// before replacing either the editor or the native HWP reader's document.
export async function readDocumentArchive(bytes: ArrayBuffer | Uint8Array, format: 'DOCX' | 'HWPX') {
  let directory: JSZip;
  try {
    directory = await JSZip.loadAsync(bytes);
  } catch (error) {
    if (error instanceof Error && /encrypted|password/i.test(error.message))
      throw new Error(`암호화된 ${format} 파일입니다. 암호를 해제한 사본을 열어 주세요.`);
    throw new Error(`${format} 파일을 읽을 수 없습니다. 파일 형식이나 손상 여부를 확인하세요.`);
  }

  // JSZip's checkCRC32 starts inflating entries immediately. Apply the
  // original size and entry limits in a metadata-only pass first.
  const entries = Object.values(directory.files);
  if (entries.length > 10000) throw new Error(`${format}에 내부 파일이 너무 많습니다.`);
  let total = 0;
  for (const entry of entries) {
    const size = (entry as { _data?: { uncompressedSize?: number } })._data?.uncompressedSize ?? 0;
    if (!Number.isSafeInteger(size) || size < 0) throw new Error(`${format} 내부 파일 크기가 올바르지 않습니다.`);
    total += size;
    if (total > limits.documentInflatedBytes)
      throw new Error(`압축을 푼 ${format} 크기가 ${limits.documentInflatedBytes / 1024 / 1024} MiB를 초과합니다.`);
  }
  const required = format === 'DOCX' ? ['word/document.xml', '[Content_Types].xml'] :
    ['Contents/content.hpf', 'Contents/header.xml'];
  if (!required.every(name => directory.file(name))) throw new Error(`유효한 ${format} 문서가 아닙니다.`);
  try {
    return await JSZip.loadAsync(bytes, { checkCRC32: true });
  } catch {
    throw new Error(`${format} 내부 데이터가 손상되었습니다. 정상 파일을 다시 열어 주세요.`);
  }
}
