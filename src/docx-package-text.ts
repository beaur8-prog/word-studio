import type JSZip from 'jszip';

// XML 1.0 permits tabs and line endings, but not other C0 controls or
// unpaired surrogates. Unicode mode keeps real pairs (including emoji) intact.
const invalid = /[\u0000-\u0008\u000b\u000c\u000e-\u001f\ud800-\udfff\ufffe\uffff]/u;
const code = (char: string) => 'U+' + char.charCodeAt(0).toString(16).padStart(4, '0').toUpperCase();

export function wordInputText(text: string, notify?: (message: string) => void) {
  if (!invalid.test(text)) return text;
  notify?.('Word에서 지원하지 않는 문자를 문자 코드로 표시했습니다.');
  return text.replace(new RegExp(invalid.source, 'gu'), char => '[' + code(char) + ']');
}

// Non-paste paths include older recovery records, comments and page metadata.
// Do not silently alter them or commit a DOCX that cannot be opened again.
export function checkWordText(value: unknown): void {
  if (typeof value === 'string') {
    const match = invalid.exec(value);
    if (match) throw new Error('Word에서 지원하지 않는 문자(' + code(match[0]) + ')를 지우거나 바꿔 주세요.');
  } else if (value && typeof value === 'object') {
    for (const child of Object.values(value)) checkWordText(child);
  }
}

/** Keep a surrogate pair together before JSZip splits strings into 16 KiB chunks. */
export async function encodeDocxXmlParts(zip: JSZip): Promise<void> {
  const encoder = new TextEncoder();
  for (const part of Object.values(zip.files)) {
    if (!part.dir && /\.(xml|rels)$/.test(part.name))
      zip.file(part.name, encoder.encode(await part.async('string')));
  }
}
