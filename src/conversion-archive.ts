import JSZip from 'jszip';

export type BatchEntry = {
  source: string;
  output?: string;
  status: 'converted' | 'failed' | 'skipped';
  sourcePages?: number;
  outputPages?: number;
  warnings: string[];
};

const reportName = 'conversion-report.json';
const encoder = new TextEncoder();

// Leave space for the extension and numeric disambiguator in a 255-byte
// filename. Count whole Unicode code points rather than UTF-16 halves.
export function safeFileStem(name: string) {
  let result = '',
    bytes = 0;
  for (const point of name
    .normalize('NFC')
    .replace(/[\x00-\x1f<>:"/\\|?*]/g, '-')
    .trim()
    .replace(/^\.+/, '')) {
    bytes += encoder.encode(point).length;
    if (bytes > 230 || result.length + point.length > 160) break;
    result += point;
  }
  result = result.replace(/[. ]+$/, '') || '문서';
  return /^(?:CON|PRN|AUX|NUL|COM[1-9¹²³]|LPT[1-9¹²³]|__proto__)(?:\s*\.|$)/i.test(result) ? '_' + result : result;
}

// Use one namespace for files AND intermediate directories. In particular,
// "a.hwp" and "a.docx/b.hwp" cannot both claim a file named a.docx.
export function archiveNames() {
  const used = new Set([reportName]);
  const folders = new Map<string, string>();
  const counters = new Map<string, number>();
  function reserve(parent: string, stem: string, ext: string) {
    const key = (parent + stem + ext).toLowerCase();
    let index = counters.get(key) ?? 1;
    for (;;) {
      const output = parent + stem + (index === 1 ? '' : ' (' + index + ')') + ext;
      const id = output.toLowerCase();
      index++;
      if (used.has(id)) continue;
      used.add(id);
      counters.set(key, index);
      return output;
    }
  }
  return (source: string, extension: 'docx' | 'hwpx' | 'hwp') => {
    const pieces = source.split('/');
    const basename = pieces.pop()!.replace(/\.(?:docx|hwpx?)$/i, '');
    let raw = '',
      parent = '';
    for (const piece of pieces) {
      raw += piece + '/';
      let folder = folders.get(raw);
      if (folder === undefined) {
        folder = reserve(parent, safeFileStem(piece), '') + '/';
        folders.set(raw, folder);
      }
      parent = folder;
    }
    const output = reserve(parent, safeFileStem(basename), '.' + extension);
    if (encoder.encode(output).length > 65520) throw Error('하위 폴더 경로가 ZIP 파일 이름 제한을 초과합니다.');
    return output;
  };
}

// Store the already compressed documents unchanged. Periodically hand
// bytes to Blob storage instead of constructing another archive-sized
// typed array. Cancellation stops the producer as well as the dialog.
function pack(zip: JSZip, signal: AbortSignal): Promise<Blob> {
  signal.throwIfAborted();
  return new Promise((resolve, reject) => {
    const stream = zip.generateInternalStream({ type: 'uint8array', compression: 'STORE', streamFiles: true });
    const parts: BlobPart[] = [],
      pending: ArrayBuffer[] = [];
    let length = 0;
    const cleanup = () => signal.removeEventListener('abort', abort);
    const abort = () => {
      stream.pause();
      cleanup();
      reject(signal.reason);
    };
    signal.addEventListener('abort', abort, { once: true });
    stream
      .on('data', (bytes) => {
        pending.push(bytes.slice().buffer);
        length += bytes.byteLength;
        if (length >= 1024 * 1024) {
          parts.push(new Blob(pending));
          pending.length = 0;
          length = 0;
        }
      })
      .on('end', () => {
        cleanup();
        resolve(new Blob([...parts, ...pending], { type: 'application/zip' }));
      })
      .on('error', (error) => {
        cleanup();
        reject(error);
      })
      .resume();
  });
}

/** Each volume opens on its own, includes its own report, and never
 * divides an editable document. Use the same path map for all volumes. */
export class ConversionArchive {
  private zip = new JSZip();
  private pending: BatchEntry[] = [];
  private volumes: Blob[] = [];
  private size = 0;
  private outputs = 0;
  private nextName = archiveNames();
  constructor(
    private target: string,
    private limit: number,
    private signal: AbortSignal,
  ) {}

  private async seal() {
    const converted = this.outputs;
    const failed = this.pending.filter((r) => r.status === 'failed').length;
    this.zip.file(
      reportName,
      JSON.stringify(
        {
          target: this.target,
          part: this.volumes.length + 1,
          converted,
          failed,
          records: this.pending,
        },
        null,
        2,
      ),
    );
    this.volumes.push(await pack(this.zip, this.signal));
    this.zip = new JSZip();
    this.pending = [];
    this.size = 0;
    this.outputs = 0;
  }

  async add(entry: BatchEntry, result?: { extension: 'docx' | 'hwpx' | 'hwp'; blob: Blob }) {
    this.signal.throwIfAborted();
    if (result) {
      // Traditional ZIP uses a 16-bit file count. Reserve an entry for
      // the report and avoid the ZIP64 sentinel.
      if (this.outputs && (this.size + result.blob.size > this.limit || this.outputs >= 65533)) await this.seal();
      this.signal.throwIfAborted();
      try {
        const output = this.nextName(entry.source, result.extension);
        const bytes = await result.blob.arrayBuffer();
        this.signal.throwIfAborted();
        this.zip.file(output, bytes, { createFolders: false });
        entry.output = output;
        entry.status = 'converted';
        this.outputs++;
        this.size += bytes.byteLength;
      } catch (error) {
        this.signal.throwIfAborted();
        entry.status = 'failed';
        entry.warnings.push(error instanceof Error ? error.message : String(error));
      }
    }
    this.pending.push(entry);
  }
  async finish() {
    await this.seal();
    this.signal.throwIfAborted();
    const count = this.volumes.length;
    return this.volumes.map(
      (blob, index) =>
        new File([blob], 'Word Studio 변환 결과' + (count === 1 ? '' : ' ' + (index + 1) + '-' + count) + '.zip', {
          type: blob.type,
        }),
    );
  }
}
