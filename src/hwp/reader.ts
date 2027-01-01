import type { HwpExportTextBox } from './export-textboxes';
import type { NativePrintPlan } from './export-table-lead';
import DOMPurify from 'dompurify';
import type { EditableHwp } from './conversion';
import type { PageSettings } from '../types';
import documentLimits from '../../electron/document-limits.json';
import { checkHwpHtmlSize, hwpHtmlBytes } from './conversion';
import type { HwpProgressReporter } from './progress';
import { prepareEditableHwp } from './svg-images';
import { useWindowsHwpMetrics } from './layout-platform';

export interface HwpPageSize { width: number; height: number }
export interface HwpInfo { count: number; fonts: string[]; version: string; warnings: number; pages: HwpPageSize[]; conversionBlock?: string }
export interface HwpPage { svg: string; text: string; width: number; height: number }

/** Only inert SVG paint from the local parser reaches the document. */
export function safeHwpSvg(source: string): Pick<HwpPage, 'svg' | 'width' | 'height'> {
  const sanitized = DOMPurify.sanitize(source, { USE_PROFILES: { svg: true, svgFilters: true },
    FORBID_TAGS: ['style', 'script', 'foreignObject', 'a', 'animate', 'animateMotion', 'animateTransform', 'set'], ADD_ATTR: ['xml:space'] });
  const doc = new DOMParser().parseFromString(sanitized, 'image/svg+xml');
  const svg = doc.documentElement;
  if (svg.localName !== 'svg' || doc.querySelector('parsererror')) throw new Error('HWP 쪽을 표시하지 못했습니다.');
  // SVG fragment IDs are document-global, including across different inline
  // SVG roots. Multiple printed pages must not reuse another page's cell clip.
  const prefix = `hwp-${crypto.randomUUID()}-`, ids = new Map<string, string>();
  for (const el of [svg, ...svg.querySelectorAll('*')]) {
    const id = el.getAttribute('id');
    if (id) { const next = prefix + ids.size; ids.set(id, next); el.setAttribute('id', next); }
  }
  for (const el of [svg, ...svg.querySelectorAll('*')]) {
    for (const attribute of [...el.attributes]) {
      const value = attribute.value.trim();
      if (/^(?:href|xlink:href)$/i.test(attribute.name)) {
        if (value.startsWith('#') && ids.has(value.slice(1))) attribute.value = '#' + ids.get(value.slice(1));
        else if (!/^data:image\/(?:png|jpeg|gif|webp|bmp);base64,[a-z0-9+/=\s]+$/i.test(value)) el.removeAttributeNode(attribute);
      } else if (/url\s*\(/i.test(value)) {
        const reference = value.match(/^url\(\s*['"]?#([\w.-]+)['"]?\s*\)$/)?.[1];
        if (reference && ids.has(reference)) attribute.value = `url(#${ids.get(reference)})`; else el.removeAttributeNode(attribute);
      }
    }
  }
  const width = Number(svg.getAttribute('width')), height = Number(svg.getAttribute('height'));
  if (![width, height].every(value => Number.isFinite(value) && value >= 50 && value <= 5000)) throw new Error('지원하지 않는 HWP 용지 크기입니다.');
  return { svg: new XMLSerializer().serializeToString(svg), width, height };
}

export class HwpReaderSession {
  private worker = new Worker(new URL('./reader-worker.ts', import.meta.url), { type: 'module' });
  private next = 0;
  private closed = false;
  private previewAbort = new AbortController();
  private active?: number;
  private queue: number[] = [];
  private pending = new Map<number, { action: string; payload: object; transfer: Transferable[]; onProgress?: HwpProgressReporter; resolve(value: unknown): void; reject(error: Error): void; timer?: ReturnType<typeof setTimeout> }>();
  constructor() {
    this.worker.onmessage = ({ data }) => {
      const request = this.pending.get(data.id);
      if (!request) return;
      // Progress is not a response: keep the request, its original deadline,
      // and the serial Worker slot until the actual result or error arrives.
      if (data.kind === 'progress') { request.onProgress?.(data.progress); return; }
      clearTimeout(request.timer); this.pending.delete(data.id);
      if (this.active === data.id) this.active = undefined;
      if (data.error) request.reject(new Error(data.error)); else request.resolve(data.result);
      this.dispatch();
    };
    this.worker.onerror = () => this.close('HWP 해석 중 오류가 발생했습니다. 다른 문서를 열어 주세요.');
  }
  private dispatch() {
    if (this.closed || this.active !== undefined) return;
    const id = this.queue.shift();
    if (id === undefined) return;
    const request = this.pending.get(id)!;
    this.active = id;
    // Start the timeout when work actually reaches the Worker. Scrolling during
    // a long conversion must not time out a page merely waiting in the queue.
    const timeout = ['editable', 'export'].includes(request.action) ? 180000 : request.action === 'open' ? 120000 : 45000;
    request.timer = setTimeout(() => this.close('HWP 처리 시간이 초과됐습니다. 그림을 줄이거나 문서를 나눠 주세요.'), timeout);
    try { this.worker.postMessage({ id, action: request.action, ...request.payload }, request.transfer); }
    catch (error) {
      clearTimeout(request.timer); this.pending.delete(id); this.active = undefined;
      request.reject(error instanceof Error ? error : new Error(String(error))); this.dispatch();
    }
  }
  private call<T>(action: string, payload: object = {}, transfer: Transferable[] = [], onProgress?: HwpProgressReporter): Promise<T> {
    if (this.closed) return Promise.reject(new Error('읽기 작업이 취소됐습니다.'));
    const id = ++this.next;
    return new Promise<T>((resolve, reject) => {
      this.pending.set(id, { action, payload, transfer, onProgress, resolve: value => resolve(value as T), reject });
      if (this.active !== undefined) onProgress?.({ label: '앞선 문서 처리가 끝나기를 기다리는 중…' });
      this.queue.push(id); this.dispatch();
    });
  }
  async open(file: File, onProgress?: HwpProgressReporter): Promise<HwpInfo> {
    if (!file.size || file.size > documentLimits.documentFileBytes) throw new Error(`${documentLimits.documentFileBytes / 1024 / 1024} MiB 이하의 HWP/HWPX 문서를 선택하세요.`);
    onProgress?.({ label: '문서 파일을 읽는 중…' });
    const bytes = await file.arrayBuffer();
    return this.call('open', { bytes, name: file.name, extension: file.name.split('.').pop()?.toLowerCase() }, [bytes], onProgress);
  }
  discardQueuedPages(keep: ReadonlySet<number>) {
    this.queue = this.queue.filter(id => {
      const request = this.pending.get(id)!, payload = request.payload as { page?: number; purpose?: string };
      if (request.action !== 'page' || payload.purpose !== 'view' || keep.has(payload.page!)) return true;
      this.pending.delete(id); request.reject(new Error('쪽 읽기 작업이 취소됐습니다.')); return false;
    });
  }
  protectQueuedPage(index: number) {
    for (const id of this.queue) {
      const request = this.pending.get(id)!, payload = request.payload as { page?: number; purpose?: string };
      if (request.action === 'page' && payload.page === index) payload.purpose = 'print';
    }
  }
  async page(index: number, purpose: 'view' | 'print' = 'view'): Promise<HwpPage> {
    const page = await this.call<{ svg: string; text: string }>('page', { page: index, purpose });
    return { ...page, ...safeHwpSvg(page.svg) };
  }
  text(): Promise<string> { return this.call('text'); }
  /** Geometry is requested only by the local layout regression runner.
   * It comes from the very same open document as the viewer and conversion. */
  layoutPage(index:number) {
    return this.call<{runs: Record<string,unknown>[];tables: Record<string,unknown>[];pictures: Record<string,unknown>[];margins:number[]}>('geometry',{page:index});
  }
  pageText(index: number): Promise<string> { return this.call('pageText', { page: index }); }
  async editable(onProgress?: HwpProgressReporter): Promise<EditableHwp> {
    const started = performance.now();
    const result = await this.call<Omit<EditableHwp, 'html'> & { htmlBytes: ArrayBuffer }>('editable', { windowsMetrics: useWindowsHwpMetrics() }, [], onProgress);
    onProgress?.({ label: '변환한 편집 데이터를 준비하는 중…' });
    return prepareEditableHwp({ page: result.page, originalPages: result.originalPages, warnings: result.warnings, html: new TextDecoder().decode(result.htmlBytes) }, onProgress, AbortSignal.any([this.previewAbort.signal,
      AbortSignal.timeout(Math.max(1, Math.ceil(180000 - (performance.now() - started))))]));
  }
  export(html: string, page: PageSettings, format: 'hwp' | 'hwpx', onProgress?: HwpProgressReporter, textBoxes?: HwpExportTextBox[], nativePrint?: NativePrintPlan): Promise<{ bytes: Uint8Array; pages: number; warnings: string[] }> {
    checkHwpHtmlSize(hwpHtmlBytes(html));
    const htmlBytes = new TextEncoder().encode(html).buffer;
    return this.call('export', { htmlBytes, page, format, textBoxes, nativePrint }, [htmlBytes], onProgress);
  }
  close(message = '읽기 작업이 취소됐습니다.') {
    this.previewAbort.abort(new Error(message));
    if (this.closed) return;
    this.closed = true; this.worker.terminate();
    for (const request of this.pending.values()) { clearTimeout(request.timer); request.reject(new Error(message)); }
    this.pending.clear(); this.queue = []; this.active = undefined;
  }
}
