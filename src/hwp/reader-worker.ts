import init, { HwpDocument } from '@rhwp/core';
import wasmUrl from '@rhwp/core/rhwp_bg.wasm?url';
import { readDocumentArchive } from '../document-archive';
import { nativeGlyphBaselines, type NativeBodyRun, type NativePaintedControl } from './export-binary-pages';
import { checkHwpxParts } from './package-check';
import { editableHwp, serializeHwp, hwpHtmlBytes } from './conversion';
import documentLimits from '../../electron/document-limits.json';
import type { HwpProgressReporter } from './progress';
import { readHwpLayoutMetadata, type HwpLayoutMetadata } from './layout-metadata';

let document: HwpDocument | undefined;
let layoutMetadata: HwpLayoutMetadata | undefined;
const ready = init({ module_or_path: fetch(wasmUrl).then(response => {
  if (!response.ok) throw new Error('HWP 읽기 모듈을 불러오지 못했습니다.');
  return response.arrayBuffer();
}) });
const scope = self as unknown as { onmessage: ((event: MessageEvent) => void) | null; postMessage(value: unknown, transfer?: Transferable[]): void };

scope.onmessage = async ({ data }) => {
  const { id, action } = data;
  let lastProgress = 0, lastLabel = '';
  const progress: HwpProgressReporter = value => {
    const now = performance.now();
    if (value.label !== lastLabel || (value.total !== undefined && value.completed === value.total) || now - lastProgress >= 80) {
      scope.postMessage({ id, kind: 'progress', progress: value }); lastProgress = now; lastLabel = value.label;
    }
  };
  try {
    if (['open', 'editable', 'export'].includes(action)) progress({ label: '한글 문서 처리 기능을 준비하는 중…' });
    await ready;
    let result: unknown;
    const transfer: Transferable[] = [];
    if (action === 'open') {
      const bytes = new Uint8Array(data.bytes);
      if (!bytes.length || bytes.length > documentLimits.documentFileBytes) throw new Error(`${documentLimits.documentFileBytes / 1024 / 1024} MiB 이하의 HWP/HWPX 문서를 선택하세요.`);
      let parts: Awaited<ReturnType<typeof checkHwpxParts>> | undefined;
      if (data.extension === 'hwpx') {
        parts = await checkHwpxParts(await readDocumentArchive(bytes, 'HWPX'));
      } else if (![0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1].every((value, i) => bytes[i] === value)) {
        throw new Error('HWP 5.x 문서가 아닙니다. 구형 HWP 3.x는 한글에서 HWP 5.x 또는 HWPX로 변환하세요.');
      }
      progress({ label: '문서 구조와 쪽 배치를 분석하는 중…' });
      // Publish the new document and its metadata together only after the
      // last page is valid. Keep the previous session usable after an error.
      const candidate = new HwpDocument(bytes);
      try {
        candidate.setFileName(data.name);
        const info = JSON.parse(candidate.getDocumentInfo());
        const count = candidate.pageCount();
        if (!Number.isSafeInteger(count) || count < 1 || count > 1000) throw new Error('1,000쪽 이하의 문서를 선택하세요.');
        progress({ label: '원본의 쪽·단 나누기를 확인하는 중…' });
        const metadata = await readHwpLayoutMetadata(bytes, data.extension === 'hwpx', parts);
        const pages = Array.from({ length: count }, (_, number) => {
          const { width, height } = JSON.parse(candidate.getPageInfo(number));
          if (![width, height].every(value => Number.isFinite(value) && value >= 50 && value <= 5000)) throw new Error('지원하지 않는 HWP 용지 크기입니다.');
          progress({ label: '원본 쪽 정보를 확인하는 중…', completed: number + 1, total: count, unit: '쪽' });
          return { width, height };
        });
        result = { count, pages, fonts: info.fontsUsed ?? [], version: info.version,
          warnings: JSON.parse(candidate.getValidationWarnings()).count ?? 0, conversionBlock: metadata.conversionBlock };
        document?.free();
        document = candidate;
        layoutMetadata = metadata;
      } catch (error) {
        candidate.free();
        throw error;
      }
    } else if (action === 'export') {
      if (!(data.htmlBytes instanceof ArrayBuffer) || data.htmlBytes.byteLength > documentLimits.hwpEditableHtmlBytes) throw new Error('편집용 변환 데이터의 크기가 올바르지 않습니다.');
      const output = serializeHwp(HwpDocument, new TextDecoder().decode(data.htmlBytes), data.page, data.format, progress, data.textBoxes, data.nativePrint);
      result = output; transfer.push(output.bytes.buffer as ArrayBuffer);
    } else {
      if (!document) throw new Error('문서를 먼저 열어 주세요.');
      if (action === 'page' || action === 'pageText' || action === 'geometry') {
        const page = data.page;
        if (!Number.isInteger(page) || page < 0 || page >= document.pageCount()) throw new Error('쪽 번호가 올바르지 않습니다.');
        const layout = JSON.parse(document.getPageTextLayout(page));
        if(action==='geometry') {
          const controls:NativePaintedControl[]=JSON.parse(document.getPageControlLayout(page)).controls ?? [];
          const tables=controls.filter(item=>item.type==='table' && !item.headerFooter);
          const pictures=controls.filter(item=>item.type==='image' && !item.headerFooter);
          const images=pictures.filter(item=>!item.cellPath?.length);
          const source:NativeBodyRun[]=(layout.runs ?? []).filter((run:NativeBodyRun)=>!run.headerFooter && run.paraIdx!==0xffffffff);
          // The reported top of a run sharing a line with a tall inline
          // picture is the top of the *image*. Read the real SVG baseline.
          const mixed=new Set(!images.length ? [] : source.filter(run=>!run.cellPath?.length && run.fontSize>0 &&
            run.h>run.fontSize*1.5 && images.some(img=>img.secIdx===run.secIdx && img.paraIdx===run.paraIdx &&
              Math.abs(img.y-run.y)<.5 && Math.abs(img.h-run.h)<.5)));
          const baseline=mixed.size ? nativeGlyphBaselines(document.renderPageSvg(page)) : null;
          const runs=source.map(run=>({text:run.text,secIdx:run.secIdx,paraIdx:run.parentParaIdx??run.paraIdx,
            cellPath:run.cellPath,charStart:run.charStart,charX:run.charX,x:run.x,y:run.y,h:run.h,w:run.w,
            imageBaseline:baseline && mixed.has(run) ? baseline(run) : undefined}));
          const info=JSON.parse(document.getPageInfo(page));
          const margins=[info.bodyLeft,info.marginTop+info.marginHeader,
            info.width-info.bodyRight,info.marginBottom+info.marginFooter];
          result={runs,tables,pictures,margins};
        } else if (action === 'pageText') result = (layout.runs ?? []).map((run: { text: string }) => run.text).join('\n');
        else {
          const svg = document.renderPageSvg(page);
          if (hwpHtmlBytes(svg) > documentLimits.hwpPageSvgBytes) throw new Error(`이 쪽의 그림·도형 데이터가 ${documentLimits.hwpPageSvgBytes / 1024 / 1024} MiB를 넘습니다.`);
          result = { svg, text:(layout.runs ?? []).map((run: { text: string }) => run.text).join('\n') };
        }
      } else if (action === 'editable') {
        const editable = editableHwp(document, progress, layoutMetadata, false, 0, true, data.windowsMetrics === true);
        progress({ label: '변환한 본문과 그림을 편집 화면으로 보내는 중…' });
        const htmlBytes = new TextEncoder().encode(editable.html).buffer;
        result = { page: editable.page, warnings: editable.warnings, htmlBytes, originalPages: document.pageCount() }; transfer.push(htmlBytes);
      } else if (action === 'text') {
        // The upstream source-text API omits text nested in some HWP table and
        // textbox controls. Copy the same layout runs that the reader paints.
        const pages: string[] = [];
        let size = 0;
        for (let i = 0; i < document.pageCount(); i++) {
          const runs: { text: string; x: number; y: number; w: number; h: number }[] = JSON.parse(document.getPageTextLayout(i)).runs ?? [];
          let text = '', previous: typeof runs[number] | undefined;
          for (const run of runs) {
            if (previous && Math.abs(run.y - previous.y) > Math.max(2, run.h * .35)) text += '\n';
            else if (previous && run.x - previous.x - previous.w > Math.max(4, run.h * .6)) text += '\t';
            text += run.text; previous = run;
          }
          size += new TextEncoder().encode(text).byteLength + 2;
          if (size > 4 * 1024 * 1024) throw new Error('복사할 문서 텍스트가 너무 큽니다. 필요한 쪽에서 직접 선택해 복사하세요.');
          pages.push(text);
        }
        result = pages.join('\n\n');
      }
      else throw new Error('지원하지 않는 읽기 작업입니다.');
    }
    scope.postMessage({ id, result }, transfer);
  } catch (error) {
    const message = String(error instanceof Error ? error.message : error);
    scope.postMessage({ id, error: /password|비밀번호|암호화|encrypted/i.test(message)
      ? '암호화된 문서는 읽을 수 없습니다. 한글에서 암호를 해제한 사본을 여세요.' : message });
  }
};
