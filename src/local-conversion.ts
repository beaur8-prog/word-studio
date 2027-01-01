import JSZip from 'jszip';
import { generateHTML } from '@tiptap/react';
import { editorExtensions, parseDocumentHtml } from './extensions';
import { exportDocx, importFile, validateDocument, documentFileLimit } from './document-io';
import { withoutEditorReflow } from './editor-layout-task';
import { createPrintLayout } from './print-layout';
import { wordLayoutOptions } from './word-trailing-spaces';
import { sanitizeImportedHtml } from './document-html';
import { exportEditableHwp, importEditableHwp, previewEditableHwp } from './hwp/editing';
import { HwpReaderSession } from './hwp/reader';
import type { HwpProgressReporter } from './hwp/progress';
import type { StudioDocument } from './types';
import { isAndroidRuntime, saveAndroidFile } from './android/platform';

export type HancomFormat = 'hwpx' | 'hwp';
export type BatchTarget = HancomFormat | 'docx' | 'auto';
export type Conversion = HancomFormat | 'batch';
export type ConversionResult = {
  file: File;
  extension: HancomFormat | 'zip';
  warnings: string[];
  summary: string;
};
export type BatchEntry = {
  source: string;
  output?: string;
  status: 'converted' | 'failed' | 'skipped';
  sourcePages?: number;
  outputPages?: number;
  warnings: string[];
};
type Source = { document: StudioDocument; warnings: string[]; originalPages?: number };

// Directory jobs, comparisons and the local layout probe must use the same
// pagination checks and measured source spacing as the interactive reader.
export async function editableFromSession(session:HwpReaderSession,name:string,signal:AbortSignal,report?:HwpProgressReporter) {
  const source=await session.editable(report);
  signal.throwIfAborted();
  const clean=sanitizeImportedHtml(source.html);
  const preview=await previewEditableHwp({...source,html:clean.html,warnings:[...source.warnings,...clean.warnings]},name,report,signal);
  signal.throwIfAborted();
  return {document:validateDocument(importEditableHwp(preview,name)),warnings:preview.warnings};
}

export async function readLocalDocument(file: File, signal: AbortSignal, report?: HwpProgressReporter): Promise<Source> {
  signal.throwIfAborted();
  if (/\.hwpx?$/i.test(file.name)) {
    const session = new HwpReaderSession();
    const close = () => session.close();
    signal.addEventListener('abort', close, { once: true });
    try {
      const info = await session.open(file, report);
      if (info.conversionBlock) throw Error(info.conversionBlock);
      return { ...await editableFromSession(session,file.name,signal,report),originalPages:info.count };
    } finally {
      signal.removeEventListener('abort', close);
      session.close();
    }
  }
  if (!/\.docx$/i.test(file.name)) throw Error('HWP, HWPX 또는 DOCX 문서를 선택하세요.');
  const opened = await importFile(file);
  signal.throwIfAborted();
  const doc = opened.document;
  if (opened.html !== undefined) doc.content = parseDocumentHtml(opened.html);
  return { document: validateDocument(doc), warnings: opened.warnings };
}

export async function measuredPages(doc: StudioDocument, signal: AbortSignal) {
  const layout = await createPrintLayout(generateHTML(doc.content, editorExtensions), doc.page, undefined, signal,
    { ...wordLayoutOptions(doc), interactive: true, nativeDesktop: !!window.wordDesktop });
  try { return layout.pages; } finally { layout.dispose(); }
}

// The path is used only inside a new archive. Never use an input directory
// as a write destination. Windows also reserves these names with extensions.
function component(name: string) {
  const clean = name.normalize('NFC').replace(/[\x00-\x1f<>:"/\\|?*]/g, '-').trim()
    .replace(/^\.+/, '').slice(0, 160).replace(/[. ]+$/, '') || '문서';
  return /^(?:CON|PRN|AUX|NUL|COM[1-9¹²³]|LPT[1-9¹²³]|__proto__)(?:\.|$)/i.test(clean) ? '_' + clean : clean;
}
function outputName(source: string, extension: string, names: Set<string>) {
  const path = source.split('/').map(component);
  const base = path.pop()!.replace(/\.(?:docx|hwpx?)$/i, '');
  for (let i = 1; ; i++) {
    const output = [...path, base + (i === 1 ? '' : ' (' + i + ')') + '.' + extension].join('/');
    const key = output.toLowerCase();
    if (names.has(key)) continue;
    names.add(key);
    return output;
  }
}

export async function prepareHancom(doc: StudioDocument, extension: HancomFormat, signal: AbortSignal,
  report: HwpProgressReporter): Promise<ConversionResult> {
  const result = await withoutEditorReflow(() => exportEditableHwp(doc, extension, report, signal));
  signal.throwIfAborted();
  if (result.blob.size > documentFileLimit(extension)) throw Error('변환한 한글 문서가 열기 제한인 128 MiB를 초과합니다.');
  const name = component(doc.title.replace(/\.(docx|hwpx?)$/i, '')) + '.' + extension;
  return {
    extension, file: new File([result.blob], name, { type: result.blob.type }), warnings: result.warnings,
    summary: `Word 인쇄 ${result.wordPages}쪽 → ${extension.toUpperCase()} 다시 열기 ${result.outputPages}쪽`,
  };
}

export function batchFormat(name: string, target: BatchTarget) {
  if (/^~\$/.test(name)) return;
  if (/\.docx$/i.test(name)) return target === 'docx' ? undefined : target === 'auto' ? 'hwpx' : target;
  if (/\.hwpx?$/i.test(name) && (target === 'auto' || target === 'docx')) return 'docx';
}

/** Retain at most one live document/worker at a time. Only finished outputs
 * and a JSON report are included. One unreadable input never stops its siblings. */
export async function prepareBatch(files: File[], target: BatchTarget, signal: AbortSignal,
  report: HwpProgressReporter): Promise<ConversionResult> {
  const zip = new JSZip(), used = new Set<string>(), records: BatchEntry[] = [];
  let bytes = 0, converted = 0, failed = 0;
  const maxBytes = (isAndroidRuntime() ? 112 : 240) * 1024 * 1024;
  for (const file of files) {
    signal.throwIfAborted();
    const source = file.webkitRelativePath || file.name;
    const entry: BatchEntry = { source, status: 'skipped', warnings: [] };
    records.push(entry);
    const format = batchFormat(file.name, target);
    if (!format) continue;
    const progress: HwpProgressReporter = ({ label }) => report({
      label: file.name + ' · ' + label, completed: records.length - 1, total: files.length, unit: '개',
    });
    progress({ label: '파일 확인 중…' });
    try {
      const blob = await withoutEditorReflow(async () => {
        const input = await readLocalDocument(file, signal, progress);
        entry.warnings.push(...input.warnings);
        if (format === 'docx') {
          entry.sourcePages = input.originalPages;
          progress({ label: 'Word 문서로 저장 중…' });
          const output = await exportDocx(input.document, { interactive: true });
          progress({ label: '저장한 DOCX를 다시 열어 쪽 수 확인 중…' });
          const check = await readLocalDocument(new File([output], 'check.docx'), signal);
          entry.outputPages = await measuredPages(check.document, signal);
          if (entry.sourcePages !== entry.outputPages) entry.warnings.push('원본과 변환한 파일의 쪽 수가 다릅니다.');
          return output;
        }
        const output = await exportEditableHwp(input.document, format, progress, signal);
        entry.sourcePages = output.wordPages;
        entry.outputPages = output.outputPages;
        entry.warnings.push(...output.warnings);
        return output.blob;
      });
      signal.throwIfAborted();
      if (blob.size > documentFileLimit(format)) throw Error('변환 결과가 문서 열기 제한인 128 MiB를 초과합니다.');
      if (bytes + blob.size > maxBytes) throw Error('한 묶음의 메모리 한도를 초과했습니다. 이 파일은 별도로 변환하세요.');
      const output = outputName(source, format, used);
      zip.file(output, await blob.arrayBuffer(), { createFolders: false });
      entry.output = output;
      entry.status = 'converted';
      bytes += blob.size;
      converted++;
    } catch (error) {
      signal.throwIfAborted();
      entry.status = 'failed';
      entry.warnings.push(error instanceof Error ? error.message : String(error));
      failed++;
    }
    await new Promise(resolve => setTimeout(resolve, 0));
  }
  signal.throwIfAborted();
  report({ label: '변환 결과와 보고서를 묶는 중…', completed: files.length, total: files.length, unit: '개' });
  zip.file('conversion-report.json', JSON.stringify({ target, converted, failed, records }, null, 2));
  const archive = await zip.generateAsync({ type: 'blob', compression: 'STORE' });
  signal.throwIfAborted();
  return {
    extension: 'zip', file: new File([archive], 'Word Studio 변환 결과.zip', { type: 'application/zip' }),
    summary: `성공 ${converted}개 · 실패 ${failed}개 · 제외 ${files.length - converted - failed}개`,
    warnings: records.filter(row => row.status === 'failed' || row.sourcePages !== row.outputPages)
      .map(row => row.source + ' · ' + row.warnings.at(-1)),
  };
}

export async function saveConversion({ file, extension }: ConversionResult) {
  if (window.wordDesktop) {
    const saved = await window.wordDesktop.saveFile({
      name: file.name, extension, mode: 'export', data: new Uint8Array(await file.arrayBuffer()),
    });
    return saved ? 'completed' : 'cancelled';
  }
  return saveAndroidFile(file);
}
