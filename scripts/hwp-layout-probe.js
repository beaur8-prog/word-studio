// Browser half of scripts/hwp-layout-corpus.cjs. Vite serves this module to the
// test page only. The generated DOCX stays in memory unless explicitly requested.
import { generateHTML } from '@tiptap/core';
import { HwpReaderSession } from '../src/hwp/reader.ts';
import { importEditableHwp, previewEditableHwp } from '../src/hwp/editing.ts';
import { editorExtensions, parseDocumentHtml } from '../src/extensions.ts';
import { exportDocx, importFile, sanitizeImportedHtml, validateDocument } from '../src/document-io.ts';
import { createPrintLayout } from '../src/print-layout.ts';
import { wordLayoutOptions } from '../src/word-trailing-spaces.ts';
import { paragraphLineOffsets } from '../src/paragraph-fragments.ts';

async function digest(value) {
  const bytes = new TextEncoder().encode(JSON.stringify(value));
  const hash = await crypto.subtle.digest('SHA-256', bytes);
  return Array.from(new Uint8Array(hash), b => b.toString(16).padStart(2, '0')).join('');
}

async function pageSignature(body, traceLines) {
  // Keep literal text (including trailing spaces) distinct from the DOM line
  // probe. A line probe can change even if the text stayed on the same page.
  const paragraphs = [...body.querySelectorAll('p,h1,h2,h3,h4,h5,h6')];
  const breaks = paragraphs.map(p => [p.textContent, paragraphLineOffsets(p)]);
  const signature = {
    text: await digest(body.textContent),
    rows: body.querySelectorAll('tr').length,
    images: body.querySelectorAll('img').length,
    lines: await digest(breaks),
  };
  if (traceLines) {
    signature.paragraphs = await Promise.all(breaks.map(async ([text, starts], i) => ({
      text: await digest(text), starts,
      inCell: !!paragraphs[i].closest('td,th'),
      // The HWP source trace excludes control characters. Classify a
      // literal tab and its equivalent Word tab node the same way, so
      // both forms stay out of the plain-text sample. They still count
      // in every full-page and per-paragraph round-trip comparison.
      simple: !text.includes('\t') && !paragraphs[i].querySelector('br,img,svg,[data-docx-tab]'),
    })));
  }
  return signature;
}

async function readDocx(file) {
  const loaded = await importFile(file);
  return validateDocument(loaded.html === undefined ? loaded.document :
    { ...loaded.document, content: parseDocumentHtml(loaded.html) });
}

export async function measure(file, { keepDocx, traceLines, proofPdf } = {}) {
  const reader = file.name.endsWith('.docx') ? null : new HwpReaderSession();
  const timingsMs = {};
  let start = performance.now();
  function mark(step) {
    const now = performance.now();
    timingsMs[step] = Math.round(now - start);
    start = now;
  }
  async function print(doc, step) {
    const html = generateHTML(doc.content, editorExtensions);
    const layout = await createPrintLayout(html, doc.page, undefined, undefined,
      { ...wordLayoutOptions(doc), nativeDesktop: true });
    mark(step);
    try {
      const pages = [...layout.element.querySelectorAll('.print-page .print-content')];
      if (!pages.length || pages.length !== layout.pages) throw Error('Missing print page body');
      return await Promise.all(pages.map(body => pageSignature(body, traceLines)));
    } finally {
      layout.dispose();
      mark(step + 'Probe');
    }
  }
  async function roundTrip(doc, result) {
    const before = await print(doc, 'print');
    const blob = await exportDocx(doc);
    mark('save');
    const reopened = await readDocx(new File([blob], file.name + '.docx'));
    mark('reopen');
    const after = await print(reopened, 'reprint');
    if (keepDocx) {
      const url = await new Promise((resolve, reject) => {
        const r = new FileReader();
        r.onerror = () => reject(r.error);
        r.onload = () => resolve(r.result);
        r.readAsDataURL(blob);
      });
      result.docx = url.split(',')[1];
    }
    if (proofPdf) {
      // Leave the same DOCX the user opens in Word for the web on screen.
      // Render after measurements to keep PDF work out of the timing report.
      const source = reader ? reopened : doc;
      const layout = await createPrintLayout(generateHTML(source.content, editorExtensions), source.page, undefined, undefined,
        { ...wordLayoutOptions(source), nativeDesktop: true });
      if (layout.pages !== (reader ? after : before).length) throw Error('PDF proof page count changed');
      layout.element.classList.replace('measuring', 'preview');
      document.body.classList.add('studio-printing');
      await document.fonts.ready;
      await new Promise(resolve => requestAnimationFrame(() => requestAnimationFrame(resolve)));
      // The harness prints this page and closes its isolated context.
    }
    return { ...result, timingsMs, before, after };
  }
  if (!reader) {
    const doc = await readDocx(file);
    mark('open');
    return roundTrip(doc, { result: 'docx' });
  }
  try {
    let info;
    try {
      info = await reader.open(file);
    } catch (error) {
      if (!String(error).includes('HWP 5.x 문서가 아닙니다')) throw error;
      mark('open');
      return { result: 'unsupported-header', timingsMs };
    }
    mark('open');
    if (info.conversionBlock) {
      if (!info.conversionBlock.includes('변경 내용 추적')) throw Error('Unexpected conversion block');
      return { result: 'tracked-changes', reader: info.count, timingsMs };
    }
    const source = await reader.editable();
    const clean = sanitizeImportedHtml(source.html);
    const preview = await previewEditableHwp({
      ...source, html: clean.html, warnings: [...source.warnings, ...clean.warnings],
    }, file.name);
    const doc = validateDocument(importEditableHwp(preview, file.name));
    mark('convert');
    return await roundTrip(doc, { result: 'convert', reader: info.count, preview: preview.editorPages });
  } finally {
    reader.close();
  }
}
