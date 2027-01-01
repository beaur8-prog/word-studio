import { lazy, Suspense, useEffect, useRef, useState } from 'react';
import type { AndroidEditorAPI } from '../App';
const TabletEditor = lazy(() => import('../App'));
import { EditorContent, useEditor } from '@tiptap/react';
import { generateHTML, generateJSON } from '@tiptap/core';
import { EditorState } from '@tiptap/pm/state';
import { version } from '../../package.json';
import { editorExtensions, parseDocumentHtml } from '../extensions';
import { TableRowResize } from '../table-row-resize';
import { selectContextCell } from '../table-format';
import { ReferencesDialog } from '../ReferencesDialog';
import { DocumentCompare } from '../DocumentCompare';
import { PhoneComments } from './PhoneComments';
import { ReviewChanges, setTracking } from '../ReviewChanges';
import { useDocumentFonts, FontPanel, FontNotice } from '../DocumentFonts';
import { DocumentHistory, documentMetadata } from '../document-history';
import { wordLayoutOptions } from '../word-trailing-spaces';
import { importFile, exportDocx, validateDocument, sanitizeImportedHtml, documentFileLimit } from '../document-io';
import { defaultPage, type StudioDocument } from '../types';
import { createPrintLayout, type PrintLayoutProgress } from '../print-layout';
import { withoutEditorReflow } from '../editor-layout-task';
import { readHistory, saveRecovery, documentContents, recoveryNotice } from '../recovery';
import { useRecoveryTimer } from '../recovery-timer';
import { wordInputText } from '../docx-package-text';
import { importEditableHwp } from '../hwp/editing';
import { HwpReader } from '../hwp/HwpReader';
import type { EditableHwp } from '../hwp/conversion';
import { Sheet } from './Sheet';
import { ConversionDialog } from '../ConversionDialog';
import type { Conversion } from '../local-conversion';
import { TableTools } from './TableTools';
import { EditorRibbon } from './EditorRibbon';
import { ModeSwitch } from './ModeSwitch';
import { ArrowLeft, MoreHorizontal } from 'lucide-react';
import { EditorCanvas } from './EditorCanvas';
import { PagePresentation } from './PagePresentation';
import { immersiveSession } from './immersive';
import { PaperViewer, paperDocument, type PaperDocument } from './PaperViewer';
import { androidServices, saveAndroidFile, shareAndroidFile, type AndroidFile } from './platform';
import { ANDROID_PRINT_HELP, androidPrintMessage, prepareAndroidPrintDocument, printAndroidPrepared } from './printing';
import './android.css';

const blank = (): StudioDocument => ({ id: crypto.randomUUID(), format: 'word-studio', version: 1, title: '문서1',
  page: { ...defaultPage }, comments: [], content: generateJSON('<p></p>', editorExtensions), updatedAt: new Date().toISOString() });
// Desktop's 5px mouse row-resize hit area can cover an entire row after
// fitting an A4 page to a phone. Keep its row-height schema/serialization,
// and use the large numerical row tools instead of its mouse-only plugin.
const androidEditorExtensions = editorExtensions.map(extension => extension.name === 'tableRowResize'
  ? TableRowResize.extend({ addProseMirrorPlugins() { return []; } }) : extension);

type Panel = 'comments' | 'references' | 'menu' | 'compare' | 'review' | 'fonts' | 'find' | 'pages' | 'view' | 'share' | 'table' | 'recent' | 'leave' | null;

export default function AndroidApp() {
  const [documentState, setDocumentState] = useState(blank);
  const tabletAPI = useRef<AndroidEditorAPI | null>(null), tabletFileBusy = useRef(false), tabletSessionId = useRef<string | null>(null);
  const [conversion, setConversion] = useState<Conversion | null>(null);
  const convert = (mode: Conversion) => {
    if (running.current || sharePending.current || tabletFileBusy.current || composingNow.current) return;
    tabletFileBusy.current = true;
    setPanel(null);
    setConversion(mode);
  };
  const [tabletSource, setTabletSource] = useState<StudioDocument | null>(null);
  const [shortWindow, setShortWindow] = useState(false);
  const [tablet, setTablet] = useState(() => !!(window as any).__studioHostConfig?.tablet || window.matchMedia('(min-width: 840px)').matches);
  const returnToEditor = useRef(false), navigationGuard = useRef(0);
  useEffect(() => {
    const media = window.matchMedia('(min-width: 840px)'), update = () => setTablet(!!(window as any).__studioHostConfig?.tablet || media.matches);
    media.addEventListener('change', update); window.addEventListener('studio-host-config', update); update();
    return () => { media.removeEventListener('change', update); window.removeEventListener('studio-host-config', update); };
  }, []);
  const [opened, setOpened] = useState(false), [editing, setEditing] = useState(false), [dirty, setDirty] = useState(false);
  const [original, setOriginal] = useState<File | null>(null), [hwp, setHwp] = useState<File | null>(null);
  const [papers, setPapers] = useState<PaperDocument | null>(null), [panel, setPanel] = useState<Panel>(null);
  const [zoom, setZoom] = useState(100), [fit, setFit] = useState(true), [width, setWidth] = useState(0);
  const [page, setPage] = useState(0), [navigation, setNavigation] = useState({ page: 0, id: 0 });
  const [query, setQuery] = useState(''), [match, setMatch] = useState(0);
  const [message, setMessage] = useState(recoveryNotice), [status, setStatus] = useState(''), [revision, setRevision] = useState(0), [contentRevision, setContentRevision] = useState(0);
  const [operation, setOperation] = useState<{ label: string; controller: AbortController; cancellable: boolean } | null>(null);
  const pickerPending = useRef(false);
  const pendingIncoming = useRef<AndroidFile | null>(null);
  const [presentation, setPresentation] = useState(false), [fullscreenNotice, setFullscreenNotice] = useState('');
  const [immersive] = useState(immersiveSession);
  const [sharing, setSharing] = useState(false);
  const sharePending = useRef(false);
  const [composing, setComposing] = useState(false);
  const composingNow = useRef(false);
  const input = useRef<HTMLInputElement>(null), focusOnEdit = useRef(false);
  const running = useRef<AbortController | null>(null), layout = useRef<PaperDocument | null>(null);
  const state = useRef({ documentState, dirty, opened, original, editing, panel, hwp, presentation }); state.current = { documentState, dirty, opened, original, editing, panel, hwp, presentation };
  const touchedCell = useRef<HTMLElement | null>(null);
  const continuation = useRef<(() => void) | null>(null);
  const installed = useRef(false), recoveryEpoch = useRef(0);
  const recoveryTimer = useRecoveryTimer();
  const scheduleRecovery = () => {
    const epoch = ++recoveryEpoch.current;
    recoveryTimer.schedule(() => {
      void Promise.resolve().then(() => saveRecovery(snapshot())).then(() => {
        if (epoch === recoveryEpoch.current) setStatus('기기에 복구본 보관됨 · 원본 파일은 변경되지 않았습니다');
      }).catch(() => { if (epoch === recoveryEpoch.current) setStatus('복구 저장 실패 · 사본을 저장하세요'); });
    });
  };
  const editor = useEditor({ extensions: [...androidEditorExtensions, DocumentHistory], content: documentState.content, editable: false,
    editorProps: { attributes: { 'aria-label': 'Android 문서 편집 영역', spellcheck: 'false' },
      transformPastedText: text => wordInputText(text, setMessage),
      transformPastedHTML: html => sanitizeImportedHtml(html).html },
    // TipTap suppresses update events when a step only changes metadata.
    // Resolving a comment or enabling tracking must still protect unsaved work.
    onTransaction({ transaction }) { if (installed.current && state.current.editing && transaction.docChanged) { state.current.dirty = true; setDirty(true); scheduleRecovery(); setContentRevision(value => value + 1); setRevision(value => value + 1); } },
    onSelectionUpdate() { setRevision(value => value + 1); },
  });
  const fonts = useDocumentFonts(!tabletSource && opened ? editor : null,documentState.page,documentState.id,panel==='fonts');
  const snapshot = () => {
    const meta = editor && documentMetadata.getState(editor.state);
    return validateDocument(tabletAPI.current?.getDocument() ?? { ...state.current.documentState,
      ...(meta && { page:meta.page, comments:meta.comments, wordTrackRevisions:meta.wordTrackRevisions }),
      content:editor?.getJSON() ?? state.current.documentState.content, updatedAt:new Date().toISOString() });
  };
  const hasEdits = () => state.current.dirty || tabletAPI.current?.hasPendingEdits();
  useEffect(() => { editor?.setEditable(editing && !operation && !tabletSource, false); }, [editor, editing, operation, tabletSource]);
  useEffect(() => {
    if (!editor || !editing || operation || tabletSource || !focusOnEdit.current) return;
    focusOnEdit.current = false;
    const frame = requestAnimationFrame(() => editor.commands.focus(undefined, { scrollIntoView: false }));
    return () => cancelAnimationFrame(frame);
  }, [editor, editing, operation]);
  useEffect(() => {
    document.documentElement.dataset.android = 'true';
    const viewport = window.visualViewport;
    const style = document.documentElement.style;
    let frame = 0;
    const resize = () => {
      const visible = viewport?.scale === 1 ? viewport : null;
      const height = visible?.height ?? window.innerHeight;
      const top = visible?.offsetTop ?? 0;
      style.setProperty('--android-height', `${height}px`);
      style.setProperty('--android-top', `${top}px`);
      style.setProperty('--android-bottom', `${Math.max(0, innerHeight - height - top)}px`);
      setShortWindow(height < 480);
      // The keyboard can resize only the visual viewport. The browser may
      // have scrolled the input before its dialog was moved above the keys.
      cancelAnimationFrame(frame);
      frame = requestAnimationFrame(() => {
        const active = document.activeElement;
        if (active?.matches('dialog[open] :is(input,textarea)'))
          active.scrollIntoView({ block: 'nearest', inline: 'nearest' });
      });
    };
    resize(); window.addEventListener('resize', resize);
    viewport?.addEventListener('resize', resize);
    viewport?.addEventListener('scroll', resize);
    void immersive.enter(true);

    return () => {
      cancelAnimationFrame(frame);
      delete document.documentElement.dataset.android;
      for (const name of ['--android-height', '--android-top', '--android-bottom']) style.removeProperty(name);
      window.removeEventListener('resize', resize);
      viewport?.removeEventListener('resize', resize);
      viewport?.removeEventListener('scroll', resize);
      layout.current?.layout.dispose(); running.current?.abort(); void immersive.exit();
    };
  }, []);
  useEffect(() => {
    const picker = input.current;
    const cancelPicker = () => { pickerPending.current = false; setMessage('파일 선택을 취소했습니다'); };
    picker?.addEventListener('cancel', cancelPicker);
    return () => picker?.removeEventListener('cancel', cancelPicker);
  }, [editor]);
  useEffect(() => { document.title = `${opened ? documentState.title : 'Word Studio'} — ${editing ? '편집' : '읽기'}`; }, [opened, documentState.title, editing]);
  useEffect(() => {
    if (!editor || !opened || !dirty || tabletSource) {
      recoveryTimer.cancel();
      return;
    }
    scheduleRecovery();
  }, [contentRevision, dirty, opened, documentState, editor, tabletSource, recoveryTimer]);
  useEffect(() => {
    const before = (event: BeforeUnloadEvent) => { if (hasEdits()) { event.preventDefault(); event.returnValue = ''; void saveRecovery(snapshot()).catch(() => {}); } };
    window.addEventListener('beforeunload', before);
    return () => window.removeEventListener('beforeunload', before);
  }, [editor]);
  const resumeIncoming = () => {
    const incoming = pendingIncoming.current;
    if (!incoming || composingNow.current || running.current || sharePending.current || tabletFileBusy.current) return;
    pendingIncoming.current = null;
    // The final input event can follow compositionend in this same task.
    setTimeout(() => callbacks.current.incoming(incoming), 0);
  };
  const compositionChanged = (value: boolean) => {
    composingNow.current = value;
    setComposing(value);
    if (!value) resumeIncoming();
  };
  const run = async (label: string, work: (signal: AbortSignal) => Promise<void>, cancellable = true) => {
    if (running.current || sharePending.current || tabletFileBusy.current) return;
    const controller = new AbortController(); running.current = controller; setOperation({ label, controller, cancellable }); setMessage('');
    try { await new Promise(resolve => setTimeout(resolve, 0)); controller.signal.throwIfAborted(); await work(controller.signal); }
    catch (error) { if (!controller.signal.aborted) setMessage(error instanceof Error ? error.message : String(error)); }
    finally { if (running.current === controller) { running.current = null; setOperation(null);
      resumeIncoming();
    } }
  };
  const cancel = () => { running.current?.abort(); running.current = null; setOperation(null); setMessage('작업을 취소했습니다');
    resumeIncoming();
  };
  const protect = (next: () => void) => {
    if (running.current || sharePending.current || tabletFileBusy.current || composingNow.current) return;
    if (hasEdits()) { continuation.current = next; setPanel('leave'); }
    else { setPanel(null); next(); }
  };
  const reportLayout = (signal: AbortSignal) => (progress: PrintLayoutProgress) => {
    if (!signal.aborted) setOperation(current => current?.controller.signal === signal ? { ...current, label: progress.label + (progress.total ? ` ${progress.completed ?? 0}/${progress.total}` : '') } : current);
  };
  const install = async (candidate: StudioDocument, file: File | null, signal: AbortSignal, edit = false) => {
    if (!editor) return;
    const next = validateDocument(candidate), node = editor.schema.nodeFromJSON(next.content); node.check();
    next.id ||= crypto.randomUUID();
    const prepared = edit ? null : await withoutEditorReflow(() => createPrintLayout(generateHTML(next.content, editorExtensions), next.page, reportLayout(signal), signal, wordLayoutOptions(next)));
    if (signal.aborted) { prepared?.dispose(); signal.throwIfAborted(); }
    tabletAPI.current = null; tabletSessionId.current = edit && tablet ? next.id : null; setTabletSource(edit && tablet ? next : null);
    installed.current = false;
    editor.view.updateState(EditorState.create({ schema: editor.schema, doc: node, plugins: editor.state.plugins }));
    editor.view.dispatch(editor.state.tr
      .setMeta(documentMetadata, { page: next.page, comments: next.comments, wordTrackRevisions:next.wordTrackRevisions, ...wordLayoutOptions(next) }).setMeta('addToHistory', false));
    installed.current = true; ++recoveryEpoch.current; recoveryTimer.cancel();
    layout.current?.layout.dispose(); layout.current = prepared ? paperDocument(prepared) : null;
    setPapers(layout.current); setPresentation(false); setDocumentState(next); setOriginal(file); setHwp(null); setOpened(true); setEditing(edit); setDirty(false);
    setPage(0); setNavigation(value => ({ page: 0, id: value.id + 1 })); setFit(true); setPanel(null); setQuery(''); setStatus(file ? '原本'.replace('原本', '原본 파일을 읽고 있습니다') : '새 문서');
  };
  const readFile = (file: File) => run('문서를 읽고 쪽 배치를 준비하는 중…', async signal => {
    if (/\.(hwp|hwpx)$/i.test(file.name)) { signal.throwIfAborted(); setHwp(file); setPanel(null); return; }
    const result = await importFile(file); signal.throwIfAborted();
    await install({ ...result.document, content: result.html === undefined ? result.document.content : parseDocumentHtml(result.html) }, file, signal);
    if (result.warnings.length) setMessage(result.warnings.join(' '));
  });
  const openFile = () => {
    if (running.current || sharePending.current || tabletFileBusy.current || composing) return;
    void immersive.enter();
    protect(() => {
    if (pickerPending.current) return;
    if (androidServices()?.openFile) void run('파일 선택창을 기다리는 중…', async signal => {
      const file = await androidServices()!.openFile!(); signal.throwIfAborted();
      if (!file) return;
      setOperation(current => current ? { ...current, cancellable: true, label: '문서를 읽는 중…' } : current);
      // Import within this same guarded request, never recursively retry it.
      const inputFile = new File([new Uint8Array(file.data)], file.name, { type: file.type });
      if (/\.(hwp|hwpx)$/i.test(file.name)) { setHwp(inputFile); return; }
      const result = await importFile(inputFile); signal.throwIfAborted();
      await install({ ...result.document, content: result.html === undefined ? result.document.content : parseDocumentHtml(result.html) }, inputFile, signal);
      if (result.warnings.length) setMessage(result.warnings.join(' '));
    }, false);
    else { pickerPending.current = true; input.current?.click(); }
    });
  };
  const showReading = (nextPanel: Panel = null, present = false) => run('읽기 화면의 쪽 배치를 준비하는 중…', async signal => {
    const doc = snapshot();
    const prepared = await withoutEditorReflow(() => createPrintLayout(generateHTML(doc.content, editorExtensions), doc.page,
      reportLayout(signal), signal, wordLayoutOptions(doc)));
    if (signal.aborted) { prepared.dispose(); return; }
    layout.current?.layout.dispose(); layout.current = paperDocument(prepared); setPapers(layout.current); setEditing(false); setPanel(nextPanel); setPresentation(present);
    setPage(Math.min(page, prepared.pages - 1));
    setNavigation(value => ({ page: Math.min(page, prepared.pages - 1), id: value.id + 1 }));
  });
  const requestImmersive = async () => {
    const mode = await immersive.enter();
    setFullscreenNotice(mode === 'unavailable' ? '이 환경에서는 시스템 상태 표시줄을 숨길 수 없습니다.' : '');
    return mode !== 'unavailable';
  };
  const enterEditing = () => {
    if (running.current || sharePending.current || tabletFileBusy.current || composing) return;
    if (tablet && !tabletSource) { const seed = snapshot(); seed.id ||= crypto.randomUUID(); tabletSessionId.current = seed.id; setTabletSource(seed); }
    if (state.current.editing) { if (tabletAPI.current) tabletAPI.current.focus(); else editor?.commands.focus(undefined, { scrollIntoView: false }); return; }
    focusOnEdit.current = true;
    setPresentation(false); setEditing(true); setPanel(null);
  };
  const startPresentation = () => {
    if (running.current || sharePending.current || tabletFileBusy.current || composing) return;
    returnToEditor.current = editing;
    editor?.commands.blur();
    void requestImmersive();
    if (editing) void showReading(null, true); else { setPanel(null); setPresentation(true); }
  };
  const leavePresentation = () => {
    navigationGuard.current = performance.now() + 400;
    setPresentation(false); setPanel(null);
    if (returnToEditor.current) { focusOnEdit.current = true; setEditing(true); }
  };
  const newDocument = () => {
    if (running.current || composing) return;
    void immersive.enter();
    protect(() => void run('새 문서를 준비하는 중…', signal => install(blank(), null, signal, true)));
  };
  const editHwp = async (source: EditableHwp, signal?: AbortSignal) => {
    const file = state.current.hwp; if (!file || !editor) return;
    const ownSignal = signal ?? new AbortController().signal;
    if (hasEdits()) await saveRecovery(snapshot());
    ownSignal.throwIfAborted();
    await install(validateDocument(importEditableHwp(source, file.name)), file, ownSignal, true);
    setMessage('Word 편집본입니다. 사본으로 저장하며 한글 원본은 유지됩니다.');
  };
  const outputFile = async (doc = snapshot()) => {
    const blob = await exportDocx(doc);
    if (blob.size > documentFileLimit('docx')) throw new Error('저장할 DOCX가 지원하는 크기를 넘습니다.');
    return new File([blob], `${doc.title.replace(/[<>:"/\\|?*]/g, '-') || '문서'}.docx`, { type: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document' });
  };
  const continueAfterSave = () => {
    state.current.dirty = false;
    setDirty(false);
    if (state.current.panel !== 'leave') return;
    const next = continuation.current;
    continuation.current = null;
    setPanel(null);
    // Finish the guarded operation before starting the next one.
    setTimeout(() => next?.(), 0);
  };
  const save = () => run('Word 문서 사본을 준비하는 중…', async signal => {
    const doc = snapshot();
    const file = await outputFile(doc); signal.throwIfAborted();
    // Native writes cannot be cancelled by merely abandoning their promise.
    // Keep the guard until the OS host acknowledges completion/cancellation.
    if (androidServices()?.saveFile) setOperation(current => current ? { ...current, cancellable: false, label: '시스템의 사본 저장 작업을 기다리는 중…' } : current);
    const result = await saveAndroidFile(file); signal.throwIfAborted();
    if (result !== 'cancelled') {
      try { await saveRecovery(snapshot()); } catch { setMessage('파일 작업 후 복구본을 보관하지 못했습니다. 저장된 사본을 확인하세요.'); }
    }
    if (result === 'completed') {
      if (documentContents(doc) !== documentContents(snapshot())) {
        setMessage('저장 중 변경된 내용이 남아 있습니다. 다시 저장해 주세요.');
        return;
      }
      continueAfterSave();
      setStatus('Word 문서 사본 저장 완료');
    } else if (result === 'download-requested') setMessage('DOCX 다운로드를 요청했습니다. 다운로드 완료 여부를 확인하세요.');
    else setMessage('저장을 취소했습니다');
  });
  const print = (pdf = false) => {
    if (composing || !state.current.opened) return;
    setPanel(null);
    void run('인쇄할 문서를 준비하는 중…', async signal => {
      const prepared = await prepareAndroidPrintDocument(snapshot(), signal, reportLayout(signal)); signal.throwIfAborted();
      setOperation(current => current ? { ...current, cancellable: false, label: pdf ? '인쇄창에서 PDF로 저장을 선택하세요…' : '인쇄 데이터를 보내고 시스템 인쇄창을 여는 중…' } : current);
      try { setStatus(androidPrintMessage(await printAndroidPrepared(prepared))); }
      finally { requestAnimationFrame(() => {
        if (state.current.presentation) document.querySelector<HTMLElement>('.android-presentation-viewport')?.focus({ preventScroll: true });
        else if (state.current.editing) { if (tabletAPI.current) tabletAPI.current.focus(); else editor?.commands.focus(undefined, { scrollIntoView: false }); }
        else document.querySelector<HTMLElement>('.android-topbar button')?.focus({ preventScroll: true });
      }); }
    });
  };
  const share = (source: boolean) => {
    // Invoke native/browser share in the user gesture when the original is
    // available; do not hide it behind unrelated asynchronous conversion.
    if (source && original) {
      void runShare(original); return;
    }
    void run('공유할 Word 편집본을 준비하는 중…', async signal => {
      const file = await outputFile(); signal.throwIfAborted();
      // Browser activation can expire while exporting: leave a visible second
      // tap on the prepared file rather than claiming the share completed.
      setPreparedShare(file); setMessage('사본이 준비됐습니다. 준비된 사본 공유를 누르세요.');
    });
  };
  const [preparedShare, setPreparedShare] = useState<File | null>(null);
  const runShare = async (file: File) => {
    if (running.current || sharePending.current || tabletFileBusy.current) return;
    sharePending.current = true; setSharing(true);
    try { const result = await shareAndroidFile(file); setMessage(result === 'completed' ? '공유창에 파일을 전달했습니다' : '공유를 취소했습니다'); }
    catch (error) { setMessage(error instanceof Error ? error.message : String(error)); }
    finally { sharePending.current = false; setSharing(false);
      resumeIncoming();
    }
  };
  const nativePrint = useRef(print); nativePrint.current = print;
  useEffect(() => {
    const printFromKeyboard = () => {
      const hwpDialog = document.querySelector<HTMLDialogElement>('.hwp-reader[open]');
      if (hwpDialog) hwpDialog.dispatchEvent(new KeyboardEvent('keydown', { key: 'p', ctrlKey: true, bubbles: true, cancelable: true }));
      else if (!document.querySelector('dialog[open]')) nativePrint.current();
    };
    window.addEventListener('studio-native-print', printFromKeyboard);
    return () => window.removeEventListener('studio-native-print', printFromKeyboard);
  }, []);
  const back = (native = false) => {
    const convertDialog = document.querySelector<HTMLDialogElement>('.conversion-dialog[open]');
    if (convertDialog) { convertDialog.dispatchEvent(new Event('cancel', { cancelable: true })); return; }
    if (running.current || sharePending.current || tabletFileBusy.current || (native && performance.now() < navigationGuard.current)) return;
    const viewer = document.querySelector<HTMLElement>('.android-presentation');
    if (viewer) { viewer.dispatchEvent(new Event('studio-presentation-close')); return; }
    const sheet = document.querySelector<HTMLDialogElement>('.android-sheet[open]');
    if (sheet) { sheet.dispatchEvent(new Event('cancel', { cancelable: true })); return; }
    if (state.current.panel) { setPanel(null); return; }
    if (state.current.hwp) { setHwp(null); return; }
    if (tabletAPI.current?.back()) return;
    if (state.current.editing) { void showReading(); return; }
    if (!state.current.opened) { androidServices()?.close?.(); return; }
    protect(() => { void immersive.exit(); tabletAPI.current = null; tabletSessionId.current = null; setTabletSource(null); setOpened(false); setEditing(false); setOriginal(null); layout.current?.layout.dispose(); layout.current = null; setPapers(null); setMessage(''); });
  };
  useEffect(() => {
    const escape = (event: Event) => {
      event.preventDefault();
      const hwpDialog = document.querySelector<HTMLDialogElement>('.hwp-reader[open]');
      const viewer = hwpDialog ? hwpDialog.querySelector<HTMLElement>('.android-presentation') : [...document.querySelectorAll<HTMLElement>('.android-presentation')].at(-1);
      if (viewer) { viewer.dispatchEvent(new Event('studio-presentation-escape')); return; }
      const sheet = document.querySelector<HTMLDialogElement>('.android-sheet[open]');
      if (sheet) { sheet.dispatchEvent(new Event('cancel', { cancelable: true })); return; }
      if (hwpDialog) { hwpDialog.dispatchEvent(new Event('cancel', { cancelable: true })); return; }
      tabletAPI.current?.back();
    };
    window.addEventListener('studio-native-escape', escape);
    return () => window.removeEventListener('studio-native-escape', escape);
  }, []);
  const callbacks = useRef({ back, incoming: (file: AndroidFile) => protect(() => void readFile(new File([new Uint8Array(file.data)], file.name, { type: file.type }))) });
  callbacks.current = { back, incoming: file => {
    if (running.current || sharePending.current || tabletFileBusy.current || composingNow.current) {
      if (pendingIncoming.current) setMessage('이미 열기 대기 중인 파일이 있습니다. 다음 파일은 메뉴에서 다시 열어 주세요.');
      else pendingIncoming.current = file;
      return;
    }
    protect(() => void readFile(new File([new Uint8Array(file.data)], file.name, { type: file.type })));
  } };
  useEffect(() => { const services = androidServices(); const offOpen = services?.onOpenFile?.(file => callbacks.current.incoming(file)); const offBack = services?.onBack?.(() => callbacks.current.back(true)); return () => { offOpen?.(); offBack?.(); }; }, []);
  const shortcuts = useRef<(event: KeyboardEvent) => void>(() => {});
  shortcuts.current = event => {
    if (tabletAPI.current && editing && !presentation) return;
    if (!(event.ctrlKey || event.metaKey) || event.isComposing || composing || event.defaultPrevented) return;
    const key = event.key.toLowerCase();
    if (document.querySelector('dialog[open]')) {
      // The system print sheet may return the hardware keyboard to the
      // WebView one frame before focus returns to the HWP toolbar.
      if (key === 'p' && (event.target === window || event.target === document.body || event.target === document) &&
          document.querySelector('.hwp-reader[open]') && !document.querySelector('dialog[open]:not(.hwp-reader)')) {
        event.preventDefault();
        window.dispatchEvent(new Event('studio-native-print'));
      }
      return;
    }
    if (presentation && key !== 'p') return;
    if (!['s', 'o', 'n', 'f', 'p'].includes(key)) return;
    event.preventDefault();
    if (running.current || sharePending.current || tabletFileBusy.current) return;
    if (key === 's' && opened) void save();
    else if (key === 'o') openFile();
    else if (key === 'n') protect(() => void run('새 문서를 준비하는 중…', signal => install(blank(), null, signal, true)));
    else if (key === 'f' && opened) { if (editing) void showReading('find'); else setPanel('find'); }
    else if (key === 'p' && opened) print();
  };
  useEffect(() => { const key = (event: KeyboardEvent) => shortcuts.current(event); window.addEventListener('keydown', key); return () => window.removeEventListener('keydown', key); }, []);
  const sizes = papers?.sizes ?? [];
  const widest = Math.max(1, ...sizes.map(size => size.width));
  useEffect(() => { if (fit && width && sizes.length) setZoom(Math.max(10, Math.min(200, Math.floor((width - 24) / widest * 100)))); }, [fit, width, widest, papers]);
  useEffect(() => { setPreparedShare(null); }, [contentRevision, documentState, original]);
  const results = papers && query.trim() ? papers.text.flatMap((text, i) => text.toLocaleLowerCase().includes(query.trim().toLocaleLowerCase()) ? [i] : []) : [];
  const go = (number: number) => { if (!Number.isInteger(number) || !papers || number < 0 || number >= papers.sheets.length) return; setPage(number); setNavigation(value => ({ page: number, id: value.id + 1 })); };
  if (!editor) return <div className="android-start" role="status">문서 기능을 준비하는 중…</div>;
  return <div className="android-shell" data-short={shortWindow || undefined} data-mode={editing ? 'edit' : 'read'} data-presentation={presentation} data-tablet-editor={!!tabletSource && editing && !presentation && !hwp}>
    <input ref={input} type="file" hidden accept=".docx,.hwp,.hwpx,.wordstudio,.html,.htm,.txt"
      onChange={event => { pickerPending.current = false; const file = event.target.files?.[0]; event.target.value = ''; if (file) protect(() => void readFile(file)); }} />
    <header className="android-topbar"><button aria-label="뒤로" disabled={!!operation || !opened} onClick={() => back()}><ArrowLeft size={22} aria-hidden="true" /></button>
      <div><strong>{opened ? documentState.title : 'Word Studio'}</strong>{opened && !operation && !tabletSource && !!fonts.report?.missing.length
        ? <FontNotice report={fonts.report} open={()=>setPanel('fonts')}/>
        : <small>{opened ? editing ? 'Word 편집본' : dirty ? '편집본 읽기' : '읽기' : '문서 열기 · 원본 보기'}</small>}</div>
      <button aria-label="문서 메뉴" disabled={!!operation} onClick={() => setPanel('menu')}><MoreHorizontal size={23} aria-hidden="true" /></button>
      {opened && <ModeSwitch editing={editing} disabled={!!operation || composing || sharing} onEdit={enterEditing} onView={startPresentation} />}</header>
    {!opened && <main className="android-start"><h1>문서를 열어보세요</h1><p>DOCX · HWP · HWPX</p><button onClick={openFile}>파일 열기</button>
      <button onClick={newDocument}>새 문서</button>
      <button onClick={() => setPanel('recent')}>최근 문서·복구본</button></main>}
    {opened && !editing && !presentation && papers && <PaperViewer document={papers} highlight={query} zoom={zoom} navigation={navigation} onPage={setPage} onWidth={setWidth} onZoom={value => { setFit(false); setZoom(value); }} />}
    {opened && !editing && presentation && papers && <PagePresentation source={papers} sizes={papers.sizes} index={Math.min(page, papers.sheets.length - 1)}
      loadPage={async number => papers.sheets[number].cloneNode(true) as HTMLElement} onPage={go} onExit={leavePresentation}
      onEdit={enterEditing} onPrint={() => print()} notice={fullscreenNotice} />}
    {opened && editing && !tabletSource && <>
      <EditorRibbon shortWindow={shortWindow} editor={editor} disabled={!!operation || composing || sharing} onChange={() => setRevision(value => value + 1)} onSave={() => void save()}
        onTable={() => { if (touchedCell.current?.isConnected) selectContextCell(editor, touchedCell.current); setPanel('table'); }} />
      <EditorCanvas key={documentState.id} settings={documentState.page} initialPage={page} onCompositionStart={() => compositionChanged(true)} onCompositionEnd={() => compositionChanged(false)}>
        <div onPointerDownCapture={event => {
          touchedCell.current = (event.target as Element).closest<HTMLElement>('td,th');
        }}><EditorContent editor={editor} /></div>
      </EditorCanvas>
    </>}
    {tabletSource && <div className="android-tablet-editor" data-active={editing && !presentation && !hwp} inert={!editing || presentation || !!hwp || !!operation}>
      <Suspense fallback={<div role="status">PC 편집 화면을 준비하는 중…</div>}><TabletEditor key={tabletSource.id} androidSession={{
        shortWindow,
        initial: tabletSource, active: editing && !presentation && !hwp && !operation && !panel,
        modes: locked => <><button aria-label="문서 메뉴" disabled={locked} onClick={() => setPanel('menu')}><MoreHorizontal size={20} /></button><ModeSwitch editing disabled={locked || !!operation || composing || sharing} onEdit={enterEditing} onView={startPresentation} /></>,
        onReady: api => { if (tabletSessionId.current === tabletSource.id) tabletAPI.current = api; }, onDocument: (doc, changed) => {
          if (tabletSessionId.current !== tabletSource.id) return;
          if (doc.id !== state.current.documentState.id) { setOriginal(null); setPage(0); }
          setDocumentState(doc); if (changed) { state.current.dirty = true; setDirty(true); setContentRevision(x => x + 1); setRevision(x => x + 1); }
        },
        onOpen: openFile, onViewer: startPresentation, onPrint: print,
        onSaved: () => { state.current.dirty = false; setDirty(false); },
        onComposing: compositionChanged,
        onBusy: value => { tabletFileBusy.current = value; if (!value) resumeIncoming(); },
      }} /></Suspense>
    </div>}
    {opened && <footer className="android-reader-tools" aria-label="문서 도구">
      <button disabled={!!operation} onClick={() => { if (editing) void showReading('find'); else setPanel('find'); }}>찾기</button>
      <button disabled={!!operation || editing} onClick={() => setPanel('pages')}>{editing ? '편집 중' : `쪽 ${page + 1}/${papers?.sheets.length ?? '…'}`}</button>
      <button disabled={!!operation} onClick={() => editing ? void showReading() : setPanel('view')}>{editing ? '읽기' : '보기'}</button>
      <button disabled={!!operation} onClick={() => setPanel('share')}>공유·저장</button>
      <button disabled={!!operation || composing} onClick={() => { if (editing) void showReading(); else { setEditing(true); setPanel(null); } }}>{editing ? '편집 완료' : '편집'}</button>
    </footer>}
    {status && opened && <div className="android-status">{status}</div>}
    {message && !panel && <div className="android-message" role="status"><span>{message}</span><button aria-label="알림 닫기" onClick={() => setMessage('')}>닫기</button></div>}
    {operation && <div className="android-operation" role="status"><progress aria-label={operation.label} /><span>{operation.label}</span>{operation.cancellable ? <button onClick={cancel}>취소</button> : <p>시스템 선택창에서 작업을 완료하거나 취소해 주세요.</p>}</div>}
    {conversion && <ConversionDialog mode={conversion} snapshot={snapshot} saved={setMessage} close={() => {
      setConversion(null);
      tabletFileBusy.current = false;
      resumeIncoming();
    }}/>}
    {panel && <Sheet title={panel === 'comments' ? '메모' : panel === 'references'?'목차 및 참조':panel === 'compare' ? '두 문서 비교' : panel === 'review' ? '변경 검토' : panel === 'fonts' ? '누락 글꼴 확인 및 치환' : panel === 'menu' ? '문서 메뉴' : panel === 'find' ? '문서에서 찾기' : panel === 'pages' ? '쪽 이동' : panel === 'view' ? '보기 설정' : panel === 'share' ? '공유·사본 저장' : panel === 'table' ? '표 도구' : panel === 'recent' ? '최근 문서·복구본' : '변경 내용 보관'} onClose={() => setPanel(null)}>
      {message && <p role="status">{message}</p>}
      {panel === 'comments' && <PhoneComments editor={editor} readOnly={!editing || !!operation || !!tabletSource} close={() => setPanel(null)}/>}
      {panel==='references' && <ReferencesDialog editor={editor} page={documentState.page} notify={setMessage} close={()=>setPanel(null)}/>}
      {panel === 'compare' && <DocumentCompare snapshot={snapshot} close={()=>setPanel(null)}/>}
      {panel === 'review' && <ReviewChanges editor={editor} readOnly={!editing || !!operation || !!tabletSource} close={()=>setPanel(null)}/>}
      {panel === 'fonts' && <FontPanel editor={editor} page={documentState.page} audit={fonts} notify={setMessage}
        close={()=>setPanel(null)} readOnly={!editing || !!operation || !!tabletSource}/>}
      {panel === 'menu' && <><button onClick={openFile}>다른 파일 열기</button><button onClick={newDocument}>새 문서</button>
        <button onClick={() => setPanel('recent')}>최근 문서·복구본</button>
        {opened && editing && !tabletSource && <button onClick={()=>setPanel('references')}>목차·참조</button>}
        {opened && <button onClick={()=>setPanel('compare')}>문서 비교</button>}
        {opened && !tabletSource && <><button onClick={()=>setPanel('comments')}>메모</button>
          <button onClick={()=>setPanel('review')}>변경 검토</button>
          {editing && <button aria-pressed={!!documentMetadata.getState(editor.state)?.wordTrackRevisions}
            onClick={()=>{setTracking(editor,!documentMetadata.getState(editor.state)?.wordTrackRevisions); setPanel(null);}}>변경 내용 추적</button>}</>}
        {opened && !tabletSource && <button onClick={()=>setPanel('fonts')}>누락 글꼴</button>}
        <button onClick={() => convert('batch')}>폴더 일괄 변환</button>
        {original && /\.(hwp|hwpx)$/i.test(original.name) && <button onClick={() => { setPanel(null); setHwp(original); }}>한글 원본 보기</button>}{opened && <><button onClick={startPresentation}>전체 화면 뷰어</button><button onClick={() => setPanel('share')}>공유·사본 저장</button><button onClick={() => print()}>인쇄·PDF 저장</button></>}
        {opened && <label>문서 제목<input aria-label="문서 제목" value={documentState.title} onChange={event => {
          const title = event.target.value;
          if (tabletAPI.current) tabletAPI.current.rename(title);
          else {
            const next = { ...state.current.documentState, title };
            state.current.documentState = next;
            setDocumentState(next);
            scheduleRecovery();
          }
          state.current.dirty = true;
          setDirty(true);
        }} /></label>}
        <p>Word Studio {version} · Android</p><p>이 버전은 문서를 기기에서 처리합니다. 공유는 직접 선택한 파일만 전달합니다.</p></>}
      {panel === 'view' && <><button onClick={() => { setFit(true); setZoom(Math.max(10, Math.min(200, Math.floor((width - 24) / widest * 100)))); }}>폭에 맞추기</button>
        <label>문서 확대 <input aria-label="문서 확대" type="range" min="10" max="400" step="1" value={zoom} onChange={event => { setFit(false); setZoom(Number(event.target.value)); }} /><output>{Math.round(zoom)}%</output></label>
        <button onClick={() => { setFit(false); setZoom(value => Math.max(10, value - 10)); }}>축소 −</button><button onClick={() => { setFit(false); setZoom(value => Math.min(400, value + 10)); }}>확대 +</button>
        <p>용지·표·그림 배치는 그대로 두고 표시 배율만 바꿉니다. 두 손가락 확대는 기기의 기본 확대 동작을 사용합니다.</p></>}
      {panel === 'pages' && <><label>쪽 번호<input aria-label="쪽 번호" type="number" min="1" max={papers?.sheets.length} value={page + 1} onChange={event => go(Number(event.target.value) - 1)} /></label>
        <div className="android-action-row"><button disabled={page <= 0} onClick={() => go(page - 1)}>이전 쪽</button><button disabled={page + 1 >= (papers?.sheets.length ?? 0)} onClick={() => go(page + 1)}>다음 쪽</button></div><button onClick={() => setPanel(null)}>문서로 돌아가기</button></>}
      {panel === 'find' && <><label>찾을 내용<input autoFocus aria-label="찾을 내용" value={query} onChange={event => { setQuery(event.target.value); setMatch(0); }} /></label>
        <p role="status">{query.trim() ? `${results.length}개 쪽에서 찾았습니다` : '문서 전체에서 찾습니다'}</p>
        <button disabled={!results.length} onClick={() => { go(results[match % results.length]); setMatch(value => value + 1); setPanel(null); setMessage(`${results[match % results.length] + 1}쪽에서 찾았습니다`); }}>다음 결과로 이동</button></>}
      {panel === 'share' && <><button disabled={!original || !!operation || sharing} onClick={() => share(true)}>원본 파일 공유</button>
        <button disabled={!!operation} onClick={() => share(false)}>Word 편집본 사본 준비</button>{preparedShare && <button disabled={sharing} onClick={() => void runShare(preparedShare)}>준비된 사본 공유</button>}
        <button disabled={!!operation} onClick={() => void save()}>Word 문서 사본 저장 (.docx)</button>
        <button disabled={!!operation || composing} onClick={() => convert('hwpx')}>한글 표준 문서 (.hwpx) 내보내기</button>
        <button disabled={!!operation || composing} onClick={() => convert('hwp')}>한글 문서 (.hwp) 내보내기</button>
        <button disabled={!!operation || composing} onClick={() => print()}>인쇄·PDF 저장</button><p>원본은 덮어쓰지 않습니다. {ANDROID_PRINT_HELP}</p></>}
      {panel === 'recent' && <>{readHistory().length ? readHistory().map(doc => <button key={doc.id} onClick={() => protect(() => void run('복구본을 읽는 중…', signal => install(doc, null, signal)))}>{doc.title} · {new Date(doc.updatedAt).toLocaleString()}</button>) : <p>보관된 복구본이 없습니다.</p>}</>}
      {panel === 'leave' && <><p>변경한 내용을 파일 사본이나 기기의 복구본에 보관한 뒤 이동할 수 있습니다.</p><button onClick={() => { continuation.current = null; setPanel(null); }}>계속 편집</button>
        <button onClick={() => void save()}>Word 문서 사본 저장</button><button onClick={() => void run('복구본을 보관하는 중…', async signal => {
          const doc = snapshot();
          await saveRecovery(doc); signal.throwIfAborted();
          if (documentContents(doc) !== documentContents(snapshot())) {
            setMessage('보관 중 변경된 내용이 있습니다. 다시 보관해 주세요.');
            return;
          }
          continueAfterSave();
        })}>복구본 보관 후 계속</button></>}
      {panel === 'table' && <><TableTools editor={editor} disabled={!!operation || composing} onChange={() => setRevision(value => value + 1)} /><button onClick={() => setPanel(null)}>편집으로 돌아가기</button></>}
    </Sheet>}
    {hwp && <HwpReader key={`${hwp.name}:${hwp.lastModified}:${hwp.size}`} file={hwp} android onImmersive={requestImmersive} onClose={() => setHwp(null)} onOpen={openFile} onEdit={editHwp} />}
  </div>;
}
