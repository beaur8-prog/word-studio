import { version as APP_VERSION } from "../package.json";
import { documentScale } from './document-scale';
import { visibleEditorPages } from './editor-visible-pages';
import { layoutFurnitureImages, updateUniformTablePageBody } from './furniture-layout';
import { useEffect, useLayoutEffect, useMemo, useRef, useState } from "react";
import { useDocumentZoom } from "./document-zoom-gesture";
import { usePrintPreviewZoom } from "./print-preview-zoom";
import type { CSSProperties, ReactNode } from "react";
const escapeHtml = (text: string) => { const el = document.createElement('span'); el.textContent = text; return el.innerHTML; };
import { EditorContent, useEditor } from "@tiptap/react";
import { generateJSON } from "@tiptap/core";
import { EditorState } from '@tiptap/pm/state';
import { DocumentHistory, documentMetadata, changeDocumentMetadata } from './document-history';
import { createWordApi } from './api';
import { useDesktopDocument } from './desktop-document';
import type { DesktopFile, DesktopRequest } from './desktop';
import { wordLayoutOptions } from './word-trailing-spaces';
import {
  Save,
  Undo2,
  Redo2,
  FileText,
  FolderOpen,
  Search,
  ChevronDown,
  ChevronUp,
  ClipboardPaste,
  Scissors,
  Copy,
  Bold,
  Italic,
  Underline,
  Strikethrough,
  Subscript,
  Superscript,
  Highlighter,
  Type,
  AlignLeft,
  AlignCenter,
  AlignRight,
  AlignJustify,
  List,
  ListOrdered,
  IndentIncrease,
  IndentDecrease,
  RemoveFormatting,
  Table2,
  Image as ImageIcon,
  Link,
  MessageSquare,
  FilePlus2,
  FileDown,
  Printer,
  PanelLeft,
  PanelRight,
  Sun,
  Moon,
  Minus,
  Plus,
  X,
  Check,
  CheckCircle2,
  ZoomIn,
  BookOpen,
  LayoutTemplate,
  BetweenHorizontalStart,
  Columns2,
  RectangleHorizontal,
  RectangleVertical,
  Paintbrush,
  TextCursorInput,
  ArrowUp,
  ArrowDown,
  Trash2,
  Heading1,
  CalendarDays,
  RefreshCw,
} from "lucide-react";
import { editorExtensions, parseDocumentHtml } from "./extensions";
import { UpdateCenter, UpdateStatus, useStudioUpdates } from './UpdateCenter';
import { TableContextMenu } from './TableContextMenu';
import { HwpReader } from './hwp/HwpReader';
import { importEditableHwp, exportEditableHwp } from './hwp/editing';
import { HwpExportDialog, type HwpExportFile } from './hwp/ExportDialog';
import { HwpProgressPanel } from './hwp/ProgressPanel';
import { paintHwpProgress, type HwpOperation, type HwpProgressReporter } from './hwp/progress';
import type { EditableHwp } from './hwp/conversion';
import { clipboardHtml, pasteClipboard, tableClipboardText } from './clipboard';
import { basePageMargins, defaultPage, hasUniformTablePageBody, pageMargins, pageFurniture, printedPageNumber, paperSize, wordContentLanguage } from "./types";
import { readHistory, readPreviousVersions, saveRecovery, recoveryNotice } from './recovery';
import { createPrintLayout, type PrintLayout } from './print-layout';
import { suspendEditorReflow, withoutEditorReflow } from './editor-layout-task';
import type { StudioDocument, PageSettings, Comment } from "./types";
import {
  exportDocx,
  importFile,
  validateDocument,
  sanitizeImportedHtml,
  DOCX_EXPORT_NOTICE,
  documentFileLimit,
} from "./document-io";

const blank = (title = "문서1", html = "<p></p>"): StudioDocument => ({
  id: crypto.randomUUID(),
  format: "word-studio",
  version: 1,
  title,
  content: generateJSON(html, editorExtensions),
  page: { ...defaultPage },
  comments: [],
  updatedAt: new Date().toISOString(),
});
// Timestamps change on render; compare only the editable document state.
function documentContents(doc: StudioDocument) {
  const { updatedAt, ...contents } = doc;
  return JSON.stringify(contents);
}

function SaveFailureDialog({ title, onSave, onDiscard, onCancel }: {
  title: string; onSave(): Promise<boolean>; onDiscard(): void; onCancel(): void;
}) {
  const ref = useRef<HTMLDialogElement>(null);
  const [saving, setSaving] = useState(false);
  const [error, setError] = useState('');
  useEffect(() => { ref.current?.showModal(); }, []);
  return <dialog ref={ref} className="dialog save-failure-dialog" aria-labelledby="save-failure-title"
    onCancel={event => { event.preventDefault(); if (!saving) onCancel(); }}>
    <h2 id="save-failure-title">현재 문서를 저장하지 못했습니다</h2>
    <p>‘{title}’의 최신 변경 내용을 이 PC에 보관하지 못했습니다. 다른 문서를 열기 전에 파일로 저장할 수 있습니다.</p>
    <p className="muted">저장하지 않고 계속하면 저장되지 않은 변경 내용을 잃을 수 있습니다.</p>
    {error && <p role="alert">{error}</p>}
    <div className="dialog-actions">
      <button autoFocus disabled={saving} onClick={onCancel}>취소</button>
      <button disabled={saving} onClick={onDiscard}>저장하지 않고 계속</button>
      <button className="primary" disabled={saving} onClick={async () => {
        setSaving(true);
        setError('');
        try {
          if (!await onSave()) setError('파일 저장을 완료하지 못했습니다. 다시 저장하거나 취소를 선택하세요.');
        } finally { setSaving(false); }
      }}>{saving ? '저장 중…' : '파일로 저장 후 계속'}</button>
    </div>
  </dialog>;
}
function FontSizeInput({
  value,
  onCommit,
  onDone,
}: {
  value: number;
  onCommit: (size: number) => void;
  onDone: () => void;
}) {
  const [draft, setDraft] = useState(String(value));
  useEffect(() => setDraft(String(value)), [value]);
  const commit = () => {
    const n = Number(draft);
    if (Number.isFinite(n) && n >= 6 && n <= 96) {
      if (n !== value) onCommit(n);
    } else setDraft(String(value));
  };
  return (
    <input
      aria-label="글꼴 크기"
      type="number"
      min="6"
      max="96"
      value={draft}
      onChange={(e) => setDraft(e.target.value)}
      onBlur={commit}
      onKeyDown={(e) => {
        if (e.key === "Enter") {
          e.preventDefault();
          commit();
          onDone();
        }
        if (e.key === "Escape") {
          setDraft(String(value));
          onDone();
        }
      }}
    />
  );
}
function IconButton({
  label,
  children,
  onClick,
  active,
  disabled = false,
  className = "",
}: {
  label: string;
  children: ReactNode;
  onClick: () => void;
  active?: boolean;
  disabled?: boolean;
  className?: string;
}) {
  return (
    <button
      type="button"
      title={label}
      aria-label={label}
      aria-pressed={active}
      disabled={disabled}
      className={`icon-button ${active ? "active" : ""} ${className}`}
      onMouseDown={(e) => e.preventDefault()}
      onClick={onClick}
    >
      {children}
    </button>
  );
}
function Tool({
  label,
  icon,
  onClick,
  active = false,
}: {
  label: string;
  icon: ReactNode;
  onClick: () => void;
  active?: boolean;
}) {
  return (
    <button
      type="button"
      className={`tool ${active ? "active" : ""}`}
      onMouseDown={(e) => e.preventDefault()}
      onClick={onClick}
    >
      {icon}
      <span>{label}</span>
    </button>
  );
}
function Group({
  label,
  children,
  className = "",
}: {
  label: string;
  children: ReactNode;
  className?: string;
}) {
  return (
    <section className={`ribbon-group ${className}`}>
      <div className="group-content">{children}</div>
      <span className="group-label">{label}</span>
    </section>
  );
}
function Dropdown({
  label,
  icon,
  children,
  wide = false,
}: {
  label: string;
  icon?: ReactNode;
  children: ReactNode;
  wide?: boolean;
}) {
  const [open, setOpen] = useState(false);
  const ref = useRef<HTMLDivElement>(null);
  const panel = useRef<HTMLDivElement>(null);
  useLayoutEffect(() => {
    if (!open) return;
    // A horizontally scrolling ribbon clips absolutely positioned children
    // vertically too. Anchor the fixed panel to its trigger in the viewport.
    const position = () => {
      const menu = panel.current, trigger = ref.current;
      if (!menu || !trigger) return;
      const box = trigger.getBoundingClientRect();
      menu.style.left = Math.max(8, Math.min(box.left, innerWidth - menu.offsetWidth - 8)) + 'px';
      menu.style.top = box.bottom + 5 + 'px';
      menu.style.maxHeight = Math.max(0, innerHeight - box.bottom - 13) + 'px';
    };
    const dismiss = (e: KeyboardEvent) => {
      if (e.isComposing) return;
      if (e.key === 'Escape') {
        e.preventDefault();
        e.stopPropagation();
        setOpen(false);
      } else if (e.ctrlKey || e.metaKey) setOpen(false);
    };
    const close = (e: PointerEvent) => {
      if (!ref.current?.contains(e.target as Node)) setOpen(false);
    };
    position();
    window.addEventListener('resize', position);
    document.addEventListener('scroll', position, true);
    document.addEventListener('keydown', dismiss, true);
    document.addEventListener("pointerdown", close);
    return () => {
      window.removeEventListener('resize', position);
      document.removeEventListener('scroll', position, true);
      document.removeEventListener('keydown', dismiss, true);
      document.removeEventListener("pointerdown", close);
    };
  }, [open]);
  return (
    <div className={`dropdown ${wide ? "wide" : ""}`} ref={ref}>
      <button
        className={icon ? "tool dropdown-tool" : "dropdown-button"}
        aria-expanded={open}
        onMouseDown={(e) => e.preventDefault()}
        onClick={() => setOpen(!open)}
      >
        {icon}
        <span>{label}</span>
        <ChevronDown size={11} />
      </button>
      {open && (
        <div
          ref={panel}
          className="popover"
          onClick={(e) => {
            if ((e.target as HTMLElement).closest("button")) setOpen(false);
          }}
        >
          {children}
        </div>
      )}
    </div>
  );
}
function MenuItem({
  children,
  onClick,
}: {
  children: ReactNode;
  onClick: () => void;
}) {
  return (
    <button
      className="menu-item"
      onMouseDown={(e) => e.preventDefault()}
      onClick={onClick}
    >
      {children}
    </button>
  );
}
function download(blob: Blob, name: string) {
  const a = document.createElement("a");
  a.href = URL.createObjectURL(blob);
  a.download = name;
  a.click();
  setTimeout(() => URL.revokeObjectURL(a.href), 1000);
}

export type AndroidEditorAPI = { getDocument(): StudioDocument; focus(): void; back(): boolean };
export type AndroidEditorSession = {
  initial: StudioDocument; active: boolean; modes: ReactNode | ((locked: boolean) => ReactNode);
  onReady(api: AndroidEditorAPI | null): void; onDocument(doc: StudioDocument, changed: boolean): void;
  onOpen(): void; onViewer(): void; onPrint(pdf?: boolean): void; onSaved(): void; onBusy?(value: boolean): void; onComposing(value: boolean): void;
};
export default function App({ androidSession }: { androidSession?: AndroidEditorSession } = {}) {
  const session = useRef(androidSession); session.current = androidSession;
  const [initial] = useState(() => androidSession?.initial ?? blank()),
    [documentId, setDocumentId] = useState(initial.id || crypto.randomUUID()),
    [title, setTitle] = useState(initial.title),
    [page, setPage] = useState<PageSettings>(initial.page),
    [wordDefaultLanguage, setWordDefaultLanguage] = useState(initial.wordDefaultLanguage),
    [wordAutoHyphenation, setWordAutoHyphenation] = useState(initial.wordAutoHyphenation),
    [wordWrapTrailSpaces, setWordWrapTrailSpaces] = useState(initial.wordWrapTrailSpaces),
    [wordDefaultHangingSpaces, setWordDefaultHangingSpaces] = useState(initial.wordDefaultHangingSpaces),
    [comments, setComments] = useState<Comment[]>(initial.comments),
    [tab, setTab] = useState("홈"),
    [revision, setRevision] = useState(0),
    [selectionVersion, setSelectionVersion] = useState(0),
    [theme, setTheme] = useState<"dark" | "light">(() =>
      localStorage.getItem("word-studio-theme") === "light" ? "light" : "dark",
    ),
    [darkPaper, setDarkPaper] = useState(false),
    [zoom, setZoom] = useState(100),
    [pages, setPages] = useState(1),
    [paperStories, setPaperStories] = useState<{ index: number; raw: string; settings: PageSettings }[]>([]),
    [currentPage, setCurrentPage] = useState(1),
    [ruler, setRuler] = useState(true),
    [navigation, setNavigation] = useState(false),
    [navTab, setNavTab] = useState("제목"),
    [commentsOpen, setCommentsOpen] = useState(false),
    [query, setQuery] = useState(""),
    [replace, setReplace] = useState(""),
    [findIndex, setFindIndex] = useState(-1),
    [readOnly, setReadOnly] = useState(false),
    [marks, setMarks] = useState(false),
    [saved, setSaved] = useState("새 문서"),
    [toast, setToast] = useState(""),
    [modal, setModal] = useState<
      "new" | "link" | "header" | "comment" | "stats" | "about" | null
    >(null),
    [modalValue, setModalValue] = useState(""),
    [commentQuote, setCommentQuote] = useState(""),
    [fileMenu, setFileMenu] = useState(false),
    [command, setCommand] = useState(false),
    [commandQuery, setCommandQuery] = useState(""),
    [collapsed, setCollapsed] = useState(false),
    [busy, setBusy] = useState(false),
    [tableRows, setTableRows] = useState(3),
    [tableCols, setTableCols] = useState(3);
  const updates = useStudioUpdates();
  const showUpdates = useRef(updates.show);
  showUpdates.current = updates.show;
  const [printPreview, setPrintPreview] = useState<PrintLayout | null>(null);
  const [previewPreparing, setPreviewPreparing] = useState(false);
  const [hwpFile, setHwpFile] = useState<File | null>(null);
  const [hwpOriginal, setHwpOriginal] = useState<{ file: File; comparison: string; warnings: string[] } | null>(null);
  const [hwpExport, setHwpExport] = useState<(HwpExportFile & { resumeLayout(): void }) | null>(null);
  useEffect(() => () => hwpExport?.resumeLayout(), [hwpExport]);
  const [hwpOperation, setHwpOperation] = useState<HwpOperation>();
  const fileActionPending = useRef(false);
  const [fileOperation, setFileOperation] = useState<import('./desktop').NativeFileOperation | null>(null);
  const nativeFileOperation = useRef<import('./desktop').NativeFileOperation | null>(null);
  const failedFileRequest = useRef(false);
  useEffect(() => window.wordDesktop?.onFileOperation?.(operation => {
    nativeFileOperation.current = operation; setFileOperation(operation);
  }), []);
  const [openRequestVersion, setOpenRequestVersion] = useState(0);
  const [requestedFile, setRequestedFile] = useState<DesktopRequest | null>(null);
  const takingRequestedFile = useRef(false);
  const openingRequestedFile = useRef(false);
  const [failedTransition, setFailedTransition] = useState<StudioDocument | null>(null);
  const transitioning = useRef(false);
  const outputLayout = useRef<PrintLayout | null>(null);
  const pendingPreview = useRef<{ controller: AbortController; task: Promise<PrintLayout | undefined> } | null>(null);
  const searchInput = useRef<HTMLInputElement>(null);
  const [searchRequest, setSearchRequest] = useState(0);
  const filePanel = useRef<HTMLDivElement>(null);
  const previewBar = useRef<HTMLDivElement>(null);
  const previousTab = useRef("홈");
  const fileInput = useRef<HTMLInputElement>(null),
    imageInput = useRef<HTMLInputElement>(null),
    stackRef = useRef<HTMLDivElement>(null),
    scaledRef = useRef<HTMLDivElement>(null),
    workspaceRef = useRef<HTMLDivElement>(null),
    currentRef = useRef<StudioDocument>(initial),
    toastTimer = useRef<ReturnType<typeof setTimeout> | undefined>(undefined);
  const pendingRecovery = useRef(false), recoveryEpoch = useRef(0);
  const startupTouched = useRef(false);
  const commentRange = useRef<{ from: number; to: number } | null>(null);
  const editor = useEditor({
    immediatelyRender: androidSession ? false : undefined,
    extensions: [...editorExtensions, DocumentHistory],
    content: initial.content,
    onCreate({ editor }) {
      editor.view.dispatch(editor.state.tr
        .setMeta(documentMetadata, { page: initial.page, comments: initial.comments, ...wordLayoutOptions(initial) })
        .setMeta('addToHistory', false));
    },
    onUpdate({ editor }) {
      // Editor initialization can emit an update without changing the blank
      // body. Only a real edit makes the startup document recoverable.
      if (!startupTouched.current && !editor.state.doc.eq(editor.schema.nodeFromJSON(initial.content))) startupTouched.current = true;
      pendingRecovery.current = true;
      setRevision((x) => x + 1);
      setSaved("저장 중…");
    },
    onSelectionUpdate() {
      setSelectionVersion((x) => x + 1);
    },
    onTransaction({ editor }) {
      const metadata = documentMetadata.getState(editor.state);
      if (metadata) { setPage(metadata.page); setComments(metadata.comments); }
      setSelectionVersion((x) => x + 1);
    },
    editorProps: {
      attributes: { "aria-label": "문서 편집 영역", spellcheck: "false" },
      clipboardTextSerializer: tableClipboardText,
      handleDOMEvents: {
        paste: (_view, event) => {
          const html = event.clipboardData?.getData('text/html');
          if (!html) return false;
          try { clipboardHtml(html); return false; }
          catch (error) {
            event.preventDefault();
            notify(error instanceof Error ? error.message : '표를 붙여넣지 못했습니다.');
            return true;
          }
        },
      },
      transformPastedHTML: (html) => sanitizeImportedHtml(html).html,
    },
  });
  const gestureZoom = useDocumentZoom(workspaceRef, scaledRef, zoom / 100, value => setZoom(value * 100), !!editor && (!androidSession || androidSession.active) && !printPreview && !hwpFile);
  const changeZoom = (value: number | ((current: number) => number)) => {
    const next = typeof value === 'function' ? value(zoom) : value;
    gestureZoom(next / 100);
  };
  const previewZoom = usePrintPreviewZoom(printPreview);
  const inTable = !!editor?.isActive('table');
  useLayoutEffect(() => {
    if (tab !== '표 레이아웃') previousTab.current = tab;
    else if (!inTable) setTab(previousTab.current);
  }, [inTable, tab]);
  useLayoutEffect(() => {
    if (printPreview) previewBar.current?.focus({ preventScroll: true });
    else if (fileMenu) filePanel.current?.focus({ preventScroll: true });
  }, [fileMenu, printPreview]);
  const notify = (message: string) => {
    setToast(message);
    clearTimeout(toastTimer.current);
    toastTimer.current = setTimeout(() => setToast(""), 4500);
  };
  currentRef.current = {
    id: documentId,
    format: "word-studio",
    version: 1,
    title,
    content: editor?.getJSON() ?? initial.content,
    page,
    wordDefaultLanguage,
    wordAutoHyphenation,
    wordWrapTrailSpaces,
    wordDefaultHangingSpaces,
    comments,
    updatedAt: new Date().toISOString(),
  };
  const disk = useDesktopDocument(editor, currentRef);
  const lastSessionDocument = useRef<string | undefined>(undefined);
  useEffect(() => {
    if (!editor || !session.current) return;
    const doc = currentRef.current, signature = JSON.stringify([doc.id, doc.title, doc.page, doc.wordDefaultLanguage, doc.wordAutoHyphenation, doc.wordWrapTrailSpaces, doc.wordDefaultHangingSpaces, doc.comments, doc.content]);
    if (lastSessionDocument.current === signature) return;
    const changed = lastSessionDocument.current !== undefined;
    lastSessionDocument.current = signature; session.current.onDocument(structuredClone(doc), changed);
  }, [editor, documentId, title, page, wordDefaultLanguage, wordAutoHyphenation, wordWrapTrailSpaces, wordDefaultHangingSpaces, comments, revision]);
  const overlays = useRef({ modal, command, fileMenu }); overlays.current = { modal, command, fileMenu };
  useEffect(() => {
    if (!editor || !session.current) return;
    const api: AndroidEditorAPI = {
      getDocument: () => structuredClone(currentRef.current),
      focus: () => { editor.commands.focus(undefined, { scrollIntoView: false }); },
      back: () => {
        const dialog = document.querySelector<HTMLDialogElement>('.android-tablet-editor dialog[open]');
        if (dialog) { dialog.dispatchEvent(new Event('cancel', { cancelable: true })); return true; }
        const state = overlays.current;
        if (!state.modal && !state.command && !state.fileMenu) return false;
        setModal(null); setCommand(false); setFileMenu(false); return true;
      },
    };
    session.current.onReady(api);
    return () => session.current?.onReady(null);
  }, [editor]);
  useEffect(() => {
    if (!editor || !androidSession?.active) return;
    const frame = requestAnimationFrame(() => editor.commands.focus(undefined, { scrollIntoView: false }));
    return () => cancelAnimationFrame(frame);
  }, [editor, androidSession?.active]);
  const unusedStartupDocument = (doc: StudioDocument) => !startupTouched.current && doc.id === initial.id &&
    doc.title === initial.title && doc.wordDefaultLanguage === initial.wordDefaultLanguage && doc.wordAutoHyphenation === initial.wordAutoHyphenation &&
    doc.wordWrapTrailSpaces === initial.wordWrapTrailSpaces && doc.wordDefaultHangingSpaces === initial.wordDefaultHangingSpaces &&
    JSON.stringify(doc.page) === JSON.stringify(initial.page) &&
    JSON.stringify(doc.comments) === JSON.stringify(initial.comments) &&
    !!editor?.schema.nodeFromJSON(doc.content).eq(editor.schema.nodeFromJSON(initial.content));
  useEffect(() => {
    if (!editor) return;
    // Opening the app alone must not create recovery entries or evict real work
    // from the recent list. Once touched, even undoing back to blank is saved.
    if (unusedStartupDocument(currentRef.current)) {
      pendingRecovery.current = false;
      setSaved('새 문서');
      return;
    }
    startupTouched.current = true;
    pendingRecovery.current = true;
    setSaved('저장 중…');
    const epoch = ++recoveryEpoch.current;
    const snapshot = structuredClone(currentRef.current);
    const id = setTimeout(() => {
      void saveRecovery(snapshot).then(() => {
        if (epoch === recoveryEpoch.current) {
          pendingRecovery.current = false;
          setSaved(session.current ? "기기에 저장됨" : "이 PC에 저장됨");
        }
      }).catch(() => {
        if (epoch === recoveryEpoch.current) setSaved("자동 저장 실패 · 파일로 저장하세요");
      });
    }, 600);
    return () => clearTimeout(id);
  }, [editor, documentId, title, page, wordDefaultLanguage, wordAutoHyphenation, wordWrapTrailSpaces, wordDefaultHangingSpaces, comments, revision]);
  useEffect(() => {
    const persist = (event: BeforeUnloadEvent) => {
      if (disk.active ? disk.isDirty() || fileActionPending.current : pendingRecovery.current) {
        event.preventDefault();
        event.returnValue = '';
        if (pendingRecovery.current) void saveRecovery(structuredClone(currentRef.current)).catch(() => {});
      }
    };
    window.addEventListener("beforeunload", persist);
    return () => window.removeEventListener("beforeunload", persist);
  }, [editor]);
  useEffect(() => { if (recoveryNotice) notify(recoveryNotice); }, []);
  useEffect(() => {
    document.documentElement.dataset.chrome = theme;
    localStorage.setItem("word-studio-theme", theme);
    window.wordDesktop?.setTheme(theme);
  }, [theme]);
  useEffect(() => {
    document.title = `${disk.dirty ? "* " : ""}${disk.name || title} — Word Studio`;
  }, [title, disk.name, disk.dirty]);
  useEffect(() => {
    editor?.setEditable(!readOnly && (!androidSession || (androidSession.active && !busy)));
  }, [editor, readOnly, androidSession?.active, androidSession ? busy : undefined]);
  useEffect(() => {
    const el = stackRef.current;
    let frame = 0;
    const change = (e: Event) => {
      const requested = (e as CustomEvent<number>).detail;
      cancelAnimationFrame(frame);
      // Pagination emits before committing its new decorations. Measure the
      // painted extent on the next frame, after table fragments have moved.
      frame = requestAnimationFrame(() => {
        if (!editor || !el) return;
        const count = visibleEditorPages(editor.view.dom, Number(el.dataset.pageHeight) || 1122.52, requested);
        setPages(count);
        setCurrentPage(current => Math.min(current, count));
      });
    };
    el?.addEventListener("pagecount", change);
    return () => { cancelAnimationFrame(frame); el?.removeEventListener("pagecount", change); };
  }, [editor]);
  useEffect(() => {
    const stack = stackRef.current; if (!stack || !editor) return;
    let frame = 0;
    const update = () => {
      cancelAnimationFrame(frame); frame = requestAnimationFrame(() => {
        const root = editor.view.dom, origin = root.getBoundingClientRect().top, scale = documentScale(root);
        const stride = (Number(stack.dataset.pageHeight) || 1122.52) + 24, top = Number(stack.dataset.margin) || 0;
        const changes = [...root.querySelectorAll<HTMLElement>('.section-break[data-section-page]')].flatMap(marker => {
          try { const raw = marker.dataset.sectionPage!, settings = JSON.parse(raw) as PageSettings;
            const box = marker.getBoundingClientRect();
            // A page/odd/even section marker includes the gap to its new
            // sheet. Its stories begin after that gap, not on the old page.
            const edge = settings.breakType === 'continuous' ? box.top : box.bottom;
            const index = Math.max(0, Math.floor(((edge - origin) / scale - top + .5) / stride));
            return [{ index, raw, settings }];
          } catch { return []; }
        });
        setPaperStories(previous => previous.length === changes.length && previous.every((p, i) => p.index === changes[i].index && p.raw === changes[i].raw) ? previous : changes);
      });
    };
    stack.addEventListener('pagecount', update); update();
    return () => { cancelAnimationFrame(frame); stack.removeEventListener('pagecount', update); };
  }, [editor, page, pages]);
  const numberForPaper = (index: number) => printedPageNumber(index, page.pageNumberStart, paperStories);
  const furnitureForPaper = (index: number) => {
    const change = paperStories.filter(item => item.index <= index).at(-1);
    return pageFurniture(change?.settings ?? page, numberForPaper(index), index === (change?.index ?? 0));
  };
  useEffect(() => {
    const stack = stackRef.current; if (!stack || !editor) return;
    let frame = 0;
    const update = () => {
      cancelAnimationFrame(frame); frame = requestAnimationFrame(() => {
        const root = editor.view.dom;
        stack.querySelectorAll<HTMLElement>('.paper').forEach(layoutFurnitureImages);
        const margins = pageMargins(page), px = 96 / 25.4;
        const scale = documentScale(stack);
        const occupied = (selector: string, distance: number) => Math.max(0, ...[...stack.querySelectorAll<HTMLElement>(selector)].map(el =>
          el.textContent?.trim() || el.querySelector('img,table') ? distance * px + el.getBoundingClientRect().height / scale + 2 : 0));
        const story = {
          top: occupied('.paper-header', page.headerDistance ?? Math.max(0, margins.top / 2 - 3)),
          bottom: occupied('.paper-footer', page.footerDistance ?? Math.max(0, margins.bottom / 2 - 3)),
        };
        const top = Math.max(margins.top * px, story.top), bottom = Math.max(margins.bottom * px, story.bottom);
        stack.style.setProperty('--page-padding', `${top}px ${margins.right * px}px ${bottom}px ${margins.left * px}px`);
        stack.dataset.margin = String(top); stack.dataset.bottomMargin = String(bottom);
        updateUniformTablePageBody(stack, page, root.querySelector(':scope > [data-section-page]') ? undefined : story);
        for (const field of stack.querySelectorAll<HTMLElement>('.paper [data-page-number]')) {
          const index = [...stack.querySelectorAll('.paper')].indexOf(field.closest('.paper')!);
          field.textContent = String(field.dataset.pageNumber === 'NUMPAGES' ? pages : numberForPaper(index));
        }
      });
    };
    const observer = new ResizeObserver(update);
    stack.querySelectorAll('.paper-header,.paper-footer').forEach(el => observer.observe(el));
    update(); document.fonts.addEventListener('loadingdone', update);
    return () => { cancelAnimationFrame(frame); observer.disconnect(); document.fonts.removeEventListener('loadingdone', update); };
  }, [editor, page, pages, paperStories]);
  useEffect(() => {
    if (editor)
      requestAnimationFrame(() =>
        editor.view.dispatch(editor.state.tr.setMeta("addToHistory", false)),
      );
  }, [page, editor, wordDefaultLanguage]);
  useEffect(() => () => {
    clearTimeout(toastTimer.current);
    pendingPreview.current?.controller.abort();
    pendingPreview.current = null;
    outputLayout.current?.dispose();
    document.body.classList.remove('studio-printing');
  }, []);
  const activateDocument = (doc: StudioDocument, unsaved = false, filename = '') => {
    if (!editor) return;
    setHwpOriginal(null);
    // A new EditorState resets history and selection plugins together. Merely
    // excluding setContent from history would leave the old undo/redo branches.
    editor.view.updateState(EditorState.create({
      schema: editor.schema, doc: editor.schema.nodeFromJSON(doc.content), plugins: editor.state.plugins,
    }));
    editor.view.dispatch(editor.state.tr.setMeta(documentMetadata, { page: doc.page, comments: doc.comments,
      ...wordLayoutOptions(doc) }).setMeta('addToHistory', false));
    ++recoveryEpoch.current;
    startupTouched.current = true;
    pendingRecovery.current = true;
    closePreview();
    setFailedTransition(null);
    transitioning.current = false;
    const id = doc.id || crypto.randomUUID();
    disk.adopt({ ...doc, id }, unsaved, filename);
    setDocumentId(id);
    setTitle(doc.title);
    setPage(doc.page);
    setWordDefaultLanguage(doc.wordDefaultLanguage);
    setWordAutoHyphenation(doc.wordAutoHyphenation);
    setWordWrapTrailSpaces(doc.wordWrapTrailSpaces);
    setWordDefaultHangingSpaces(doc.wordDefaultHangingSpaces);
    setComments(doc.comments);
    setRevision(value => value + 1);
    setModal(null);
    setFileMenu(false);
    setQuery("");
    setFindIndex(-1);
    setReadOnly(false);
    setPages(1);
    setCurrentPage(1);
    workspaceRef.current?.scrollTo({ top: 0 });
    notify("문서를 열었습니다");
  };
  const loadDoc = async (doc: StudioDocument, html?: string, unsaved = false, filename = '') => {
    if (!editor || transitioning.current) return false;
    const next = validateDocument({ ...doc, content: html === undefined ? doc.content : parseDocumentHtml(html) });
    // Parse before replacing anything, including the current undo history.
    editor.schema.nodeFromJSON(next.content).check();
    transitioning.current = true;
    try {
      // Users can keep editing while disk I/O is pending. Flush a fresh snapshot
      // if the document changed during the write, then switch without an await.
      let snapshot: StudioDocument;
      do {
        snapshot = structuredClone(currentRef.current);
        if (!unusedStartupDocument(snapshot)) await saveRecovery(snapshot);
      } while (documentContents(snapshot) !== documentContents(currentRef.current));
      activateDocument(next, unsaved, filename);
      return true;
    } catch {
      pendingRecovery.current = true;
      setSaved('자동 저장 실패 · 파일로 저장하세요');
      setModal(null); setFileMenu(false); setCommand(false);
      setFailedTransition(next);
      return false;
    }
  };
  const openSeed = async (doc: StudioDocument, kind: 'blank' | 'template' | 'recent' | 'recovery') => {
    if (!window.wordDesktop?.openEditor) return loadDoc(doc);
    setModal(null); setFileMenu(false);
    try {
      await window.wordDesktop.openEditor({
        serialized: JSON.stringify(doc), recent: kind === 'recent', dirty: kind !== 'blank',
      });
    } catch (error) { notify(String(error)); }
  };
  const readFile = async (file: File, filename = '') => {
    let success = false;
    if (/\.(hwp|hwpx)$/i.test(file.name)) {
      closePreview();
      setFileMenu(false); setModal(null); setCommand(false);
      setHwpFile(file);
      return true;
    }
    setHwpFile(null);
    setBusy(true);
    try {
      await withoutEditorReflow(async () => {
        const result = await importFile(file);
        // A disk file is a new recovery session even if it was copied with the same embedded ID.
        if (disk.active && !unusedStartupDocument(currentRef.current)) {
          if (!filename) {
            const seed = { ...result.document, content: result.html === undefined ? result.document.content : parseDocumentHtml(result.html) };
            await openSeed(seed, 'template');
          }
          return;
        }
        const imported = disk.active ? { ...result.document, id: crypto.randomUUID() } : result.document;
        const loaded = await loadDoc(imported, result.html, false, filename);
        success = loaded;
        if (loaded) { setHwpFile(null); setHwpOriginal(null); }
        if (loaded && result.warnings.length) notify(result.warnings.join(" "));
      });
    } catch (e) {
      notify(
        `파일을 열지 못했습니다: ${e instanceof Error ? e.message : String(e)}`,
      );
    } finally {
      setBusy(false);
    }
    return success;
  };
  const receiveFile = async (request: DesktopFile) => {
    const { openId, name, data } = request;
    const resolve = window.wordDesktop?.resolveOpen;
    const occupied = () => !!hwpFile || !unusedStartupDocument(currentRef.current);
    if (openId && resolve && occupied()) {
      await resolve(openId, 'forward');
      return true;
    }
    const loaded = await readFile(new File([new Uint8Array(data)], name), openId ? name : '');
    if (openId && resolve) {
      // An edit made while a large import was being parsed wins the current window.
      if (!loaded && occupied()) { await resolve(openId, 'forward'); return true; }
      await resolve(openId, loaded && !/\.hwpx?$/i.test(name) ? 'accept' : 'discard');
    }
    return loaded;
  };
  const showHwpResult = (file: File, comparison: string, warnings: string[]) => {
    setHwpOriginal({ file, comparison, warnings });
    notify(`한글 편집본을 열었습니다. ${comparison} · 파일 메뉴에서 변환 결과를 확인하세요.`);
  };
  const editHwp = async (source: EditableHwp, signal?: AbortSignal) => {
    if (!hwpFile) return;
    const startedAt = Date.now();
    const report: HwpProgressReporter = progress => setHwpOperation({ progress, startedAt });
    setBusy(true);
    try {
      const original = hwpFile;
      report({ label: '편집 화면에 넣을 문서와 서식을 준비하는 중…' }); await paintHwpProgress(); signal?.throwIfAborted();
      const doc = validateDocument(importEditableHwp(source, original.name));
      report({ label: '편집 화면에 문서를 배치하는 중…' }); await paintHwpProgress(); signal?.throwIfAborted();
      const comparison = `원본 보기 ${source.originalPages}쪽 → Word 인쇄 ${source.editorPages}쪽`;
      if (window.wordDesktop?.openHwpCopy && !unusedStartupDocument(currentRef.current)) {
        const data = new Uint8Array(await original.arrayBuffer());
        signal?.throwIfAborted();
        await window.wordDesktop.openHwpCopy({ name: original.name, data,
          conversion: JSON.stringify({ doc, comparison, warnings: source.warnings }) });
        setHwpFile(null);
        return;
      }
      // Recovery errors must remain visible after the original-view dialog closes.
      setHwpFile(null);
      if (await loadDoc(doc, undefined, true)) showHwpResult(original, comparison, source.warnings);
    } catch (error) {
      if (signal?.aborted) return;
      if (window.wordDesktop?.openHwpCopy && !unusedStartupDocument(currentRef.current)) throw error;
      notify(`편집 변환 실패: ${error instanceof Error ? error.message : String(error)}`);
    }
    finally { setBusy(false); setHwpOperation(undefined); }
  };
  const open = async () => {
    if (fileActionPending.current || nativeFileOperation.current) return;
    if (session.current) { session.current.onOpen(); return; }
    setFileMenu(false);
    if (window.wordDesktop) {
      fileActionPending.current = true;
      try {
        const f = await window.wordDesktop.openFile();
        if (f) await receiveFile(f);
      } catch (e) {
        notify(String(e));
      } finally { fileActionPending.current = false; }
    } else fileInput.current?.click();
  };
  useEffect(() => window.wordDesktop?.onOpenRequested?.(() => {
    failedFileRequest.current = false;
    setOpenRequestVersion(version => version + 1);
  }), []);
  useEffect(() => {
    if (!editor || editor.isDestroyed || busy || modal || updates.open || command || failedTransition || (hwpFile && !disk.active) || hwpExport || hwpOperation ||
        requestedFile || takingRequestedFile.current || failedFileRequest.current || nativeFileOperation.current || !window.wordDesktop?.takeRequestedFile) return;
    takingRequestedFile.current = true;
    void window.wordDesktop.takeRequestedFile().then(setRequestedFile).catch(error => {
      failedFileRequest.current = true;
      notify(`파일을 열지 못했습니다: ${error instanceof Error ? error.message : String(error)}. 파일 메뉴에서 다시 열어 주세요.`);
    }).finally(() => { takingRequestedFile.current = false; });
  }, [editor, busy, modal, updates.open, command, failedTransition, hwpFile, hwpExport, hwpOperation, requestedFile, openRequestVersion, fileOperation]);
  useEffect(() => {
    if (!requestedFile || !editor || editor.isDestroyed || busy || modal || updates.open || command || failedTransition || (hwpFile && !disk.active) || hwpExport ||
        hwpOperation || openingRequestedFile.current) return;
    openingRequestedFile.current = true;
    // Reuse import, HWP original view and recovery-failure protection. Check
    // current state after disk I/O, including edits made while bytes were read.
    const accept = async () => {
      const transfer = 'seed' in requestedFile || requestedFile.conversion !== undefined;
      let loaded = false;
      try {
        if ('seed' in requestedFile) {
          const doc = JSON.parse(requestedFile.seed);
          loaded = await loadDoc({ ...doc, id: crypto.randomUUID() }, undefined, requestedFile.dirty);
        } else if (requestedFile.conversion !== undefined) {
          const file = new File([new Uint8Array(requestedFile.data)], requestedFile.name);
          const { doc, comparison, warnings } = JSON.parse(requestedFile.conversion);
          if (!unusedStartupDocument(currentRef.current) || !await loadDoc(doc, undefined, true)) return;
          showHwpResult(file, comparison, warnings);
          loaded = true;
        } else {
          loaded = await receiveFile(requestedFile);
        }
      } finally {
        if (transfer || requestedFile.child) await window.wordDesktop?.windowReady?.(loaded);
      }
    };
    void accept().catch(() => notify('새 창에서 문서를 열지 못했습니다.')).finally(() => {
      openingRequestedFile.current = false;
      setRequestedFile(null);
      setOpenRequestVersion(version => version + 1);
    });
  }, [requestedFile, editor, busy, modal, updates.open, command, failedTransition, hwpFile, hwpExport, hwpOperation]);
  const toggleFileMenu = () => {
    setFileMenu((open) => !open);
    if (fileMenu) editor?.commands.focus();
  };
  const save = async (
    extension: "wordstudio" | "docx" | "html" | "txt" | "hwp" | "hwpx" = androidSession ? "docx" : disk.format,
    mode: "save" | "saveAs" | "export" = "save",
  ): Promise<boolean> => {
    if (!editor || hwpExport || fileActionPending.current || nativeFileOperation.current) return false;
    if (mode === 'save' && disk.active && !disk.isDirty() && disk.name.toLowerCase().endsWith('.' + extension)) {
      setFileMenu(false);
      notify('이미 저장된 문서입니다.');
      return true;
    }
    fileActionPending.current = true;
    session.current?.onBusy?.(true);
    const startedAt = Date.now();
    const report: HwpProgressReporter = progress => setHwpOperation({ progress, startedAt });
    setBusy(true);
    setFileMenu(false);
    try {
      if (extension === 'hwp' || extension === 'hwpx') {
        report({ label: '저장할 편집본을 준비하는 중…' }); await paintHwpProgress();
      }
      const doc = structuredClone(currentRef.current);
      const snapshot = disk.capture(doc);
      if (extension === 'hwp' || extension === 'hwpx') {
        const resumeLayout = suspendEditorReflow();
        try {
          const result = await exportEditableHwp(doc, extension, report);
          setHwpExport({ ...result, resumeLayout, extension, name: `${doc.title.replace(/[<>:"/\\|?*]/g, '-') || '문서'}.${extension}` });
          return false; // The review releases the editor after saving or closing.
        } catch (error) {
          resumeLayout();
          throw error;
        }
      }
      const blob =
        extension === "docx"
          ? await withoutEditorReflow(() => exportDocx(doc, { interactive: true }))
          : extension === "wordstudio"
            ? new Blob([JSON.stringify(doc, null, 2)], {
                type: "application/json",
              })
            : extension === "txt"
              ? new Blob([editor.getText()], {
                  type: "text/plain;charset=utf-8",
                })
              : new Blob(
                  [
                    `<!doctype html><html lang="ko"><meta charset="utf-8"><title>${title.replace(/[<>&]/g, "")}</title><body>${editor.getHTML()}</body></html>`,
                  ],
                  { type: "text/html;charset=utf-8" },
                );
      const limit = documentFileLimit(extension);
      if (blob.size > limit) throw new Error(`${extension.toUpperCase()} 파일이 ${limit / 1024 / 1024} MiB를 넘습니다. 그림을 줄이거나 문서를 나눠 주세요.`);
      const name = `${title.replace(/[<>:"/\\|?*]/g, "-") || "문서"}.${extension}`;
      if (window.wordDesktop) {
        const result = await window.wordDesktop.saveFile({
          name, extension, mode, data: new Uint8Array(await blob.arrayBuffer()),
        });
        if (!result) return false;
        if (mode !== 'export' && (extension === 'wordstudio' || extension === 'docx'))
          disk.saved(snapshot, typeof result === 'object' ? result.name : name, extension);
      } else if (session.current) {
        const { saveAndroidFile } = await import('./android/platform');
        const result = await saveAndroidFile(new File([blob], name, { type: blob.type }));
        if (result !== 'completed') { notify(result === 'cancelled' ? '저장을 취소했습니다' : '다운로드를 요청했습니다. 완료 여부를 확인하세요.'); return false; }
        session.current.onSaved();
      } else download(blob, name);
      if (unusedStartupDocument(doc)) {
        startupTouched.current = true;
        setRevision(value => value + 1);
      }
      notify(
        (extension === 'wordstudio' ? '편집본 (.wordstudio)을 저장했습니다' : `${extension.toUpperCase()} 파일을 저장했습니다`) +
          (extension === "docx" && comments.length
            ? ` · ${DOCX_EXPORT_NOTICE}`
            : ""),
      );
      return true;
    } catch (e) {
      notify(`저장 실패: ${e instanceof Error ? e.message : String(e)}`);
      return false;
    } finally {
      fileActionPending.current = false;
      session.current?.onBusy?.(false);
      if (extension === 'hwp' || extension === 'hwpx') setHwpOperation(undefined);
      setBusy(false);
    }
  };
  const saveCurrent = useRef(save);
  saveCurrent.current = save;
  useEffect(() => window.wordDesktop?.onSaveAndClose?.(() => {
    void saveCurrent.current().then(done => {
      if (done && !disk.isDirty()) window.close();
    });
  }), [editor]);
  const preview = async () => {
    if (session.current) { setFileMenu(false); session.current.onViewer(); return; }
    if (pendingPreview.current) return pendingPreview.current.task;
    if (!editor) return;
    if (outputLayout.current) return outputLayout.current;
    const controller = new AbortController();
    const model = editor.state.doc;
    const doc = currentRef.current;
    setPreviewPreparing(true);
    setFileMenu(false);
    const stillCurrent = () => editor.state.doc === model && currentRef.current.page === doc.page;
    const resume = suspendEditorReflow();
    let presented = false;
    const task = (async () => {
      const layout = await createPrintLayout(editor.getHTML(), doc.page, undefined, controller.signal, {
        ...wordLayoutOptions(doc), nativeDesktop: !!window.wordDesktop, interactive: true,
      });
      if (controller.signal.aborted || !stillCurrent()) {
        layout.dispose();
        if (!controller.signal.aborted) notify('문서가 변경되어 인쇄 미리보기를 취소했습니다.');
        return;
      }
      const output = { ...layout, dispose: () => { layout.dispose(); resume(); } };
      outputLayout.current = output;
      presented = true;
      layout.element.classList.replace('measuring', 'preview');
      document.body.classList.add('studio-printing');
      setPrintPreview(output);
      return output;
    })().catch(error => {
      if (!controller.signal.aborted) throw error;
      return undefined;
    }).finally(() => {
      if (!presented) resume();
      if (pendingPreview.current?.controller === controller) {
        pendingPreview.current = null;
        setPreviewPreparing(false);
      }
    });
    pendingPreview.current = { controller, task };
    return task;
  };
  const closePreview = () => {
    pendingPreview.current?.controller.abort();
    pendingPreview.current = null;
    setPreviewPreparing(false);
    outputLayout.current?.dispose(); outputLayout.current = null;
    document.body.classList.remove('studio-printing'); setPrintPreview(null);
  };
  const print = async (pdf = false) => {
    if (session.current) { setFileMenu(false); setModal(null); session.current.onPrint(pdf); return; }
    if (fileActionPending.current || nativeFileOperation.current) return;
    fileActionPending.current = true;
    setFileMenu(false);
    try {
      if (!(outputLayout.current ?? await preview())) return;
      if (window.wordDesktop) {
        if (pdf) {
          if (
            await window.wordDesktop.exportPdf({
              name: `${title}.pdf`,
              header: page.header,
              footer: page.footer,
              pageNumbers: page.pageNumbers,
              margin: page.margin,
              paginated: true,
            })
          )
            notify("PDF를 저장했습니다");
        } else await window.wordDesktop.print();
      } else window.print();
    } catch (e) {
      notify(`출력 실패: ${String(e)}`);
    } finally { fileActionPending.current = false; }
  };
  const addComment = () => {
    const s = editor?.state.selection;
    commentRange.current = s ? { from: s.from, to: s.to } : null;
    setCommentQuote(s ? editor!.state.doc.textBetween(s.from, s.to, " ") : "");
    setModalValue("");
    setModal("comment");
  };
  const openSearch = (mode: "검색" | "바꾸기") => {
    setFileMenu(false);
    setNavigation(true);
    setNavTab(mode);
    setSearchRequest(n => n + 1);
  };
  // Wait until the workspace is interactive, even if File covered an open search.
  useLayoutEffect(() => {
    if (!searchRequest) return;
    searchInput.current?.focus();
    searchInput.current?.select();
  }, [searchRequest]);
  const actions = [
    { name: "새 문서", hint: "Ctrl+N", action: () => setModal("new") },
    { name: "파일 열기", hint: "Ctrl+O", action: open },
    { name: disk.active ? "저장" : "편집본 저장", hint: "." + disk.format, action: () => save() },
    { name: "Word 문서로 내보내기", hint: "DOCX", action: () => save("docx", "export") },
    { name: "PDF로 내보내기", hint: "PDF", action: () => print(true) },
    { name: '인쇄 미리보기', hint: '페이지 확인', action: () => { void preview().catch(e => notify(String(e))); } },
    { name: "인쇄", hint: "Ctrl+P", action: () => print() },
    {
      name: "찾기 및 바꾸기",
      hint: "Ctrl+F",
      action: () => openSearch("검색"),
    },
    { name: "새 메모", hint: "검토", action: addComment },
    { name: "단어 개수", hint: "통계", action: () => setModal("stats") },
    { name: '한글 문서로 내보내기', hint: 'HWP', action: () => save('hwp') },
    { name: '한글 표준 문서로 내보내기', hint: 'HWPX', action: () => save('hwpx') },
    {
      name: "화면 테마 전환",
      hint: theme === "dark" ? "밝게" : "어둡게",
      action: () => setTheme(theme === "dark" ? "light" : "dark"),
    },
  ];
  const actionRef = useRef(actions);
  actionRef.current = actions;
  useEffect(() => {
    const key = (e: KeyboardEvent) => {
      if (session.current && !session.current.active) return;
      if (e.isComposing || e.keyCode === 229) return;
      if (document.querySelector('.update-dialog[open]')) return;
      if (document.querySelector('.hwp-reader[open]')) return;
      if (document.querySelector('.hwp-conversion-dialog[open]')) return;
      if (document.querySelector('.save-failure-dialog[open]')) return;
      if (e.key === "Escape") {
        if ((outputLayout.current || pendingPreview.current) && !fileActionPending.current && !overlays.current.modal && !overlays.current.command) {
          closePreview();
          return;
        }
        if (!overlays.current.modal && !overlays.current.command && overlays.current.fileMenu) {
          editor?.commands.focus(undefined, { scrollIntoView: false });
        }
        setModal(null);
        setCommand(false);
        setFileMenu(false);
        return;
      }
      if (!(e.ctrlKey || e.metaKey)) return;
      if ((outputLayout.current || pendingPreview.current) && e.key.toLowerCase() !== 'p') {
        if (['s', 'n', 'o', 'f', 'k'].includes(e.key.toLowerCase())) e.preventDefault();
        return;
      }
      if (e.key.toLowerCase() === 's' && e.shiftKey) {
        e.preventDefault();
        setFileMenu(true);
        return;
      }
      const map: Record<string, string> = {
        s: disk.active ? "저장" : "편집본 저장",
        o: "파일 열기",
        n: "새 문서",
        p: "인쇄",
        f: "찾기 및 바꾸기",
      };
      if (map[e.key.toLowerCase()]) {
        e.preventDefault();
        actionRef.current
          .find((a) => a.name === map[e.key.toLowerCase()])
          ?.action();
      }
      if (e.key.toLowerCase() === "k" && e.shiftKey) {
        e.preventDefault();
        setCommand(true);
      }
    };
    window.addEventListener("keydown", key);
    const off = window.wordDesktop?.onMenu((a) => {
      if (a === 'updates' || a === 'updates-check') { showUpdates.current(a === 'updates-check'); return; }
      if (document.querySelector('.update-dialog[open]')) return;
      if (document.querySelector('.hwp-reader[open]')) return;
      if (document.querySelector('.hwp-conversion-dialog[open]')) return;
      if (document.querySelector('.save-failure-dialog[open]')) return;
      if ((outputLayout.current || pendingPreview.current) && a !== 'print' && a !== 'export-pdf') return;
      if (a === 'save-as') { setFileMenu(true); return; }
      const map: Record<string, string> = {
        new: "새 문서",
        open: "파일 열기",
        save: disk.active ? "저장" : "편집본 저장",
        "export-docx": "Word 문서로 내보내기",
        "export-hwp": "한글 문서로 내보내기",
        "export-hwpx": "한글 표준 문서로 내보내기",
        "export-pdf": "PDF로 내보내기",
        print: "인쇄",
      };
      actionRef.current.find((x) => x.name === map[a])?.action();
    });
    return () => {
      window.removeEventListener("keydown", key);
      off?.();
    };
  }, [editor]);
  // Save progress and selection changes can render repeatedly while the
  // immutable editing document stays the same.
  const editorDocument = editor?.state.doc;
  const { text, words, headings } = useMemo(() => {
    const text = editor?.getText() ?? '';
    const words = text.trim() ? text.trim().split(/\s+/).length : 0;
    const headings: { title: string; level: number; pos: number }[] = [];
    editorDocument?.descendants((node, pos) => {
      if (node.type.name === "heading")
        headings.push({ title: node.textContent, level: node.attrs.level, pos });
    });
    return { text, words, headings };
  }, [editor, editorDocument]);
  const word = useMemo(() => editor && createWordApi(editor), [editor]);
  const matches = useMemo(() => word?.read.find(query) ?? [], [word, editorDocument, query]);
  useLayoutEffect(() => {
    const match = matches[findIndex];
    if (!editor || !navigation || navTab === '제목' || !match || !CSS.highlights || typeof Highlight === 'undefined') return;
    // The editor's native selection is invisible while the search input owns focus.
    const start = editor.view.domAtPos(match.from), end = editor.view.domAtPos(match.to);
    const range = new Range();
    range.setStart(start.node, start.offset);
    range.setEnd(end.node, end.offset);
    CSS.highlights.set('word-studio-find', new Highlight(range));
    return () => { CSS.highlights.delete('word-studio-find'); };
  }, [editor, navigation, navTab, matches, findIndex]);
  if (!editor) return <div className="loading">Word Studio를 여는 중…</div>;
  const selectMatch = (i: number) => {
    if (!matches.length) return;
    const index = (i + matches.length) % matches.length;
    setFindIndex(index);
    searchInput.current?.focus({ preventScroll: true });
    editor
      .chain()
      .setTextSelection(matches[index])
      .scrollIntoView()
      .run();
  };
  const replaceMatch = (all = false) => {
    if (!word || !matches.length) return;
    const index = Math.max(0, Math.min(findIndex, matches.length - 1));
    const plan = word.edits.plan([all
      ? { op: 'word.replaceMatches', results: matches, expectedCount: matches.length, text: replace }
      : { op: 'word.replaceText', results: matches, index, expectedText: matches[index].text, text: replace }
    ]);
    const result = plan.ok ? word.edits.commit(plan.value) : plan;
    if (!result.ok) {
      if (result.code === 'EDITOR_BUSY') return notify('입력을 마친 뒤 다시 시도하세요.');
      if (result.code === 'READ_ONLY') return notify('편집 모드에서 바꿀 수 있습니다.');
      return notify('문서가 변경되었습니다. 검색 결과를 다시 확인하세요.');
    }
    notify(`${result.value.changedCount}개 항목을 바꿨습니다`);
  };
  const setIndent = (delta: number) => {
    const type = editor.isActive("heading") ? "heading" : "paragraph";
    const current = editor.getAttributes(type).indent || 0;
    editor
      .chain()
      .focus()
      .updateAttributes(type, {
        indent: Math.max(0, Math.min(240, current + delta)),
      })
      .run();
  };
  const insertImage = async (file: File) => {
    if (!/^image\/(png|jpeg|gif|webp)$/.test(file.type)) {
      notify("PNG, JPEG, GIF 또는 WebP 이미지를 선택하세요");
      return;
    }
    if (file.size > 15 * 1024 * 1024) {
      notify("이미지는 15MB 이하로 선택하세요");
      return;
    }
    const reader = new FileReader();
    reader.onload = () =>
      editor
        .chain()
        .focus()
        .setImage({ src: String(reader.result), alt: file.name })
        .run();
    reader.readAsDataURL(file);
  };
  const dims = paperSize(page).map(n => Math.round(n * 96 / 25.4 * 100) / 100),
    pageWidth = page.orientation === "portrait" ? dims[0] : dims[1],
    pageHeight = page.orientation === "portrait" ? dims[1] : dims[0],
    margin = (pageMargins(page).top * 96) / 25.4;
  const changeMetadata = (change: Partial<Pick<StudioDocument, 'page' | 'comments'>>, tr = editor.state.tr) => {
    const before = documentMetadata.getState(editor.state) ?? { page: currentRef.current.page, comments: currentRef.current.comments };
    changeDocumentMetadata(editor, before, { ...before, ...change }, tr);
  };
  const setPageValue = (change: Partial<PageSettings>) => {
    const p = documentMetadata.getState(editor.state)?.page ?? currentRef.current.page;
    const next = { ...p, ...change, ...(change.margin !== undefined ? { margins: undefined } : {}),
      ...Object.fromEntries(['header','footer','firstHeader','firstFooter','evenHeader','evenFooter'].filter(key => key in change).map(key => [`${key}Html`, undefined])) };
    // Document page controls describe the first section. Its independent
    // editor frame must follow the same metadata transaction, while later
    // imported section settings and a single-step undo stay unchanged.
    const tr = editor.state.tr, first = tr.doc.firstChild;
    if (first?.type.name === 'sectionContent') {
      tr.setNodeMarkup(0, null, { ...first.attrs, page: JSON.stringify(next) });
      // Identical continuous sections share this frame's page controls while
      // retaining each original boundary and its single-step undo history.
      first.forEach((node, offset) => {
        if (node.type.name === 'sectionBreak') tr.setNodeMarkup(1 + offset, null,
          { ...node.attrs, page: JSON.stringify({ ...next, pageNumberStart: JSON.parse(node.attrs.page).pageNumberStart, breakType: 'continuous' }) });
      });
    }
    changeMetadata({ page: next }, tr);
  };
  const format = editor.getAttributes("textStyle");
  void selectionVersion;
  const fit = () => {
    if (workspaceRef.current)
      changeZoom(
        Math.max(
          40,
          Math.min(
            150,
            Math.floor(
              ((workspaceRef.current.clientWidth - 90) / pageWidth) * 100,
            ),
          ),
        ),
      );
  };
  const chooseReadMode = (read: boolean) => {
    if (read && session.current) session.current.onViewer(); else setReadOnly(read);
  };
  const history = readHistory();
  const margins = pageMargins(page);
  // The gutter belongs to the page layout, not to the editable margins.
  const editableMargins = basePageMargins(page);
  const uniformMargin = Object.values(editableMargins).every(v => v === editableMargins.top)
    ? Number(editableMargins.top.toFixed(1)) : undefined;
  return (
    <div
      className={`office-shell ${window.wordDesktop ? "desktop-windows" : ""} ${readOnly ? "read-mode" : ""}`}
      data-android-desktop={androidSession ? "true" : undefined}
      onCompositionStart={androidSession ? () => session.current?.onComposing(true) : undefined}
      onCompositionEnd={androidSession ? () => session.current?.onComposing(false) : undefined}
    >
      <style>{`@page {size:${page.size} ${page.orientation};margin:${margins.top}mm ${margins.right}mm ${margins.bottom}mm ${margins.left}mm;}`}</style>
      <header className="topbar" inert={!!printPreview}>
        <div className="app-brand">
          <span className="brand-mark">
            <FileText size={17} />
          </span>
          <span>
            Word <b>Studio</b>
          </span>
        </div>
        <div className="quick-actions">
          <IconButton label={androidSession ? "Word 문서 사본 저장 (.docx)" : disk.active ? `저장 (.${disk.format}, Ctrl+S)` : "편집본 저장 (.wordstudio, Ctrl+S)"} onClick={() => save()}>
            <Save size={16} />
          </IconButton>
          <IconButton
            label="실행 취소 (Ctrl+Z)"
            disabled={readOnly || !editor.can().undo()}
            onClick={() => editor.chain().focus().undo().run()}
          >
            <Undo2 size={16} />
          </IconButton>
          <IconButton
            label="다시 실행 (Ctrl+Y)"
            disabled={readOnly || !editor.can().redo()}
            onClick={() => editor.chain().focus().redo().run()}
          >
            <Redo2 size={16} />
          </IconButton>
        </div>
        <div className="document-title">
          <input
            aria-label="문서 제목"
            value={title}
            onChange={(e) => setTitle(e.target.value)}
          />
          <span
            className={
              saved.includes("실패") ? "save-indicator error" : "save-indicator"
            }
          >
            <CheckCircle2 size={12} />
            <span title={disk.name || undefined} style={{ maxWidth: '16em', overflow: 'hidden', textOverflow: 'ellipsis' }}>
              {disk.active && !saved.includes('실패')
                ? disk.dirty ? '수정됨 · Ctrl+S' : disk.name || saved
                : saved}
            </span>
          </span>
        </div>
        <button className="command-trigger" onClick={() => setCommand(true)}>
          <Search size={14} />
          <span>어떤 작업을 원하시나요?</span>
          <kbd>Ctrl Shift K</kbd>
        </button>
        {androidSession ? (typeof androidSession.modes === "function" ? androidSession.modes(busy) : androidSession.modes) : <div className="suite-badge">STUDIO OFFICE</div>}
        <IconButton
          label="화면 테마 전환"
          onClick={() => setTheme(theme === "dark" ? "light" : "dark")}
        >
          {theme === "dark" ? <Sun size={16} /> : <Moon size={16} />}
        </IconButton>
      </header>
      <nav className="tabs" inert={!!printPreview} aria-label="리본 메뉴" onClick={(event) => {
        // File and Export toggle the same panel. All other ribbon actions
        // should take effect on the first click, including the mode dropdown.
        if (!(event.target as Element).closest('[aria-controls="file-menu-panel"]')) setFileMenu(false);
      }}>
        <button
          className={fileMenu ? "selected-tab" : ""}
          aria-expanded={fileMenu}
          aria-controls="file-menu-panel"
          onClick={toggleFileMenu}
        >
          파일
        </button>
        {[
          "홈",
          "삽입",
          "디자인",
          "레이아웃",
          "검토",
          "보기",
          ...(inTable ? ["표 레이아웃"] : []),
        ].map((t) => (
          <button
            key={t}
            className={!fileMenu && tab === t ? "selected-tab" : ""}
            onClick={() => { setTab(t); setCollapsed(false); }}
          >
            {t}
          </button>
        ))}
        <span className="tab-spacer" />
        <button
          className={commentsOpen ? "tab-action selected-tab" : "tab-action"}
          onClick={() => setCommentsOpen(!commentsOpen)}
        >
          <MessageSquare size={14} />
          메모 {comments.filter((c) => !c.resolved).length || ""}
        </button>
        <Dropdown label={readOnly ? "읽기 모드" : "편집 모드"}>
          <MenuItem onClick={() => setReadOnly(false)}>
            편집 · 문서 수정
          </MenuItem>
          <MenuItem onClick={() => chooseReadMode(true)}>
            읽기 · 문서 살펴보기
          </MenuItem>
        </Dropdown>
        <button
          className={fileMenu ? "export-top selected-tab" : "export-top"}
          aria-expanded={fileMenu}
          aria-controls="file-menu-panel"
          title={fileMenu ? "편집 화면으로 돌아가기" : "다른 형식으로 저장"}
          onClick={toggleFileMenu}
        >
          <FileDown size={14} />
          내보내기
        </button>
      </nav>
      {!collapsed && (
        <div
          className="ribbon"
          role="toolbar"
          aria-label={`${tab} 도구`}
          inert={fileMenu || !!printPreview || (readOnly && !["보기", "검토"].includes(tab))}
        >
          {tab === "홈" && (
            <>
              <Group label="클립보드">
                <Tool
                  label="붙여넣기"
                  icon={<ClipboardPaste size={26} />}
                  onClick={() => { void pasteClipboard(editor, notify); }}
                />
                <div className="tools-stack">
                  <button
                    onClick={() => {
                      editor.commands.focus();
                      document.execCommand("cut");
                    }}
                  >
                    <Scissors />
                    잘라내기
                  </button>
                  <button
                    onClick={() => {
                      editor.commands.focus();
                      document.execCommand("copy");
                      notify("선택한 내용을 복사했습니다");
                    }}
                  >
                    <Copy />
                    복사
                  </button>
                  <button
                    onClick={() =>
                      editor.chain().focus().unsetAllMarks().clearNodes().run()
                    }
                  >
                    <RemoveFormatting />
                    서식 지우기
                  </button>
                </div>
              </Group>
              <Group label="글꼴" className="font-group">
                <div className="tool-rows">
                  <div className="font-row">
                    <select
                      aria-label="글꼴"
                      value={format.fontFamily || "Malgun Gothic"}
                      onChange={(e) =>
                        editor
                          .chain()
                          .focus()
                          .setFontFamily(e.target.value)
                          .run()
                      }
                    >
                      {[
                        "Malgun Gothic",
                        "Arial",
                        "Calibri",
                        "Aptos",
                        "Georgia",
                        "Times New Roman",
                        "Batang",
                        "Gulim",
                        "Courier New",
                      ].map((f) => (
                        <option key={f} value={f}>
                          {f === "Malgun Gothic"
                            ? "맑은 고딕"
                            : f === "Batang"
                              ? "바탕"
                              : f === "Gulim"
                                ? "굴림"
                                : f}
                        </option>
                      ))}
                    </select>
                    <FontSizeInput
                      value={parseFloat(format.fontSize || "11")}
                      onCommit={(n) =>
                        editor.chain().setFontSize(`${n}pt`).run()
                      }
                      onDone={() => editor.commands.focus()}
                    />
                    <IconButton
                      label="글꼴 크기 늘림"
                      onClick={() =>
                        editor
                          .chain()
                          .focus()
                          .setFontSize(
                            `${Math.min(96, parseFloat(format.fontSize || "11") + 1)}pt`,
                          )
                          .run()
                      }
                    >
                      <span>
                        A<sup>+</sup>
                      </span>
                    </IconButton>
                    <IconButton
                      label="글꼴 크기 줄임"
                      onClick={() =>
                        editor
                          .chain()
                          .focus()
                          .setFontSize(
                            `${Math.max(6, parseFloat(format.fontSize || "11") - 1)}pt`,
                          )
                          .run()
                      }
                    >
                      <span>
                        A<sup>−</sup>
                      </span>
                    </IconButton>
                  </div>
                  <div className="button-row">
                    <IconButton
                      label="굵게 (Ctrl+B)"
                      active={editor.isActive("bold")}
                      onClick={() => editor.chain().focus().toggleBold().run()}
                    >
                      <Bold />
                    </IconButton>
                    <IconButton
                      label="기울임꼴 (Ctrl+I)"
                      active={editor.isActive("italic")}
                      onClick={() =>
                        editor.chain().focus().toggleItalic().run()
                      }
                    >
                      <Italic />
                    </IconButton>
                    <IconButton
                      label="밑줄 (Ctrl+U)"
                      active={editor.isActive("underline")}
                      onClick={() =>
                        editor.chain().focus().toggleUnderline().run()
                      }
                    >
                      <Underline />
                    </IconButton>
                    <IconButton
                      label="취소선"
                      active={editor.isActive("strike")}
                      onClick={() =>
                        editor.chain().focus().toggleStrike().run()
                      }
                    >
                      <Strikethrough />
                    </IconButton>
                    <IconButton
                      label="아래 첨자"
                      active={editor.isActive("subscript")}
                      onClick={() =>
                        editor.chain().focus().toggleSubscript().run()
                      }
                    >
                      <Subscript />
                    </IconButton>
                    <IconButton
                      label="위 첨자"
                      active={editor.isActive("superscript")}
                      onClick={() =>
                        editor.chain().focus().toggleSuperscript().run()
                      }
                    >
                      <Superscript />
                    </IconButton>
                    <label className="color-tool" title="텍스트 강조 색">
                      <Highlighter />
                      <input
                        aria-label="텍스트 강조 색"
                        type="color"
                        value="#fff29a"
                        onChange={(e) =>
                          editor
                            .chain()
                            .focus()
                            .setHighlight({ color: e.target.value })
                            .run()
                        }
                      />
                      <i style={{ background: "#fff29a" }} />
                    </label>
                    <label className="color-tool" title="글꼴 색">
                      <Type />
                      <input
                        aria-label="글꼴 색"
                        type="color"
                        value={format.color || "#1d2430"}
                        onChange={(e) =>
                          editor.chain().focus().setColor(e.target.value).run()
                        }
                      />
                      <i style={{ background: format.color || "#db4b4b" }} />
                    </label>
                  </div>
                </div>
              </Group>
              <Group label="단락">
                <div className="tool-rows">
                  <div className="button-row">
                    <IconButton
                      label="글머리 기호"
                      active={editor.isActive("bulletList")}
                      onClick={() =>
                        editor.chain().focus().toggleBulletList().run()
                      }
                    >
                      <List />
                    </IconButton>
                    <IconButton
                      label="번호 매기기"
                      active={editor.isActive("orderedList")}
                      onClick={() =>
                        editor.chain().focus().toggleOrderedList().run()
                      }
                    >
                      <ListOrdered />
                    </IconButton>
                    <IconButton label="내어쓰기" onClick={() => setIndent(-24)}>
                      <IndentDecrease />
                    </IconButton>
                    <IconButton label="들여쓰기" onClick={() => setIndent(24)}>
                      <IndentIncrease />
                    </IconButton>
                    <IconButton
                      label="편집 기호 표시"
                      active={marks}
                      onClick={() => setMarks(!marks)}
                    >
                      <span className="pilcrow">¶</span>
                    </IconButton>
                  </div>
                  <div className="button-row">
                    {[
                      ["left", AlignLeft, "왼쪽 맞춤"],
                      ["center", AlignCenter, "가운데 맞춤"],
                      ["right", AlignRight, "오른쪽 맞춤"],
                      ["justify", AlignJustify, "양쪽 맞춤"],
                    ].map(([align, Icon, label]) => {
                      const I = Icon as typeof AlignLeft;
                      return (
                        <IconButton
                          key={String(align)}
                          label={String(label)}
                          active={editor.isActive({ textAlign: align })}
                          onClick={() =>
                            editor
                              .chain()
                              .focus()
                              .setTextAlign(String(align))
                              .run()
                          }
                        >
                          <I />
                        </IconButton>
                      );
                    })}
                    <Dropdown label="줄 간격">
                      {["1", "1.15", "1.5", "2", "2.5", "3"].map((n) => (
                        <MenuItem
                          key={n}
                          onClick={() =>
                            editor
                              .chain()
                              .focus()
                              .updateAttributes(
                                editor.isActive("heading")
                                  ? "heading"
                                  : "paragraph",
                                { lineSpacing: n, wordLineRule: editor.getAttributes(editor.isActive('heading') ? 'heading' : 'paragraph').wordLineRule ? 'auto' : null },
                              )
                              .run()
                          }
                        >
                          {n}
                        </MenuItem>
                      ))}
                    </Dropdown>
                  </div>
                </div>
              </Group>
              <Group label="스타일" className="styles-group">
                <div className="style-gallery">
                  {[
                    { name: "표준", level: 0 },
                    { name: "제목 1", level: 1 },
                    { name: "제목 2", level: 2 },
                    { name: "제목 3", level: 3 },
                  ].map((s) => (
                    <button
                      key={s.name}
                      className={`style-choice ${s.level === 0 ? (editor.isActive("paragraph") ? "chosen" : "") : editor.isActive("heading", { level: s.level }) ? "chosen" : ""}`}
                      onMouseDown={(e) => e.preventDefault()}
                      onClick={() =>
                        s.level
                          ? editor
                              .chain()
                              .focus()
                              .setHeading({ level: s.level as 1 | 2 | 3 })
                              .run()
                          : editor.chain().focus().setParagraph().run()
                      }
                    >
                      <span
                        style={{
                          fontSize:
                            s.level === 1 ? 22 : s.level === 2 ? 18 : 14,
                          color: s.level ? "var(--style-blue)" : undefined,
                        }}
                      >
                        가나다Aa
                      </span>
                      <small>{s.name}</small>
                    </button>
                  ))}
                </div>
              </Group>
              <Group label="편집">
                <div className="tools-stack">
                  <button
                    onClick={() => openSearch("검색")}
                  >
                    <Search />
                    찾기
                  </button>
                  <button
                    onClick={() => openSearch("바꾸기")}
                  >
                    <TextCursorInput />
                    바꾸기
                  </button>
                  <button
                    onClick={() => editor.chain().focus().selectAll().run()}
                  >
                    <Check />
                    모두 선택
                  </button>
                </div>
              </Group>
            </>
          )}
          {tab === "삽입" && (
            <>
              <Group label="페이지">
                <Tool
                  label="새 페이지"
                  icon={<FilePlus2 />}
                  onClick={() =>
                    editor
                      .chain()
                      .focus()
                      .insertContent([
                        { type: "pageBreak" },
                        { type: "paragraph" },
                      ])
                      .run()
                  }
                />
                <Tool
                  label="페이지 나누기"
                  icon={<BetweenHorizontalStart />}
                  onClick={() =>
                    editor
                      .chain()
                      .focus()
                      .insertContent({ type: "pageBreak" })
                      .run()
                  }
                />
              </Group>
              <Group label="표">
                <Dropdown label="표" icon={<Table2 size={28} />} wide>
                  <h4>표 삽입</h4>
                  <div className="table-grid">
                    {Array.from({ length: 48 }, (_, i) => (
                      <button
                        key={i}
                        aria-label={`${Math.floor(i / 8) + 1}행 ${(i % 8) + 1}열 표`}
                        className={
                          Math.floor(i / 8) < tableRows && i % 8 < tableCols
                            ? "picked"
                            : ""
                        }
                        onMouseEnter={() => {
                          setTableRows(Math.floor(i / 8) + 1);
                          setTableCols((i % 8) + 1);
                        }}
                        onClick={() =>
                          editor
                            .chain()
                            .focus()
                            .insertTable({
                              rows: Math.floor(i / 8) + 1,
                              cols: (i % 8) + 1,
                              withHeaderRow: true,
                            })
                            .run()
                        }
                      />
                    ))}
                  </div>
                  <p className="menu-hint">
                    {tableRows}행 × {tableCols}열
                  </p>
                </Dropdown>
              </Group>
              <Group label="일러스트레이션">
                <Tool
                  label="그림"
                  icon={<ImageIcon size={28} />}
                  onClick={() => imageInput.current?.click()}
                />
                <Tool
                  label="가로줄"
                  icon={<Minus size={28} />}
                  onClick={() =>
                    editor.chain().focus().setHorizontalRule().run()
                  }
                />
              </Group>
              <Group label="링크">
                <Tool
                  label="링크"
                  icon={<Link size={26} />}
                  onClick={() => {
                    setModalValue(
                      editor.getAttributes("link").href || "https://",
                    );
                    setModal("link");
                  }}
                />
              </Group>
              <Group label="메모">
                <Tool
                  label="새 메모"
                  icon={<MessageSquare size={26} />}
                  onClick={addComment}
                />
              </Group>
              <Group label="머리글 / 바닥글">
                <Tool
                  label="머리글·바닥글"
                  icon={<LayoutTemplate size={26} />}
                  onClick={() => setModal("header")}
                />
                <Tool
                  label="페이지 번호"
                  icon={<FileText size={26} />}
                  active={page.pageNumbers}
                  onClick={() =>
                    setPageValue({ pageNumbers: !page.pageNumbers })
                  }
                />
              </Group>
              <Group label="텍스트">
                <Tool
                  label="날짜"
                  icon={<CalendarDays size={26} />}
                  onClick={() =>
                    editor
                      .chain()
                      .focus()
                      .insertContent(new Date().toLocaleDateString("ko-KR"))
                      .run()
                  }
                />
                <Dropdown label="기호" icon={<span className="symbol">Ω</span>}>
                  <div className="symbol-grid">
                    {[
                      "©",
                      "®",
                      "™",
                      "±",
                      "×",
                      "÷",
                      "°",
                      "→",
                      "✓",
                      "★",
                      "●",
                      "■",
                      "□",
                      "※",
                      "·",
                      "—",
                    ].map((s) => (
                      <button
                        key={s}
                        onClick={() =>
                          editor.chain().focus().insertContent(s).run()
                        }
                      >
                        {s}
                      </button>
                    ))}
                  </div>
                </Dropdown>
              </Group>
            </>
          )}
          {tab === "디자인" && (
            <>
              <Group label="문서 서식">
                <Tool
                  label="기본 서식"
                  icon={<Type size={27} />}
                  onClick={() => {
                    editor.chain().focus().selectAll().unsetAllMarks().run();
                    notify("문자 서식을 초기화했습니다");
                  }}
                />
                <Tool
                  label="클래식"
                  icon={<BookOpen size={27} />}
                  onClick={() =>
                    editor
                      .chain()
                      .focus()
                      .selectAll()
                      .setFontFamily("Georgia")
                      .run()
                  }
                />
                <Tool
                  label="모던"
                  icon={<Paintbrush size={27} />}
                  onClick={() =>
                    editor
                      .chain()
                      .focus()
                      .selectAll()
                      .setFontFamily("Malgun Gothic")
                      .run()
                  }
                />
              </Group>
              <Group label="화면">
                <Tool
                  label="밝은 테마"
                  icon={<Sun />}
                  active={theme === "light"}
                  onClick={() => setTheme("light")}
                />
                <Tool
                  label="어두운 테마"
                  icon={<Moon />}
                  active={theme === "dark"}
                  onClick={() => setTheme("dark")}
                />
                <Tool
                  label="페이지 색 전환"
                  icon={<FileText />}
                  active={darkPaper}
                  onClick={() => setDarkPaper(!darkPaper)}
                />
              </Group>
            </>
          )}
          {tab === "레이아웃" && (
            <>
              <Group label="방향별 여백 · mm"><div className="layout-fields margin-fields">
                {(['top', 'right', 'bottom', 'left'] as const).map((side, i) => <label key={side}>
                  {['위', '오른쪽', '아래', '왼쪽'][i]}
                  <input aria-label={`${['위', '오른쪽', '아래', '왼쪽'][i]} 여백`} type="number" min="0" max="75" step="0.1" value={Number(editableMargins[side].toFixed(1))}
                    onChange={e => { const value = Number(e.target.value); if (Number.isFinite(value) && value >= 0 && value <= 75) setPageValue({ margins: { ...editableMargins, [side]: value } }); }} />
                </label>)}
              </div></Group>
              <Group label="페이지 설정">
                <Dropdown label="여백" icon={<LayoutTemplate size={28} />}>
                  {[
                    { label: "기본 · 25.4 mm", value: 25.4 },
                    { label: "좁게 · 12.7 mm", value: 12.7 },
                    { label: "보통 · 20 mm", value: 20 },
                    { label: "넓게 · 38.1 mm", value: 38.1 },
                  ].map((m) => (
                    <MenuItem
                      key={m.value}
                      onClick={() => setPageValue({ margin: m.value })}
                    >
                      {uniformMargin === m.value ? "✓ " : ""}
                      {m.label}
                    </MenuItem>
                  ))}
                </Dropdown>
                <Dropdown
                  label="용지 방향"
                  icon={
                    page.orientation === "portrait" ? (
                      <RectangleVertical size={28} />
                    ) : (
                      <RectangleHorizontal size={28} />
                    )
                  }
                >
                  <MenuItem
                    onClick={() => setPageValue({ orientation: "portrait" })}
                  >
                    세로
                  </MenuItem>
                  <MenuItem
                    onClick={() => setPageValue({ orientation: "landscape" })}
                  >
                    가로
                  </MenuItem>
                </Dropdown>
                <Dropdown label="크기" icon={<FileText size={28} />}>
                  <MenuItem onClick={() => setPageValue({ size: "A4" })}>
                    A4 · 210 × 297 mm
                  </MenuItem>
                  <MenuItem onClick={() => setPageValue({ size: "Letter" })}>
                    Letter · 216 × 279 mm
                  </MenuItem>
                </Dropdown>
                <Tool
                  label="페이지 나누기"
                  icon={<BetweenHorizontalStart />}
                  onClick={() =>
                    editor
                      .chain()
                      .focus()
                      .insertContent({ type: "pageBreak" })
                      .run()
                  }
                />
              </Group>
              <Group label="단락">
                <Tool
                  label="내어쓰기"
                  icon={<IndentDecrease />}
                  onClick={() => setIndent(-24)}
                />
                <Tool
                  label="들여쓰기"
                  icon={<IndentIncrease />}
                  onClick={() => setIndent(24)}
                />
                <div className="layout-fields">
                  <label>
                    줄 간격{" "}
                    <select
                      aria-label="단락 줄 간격"
                      onChange={(e) =>
                        editor
                          .chain()
                          .focus()
                          .updateAttributes(
                            editor.isActive("heading")
                              ? "heading"
                              : "paragraph",
                            { lineSpacing: e.target.value, wordLineRule: editor.getAttributes(editor.isActive('heading') ? 'heading' : 'paragraph').wordLineRule ? 'auto' : null },
                          )
                          .run()
                      }
                      defaultValue="1.65"
                    >
                      {["1", "1.15", "1.5", "1.65", "2", "3"].map((x) => (
                        <option key={x}>{x}</option>
                      ))}
                    </select>
                  </label>
                  <span>
                    {uniformMargin === undefined ? '사용자 지정 여백' : `여백 ${uniformMargin} mm`} · {page.size}
                  </span>
                </div>
              </Group>
            </>
          )}
          {tab === "검토" && (
            <>
              <Group label="문서 검사">
                <Tool
                  label="단어 개수"
                  icon={<TextCursorInput size={26} />}
                  onClick={() => setModal("stats")}
                />
              </Group>
              <Group label="메모">
                <Tool
                  label="새 메모"
                  icon={<MessageSquare size={26} />}
                  onClick={addComment}
                />
                <Tool
                  label="메모 표시"
                  icon={<PanelRight size={26} />}
                  active={commentsOpen}
                  onClick={() => setCommentsOpen(!commentsOpen)}
                />
              </Group>
              <Group label="읽기">
                <Tool
                  label={readOnly ? "편집 모드" : "읽기 모드"}
                  icon={<BookOpen size={26} />}
                  active={readOnly}
                  onClick={() => chooseReadMode(!readOnly)}
                />
              </Group>
              <div className="ribbon-note">
                메모로 생각을 남기고, 문서를 함께 검토하세요.
                <br />
                <span>이 문서의 메모는 현재 PC에 저장됩니다.</span>
              </div>
            </>
          )}
          {tab === "보기" && (
            <>
              <Group label="출력"><Tool label="인쇄 미리보기" icon={<Printer />} onClick={() => { void preview().catch(e => notify(String(e))); }} /></Group>
              <Group label="표시">
                <Tool
                  label="탐색 창"
                  icon={<PanelLeft size={26} />}
                  active={navigation}
                  onClick={() => setNavigation(!navigation)}
                />
                <Tool
                  label="눈금자"
                  icon={<BetweenHorizontalStart size={26} />}
                  active={ruler}
                  onClick={() => setRuler(!ruler)}
                />
                <Tool
                  label="편집 기호"
                  icon={<span className="symbol">¶</span>}
                  active={marks}
                  onClick={() => setMarks(!marks)}
                />
              </Group>
              <Group label="확대 / 축소">
                <Tool
                  label="100%"
                  icon={<ZoomIn size={26} />}
                  onClick={() => changeZoom(100)}
                />
                <Tool
                  label="페이지 너비"
                  icon={<Columns2 size={26} />}
                  onClick={fit}
                />
                <Tool
                  label="한 페이지"
                  icon={<FileText size={26} />}
                  onClick={() =>
                    changeZoom(
                      Math.max(
                        40,
                        Math.floor(
                          (((workspaceRef.current?.clientHeight || 800) - 65) /
                            pageHeight) *
                            100,
                        ),
                      ),
                    )
                  }
                />
              </Group>
              <Group label="화면 모드">
                <Tool
                  label="읽기 모드"
                  icon={<BookOpen size={26} />}
                  active={readOnly}
                  onClick={() => chooseReadMode(!readOnly)}
                />
                <Tool
                  label="페이지 색 전환"
                  icon={darkPaper ? <Sun size={26} /> : <Moon size={26} />}
                  active={darkPaper}
                  onClick={() => setDarkPaper(!darkPaper)}
                />
              </Group>
              <Group label="Studio">
                <Tool label="업데이트 확인" icon={<RefreshCw size={26} />} onClick={() => updates.show(true)} />
                <Tool
                  label="앱 정보"
                  icon={<FileText size={26} />}
                  onClick={() => setModal("about")}
                />
              </Group>
            </>
          )}
          {tab === "표 레이아웃" && (
            <>
              <Group label="행과 열">
                <Tool
                  label="위에 삽입"
                  icon={<ArrowUp />}
                  onClick={() => editor.chain().focus().addRowBefore().run()}
                />
                <Tool
                  label="아래에 삽입"
                  icon={<ArrowDown />}
                  onClick={() => editor.chain().focus().addRowAfter().run()}
                />
                <Tool
                  label="왼쪽에 삽입"
                  icon={<IndentDecrease />}
                  onClick={() => editor.chain().focus().addColumnBefore().run()}
                />
                <Tool
                  label="오른쪽에 삽입"
                  icon={<IndentIncrease />}
                  onClick={() => editor.chain().focus().addColumnAfter().run()}
                />
              </Group>
              <Group label="병합">
                <Tool
                  label="셀 병합"
                  icon={<Table2 />}
                  onClick={() => editor.chain().focus().mergeCells().run()}
                />
                <Tool
                  label="셀 분할"
                  icon={<Columns2 />}
                  onClick={() => editor.chain().focus().splitCell().run()}
                />
                <Tool
                  label="머리글 행"
                  icon={<LayoutTemplate />}
                  onClick={() => editor.chain().focus().toggleHeaderRow().run()}
                />
              </Group>
              <Group label="삭제">
                <Tool
                  label="행 삭제"
                  icon={<Minus />}
                  onClick={() => editor.chain().focus().deleteRow().run()}
                />
                <Tool
                  label="열 삭제"
                  icon={<Minus />}
                  onClick={() => editor.chain().focus().deleteColumn().run()}
                />
                <Tool
                  label="표 삭제"
                  icon={<Trash2 />}
                  onClick={() => editor.chain().focus().deleteTable().run()}
                />
              </Group>
            </>
          )}
          <button
            className="collapse-ribbon"
            title="리본 메뉴 접기"
            onClick={() => setCollapsed(true)}
          >
            <ChevronUp size={13} />
          </button>
        </div>
      )}
      {collapsed && (
        <button className="expand-ribbon" onClick={() => setCollapsed(false)}>
          <ChevronDown size={13} />
          리본 메뉴 펼치기
        </button>
      )}
      <main className="workspace-shell" inert={fileMenu || !!printPreview}>
        {navigation && (
          <aside className="navigation-pane">
            <div className="pane-heading">
              <h3>탐색</h3>
              <IconButton
                label="탐색 창 닫기"
                onClick={() => setNavigation(false)}
              >
                <X size={17} />
              </IconButton>
            </div>
            <div className="nav-tabs">
              {["제목", "검색", "바꾸기"].map((t) => (
                <button
                  className={navTab === t ? "selected" : ""}
                  key={t}
                  onClick={() => setNavTab(t)}
                >
                  {t}
                </button>
              ))}
            </div>
            {navTab === "제목" ? (
              <div className="outline">
                {headings.length ? (
                  headings.map((h) => (
                    <button
                      key={h.pos}
                      style={{ paddingLeft: 16 + (h.level - 1) * 14 }}
                      onClick={() =>
                        editor
                          .chain()
                          .focus()
                          .setTextSelection(h.pos + 1)
                          .scrollIntoView()
                          .run()
                      }
                    >
                      {h.title || "제목"}
                    </button>
                  ))
                ) : (
                  <div className="empty-pane">
                    <Heading1 size={28} />
                    <p>문서의 흐름을 한눈에</p>
                    <span>
                      홈에서 제목 스타일을 적용하면 여기에 표시됩니다.
                    </span>
                  </div>
                )}
              </div>
            ) : (
              <div className="search-pane" onKeyDown={e => {
                if (e.key !== 'Escape' || e.nativeEvent.isComposing || e.keyCode === 229) return;
                e.preventDefault();
                e.stopPropagation();
                setNavigation(false);
                editor.commands.focus(undefined, { scrollIntoView: false });
              }}>
                <div className="search-box">
                  <Search size={15} />
                  <input
                    ref={searchInput}
                    autoFocus
                    aria-label="문서에서 찾기"
                    placeholder="문서에서 찾기"
                    value={query}
                    onChange={(e) => {
                      setQuery(e.target.value);
                      setFindIndex(-1);
                    }}
                    onKeyDown={(e) => {
                      if (e.key !== 'Enter' || e.nativeEvent.isComposing || e.keyCode === 229) return;
                      e.preventDefault();
                      selectMatch(e.shiftKey ? Math.max(0, findIndex) - 1 : findIndex + 1);
                    }}
                  />
                </div>
                {navTab === "바꾸기" && (
                  <>
                    <input
                      className="replace-input"
                      aria-label="바꿀 내용"
                      placeholder="바꿀 내용"
                      value={replace}
                      onChange={(e) => setReplace(e.target.value)}
                    />
                    <div className="replace-actions" inert={readOnly}>
                      <button onClick={() => replaceMatch()}>바꾸기</button>
                      <button onClick={() => replaceMatch(true)}>
                        모두 바꾸기
                      </button>
                    </div>
                  </>
                )}
                <div className="search-summary">
                  <span>
                    {query ? `${matches.length}개 결과` : "검색어를 입력하세요"}
                  </span>
                  <IconButton
                    label="이전 검색 결과"
                    onClick={() => selectMatch(Math.max(0, findIndex) - 1)}
                  >
                    <ChevronUp size={15} />
                  </IconButton>
                  <IconButton
                    label="다음 검색 결과"
                    onClick={() => selectMatch(findIndex + 1)}
                  >
                    <ChevronDown size={15} />
                  </IconButton>
                </div>
                {matches.map((m, i) => (
                  <button
                    className={`search-result ${i === findIndex ? "selected" : ""}`}
                    key={m.from}
                    onClick={() => selectMatch(i)}
                  >
                    <small>{i + 1}</small>
                    {m.preview.slice(0, 130)}
                  </button>
                ))}
              </div>
            )}
          </aside>
        )}
        <div
          className={`document-workspace ${darkPaper ? "dark-paper" : ""}`}
          ref={workspaceRef}
          onScroll={() => {
            if (workspaceRef.current)
              setCurrentPage(
                Math.min(
                  pages,
                  Math.max(
                    1,
                    Math.floor(
                      workspaceRef.current.scrollTop /
                        (((pageHeight + 24) * zoom) / 100),
                    ) + 1,
                  ),
                ),
              );
          }}
        >
          {readOnly && (
            <div className="reading-banner">
              <BookOpen size={14} />
              읽기 모드{" "}
              <button onClick={() => setReadOnly(false)}>
                편집으로 돌아가기
              </button>
            </div>
          )}
          <div
            className="zoom-stage"
            style={{
              width: ((pageWidth + 52) * zoom) / 100,
              minHeight: ((pages * (pageHeight + 24) + 65) * zoom) / 100,
            }}
          >
            <div
              className="scaled-document"
              ref={scaledRef}
              style={{ width: pageWidth, transform: `scale(${zoom / 100})` }}
            >
              {ruler && (
                <div
                  className="ruler"
                  style={{ "--margin": `${margin}px` } as CSSProperties}
                >
                  <span className="ruler-indent left" />
                  <span className="ruler-indent right" />
                  {Array.from(
                    { length: Math.floor(pageWidth / 37.8) },
                    (_, i) => (
                      <span key={i}>{i === 0 ? "" : i}</span>
                    ),
                  )}
                </div>
              )}
              <div
                className={`document-stack ${marks ? "show-marks" : ""}`}
                lang={wordContentLanguage(wordDefaultLanguage)}
                data-page-height={pageHeight}
                data-margin={margin}
                data-bottom-margin={margins.bottom * 96 / 25.4}
                data-left-margin={margins.left * 96 / 25.4}
                data-right-margin={margins.right * 96 / 25.4}
                data-hide-empty-lines={page.hideEmptyLines === true}
                data-suppress-bottom-spacing={page.suppressBottomSpacing !== false}
                data-uniform-table-page-body={hasUniformTablePageBody(page)}
                ref={stackRef}
                style={
                  {
                    width: pageWidth,
                    minHeight: pages * (pageHeight + 24) - 24,
                    "--page-width": `${pageWidth}px`,
                    "--page-height": `${pageHeight}px`,
                    "--page-margin": `${margin}px`,
                    "--page-padding": `${margins.top * 96 / 25.4}px ${margins.right * 96 / 25.4}px ${margins.bottom * 96 / 25.4}px ${margins.left * 96 / 25.4}px`,
                  } as CSSProperties
                }
              >
                <div className="paper-backgrounds" aria-hidden="true">
                  {Array.from({ length: pages }, (_, i) => (
                    <div
                      key={i}
                      className="paper"
                      style={{ top: i * (pageHeight + 24), height: pageHeight }}
                    >
                      <div
                        className="paper-header document-furniture"
                        style={{
                          left: margins.left * 96 / 25.4,
                          right: margins.right * 96 / 25.4,
                          top: page.headerDistance !== undefined ? page.headerDistance * 96 / 25.4 : Math.max(12, margin / 2 - 8),
                        }}
                        dangerouslySetInnerHTML={{ __html: sanitizeImportedHtml(furnitureForPaper(i).headerHtml || `<p>${escapeHtml(furnitureForPaper(i).header)}</p>`).html }}
                      />
                      <div
                        className="paper-footer"
                        style={{
                          left: margins.left * 96 / 25.4,
                          right: margins.right * 96 / 25.4,
                          bottom: page.footerDistance !== undefined ? page.footerDistance * 96 / 25.4 : Math.max(12, margins.bottom * 96 / 25.4 / 2 - 8),
                        }}
                      >
                        <div className="document-furniture" dangerouslySetInnerHTML={{ __html: sanitizeImportedHtml(furnitureForPaper(i).footerHtml || `<p>${escapeHtml(furnitureForPaper(i).footer)}</p>`).html }} />
                        {furnitureForPaper(i).pageNumbers && !/data-page-number/.test((furnitureForPaper(i).headerHtml || '') + (furnitureForPaper(i).footerHtml || '')) && <span>{numberForPaper(i)}</span>}
                      </div>
                    </div>
                  ))}
                </div>
                <EditorContent editor={editor} />
                <TableContextMenu editor={editor} readOnly={readOnly} notify={notify} />
              </div>
            </div>
          </div>
        </div>
        {commentsOpen && (
          <aside className="comments-pane">
            <div className="pane-heading">
              <h3>메모</h3>
              <IconButton
                label="메모 창 닫기"
                onClick={() => setCommentsOpen(false)}
              >
                <X size={17} />
              </IconButton>
            </div>
            <button className="new-comment" onClick={addComment}>
              <Plus size={15} />새 메모
            </button>
            {comments.length ? (
              comments.map((c) => (
                <article
                  key={c.id}
                  className={`comment-card ${c.resolved ? "resolved" : ""}`}
                >
                  <div className="comment-meta">
                    <span className="avatar">나</span>
                    <strong>나</strong>
                    <time>
                      {new Date(c.createdAt).toLocaleDateString("ko-KR")}
                    </time>
                  </div>
                  {c.quote && <blockquote>{c.quote}</blockquote>}
                  <button onClick={() => {
                    let from = -1, to = -1;
                    editor.state.doc.descendants((node, pos) => {
                      if (node.marks.some(mark => mark.type.name === 'commentAnchor' && mark.attrs.ids.split(' ').includes(c.id))) {
                        if (from < 0) from = pos; to = pos + node.nodeSize;
                      }
                    });
                    if (from >= 0) editor.chain().focus().setTextSelection({ from, to }).scrollIntoView().run();
                    else notify('연결된 본문이 삭제됐거나 문서 전체에 남긴 메모입니다.');
                  }}>본문으로 이동</button>
                  {c.author && <small>{c.author}{c.initials ? ` (${c.initials})` : ''}</small>}
                  {c.html ? <div className="comment-story" dangerouslySetInnerHTML={{ __html: sanitizeImportedHtml(c.html).html }} /> : <p>{c.text}</p>}
                  <button
                    onClick={() =>
                      changeMetadata({ comments:
                        comments.map((x) =>
                          x.id === c.id ? { ...x, resolved: !x.resolved } : x,
                        ),
                      })
                    }
                  >
                    {c.resolved ? (
                      <>
                        <Check size={13} />
                        해결됨 · 다시 열기
                      </>
                    ) : (
                      <>
                        <Check size={13} />
                        해결
                      </>
                    )}
                  </button>
                  <button
                    title="메모 삭제"
                    onClick={() => {
                      const tr = editor.state.tr;
                      editor.state.doc.descendants((node, pos) => {
                        const mark = node.marks.find(m => m.type.name === 'commentAnchor');
                        if (!mark) return;
                        const ids = mark.attrs.ids.split(' ').filter((id: string) => id !== c.id);
                        tr.removeMark(pos, pos + node.nodeSize, mark.type);
                        if (ids.length) tr.addMark(pos, pos + node.nodeSize, mark.type.create({ ids: ids.join(' ') }));
                      });
                      changeMetadata({ comments: comments.filter((x) => x.id !== c.id) }, tr);
                    }}
                  >
                    <Trash2 size={13} />
                  </button>
                </article>
              ))
            ) : (
              <div className="empty-pane">
                <MessageSquare size={30} />
                <p>생각을 남겨 보세요</p>
                <span>문장을 선택하고 새 메모를 눌러 의견을 기록하세요.</span>
              </div>
            )}
          </aside>
        )}
      </main>
      {printPreview && <div ref={previewBar} tabIndex={-1} className="print-preview-controls" data-desktop-platform={window.wordDesktop?.platform} role="toolbar" aria-label="인쇄 미리보기">
        <strong>인쇄 미리보기 · {printPreview.pages}쪽</strong>
        <button aria-label="인쇄 미리보기 배율 초기화" onClick={previewZoom.reset}>{Math.round(previewZoom.scale * 100)}%</button>
        <span className="preview-warning">{printPreview.warnings.join(' ') || '이 페이지 배치로 PDF와 인쇄를 출력합니다.'}</span>
        <button onClick={() => print(true)}>PDF 저장</button>
        <button onClick={() => print()}>인쇄</button>
        <button onClick={closePreview} title="인쇄 미리보기 닫기 (Esc)">편집으로 돌아가기</button>
      </div>}
      <footer className="statusbar" inert={fileMenu || !!printPreview}>
        <button
          disabled={!!printPreview}
          onClick={() => {
            setNavigation(!navigation);
            setNavTab("제목");
          }}
        >
          {printPreview ? `${printPreview.pages} 페이지 (인쇄)` : `${currentPage}/${pages} 페이지`}
        </button>
        <span className="status-divider" />
        <button onClick={() => setModal("stats")}>
          {words.toLocaleString()}개 단어
        </button>
        <span className="status-divider" />
        <span>한국어</span>
        <span className="local-status">
          <span />
          오프라인 · 로컬 문서
        </span>
        <UpdateStatus updates={updates} />
        <div className="status-spacer" />
        <IconButton
          label="읽기 모드 전환"
          active={readOnly}
          onClick={() => chooseReadMode(!readOnly)}
        >
          <BookOpen size={15} />
        </IconButton>
        <IconButton
          label="인쇄 모양"
          active={!readOnly}
          onClick={() => setReadOnly(false)}
        >
          <FileText size={15} />
        </IconButton>
        <span className="status-divider" />
        <IconButton
          label="축소"
          onClick={() => changeZoom((z) => Math.max(10, z - 10))}
        >
          <Minus size={14} />
        </IconButton>
        <input
          aria-label="확대 축소"
          type="range"
          min="10"
          max="400"
          step="5"
          value={zoom}
          onChange={(e) => changeZoom(Number(e.target.value))}
        />
        <IconButton
          label="확대"
          onClick={() => changeZoom((z) => Math.min(400, z + 10))}
        >
          <Plus size={14} />
        </IconButton>
        <button className="zoom-value" onClick={() => changeZoom(100)}>
          {Math.round(zoom)}%
        </button>
      </footer>
      <input
        ref={fileInput}
        type="file"
        hidden
        accept=".wordstudio,.docx,.hwp,.hwpx,.html,.htm,.txt"
        onChange={(e) => {
          const f = e.target.files?.[0];
          if (f) void readFile(f);
          e.target.value = "";
        }}
      />
      <input
        ref={imageInput}
        type="file"
        hidden
        accept="image/png,image/jpeg,image/gif,image/webp"
        onChange={(e) => {
          const f = e.target.files?.[0];
          if (f) void insertImage(f);
          e.target.value = "";
        }}
      />
      {fileMenu && (
        <div ref={filePanel} tabIndex={-1} id="file-menu-panel" className="file-backdrop" onClick={() => setFileMenu(false)}>
          <div className="backstage" onClick={(e) => e.stopPropagation()}>
            <div className="backstage-nav">
              <button
                className="back-button"
                onClick={() => setFileMenu(false)}
              >
                ← 문서로 돌아가기
              </button>
              <h2>Word Studio</h2>
              {actions.slice(0, 6).map((a) => (
                <button
                  key={a.name}
                  onClick={() => {
                    setFileMenu(false);
                    void a.action();
                  }}
                >
                  {a.name}
                  <small>{a.hint}</small>
                </button>
              ))}
              {disk.active && <button onClick={() => save('wordstudio', 'saveAs')}>편집본 다른 이름으로 저장 <small>.wordstudio</small></button>}
              <button onClick={() => save('hwp')}>한글 문서로 내보내기 <small>HWP</small></button>
              <button onClick={() => save('hwpx')}>한글 표준 문서로 내보내기 <small>HWPX</small></button>
              {hwpOriginal && <button onClick={() => { setFileMenu(false); setHwpFile(hwpOriginal.file); }}>한글 원본 보기</button>}
              <button onClick={() => save("html", "export")}>HTML로 내보내기</button>
              <button onClick={() => save("txt", "export")}>텍스트로 내보내기</button>
              <button onClick={() => { setFileMenu(false); updates.show(true); }}>업데이트 확인</button>
              <button onClick={() => { setFileMenu(false); updates.show(); }}>수동 업데이트·설정</button>
              <button
                onClick={() => {
                  setFileMenu(false);
                  setModal("about");
                }}
              >
                앱 정보
              </button>
            </div>
            <div className="backstage-content">
              <span className="eyebrow">YOUR LOCAL WORKSPACE</span>
              <h1>문서에 담는 새로운 생각.</h1>
              <p>작성 중인 문서는 현재 PC에 자동으로 저장됩니다.</p>
              {hwpOriginal && <section aria-label="한글 편집 변환 안내">
                <details>
                  <summary>한글 변환 결과 · {hwpOriginal.comparison}</summary>
                  <p>변환 당시의 인쇄 미리보기 기준입니다. 편집 화면의 쪽 표시와 다를 수 있습니다. 한글 원본은 유지됩니다.</p>
                  <ul>{hwpOriginal.warnings.map((warning, i) => <li key={i}>{warning}</li>)}</ul>
                </details>
              </section>}
              <section className="save-formats" aria-label="다른 형식으로 저장">
                <h3>{disk.active ? "다른 이름으로 저장" : "다른 형식으로 저장"}</h3>
                <div className="format-cards">
                  <button onClick={() => save('docx', 'saveAs')}>
                    <strong>Word 문서 (.docx)</strong>
                    <span>Microsoft Word에서 열고 편집</span>
                  </button>
                  <button onClick={() => save('hwp')}>
                    <strong>한글 문서 (.hwp)</strong>
                    <span>한글에서 열고 편집 · 변환 결과 확인</span>
                  </button>
                  <button onClick={() => save('hwpx')}>
                    <strong>한글 표준 문서 (.hwpx)</strong>
                    <span>한글 표준 형식 · 변환 결과 확인</span>
                  </button>
                  <button onClick={() => print(true)}>
                    <strong>PDF 문서 (.pdf)</strong>
                    <span>페이지 배치를 유지해 공유·인쇄</span>
                  </button>
                </div>
                <p>편집본 (.wordstudio)은 메모와 편집 상태를 보관하는 전용 형식입니다. Word와 주고받으려면 Word 문서 (.docx)를 선택하세요.</p>
              </section>
              <div className="file-cards">
                <button
                  onClick={() => {
                    setFileMenu(false);
                    setModal("new");
                  }}
                >
                  <FilePlus2 size={34} />
                  <strong>새 문서</strong>
                  <span>빈 페이지에서 시작</span>
                </button>
                <button onClick={open}>
                  <FolderOpen size={34} />
                  <strong>파일 열기</strong>
                  <span>DOCX · HWP/HWPX · 편집본 (.wordstudio) · HTML · TXT</span>
                </button>
              </div>
              <h3>최근 작업한 문서</h3>
              {readPreviousVersions().find(d => d.id === documentId) && <button className="recent-document" onClick={() => {
                const previous = readPreviousVersions().find(d => d.id === documentId);
                if (previous) void openSeed({ ...previous, id: crypto.randomUUID(), title: `${previous.title} · 복원본` }, 'recovery');
              }}>이 문서의 이전 정상 버전을 복사해 열기</button>}
              {history.length ? (
                history.map((d, i) => (
                  <button
                    className="recent-document"
                    key={i}
                    onClick={() => { void openSeed(d, 'recent'); }}
                  >
                    <FileText size={22} />
                    <span>
                      {d.title}
                      <small>
                        {new Date(d.updatedAt).toLocaleString("ko-KR")}
                      </small>
                    </span>
                  </button>
                ))
              ) : (
                <p className="muted">
                  다른 문서를 열면 여기에 작업 기록이 표시됩니다.
                </p>
              )}
            </div>
          </div>
        </div>
      )}
      {command && (
        <div className="modal-overlay" onClick={() => setCommand(false)}>
          <div className="command-dialog" onClick={(e) => e.stopPropagation()}>
            <div className="command-input">
              <Search size={20} />
              <input
                autoFocus
                placeholder="명령 검색…"
                aria-label="명령 검색"
                value={commandQuery}
                onChange={(e) => setCommandQuery(e.target.value)}
              />
              <kbd>ESC</kbd>
            </div>
            {actions
              .filter((a) => a.name.includes(commandQuery))
              .map((a) => (
                <button
                  key={a.name}
                  onClick={() => {
                    setCommand(false);
                    setCommandQuery("");
                    void a.action();
                  }}
                >
                  {a.name}
                  <kbd>{a.hint}</kbd>
                </button>
              ))}
          </div>
        </div>
      )}
      {modal && (
        <div className="modal-overlay" onMouseDown={() => setModal(null)}>
          <section
            className={`dialog ${modal === "new" ? "template-dialog" : ""}`}
            role="dialog"
            aria-modal="true"
            onMouseDown={(e) => e.stopPropagation()}
          >
            <div className="dialog-heading">
              <h2>
                {
                  {
                    new: "새 문서",
                    link: "링크 삽입",
                    header: "머리글 및 바닥글",
                    comment: "새 메모",
                    stats: "문서 통계",
                    about: "Word Studio",
                  }[modal]
                }
              </h2>
              <IconButton label="대화상자 닫기" onClick={() => setModal(null)}>
                <X size={19} />
              </IconButton>
            </div>
            {modal === "new" && (
              <>
                <p className="muted">
                  현재 문서는 최근 작업 목록에 보관됩니다.
                </p>
                <div className="template-grid">
                  {[
                    {
                      name: "빈 문서",
                      hint: "자유롭게 시작하세요",
                      html: "<p></p>",
                    },
                    {
                      name: "프로젝트 기획안",
                      hint: "목표부터 실행 계획까지",
                      html: "<h1>프로젝트 기획안</h1><p>프로젝트명 · 작성자 · 작성일</p><h2>1. 프로젝트 개요</h2><p>이 프로젝트의 목적과 배경을 작성하세요.</p><h2>2. 목표 및 기대 효과</h2><ul><li><p>달성하고자 하는 목표</p></li><li><p>기대하는 변화</p></li></ul><h2>3. 추진 일정</h2><table><tr><th><p>단계</p></th><th><p>일정</p></th><th><p>담당</p></th></tr><tr><td><p>기획</p></td><td><p></p></td><td><p></p></td></tr><tr><td><p>실행</p></td><td><p></p></td><td><p></p></td></tr></table><h2>4. 다음 단계</h2><p>첫 번째 실행 항목을 작성하세요.</p>",
                    },
                    {
                      name: "회의록",
                      hint: "결정 사항과 다음 할 일",
                      html:
                        "<h1>회의록</h1><p>날짜: " +
                        new Date().toLocaleDateString("ko-KR") +
                        "</p><p>참석자:</p><h2>안건</h2><ol><li><p>첫 번째 안건</p></li></ol><h2>논의 내용</h2><p></p><h2>결정 사항</h2><ul><li><p></p></li></ul><h2>다음 할 일</h2><table><tr><th><p>할 일</p></th><th><p>담당자</p></th><th><p>기한</p></th></tr><tr><td><p></p></td><td><p></p></td><td><p></p></td></tr></table>",
                    },
                  ].map((t, i) => (
                    <button
                      className="template-card"
                      key={t.name}
                      onClick={() =>
                        void openSeed(blank(i === 0 ? "문서1" : t.name, t.html), i === 0 ? "blank" : "template")
                      }
                    >
                      <div className="template-preview">
                        <div className="mini-page">
                          {i !== 0 && (
                            <>
                              <b />
                              <i />
                              <i />
                              <i />
                              <strong />
                              <i />
                              <i />
                              <strong />
                              <i />
                            </>
                          )}
                        </div>
                      </div>
                      <strong>{t.name}</strong>
                      <span>{t.hint}</span>
                    </button>
                  ))}
                </div>
              </>
            )}
            {modal === "link" && (
              <>
                <label className="dialog-field">
                  주소
                  <input
                    autoFocus
                    aria-label="링크 주소"
                    value={modalValue}
                    onChange={(e) => setModalValue(e.target.value)}
                    placeholder="https://example.com"
                  />
                </label>
                <div className="dialog-actions">
                  <button
                    onClick={() => {
                      editor.chain().focus().unsetLink().run();
                      setModal(null);
                    }}
                  >
                    링크 제거
                  </button>
                  <button
                    className="primary"
                    onClick={() => {
                      if (!/^(https?:\/\/|mailto:|tel:)/i.test(modalValue)) {
                        notify(
                          "http, https, mailto 또는 tel 주소를 입력하세요",
                        );
                        return;
                      }
                      if (editor.state.selection.empty)
                        editor
                          .chain()
                          .focus()
                          .insertContent({
                            type: "text",
                            text: modalValue,
                            marks: [
                              { type: "link", attrs: { href: modalValue } },
                            ],
                          })
                          .run();
                      else
                        editor
                          .chain()
                          .focus()
                          .setLink({ href: modalValue })
                          .run();
                      setModal(null);
                    }}
                  >
                    삽입
                  </button>
                </div>
              </>
            )}
            {modal === "header" && (
              <>
                <label className="dialog-field">
                  머리글
                  <input
                    aria-label="머리글"
                    value={page.header}
                    onChange={(e) => setPageValue({ header: e.target.value })}
                  />
                </label>
                <label className="dialog-field">
                  바닥글
                  <input
                    aria-label="바닥글"
                    value={page.footer}
                    onChange={(e) => setPageValue({ footer: e.target.value })}
                  />
                </label>
                <label className="checkbox-label">
                  <input
                    type="checkbox"
                    checked={page.pageNumbers}
                    onChange={(e) =>
                      setPageValue({ pageNumbers: e.target.checked })
                    }
                  />
                  페이지 번호 표시
                </label>
                {(['first', 'even'] as const).map(kind => {
                  const first = kind === 'first', enabled = first ? page.differentFirstPage : page.differentOddEven;
                  const label = first ? '첫 페이지' : '짝수 페이지';
                  return <div key={kind}>
                    <label className="checkbox-label"><input type="checkbox" checked={!!enabled}
                      onChange={e => setPageValue(first ? { differentFirstPage: e.target.checked } : { differentOddEven: e.target.checked })} />
                      {first ? '첫 페이지 다르게 지정' : '홀수·짝수 페이지 다르게 지정'}
                    </label>
                    {enabled && <>
                      <label className="dialog-field">{label} 머리글<input aria-label={`${label} 머리글`} value={page[`${kind}Header`] ?? ''}
                        onChange={e => setPageValue({ [`${kind}Header`]: e.target.value })} /></label>
                      <label className="dialog-field">{label} 바닥글<input aria-label={`${label} 바닥글`} value={page[`${kind}Footer`] ?? ''}
                        onChange={e => setPageValue({ [`${kind}Footer`]: e.target.value })} /></label>
                      <label className="checkbox-label"><input type="checkbox" checked={page[`${kind}PageNumbers`] ?? false}
                        onChange={e => setPageValue({ [`${kind}PageNumbers`]: e.target.checked })} />{label} 페이지 번호 표시</label>
                    </>}
                  </div>;
                })}
                <div className="dialog-actions">
                  <button className="primary" onClick={() => setModal(null)}>
                    완료
                  </button>
                </div>
              </>
            )}
            {modal === "comment" && (
              <>
                {commentQuote && (
                  <blockquote className="selected-quote">
                    {commentQuote}
                  </blockquote>
                )}
                <textarea
                  autoFocus
                  aria-label="메모 내용"
                  placeholder="의견이나 아이디어를 남겨 보세요…"
                  value={modalValue}
                  onChange={(e) => setModalValue(e.target.value)}
                />
                <div className="dialog-actions">
                  <button onClick={() => setModal(null)}>취소</button>
                  <button
                    className="primary"
                    disabled={!modalValue.trim()}
                    onClick={() => {
                      const id = crypto.randomUUID();
                      const range = commentRange.current;
                      const tr = editor.state.tr;
                      if (range && range.from < range.to) {
                        editor.state.doc.nodesBetween(range.from, range.to, (node, pos) => {
                          if (!node.isText) return;
                          const prior = node.marks.find(m => m.type.name === 'commentAnchor')?.attrs.ids || '';
                          tr.addMark(Math.max(pos, range.from), Math.min(pos + node.nodeSize, range.to), editor.schema.marks.commentAnchor.create({ ids: [...new Set([...prior.split(' ').filter(Boolean), id])].join(' ') }));
                        });
                      }
                      changeMetadata({ comments: [
                        ...comments,
                        {
                          id,
                          quote: commentQuote,
                          text: modalValue.trim(),
                          createdAt: new Date().toISOString(),
                          resolved: false,
                        },
                      ] }, tr);
                      setCommentsOpen(true);
                      setModal(null);
                    }}
                  >
                    메모 추가
                  </button>
                </div>
              </>
            )}
            {modal === "stats" && (
              <div className="statistics">
                {[
                  ["페이지 (편집 화면)", pages],
                  ["단어", words],
                  ["문자 (공백 포함)", text.length],
                  ["문자 (공백 제외)", text.replace(/\s/g, "").length],
                  ["단락", editor.state.doc.childCount],
                ].map(([label, n]) => (
                  <div key={label}>
                    <span>{label}</span>
                    <strong>{Number(n).toLocaleString()}</strong>
                  </div>
                ))}
              </div>
            )}
            {modal === "about" && (
              <div className="about-content">
                <span className="about-logo">
                  <FileText size={40} />
                </span>
                <h3>
                  Word Studio <small>{APP_VERSION}</small>
                </h3>
                <p>생각을 담는 로컬 문서 편집기.</p>
                <p className="muted">
                  Slide Studio와 같은 Studio Office 디자인을 사용하는 독립
                  앱입니다. 문서와 메모는 현재 PC에 저장됩니다.
                </p>
                <p className="muted">
                  DOCX의 본문, 기본 서식, 표와 이미지를 지원합니다. 매크로, 변경
                  내용 추적, 복잡한 구역·도형 및 원본 페이지 배치는 완전히
                  재현되지 않을 수 있습니다.
                </p>
                <p className="muted">
                  Microsoft Word와 제휴하지 않은 독립 구현입니다.
                </p>
              </div>
            )}
          </section>
        </div>
      )}
      <UpdateCenter updates={updates} currentVersion={APP_VERSION} />
      {failedTransition && <SaveFailureDialog title={title}
        onCancel={() => { setFailedTransition(null); transitioning.current = false; }}
        onDiscard={() => activateDocument(failedTransition)}
        onSave={async () => {
          const contents = documentContents(currentRef.current);
          if (!await save() || contents !== documentContents(currentRef.current)) return false;
          activateDocument(failedTransition);
          return true;
        }} />}
      {hwpFile && <HwpReader key={`${hwpFile.name}-${hwpFile.lastModified}`} file={hwpFile} onClose={() => setHwpFile(null)} onOpen={() => void open()} onEdit={editHwp} />}
      {hwpExport && <HwpExportDialog file={hwpExport} onClose={() => setHwpExport(null)} onSave={async () => {
        const file = hwpExport;
        if (window.wordDesktop) {
          const saved = await window.wordDesktop.saveFile({ name: file.name, extension: file.extension, data: new Uint8Array(await file.blob.arrayBuffer()) });
          if (!saved) return false;
        } else if (session.current) {
          const { saveAndroidFile } = await import('./android/platform');
          if (await saveAndroidFile(new File([file.blob], file.name, { type: file.blob.type })) !== 'completed') return false;
        } else download(file.blob, file.name);
        notify(`${file.extension.toUpperCase()} 파일을 저장했습니다.`);
        return true;
      }} />}
      {toast && (
        <div className="toast" role="status">
          <CheckCircle2 size={17} />
          <span>{toast}</span>
          <button aria-label="알림 닫기" onClick={() => setToast("")}>
            <X size={14} />
          </button>
        </div>
      )}
      {previewPreparing && <div className="busy-indicator" role="status">
        인쇄 미리보기를 준비하는 중… <button onClick={closePreview}>미리보기 준비 취소</button>
      </div>}
      {(busy || hwpOperation || fileOperation) && <div role="status" className={`busy-indicator ${hwpOperation && !fileOperation ? 'hwp-progress-floating' : ''}`}>
        {fileOperation ? <span className="file-operation-wait"><span className="file-operation-spinner" aria-hidden="true" />
          {fileOperation === 'open' ? '파일 선택창을 기다리는 중… 파일을 선택하거나 취소해 주세요.'
            : fileOperation === 'print' ? '인쇄창을 기다리는 중… 인쇄하거나 취소해 주세요.'
            : '저장 위치 선택창을 기다리는 중… 저장하거나 취소해 주세요.'}</span>
          : hwpOperation ? <HwpProgressPanel operation={hwpOperation} /> : '문서를 처리하고 있습니다…'}
      </div>}
    </div>
  );
}
