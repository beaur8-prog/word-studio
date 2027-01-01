import { version as APP_VERSION } from "../package.json";
import { documentScale } from './document-scale';
import { visibleEditorPages } from './editor-visible-pages';
import { layoutTextBoxes } from './textbox-frame';
import { layoutFurnitureImages, storyExtraSpace, updateUniformTablePageBody } from './furniture-layout';
import { useEffect, useLayoutEffect, useMemo, useRef, useState } from "react";
import { ReferencesDialog } from './ReferencesDialog';
import { DocumentCompare } from './DocumentCompare';
import { GitCompare } from 'lucide-react';
import { ReviewChanges, setTracking } from './ReviewChanges';
import { FilePenLine, ListChecks } from 'lucide-react';
import { FontPanel, FontNotice, useDocumentFonts } from './DocumentFonts';
import { applyPictureFlow, pictureFlows } from './document-image';
import { Dropdown, MenuItem, ColorTool, QuickTools } from './RibbonMenu';
import { CommandSearch, type StudioCommand } from './CommandSearch';
import { useFormatPainter } from './format-painter';
import { RibbonPager } from './RibbonPager';
import { alignKeys, editorShortcut, ribbonEdit, ribbonKeys, ribbonTabs, shortcutLabel, useRibbonNavigation } from './ribbon-navigation';
import { useDocumentZoom } from "./document-zoom-gesture";
import { revealFindResult } from './selection-navigation';
import { usePrintPreviewZoom } from "./print-preview-zoom";
import type { CSSProperties, ReactNode } from "react";
const escapeHtml = (text: string) => { const el = document.createElement('span'); el.textContent = text; return el.innerHTML; };
import { EditorContent, useEditor } from "@tiptap/react";
import { generateJSON } from "@tiptap/core";
import { EditorState } from '@tiptap/pm/state';
import { DocumentHistory, documentMetadata, changeDocumentMetadata } from './document-history';
import { createWordApi } from './api';
import { useDesktopDocument, type PendingSave, type SaveSnapshot } from './desktop-document';
import { useRecoveryTimer } from './recovery-timer';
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
  ArrowLeft,
  CircleHelp,
  HardDrive,
  Keyboard,
  ListCollapse,
  Pencil,
  Pin,
  SaveAll,
  Settings,
  TextSelect,
  Type,
  AlignLeft,
  WrapText,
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
  CircleAlert,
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
import { layoutHwpReservedHeader } from './hwp-reserved-header';
import { HwpReader } from './hwp/HwpReader';
import { importEditableHwp } from './hwp/editing';
import { SectionDialog } from './SectionDialog';
import { ConversionDialog } from './ConversionDialog';
import type { Conversion } from './local-conversion';
import { HwpProgressPanel } from './hwp/ProgressPanel';
import { paintHwpProgress, type HwpOperation, type HwpProgressReporter } from './hwp/progress';
import type { EditableHwp } from './hwp/conversion';
import { clipboardHtml, pasteClipboard, tableClipboardText } from './clipboard';
import { wordInputText } from './docx-package-text';
import { basePageMargins, defaultPage, hasUniformTablePageBody, pageMargins, pageFurniture, printedPageNumber, paperSize, wordContentLanguage } from "./types";
import { readHistory, readPreviousVersions, saveRecovery, recoveryNotice, documentContents } from './recovery';
import { createPrintLayout, type PrintLayout } from './print-layout';
import { suspendEditorReflow, withoutEditorReflow } from './editor-layout-task';
import type { StudioDocument, PageSettings, Comment } from "./types";
import {
  exportDocx,
  importFile,
  validateDocument,
  sanitizeImportedHtml,
  documentFileLimit,
} from "./document-io";

// Only show a short, actionable explanation. Electron can include IPC
// method names, local paths and system diagnostics in error.message.
function fileProblem(error: unknown, fallback: string) {
  const message = error instanceof Error ? error.message : String(error);
  if (/ENOENT/.test(message)) return '파일 위치를 확인해 주세요.';
  if (/EACCES|EPERM/.test(message)) return '파일 접근 권한을 확인해 주세요.';
  if (/ENOSPC|disk full/i.test(message)) return '저장 공간을 확보해 주세요.';
  if (/EBUSY/.test(message)) return '다른 앱에서 파일을 닫고 다시 시도하세요.';
  const reason = message.replace(/^Error invoking remote method '[^']+': /, '').replace(/^(?:Type)?Error: /, '');
  return reason.length <= 65 && /[가-힣]/.test(reason) && !/[\\/\r\n]/.test(reason) ? reason : fallback;
}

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
function useWindowQuery(query: string) {
  const [matches, setMatches] = useState(() => matchMedia(query).matches);
  useEffect(() => {
    const media = matchMedia(query);
    const update = () => setMatches(media.matches);
    media.addEventListener('change', update);
    update();
    return () => media.removeEventListener('change', update);
  }, [query]);
  return matches;
}

function EditorDialog({ children, dismiss }: { children: ReactNode; dismiss(): void }) {
  const ref = useRef<HTMLDialogElement>(null);
  useLayoutEffect(() => {
    const dialog = ref.current!;
    // showModal makes the editor inert, even when it still has a selection
    // or a scheduled focus request from a previous ribbon command.
    dialog.showModal();
    dialog.querySelector<HTMLElement>('input, textarea')?.focus();
    return () => dialog.close();
  }, []);
  return <dialog ref={ref} className="modal-overlay" aria-labelledby="editor-dialog-title"
    onCancel={event => { event.preventDefault(); dismiss(); }}
    onMouseDown={event => { if (event.target === event.currentTarget) dismiss(); }}
    onKeyDown={event => {
      if (event.key !== 'Tab' || event.nativeEvent.isComposing) return;
      const controls = event.currentTarget.querySelectorAll<HTMLElement>('button:enabled, input:enabled, textarea:enabled, select:enabled');
      const first = controls[0], last = controls[controls.length - 1];
      if (event.shiftKey && event.target === first) { event.preventDefault(); last.focus(); }
      if (!event.shiftKey && event.target === last) { event.preventDefault(); first.focus(); }
    }}>{children}</dialog>;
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
  title,
}: {
  label: string;
  title?: string;
  children: ReactNode;
  onClick: () => void;
  active?: boolean;
  disabled?: boolean;
  className?: string;
}) {
  return (
    <button
      type="button"
      title={title ?? label}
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
  active,
  title,
  disabled,
}: {
  label: string;
  title?: string;
  disabled?: boolean;
  icon: ReactNode;
  onClick: () => void;
  active?: boolean;
}) {
  return (
    <button
      type="button"
      title={title ?? label}
      aria-pressed={active}
      disabled={disabled}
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
const fontNames: Record<string, string> = {
  "Malgun Gothic": "맑은 고딕", "Batang": "바탕", "BatangChe": "바탕체",
  "Gulim": "굴림", "GulimChe": "굴림체", "Dotum": "돋움", "DotumChe": "돋움체",
  "Gungsuh": "궁서", "Noto Sans KR": "Noto Sans KR", "Noto Serif KR": "Noto Serif KR",
  Arial: "Arial", Aptos: "Aptos", Calibri: "Calibri", Cambria: "Cambria",
  "Century Gothic": "Century Gothic", "Courier New": "Courier New", Georgia: "Georgia",
  "Times New Roman": "Times New Roman",
};
// DOCX and HTML may supply quoted CSS names and fallback lists. Only the
// ribbon label is normalized. The editor keeps the imported font unchanged.
function ribbonFont(value?: string) {
  const first = value?.split(',')[0].trim().replace(/^["']|["']$/g, '') || 'Malgun Gothic';
  return Object.keys(fontNames).find(key => key.toLowerCase() === first.toLowerCase() || fontNames[key] === first) ?? first;
}
const fontSteps = [8, 9, 10, 10.5, 11, 12, 14, 16, 18, 20, 22, 24, 26, 28, 36, 48, 72];
const headingStyles = [
  { name: "표준", level: 0 }, { name: "제목 1", level: 1 },
  { name: "제목 2", level: 2 }, { name: "제목 3", level: 3 },
] as const;
function PageRuler({ width, left, right }: { width: number; left: number; right: number }) {
  // The ruler is inside the zoomed page. Its origin follows the text area,
  // including any binding gutter. Paper width is in CSS pixels, margins in mm.
  const first = -Math.floor(left / 10);
  const last = Math.floor((width * 25.4 / 96 - left) / 10);
  return <div className="ruler" aria-hidden="true"
    style={{ '--ruler-left': left + 'mm', '--ruler-right': right + 'mm' } as CSSProperties}>
    {Array.from({ length: last - first + 1 }, (_, index) => {
      const cm = first + index;
      return cm !== 0 && <span key={cm} style={{ left: (left + 10 * cm) + 'mm' }}>{Math.abs(cm)}</span>;
    })}
    <span className="ruler-indent left"/>
    <span className="ruler-indent right"/>
  </div>;
}

function download(blob: Blob, name: string) {
  const a = document.createElement("a");
  a.href = URL.createObjectURL(blob);
  a.download = name;
  a.click();
  setTimeout(() => URL.revokeObjectURL(a.href), 1000);
}

export type AndroidEditorAPI = { getDocument(): StudioDocument; hasPendingEdits(): boolean; rename(title: string): void; focus(): void; back(): boolean };
export type AndroidEditorSession = {
  shortWindow: boolean;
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
    [wordDoNotExpandShiftReturn, setWordDoNotExpandShiftReturn] = useState(initial.wordDoNotExpandShiftReturn),
    [wordWrapTrailSpaces, setWordWrapTrailSpaces] = useState(initial.wordWrapTrailSpaces),
    [wordDefaultHangingSpaces, setWordDefaultHangingSpaces] = useState(initial.wordDefaultHangingSpaces),
    [wordTrackRevisions, setTrack] = useState(initial.wordTrackRevisions),
    [comments, setComments] = useState<Comment[]>(initial.comments),
    [tab, setTab] = useState("홈"),
    [revision, setRevision] = useState(0),
    [selectionVersion, setSelectionVersion] = useState(0),
    [theme, setTheme] = useState<"dark" | "light">(() => {
      try {
        const stored = localStorage.getItem("word-studio-theme");
        if (stored === "light" || stored === "dark") return stored;
      } catch { /* The system theme also works without storage access. */ }
      return matchMedia("(prefers-color-scheme: dark)").matches ? "dark" : "light";
    }),
    [darkPaper, setDarkPaper] = useState(false),
    [ink, setInk] = useState('#c00000'),
    [marker, setMarker] = useState('#ffff00'),
    [zoom, setZoom] = useState(100),
    [pages, setPages] = useState(1),
    [paperStories, setPaperStories] = useState<{ index: number; raw: string; settings: PageSettings }[]>([]),
    [currentPage, setCurrentPage] = useState(1),
    [ruler, setRuler] = useState(true),
    [navTab, setNavTab] = useState("제목"),
    [activeComment, setActiveComment] = useState<string | null>(null),
    [query, setQuery] = useState(""),
    [replace, setReplace] = useState(""),
    [findIndex, setFindIndex] = useState(-1),
    [readOnly, setReadOnly] = useState(false),
    [marks, setMarks] = useState(false),
    [saved, setSaved] = useState("새 문서"),
    [toast, setToast] = useState(""),
    [modal, setModal] = useState<
      "new" | "link" | "fonts" | "compare" | "review" | "references" | "section" | "header" | "comment" | "stats" | "about" | "keys" | Conversion | null
    >(null),
    [modalValue, setModalValue] = useState(""),
    [linkError, setLinkError] = useState(false),
    [commentQuote, setCommentQuote] = useState(""),
    [fileMenu, setFileMenu] = useState(false),
    [command, setCommand] = useState(false),
    [busy, setBusy] = useState(false),
    [tableRows, setTableRows] = useState(3),
    [tableCols, setTableCols] = useState(3);
  const narrow = useWindowQuery('(max-width: 720px)');
  const short = useWindowQuery('(max-height: 419px)');
  // In split or highly zoomed windows, keep space for the document. Restore
  // both panes on widening if the user hasn't switched or closed them.
  type Pane = 'navigation' | 'comments';
  const [panes, setPanes] = useState<Pane[]>([]);
  const visiblePanes = narrow ? panes.slice(-1) : panes;
  const navigation = visiblePanes.includes('navigation');
  const commentsOpen = visiblePanes.includes('comments');
  function togglePane(name: Pane, show: boolean) {
    setPanes(old => {
      const others = narrow ? [] : old.filter(pane => pane !== name);
      return show ? [...others, name] : others;
    });
  }
  const setNavigation = (show: boolean) => togglePane('navigation', show);
  const setCommentsOpen = (show: boolean) => togglePane('comments', show);
  const updates = useStudioUpdates();
  const showUpdates = useRef(updates.show);
  showUpdates.current = updates.show;
  const [printPreview, setPrintPreview] = useState<PrintLayout | null>(null);
  const [previewPreparing, setPreviewPreparing] = useState(false);
  const [hwpFile, setHwpFile] = useState<File | null>(null);
  const [importNotes, setImportNotes] = useState<string[]>([]);
  const [hwpOriginal, setHwpOriginal] = useState<{ file: File; comparison: string; warnings: string[] } | null>(null);
  const [hwpOperation, setHwpOperation] = useState<HwpOperation>();
  const fileActionPending = useRef(false);
  const activeSave = useRef<PendingSave | null>(null);
  const [fileOperation, setFileOperation] = useState<import('./desktop').NativeFileOperation | null>(null);
  const nativeFileOperation = useRef<import('./desktop').NativeFileOperation | null>(null);
  const failedFileRequest = useRef(false);
  useEffect(() => window.wordDesktop?.onFileOperation?.(operation => {
    nativeFileOperation.current = operation; setFileOperation(operation);
  }), []);
  const [openRequestVersion, setOpenRequestVersion] = useState(0);
  const pendingFile = useRef<DesktopRequest | null>(null);
  const handlingRequest = useRef(false);
  const requestArrived = useRef(false);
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
  const recoveryTimer = useRecoveryTimer();
  const startupTouched = useRef(false);
  const scheduleRecovery = () => {
    pendingRecovery.current = true;
    setSaved('저장 중…');
    const epoch = ++recoveryEpoch.current;
    recoveryTimer.schedule(() => {
      void saveRecovery(currentRef.current).then(() => {
        if (epoch === recoveryEpoch.current) {
          pendingRecovery.current = false;
          setSaved(session.current ? "기기에 저장됨" : "이 PC에 저장됨");
        }
      }).catch(() => {
        if (epoch === recoveryEpoch.current) setSaved("자동 저장 실패 · 파일로 저장하세요");
      });
    });
  };
  const renameDocument = (value: string) => {
    if (currentRef.current.title === value) return;
    currentRef.current = { ...currentRef.current, title: value, updatedAt: new Date().toISOString() };
    startupTouched.current = true;
    scheduleRecovery();
    setTitle(value);
  };
  // The ProseMirror document is immutable. Reuse its JSON for selection-only
  // updates, and publish a changed body before the next React render.
  const lastBody = useRef<{ node: EditorState['doc']; json: StudioDocument['content'] } | null>(null);
  const bodyJSON = (node: EditorState['doc']) => {
    if (lastBody.current?.node !== node) lastBody.current = { node, json: node.toJSON() };
    return lastBody.current.json;
  };
  const commentRange = useRef<{ from: number; to: number } | null>(null);
  const commentPane = useRef<HTMLElement>(null);
  useLayoutEffect(() => {
    if (commentsOpen && activeComment) {
      commentPane.current?.querySelector('.comment-card[aria-current="true"]')?.scrollIntoView({ block: 'nearest' });
    }
  }, [activeComment, commentsOpen, comments]);
  const editorKeys = useRef<(event: KeyboardEvent) => boolean>(() => false);
  const editor = useEditor({
    immediatelyRender: androidSession ? false : undefined,
    extensions: [...editorExtensions, DocumentHistory],
    content: initial.content,
    onCreate({ editor }) {
      editor.view.dispatch(editor.state.tr
        .setMeta(documentMetadata, { page: initial.page, comments: initial.comments, wordTrackRevisions:initial.wordTrackRevisions, ...wordLayoutOptions(initial) })
        .setMeta('addToHistory', false));
    },
    onUpdate({ editor }) {
      // Editor initialization can emit an update without changing the blank
      // body. Only a real edit makes the startup document recoverable.
      if (!startupTouched.current && !editor.state.doc.eq(editor.schema.nodeFromJSON(initial.content))) startupTouched.current = true;
      // A tab can be suspended in this task, before the effect on revision.
      if (startupTouched.current) scheduleRecovery();
      setRevision((x) => x + 1);
    },
    onSelectionUpdate() {
      setSelectionVersion((x) => x + 1);
    },
    onTransaction({ editor }) {
      const metadata = documentMetadata.getState(editor.state);
      const doc = currentRef.current;
      const content = bodyJSON(editor.state.doc);
      const nextPage = metadata?.page ?? doc.page, nextComments = metadata?.comments ?? doc.comments;
      const track=metadata ? metadata.wordTrackRevisions : doc.wordTrackRevisions;
      if (content !== doc.content || nextPage !== doc.page || nextComments !== doc.comments || track !== doc.wordTrackRevisions) {
        currentRef.current = { ...doc, content, page: nextPage, comments: nextComments, wordTrackRevisions: track, updatedAt: new Date().toISOString() };
      }
      if (metadata) { setPage(metadata.page); setComments(metadata.comments); setTrack(metadata.wordTrackRevisions); }
      setSelectionVersion((x) => x + 1);
    },
    editorProps: {
      attributes: { "aria-label": "문서 편집 영역", spellcheck: "false" },
      clipboardTextSerializer: tableClipboardText,
      handleKeyDown: (_view, event) => editorKeys.current(event),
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
      transformPastedText: text => wordInputText(text, notify),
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
  useLayoutEffect(() => {
    const bar = previewBar.current;
    if (!bar || !printPreview) return;
    const viewport = printPreview.element;
    const fit = () => viewport.style.setProperty('--preview-controls-height', bar.offsetHeight + 'px');
    const observer = new ResizeObserver(fit);
    observer.observe(bar);
    fit();
    return () => { observer.disconnect(); viewport.style.removeProperty('--preview-controls-height'); };
  }, [printPreview]);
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
    content: editor ? bodyJSON(editor.state.doc) : initial.content,
    page,
    wordDefaultLanguage,
    wordAutoHyphenation,
    wordDoNotExpandShiftReturn,
    wordWrapTrailSpaces,
    wordDefaultHangingSpaces,
    wordTrackRevisions,
    comments,
    updatedAt: new Date().toISOString(),
  };
  const disk = useDesktopDocument(editor, currentRef);
  const lastSessionDocument = useRef<string | undefined>(undefined);
  const sessionSignature = (doc: StudioDocument) => JSON.stringify([doc.id, doc.title, doc.page, doc.wordDefaultLanguage,
    doc.wordAutoHyphenation, doc.wordDoNotExpandShiftReturn, doc.wordWrapTrailSpaces, doc.wordDefaultHangingSpaces, doc.wordTrackRevisions, doc.comments, doc.content]);
  useEffect(() => {
    if (!editor || !session.current) return;
    const doc = currentRef.current, signature = sessionSignature(doc);
    if (lastSessionDocument.current === signature) return;
    const changed = lastSessionDocument.current !== undefined;
    lastSessionDocument.current = signature; session.current.onDocument(structuredClone(doc), changed);
  }, [editor, documentId, title, page, wordDefaultLanguage, wordAutoHyphenation, wordDoNotExpandShiftReturn, wordWrapTrailSpaces, wordDefaultHangingSpaces, wordTrackRevisions, comments, revision]);
  const overlays = useRef({ modal, command, fileMenu }); overlays.current = { modal, command, fileMenu };
  useEffect(() => {
    if (!editor || !session.current) return;
    const api: AndroidEditorAPI = {
      getDocument: () => structuredClone(currentRef.current),
      // A native file intent can arrive between a transaction and onDocument.
      hasPendingEdits: () => lastSessionDocument.current !== sessionSignature(currentRef.current),
      rename: renameDocument,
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
    doc.wordDoNotExpandShiftReturn === initial.wordDoNotExpandShiftReturn &&
    doc.wordWrapTrailSpaces === initial.wordWrapTrailSpaces && doc.wordDefaultHangingSpaces === initial.wordDefaultHangingSpaces && doc.wordTrackRevisions === initial.wordTrackRevisions &&
    JSON.stringify(doc.page) === JSON.stringify(initial.page) &&
    JSON.stringify(doc.comments) === JSON.stringify(initial.comments) &&
    !!editor?.schema.nodeFromJSON(doc.content).eq(editor.schema.nodeFromJSON(initial.content));
  useEffect(() => {
    if (!editor) return;
    // Opening the app alone must not create recovery entries or evict real work
    // from the recent list. Once touched, even undoing back to blank is saved.
    if (unusedStartupDocument(currentRef.current)) {
      recoveryTimer.cancel();
      pendingRecovery.current = false;
      setSaved('새 문서');
      return;
    }
    startupTouched.current = true;
    scheduleRecovery();
  }, [recoveryTimer, editor, documentId, title, page, wordDefaultLanguage, wordAutoHyphenation, wordDoNotExpandShiftReturn, wordWrapTrailSpaces, wordDefaultHangingSpaces, wordTrackRevisions, comments, revision]);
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
    try { localStorage.setItem("word-studio-theme", theme); } catch { /* Keep the in-memory setting. */ }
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
        const sections = root.querySelectorAll<HTMLElement>('.section-break[data-section-page]');
        const changes = new Map(paperStories.map((item, i) => [item.index, item.settings.breakType === 'continuous' ? sections[i] : undefined]));
        const occupied = (selector: string, distance: number) => Math.max(0, ...[...stack.querySelectorAll<HTMLElement>(selector)].map((el, i) => {
          if (selector === '.paper-header') {
            const marker = changes.get(i), line = marker?.previousElementSibling;
            const blank = line?.previousElementSibling?.matches('[data-page-break],.page-break') ? line : null;
            if (layoutHwpReservedHeader(el, blank, marker?.nextElementSibling ?? null, margins.top * px, scale)) return 0;
          }
          return el.textContent?.trim() || el.querySelector('img,table') ? distance * px + el.getBoundingClientRect().height / scale + storyExtraSpace(el) : 0;
        }));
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
    editor.view.dispatch(editor.state.tr.setMeta(documentMetadata, { page: doc.page, comments: doc.comments, wordTrackRevisions:doc.wordTrackRevisions,
      ...wordLayoutOptions(doc) }).setMeta('addToHistory', false));
    // A new editor state is visible immediately, even before React renders
    // the new page settings. Align its text boxes with the first picture paint.
    // TextBoxLayout remeasures with the final paper, fonts and pagination.
    layoutTextBoxes(editor.view.dom);
    recoveryTimer.cancel();
    ++recoveryEpoch.current;
    startupTouched.current = true;
    pendingRecovery.current = true;
    closePreview();
    setFailedTransition(null);
    transitioning.current = false;
    const id = doc.id || crypto.randomUUID();
    // The editor already shows the new document. Keep its save snapshot
    // in sync even if Ctrl+S arrives before the next React render.
    currentRef.current = { ...doc, id, content: bodyJSON(editor.state.doc) };
    disk.adopt(currentRef.current, unsaved, filename);
    setDocumentId(id);
    setTitle(doc.title);
    setPage(doc.page);
    setWordDefaultLanguage(doc.wordDefaultLanguage);
    setWordAutoHyphenation(doc.wordAutoHyphenation);
    setWordDoNotExpandShiftReturn(doc.wordDoNotExpandShiftReturn);
    setWordWrapTrailSpaces(doc.wordWrapTrailSpaces);
    setWordDefaultHangingSpaces(doc.wordDefaultHangingSpaces);
    setTrack(doc.wordTrackRevisions);
    setComments(doc.comments);
    setRevision(value => value + 1);
    setModal(null);
    setFileMenu(false);
    setQuery("");
    setFindIndex(-1);
    setReadOnly(false);
    setActiveComment(null);
    setPages(1);
    setCurrentPage(1);
    workspaceRef.current?.scrollTo({ top: 0 });
    setImportNotes([]);
    setToast("");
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
    } catch (error) { notify(fileProblem(error, '문서를 열 수 없습니다. 다시 시도하세요.')); }
  };
  type OpenResult = 'accept' | 'protect' | 'view' | null;
  const readFile = async (file: File, filename = ''): Promise<OpenResult> => {
    let outcome: OpenResult = null;
    if (/\.(hwp|hwpx)$/i.test(file.name)) {
      closePreview();
      setFileMenu(false); setModal(null); setCommand(false);
      setHwpFile(file);
      return 'view';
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
        if (loaded) {
          outcome = result.protectOriginal ? 'protect' : 'accept';
          if (filename && result.protectOriginal) notify('일부 원본 정보는 편집할 수 없어 별도 DOCX로 저장합니다.');
          setHwpFile(null);
          setImportNotes(result.warnings.filter(note => /[가-힣]/.test(note) && !/^Unrecognised /.test(note)));
        }
      });
    } catch (e) {
      notify('파일을 열지 못했습니다: ' + fileProblem(e, '파일 형식이나 손상 여부를 확인하세요.'));
    } finally {
      setBusy(false);
    }
    return outcome;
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
      await resolve(openId, loaded && loaded !== 'view' ? loaded : 'discard');
    }
    return !!loaded;
  };
  const showHwpResult = (file: File, comparison: string, warnings: string[]) => {
    setHwpOriginal({ file, comparison, warnings });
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
      notify(fileProblem(error, '한글 문서를 변환할 수 없습니다. 원본을 확인하세요.'));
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
        notify(fileProblem(e, '파일을 열 수 없습니다. 다시 시도하세요.'));
      } finally { fileActionPending.current = false; }
    } else fileInput.current?.click();
  };
  useEffect(() => window.wordDesktop?.onOpenRequested?.(() => {
    failedFileRequest.current = false;
    requestArrived.current = true;
    setOpenRequestVersion(version => version + 1);
  }), []);
  useEffect(() => {
    if (!editor || editor.isDestroyed || busy || modal || updates.open || command || failedTransition || (hwpFile && !disk.active) ||
        hwpOperation || handlingRequest.current || failedFileRequest.current || nativeFileOperation.current || !window.wordDesktop?.takeRequestedFile) return;
    handlingRequest.current = true;
    const requestedFile = pendingFile.current;
    if (!requestedFile) {
      requestArrived.current = false;
      void window.wordDesktop.takeRequestedFile().then(file => {
        pendingFile.current = file;
      }).catch(error => {
        failedFileRequest.current = !requestArrived.current;
        notify(fileProblem(error, '파일을 열 수 없습니다. 다시 시도하세요.'));
      }).finally(() => {
        handlingRequest.current = false;
        // Recheck dialogs and edits after I/O. An OS request can arrive
        // while a previous poll is returning an empty queue.
        if (pendingFile.current || requestArrived.current) setOpenRequestVersion(version => version + 1);
      });
      return;
    }
    // Consume the ticket synchronously. A render triggered by the editor
    // can run before React commits a queued state reset.
    pendingFile.current = null;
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
    void accept().catch(error => {
      notify(fileProblem(error, '문서를 열 수 없습니다. 다시 시도하세요.'));
    }).finally(() => {
      handlingRequest.current = false;
      setOpenRequestVersion(version => version + 1);
    });
  }, [editor, busy, modal, updates.open, command, failedTransition, hwpFile, hwpOperation, openRequestVersion, fileOperation, disk.active]);
  const conversion = modal === 'hwpx' || modal === 'hwp' || modal === 'batch' ? modal : null;
  const convert = (mode: Conversion) => {
    if (!editor || editor.view.composing || busy || fileActionPending.current || nativeFileOperation.current) return;
    setFileMenu(false);
    setModal(mode);
  };
  useEffect(() => {
    if (!conversion) return;
    session.current?.onBusy?.(true);
    return () => session.current?.onBusy?.(false);
  }, [conversion]);
  const toggleFileMenu = () => {
    setFileMenu((open) => !open);
    if (fileMenu) editor?.commands.focus();
  };
  type SaveMode = 'save' | 'saveAs' | 'export';
  const writeDocx = async ({ doc, baseline }: SaveSnapshot, mode: SaveMode) => {
    const extension = 'docx';
    const blob = await withoutEditorReflow(() => exportDocx(doc, { interactive: true }));
    const limit = documentFileLimit(extension);
    if (blob.size > limit) throw new Error(`${extension.toUpperCase()} 파일이 ${limit / 1024 / 1024} MiB를 넘습니다. 그림을 줄이거나 문서를 나눠 주세요.`);
    const name = `${doc.title.replace(/[<>:"/\\|?*]/g, "-") || "문서"}.${extension}`;
    if (window.wordDesktop) {
      const result = await window.wordDesktop.saveFile({
        name, extension, mode, data: new Uint8Array(await blob.arrayBuffer()),
      });
      if (!result) return false;
      if (doc.id !== currentRef.current.id) return false;
      if (mode !== 'export') disk.saved(baseline, typeof result === 'object' ? result.name : name);
    } else if (session.current) {
      const { saveAndroidFile } = await import('./android/platform');
      const result = await saveAndroidFile(new File([blob], name, { type: blob.type }));
      if (result !== 'completed') { notify(result === 'cancelled' ? '저장을 취소했습니다' : '다운로드를 요청했습니다. 완료 여부를 확인하세요.'); return false; }
      if (disk.matches(baseline)) session.current.onSaved();
    } else download(blob, name);
    return true;
  };
  const save = async (mode: SaveMode = 'save'): Promise<boolean> => {
    if (!editor || conversion) return false;
    // A second Save may arrive while the first DOCX is being serialized or
    // written. Remember only the last explicitly requested revision. Never
    // replay a cancelled dialog or capture typing that happened after Save.
    const active = activeSave.current;
    if (mode === 'save' && active && active.job.writing.doc.id === currentRef.current.id) {
      active.job.next = disk.matches(active.job.writing.baseline) ? undefined : disk.snapshot();
      // The originating Save reports the failure once. Every queued caller,
      // including Save and Close, must also receive a definitive false.
      return active.task.catch(() => false);
    }
    if (fileActionPending.current || nativeFileOperation.current) return false;
    if (mode === 'save' && disk.active && !disk.isDirty() && disk.name.toLowerCase().endsWith('.docx')) {
      setFileMenu(false);
      try {
        if (!await disk.verifySaved()) return false;
      } catch (error) {
        notify(fileProblem(error, '원본 파일을 확인할 수 없습니다. 다른 이름으로 저장해 주세요.'));
        return false;
      }
      notify('이미 저장된 문서입니다.');
      return true;
    }
    fileActionPending.current = true;
    session.current?.onBusy?.(true);
    setBusy(true);
    setFileMenu(false);
    try {
      const job: PendingSave['job'] = { writing: disk.snapshot() };
      const run = async () => {
        if (!await writeDocx(job.writing, mode)) return false;
        while (job.next) {
          job.writing = job.next;
          job.next = undefined;
          if (!await writeDocx(job.writing, 'save')) return false;
        }
        return true;
      };
      const task = run();
      if (disk.active && mode !== 'export') activeSave.current = { job, task };
      if (!await task) return false;
      if (unusedStartupDocument(job.writing.doc)) {
        startupTouched.current = true;
        setRevision(value => value + 1);
      }
      notify(disk.matches(job.writing.baseline) ? 'DOCX 파일을 저장했습니다'
        : '저장 중 변경된 내용이 남아 있습니다. 다시 저장해 주세요.');
      return true;
    } catch (e) {
      notify('저장 실패: ' + fileProblem(e, '다른 이름으로 저장해 주세요.'));
      return false;
    } finally {
      activeSave.current = null;
      fileActionPending.current = false;
      session.current?.onBusy?.(false);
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
      notify('출력 실패: ' + fileProblem(e, '출력 설정을 확인해 주세요.'));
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
  const mac = !androidSession && (window.wordDesktop?.platform === 'darwin' || (!window.wordDesktop && /Mac/.test(navigator.platform)));
  const shortcut = (label: string) => shortcutLabel(label, mac);
  editorKeys.current = event => !!editor && !readOnly && !fileMenu && !modal && !command &&
    !busy && !printPreview && !previewPreparing && !hwpFile && !updates.open && !failedTransition &&
    editorShortcut(event, editor, mac, addComment, () => { void save('saveAs'); });
  const openCommands = () => {
    setFileMenu(false);
    setCommand(true);
  };
  const focusEditor = () => { editor?.commands.focus(undefined, { scrollIntoView: false }); };
  const ribbon = useRibbonNavigation({
    compact: androidSession?.shortWindow ?? short,
    disabled: !!(modal || command || updates.open || failedTransition || printPreview || previewPreparing ||
      hwpFile || busy || fileOperation || (androidSession && !androidSession.active)),
    mac, file: fileMenu, focusEditor, openSearch: openCommands, openFile: toggleFileMenu,
    changeTab: name => { setFileMenu(false); setTab(name); },
  });
  const painter = useFormatPainter(editor, documentId,
    !!(readOnly || fileMenu || printPreview || previewPreparing || modal || command || hwpFile ||
       updates.open || busy || (androidSession && !androidSession.active)));
  const openLink = () => {
    setLinkError(false);
    setModalValue(editor?.getAttributes("link").href || "https://");
    setModal("link");
  };
  const showPreview = () => { void preview().catch(e => notify(fileProblem(e, '인쇄 미리보기를 열 수 없습니다.'))); };
  const actions: StudioCommand[] = [
    { name: "새 문서", icon: FilePlus2, hint: "Ctrl+N", action: () => setModal("new") },
    { name: "파일 열기", icon: FolderOpen, hint: "Ctrl+O", action: open },
    { name: "저장", icon: Save, hint: ".docx", terms: "Word DOCX", action: () => save() },
    { name: "다른 이름으로 저장", icon: SaveAll, hint: "Ctrl+Shift+S", action: () => save("saveAs") },
    { name: "Word 문서로 내보내기", icon: FileText, hint: "DOCX", action: () => save("export") },
    { name: "PDF로 내보내기", icon: FileDown, terms: "PDF 인쇄 저장", hint: "PDF", action: () => print(true) },
    { name: "인쇄 미리보기", icon: Printer, hint: "페이지 확인", action: showPreview },
    { name: "인쇄", icon: Printer, hint: "Ctrl+P", action: () => print() },
    { name: "한글 표준 문서로 내보내기", icon: FileText, hint: "HWPX", terms: "hwpx 저장 변환", action: () => convert('hwpx') },
    { name: "한글 문서로 내보내기", icon: FileText, hint: "HWP", terms: "hwp 저장 변환", action: () => convert('hwp') },
    { name: "폴더 일괄 변환", icon: FolderOpen, hint: "ZIP", terms: "batch 폴더 변환", action: () => convert('batch') },
    {
      name: "찾기 및 바꾸기", icon: Search, terms: "검색 탐색",
      hint: "Ctrl+F",
      action: () => openSearch("검색"),
    },
    { name: "바꾸기", icon: TextCursorInput, hint: mac ? '홈' : 'Ctrl+H', action: () => openSearch("바꾸기") },
    { name: "새 메모", icon: MessageSquare, hint: "검토", action: addComment },
    { name: "링크 삽입", icon: Link, hint: "Ctrl+K", terms: "하이퍼링크", action: openLink },
    { name: "단어 개수", icon: TextCursorInput, terms: "글자 수 통계", hint: "통계", action: () => setModal("stats") },
    {
      name: "화면 테마 전환", icon: theme === "dark" ? Sun : Moon,
      hint: theme === "dark" ? "밝게" : "어둡게",
      action: () => setTheme(theme === "dark" ? "light" : "dark"),
    },
  ];
  const actionRef = useRef(actions);
  actionRef.current = actions;
  const shortcutState = useRef({ mac, readOnly });
  shortcutState.current = { mac, readOnly };
  useEffect(() => {
    const key = (e: KeyboardEvent) => {
      if (session.current && !session.current.active) return;
      if (e.isComposing || e.keyCode === 229) return;
      if (document.querySelector('.update-dialog[open]')) return;
      if (document.querySelector('.hwp-reader[open]')) return;
      if (document.querySelector('.save-failure-dialog[open], .conversion-dialog[open]')) return;
      if (e.key === "Escape") {
        if ((outputLayout.current || pendingPreview.current) && !fileActionPending.current && !overlays.current.modal && !overlays.current.command) {
          closePreview();
          return;
        }
        if (overlays.current.modal || overlays.current.fileMenu) {
          editor?.commands.focus(undefined, { scrollIntoView: false });
        }
        setModal(null);
        setCommand(false);
        setFileMenu(false);
        return;
      }
      if (e.defaultPrevented || !(e.ctrlKey || e.metaKey) || e.altKey || overlays.current.modal) return;
      if ((outputLayout.current || pendingPreview.current) && e.key.toLowerCase() !== 'p') {
        if (['s', 'n', 'o', 'f', 'k'].includes(e.key.toLowerCase())) e.preventDefault();
        return;
      }
      const map: Record<string, string> = {
        s: e.shiftKey ? "다른 이름으로 저장" : "저장",
        o: "파일 열기",
        n: "새 문서",
        p: "인쇄",
        f: "찾기 및 바꾸기",
        ...(!e.shiftKey && !shortcutState.current.mac && !shortcutState.current.readOnly ? { h: "바꾸기" } : {}),
        ...(!e.shiftKey && editor?.isEditable && !shortcutState.current.readOnly &&
          (editor.isFocused || overlays.current.command) ? { k: "링크 삽입" } : {}),
      };
      if (map[e.key.toLowerCase()]) {
        e.preventDefault();
        setCommand(false);
        actionRef.current
          .find((a) => a.name === map[e.key.toLowerCase()])
          ?.action();
      }
      if (e.key.toLowerCase() === "k" && e.shiftKey) {
        e.preventDefault();
        openCommands();
      }
    };
    window.addEventListener("keydown", key);
    const off = window.wordDesktop?.onMenu((a) => {
      if (overlays.current.modal) return;
      if (a === 'updates' || a === 'updates-check') { showUpdates.current(a === 'updates-check'); return; }
      if (document.querySelector('.update-dialog[open]')) return;
      if (document.querySelector('.hwp-reader[open]')) return;
      if (document.querySelector('.save-failure-dialog[open], .conversion-dialog[open]')) return;
      if ((outputLayout.current || pendingPreview.current) && a !== 'print' && a !== 'export-pdf') return;
      const map: Record<string, string> = {
        new: "새 문서",
        open: "파일 열기",
        save: "저장",
        "save-as": "다른 이름으로 저장",
        "export-docx": "Word 문서로 내보내기",
        "export-pdf": "PDF로 내보내기",
        print: "인쇄",
      };
      setCommand(false);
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
  const fonts = useDocumentFonts(editor,page,documentId,modal === 'fonts');
  if (!editor) return <div className="loading">Word Studio를 여는 중…</div>;
  const selectMatch = (i: number) => {
    if (!matches.length) return;
    const index = (i + matches.length) % matches.length;
    setFindIndex(index);
    searchInput.current?.focus({ preventScroll: true });
    editor.commands.setTextSelection(matches[index]);
    revealFindResult(editor, workspaceRef.current);
  };
  const closeNavigation = () => {
    setNavigation(false);
    editor.commands.focus(undefined, { scrollIntoView: navTab !== '제목' && !!matches[findIndex] });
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
  const face = ribbonFont(format.fontFamily);
  const paragraph = editor.getAttributes(editor.isActive("heading") ? "heading" : "paragraph");
  const spacing = String(paragraph.lineSpacing || '1.65');
  const textSize = parseFloat(format.fontSize || "11");
  const resizeText = (step: number) => editor.chain().focus().setFontSize(
    Math.max(6, Math.min(96, textSize + step)) + 'pt',
  ).run();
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
  const showComment = (id: string, explicit = false) => {
    setCommentsOpen(true);
    setActiveComment(id);
    let from = -1, to = -1;
    editor.state.doc.descendants((node, pos) => {
      if (node.marks.some(mark => mark.type.name === 'commentAnchor' && mark.attrs.ids.split(' ').includes(id))) {
        if (from < 0) from = pos;
        to = pos + node.nodeSize;
      }
    });
    if (from >= 0) editor.chain().focus().setTextSelection({ from, to }).scrollIntoView().run();
    else if (explicit) notify('연결된 본문이 삭제됐거나 문서 전체에 남긴 메모입니다.');
  };
  const stepComment = (delta: number) => {
    if (!comments.length) return;
    const current = comments.findIndex(c => c.id === activeComment);
    const index = current < 0 ? (delta > 0 ? 0 : comments.length - 1)
      : (current + delta + comments.length) % comments.length;
    showComment(comments[index].id);
  };
  const activateStyle = (level: 0 | 1 | 2 | 3) => {
    if (level) editor.chain().focus().setHeading({ level }).run();
    else editor.chain().focus().setParagraph().run();
  };
  const activeStyle = (level: number) => level === 0 ? editor.isActive('paragraph') : editor.isActive('heading', { level });
  const insertBreak = () => ribbonEdit(editor, chain => chain.insertContent({ type: "pageBreak" }));
  const changeSpacing = (value: string) => {
    const type = editor.isActive("heading") ? "heading" : "paragraph";
    ribbonEdit(editor, chain => chain.updateAttributes(type, {
      lineSpacing: value, wordLineRule: editor.getAttributes(type).wordLineRule ? 'auto' : null,
    }));
  };
  const availableTabs = inTable ? [...ribbonTabs, '표 레이아웃'] : ribbonTabs;
  const goToTool = (name: string, label: string, open = false) => {
    ribbon.choose(name);
    requestAnimationFrame(() => {
      const tool = ribbon.bar.current?.querySelector<HTMLElement>('[aria-label="' + label + '"]');
      tool?.focus();
      if (open) tool?.click();
    });
  };
  const viewAction = (fn: () => void) => () => { fn(); focusEditor(); };
  const commands: StudioCommand[] = command ? [
    ...actions.filter(item => !readOnly || !['링크 삽입', '새 메모', '바꾸기'].includes(item.name)),
    { name: '탐색 창', hint: '보기', icon: PanelLeft, action: () => { setNavigation(true); setNavTab('제목'); } },
    { name: '눈금자', hint: '보기', icon: BetweenHorizontalStart, action: viewAction(() => setRuler(!ruler)) },
    { name: '편집 기호 표시', hint: '보기', icon: Type, terms: '문단 기호', action: viewAction(() => setMarks(!marks)) },
    { name: '페이지 너비', hint: '보기', icon: Columns2, terms: '확대 축소', action: viewAction(fit) },
    { name: '100%', hint: '보기', icon: ZoomIn, terms: '확대 축소', action: viewAction(() => changeZoom(100)) },
    { name: '메모 표시', hint: '검토', icon: MessageSquare, action: viewAction(() => setCommentsOpen(!commentsOpen)) },
    ...(comments.length ? [
      { name: '이전 메모', hint: '검토', icon: ArrowUp, action: () => stepComment(-1) },
      { name: '다음 메모', hint: '검토', icon: ArrowDown, action: () => stepComment(1) },
    ] : []),
    { name: '단축키 안내', hint: '도움말', icon: Keyboard, terms: '바로 가기 키', action: () => setModal('keys') },
    { name: '업데이트 확인', hint: '도움말', icon: RefreshCw, action: () => updates.show(true) },
    ...(!readOnly ? [
      { name: '글꼴', hint: '홈', icon: Type, terms: '폰트', action: () => goToTool('홈', '글꼴') },
      { name: '글꼴 크기', hint: '홈', icon: Type, terms: '글자 크기', action: () => goToTool('홈', '글꼴 크기') },
      { name: '글꼴 색', hint: '홈', icon: Type, terms: '글자색 색상', action: () => goToTool('홈', '글꼴 색 선택', true) },
      { name: '텍스트 강조 색', hint: '홈', icon: Paintbrush, terms: '형광펜', action: () => goToTool('홈', '텍스트 강조 색 선택', true) },
      { name: '서식 복사', hint: '홈', icon: Paintbrush, terms: '모양 복사', action: () => goToTool('홈', '서식 복사', true) },
      { name: '굵게', hint: 'Ctrl+B', icon: Bold, terms: '진하게 볼드', action: () => editor.chain().focus().toggleBold().run() },
      { name: '기울임꼴', hint: 'Ctrl+I', icon: Italic, action: () => editor.chain().focus().toggleItalic().run() },
      { name: '밑줄', hint: 'Ctrl+U', icon: Underline, action: () => editor.chain().focus().toggleUnderline().run() },
      { name: '줄 간격', hint: '홈', terms: '단락', icon: ListCollapse, action: () => goToTool('홈', '줄 간격', true) },
      { name: '표 삽입', hint: '삽입', icon: Table2, action: () => goToTool('삽입', '표', true) },
      { name: '목차·참조', hint:'삽입', terms:'캡션 각주 미주 상호 참조 갱신 번호 F9', icon:ListChecks, action:()=>setModal('references') },
      { name: '문서 비교', hint:'검토', terms:'대조 차이 diff', icon:GitCompare, action:()=>setModal('compare') },
      { name: '변경 검토', hint:'검토', terms:'이력 삽입 삭제 수락 거절', icon:ListChecks, action:()=>setModal('review') },
      { name: '변경 내용 추적', hint:'검토', terms:'기록 이력', icon:FilePenLine, action:()=>setTracking(editor,!wordTrackRevisions) },
      { name: '누락 글꼴', hint: '검토', terms: '폰트 대체 일괄 치환 글자 폭', icon: Type, action: () => setModal('fonts') },
      { name: '그림 삽입', hint: '삽입', terms: '사진 이미지', icon: ImageIcon, action: () => imageInput.current?.click() },
      { name: '구역 설정', hint: '레이아웃', icon: LayoutTemplate, terms: '구역 나누기 다단 페이지 시작 번호 가로 세로 홀짝', action: () => setModal('section') },
      { name: '머리글 및 바닥글', hint: '삽입', icon: LayoutTemplate, terms: '꼬리말 머리말', action: () => setModal('header') },
      { name: '페이지 나누기', hint: '삽입', icon: BetweenHorizontalStart, terms: '쪽 나누기', action: insertBreak },
      ...['여백','용지 방향','크기'].map((name, i) => ({
        name, hint: '레이아웃', icon: LayoutTemplate, terms: ['페이지 설정', '가로 세로', '용지 크기 A4'][i],
        action: () => goToTool('레이아웃', name, true),
      })),
      ...headingStyles.map(({ name, level }) => ({ name, hint: '스타일', icon: Heading1, action: () => activateStyle(level) })),
    ] : []),
    ...availableTabs.map(name => ({ name, hint: '리본 탭', action: () => {
      ribbon.choose(name);
      ribbon.nav.current?.querySelector<HTMLButtonElement>('[data-ribbon-tab="' + name + '"]')?.focus();
    } })),
  ] : [];
  const history = readHistory();
  const saveError = saved.includes('실패');
  const saveState = disk.active && !saveError
    ? disk.dirty ? (mac ? '수정됨 · ⌘S' : '수정됨 · Ctrl+S') : disk.name ? '저장됨' : saved
    : saved;
  const ribbonToggle = (
    <button className="collapse-ribbon"
      title={(ribbon.temporary ? '리본 메뉴 고정' : '리본 메뉴 접기') + (mac ? ' (⌘F1)' : ' (Ctrl+F1)')}
      aria-label={ribbon.temporary ? '리본 메뉴 고정' : '리본 메뉴 접기'}
      onClick={ribbon.toggle}>
      {ribbon.temporary ? <Pin size={14}/> : <ChevronUp size={15}/>}
    </button>
  );
  const margins = pageMargins(page);
  // The gutter belongs to the page layout, not to the editable margins.
  const editableMargins = basePageMargins(page);
  const uniformMargin = Object.values(editableMargins).every(v => v === editableMargins.top)
    ? Number(editableMargins.top.toFixed(1)) : undefined;
  return (
    <div
      className={`office-shell ${window.wordDesktop?.platform === 'win32' ? "desktop-windows" : ""} ${readOnly ? "read-mode" : ""}`}
      data-native-desktop={!!window.wordDesktop || undefined}
      data-ribbon-tips={ribbon.tips || undefined} data-format-painter={painter.active || undefined}
      data-android-desktop={androidSession ? "true" : undefined}
      onCompositionStart={androidSession ? () => session.current?.onComposing(true) : undefined}
      onCompositionEnd={androidSession ? () => session.current?.onComposing(false) : undefined}
    >
      <style>{`@page {size:${page.size} ${page.orientation};margin:${margins.top}mm ${margins.right}mm ${margins.bottom}mm ${margins.left}mm;}`}</style>
      <header className="topbar" inert={!!printPreview}>
        <div className="title-start">
          <div className="app-brand">
            <span className="brand-mark">
              <FileText size={17} />
            </span>
            <span>
              Word <b>Studio</b>
            </span>
          </div>
          <div className="quick-actions" role="group" aria-label="빠른 실행 도구 모음">
            <IconButton label={androidSession ? "Word 문서 사본 저장 (.docx)" : shortcut("저장 (.docx, Ctrl+S)")} onClick={() => save()}>
              <Save size={16} />
            </IconButton>
            <IconButton
              label={shortcut("실행 취소 (Ctrl+Z)")}
              disabled={readOnly || !editor.can().undo()}
              onClick={() => editor.chain().focus().undo().run()}
            >
              <Undo2 size={16} />
            </IconButton>
            <IconButton
              label={shortcut("다시 실행 (Ctrl+Y)")}
              disabled={readOnly || !editor.can().redo()}
              onClick={() => editor.chain().focus().redo().run()}
            >
              <Redo2 size={16} />
            </IconButton>
            {!androidSession && <QuickTools tools={{
              '새 문서': <IconButton key="new" label={shortcut("새 문서 (Ctrl+N)")} onClick={() => { setFileMenu(false); setModal("new"); }}><FilePlus2/></IconButton>,
              '파일 열기': <IconButton key="open" label={shortcut("파일 열기 (Ctrl+O)")} onClick={open}><FolderOpen/></IconButton>,
              '인쇄 미리보기': <IconButton key="preview" label="빠른 인쇄 미리보기" onClick={showPreview}><Printer/></IconButton>,
            }}/>}
          </div>
          <div className="document-title">
            <input
              aria-label="문서 제목" title={title}
              value={title}
              onKeyDown={e => {
                if (e.key === 'Enter' && !e.nativeEvent.isComposing) focusEditor();
              }}
              onChange={e => renameDocument(e.target.value)}
            />
            <span className={saveError ? 'save-indicator error' : 'save-indicator'}
              title={disk.name ? disk.name + " · " + saveState : saveState} aria-label={saveState}>
              {saveError ? <CircleAlert size={13}/> : disk.active && disk.dirty
                ? <Pencil size={12}/> : <CheckCircle2 size={12}/>}
              <span>{saveState}</span>
            </span>
          </div>
        </div>
        <div className="command-box">
          {command ? <CommandSearch commands={commands} mac={mac}
            dismiss={restore => { setCommand(false); if (restore) focusEditor(); }}/>
            : <button type="button" className="command-trigger" aria-label="명령 검색 열기"
                aria-keyshortcuts={mac ? 'Meta+Shift+K' : 'Alt+Q Control+Shift+K'}
                title={mac ? '명령 검색 (⌘⇧K)' : '명령 검색 (Alt+Q 또는 Ctrl+Shift+K)'} onClick={openCommands}>
                <Search size={16}/><span>검색</span><kbd>{mac ? '⌘ ⇧ K' : 'Alt+Q'}</kbd>
              </button>}
        </div>
        {androidSession ? (typeof androidSession.modes === "function" ? androidSession.modes(busy) : androidSession.modes)
          : <span className="title-space" aria-hidden="true"/>}
        <IconButton
          label="화면 테마 전환"
          onClick={() => setTheme(theme === "dark" ? "light" : "dark")}
        >
          {theme === "dark" ? <Sun size={16} /> : <Moon size={16} />}
        </IconButton>
      </header>
      <nav ref={ribbon.nav} className="tabs" inert={!!printPreview} aria-label="리본 메뉴" onClick={(event) => {
        // File and Export toggle the same panel. All other ribbon actions
        // should take effect on the first click, including the mode dropdown.
        if (!(event.target as Element).closest('[aria-controls="file-menu-panel"]')) setFileMenu(false);
      }}>
        <button
          className={fileMenu ? "selected-tab" : ""}
          data-ribbon-tab="파일" data-keytip="F" onKeyDown={ribbon.tabKey}
          aria-keyshortcuts={mac ? undefined : 'Alt+F'}
          aria-expanded={fileMenu}
          aria-controls="file-menu-panel"
          onClick={toggleFileMenu}
        >
          파일
        </button>
        {availableTabs.map(t => (
          <button key={t} data-ribbon-tab={t} data-keytip={ribbonKeys[t]}
            aria-keyshortcuts={!mac && ribbonKeys[t] ? 'Alt+' + ribbonKeys[t] : undefined}
            aria-pressed={!fileMenu && tab === t}
            className={!fileMenu && tab === t ? "selected-tab" : ""}
            onKeyDown={ribbon.tabKey}
            onClick={() => ribbon.choose(t)}
            onDoubleClick={ribbon.toggle}>
            {t}
          </button>
        ))}
        <span className="tab-spacer" />
        <button
          aria-pressed={commentsOpen}
          className={commentsOpen ? "tab-action selected-tab" : "tab-action"}
          onClick={() => setCommentsOpen(!commentsOpen)}
        >
          <MessageSquare size={14} />
          메모 {comments.filter((c) => !c.resolved).length || ""}
        </button>
        {!androidSession && <Dropdown className="mode-dropdown" label={readOnly ? "읽기 모드" : "편집 모드"}
          icon={readOnly ? <BookOpen size={14}/> : <Pencil size={14}/>}>
          <MenuItem onClick={() => setReadOnly(false)}>
            편집 · 문서 수정
          </MenuItem>
          <MenuItem onClick={() => chooseReadMode(true)}>
            읽기 · 문서 살펴보기
          </MenuItem>
        </Dropdown>}
        <button
          className={fileMenu ? "export-top selected-tab" : "export-top"}
          aria-expanded={fileMenu}
          aria-controls="file-menu-panel"
          title={fileMenu ? "편집 화면으로 돌아가기" : "Word 문서로 저장 또는 PDF 인쇄"}
          onClick={toggleFileMenu}
        >
          <FileDown size={14} />
          내보내기
        </button>
        {ribbon.collapsed && !ribbon.temporary && <button className="expand-ribbon"
          aria-label="리본 메뉴 펼치기" title={mac ? '리본 메뉴 펼치기 (⌘F1)' : '리본 메뉴 펼치기 (Ctrl+F1)'} onClick={ribbon.toggle}>
          <ChevronDown size={16}/>
        </button>}
        <RibbonPager tabs/>
      </nav>
      {ribbon.visible && (
        <div
          ref={ribbon.bar}
          className={ribbon.temporary ? "ribbon temporary-ribbon" : "ribbon"}
          onClick={e => {
            if (ribbon.temporary && (e.target as Element).closest('button:not([aria-expanded]):not(.collapse-ribbon):not([data-ribbon-page])')) {
              ribbon.dismiss();
            }
          }}
          role="toolbar"
          aria-label={`${tab} 도구`}
          inert={fileMenu || !!printPreview || (readOnly && !["보기", "검토", "도움말"].includes(tab))}
        >
          {tab === "홈" && (
            <>
              <Group label="클립보드" className="clipboard-group">
                <Tool
                  label="붙여넣기"
                  icon={<ClipboardPaste size={26} />}
                  onClick={() => { void pasteClipboard(editor, notify); }}
                />
                <div className="tools-stack">
                  <button title={shortcut("잘라내기 (Ctrl+X)")} aria-label="잘라내기" onMouseDown={e => e.preventDefault()}
                    onClick={() => {
                      editor.commands.focus();
                      document.execCommand("cut");
                    }}
                  >
                    <Scissors />
                    <span>잘라내기</span>
                  </button>
                  <button title={shortcut("복사 (Ctrl+C)")} aria-label="복사" onMouseDown={e => e.preventDefault()}
                    onClick={() => {
                      editor.commands.focus();
                      document.execCommand("copy");
                      notify("선택한 내용을 복사했습니다");
                    }}
                  >
                    <Copy />
                    <span>복사</span>
                  </button>
                  <button type="button" aria-label="서식 복사" aria-pressed={painter.active}
                    title="서식 복사 (두 번 클릭하면 반복 적용, Esc로 종료)"
                    onMouseDown={e => e.preventDefault()}
                    onClick={e => painter.start(e.detail)}>
                    <Paintbrush/><span>서식 복사</span>
                  </button>
                </div>
              </Group>
              <Group label="글꼴" className="font-group">
                <div className="tool-rows">
                  <div className="font-row">
                    <select
                      aria-label="글꼴"
                      value={face}
                      onChange={(e) =>
                        editor
                          .chain()
                          .focus()
                          .setFontFamily(e.target.value)
                          .run()
                      }
                    >
                      {!Object.hasOwn(fontNames, face) && <option value={face}>{face}</option>}
                      {Object.entries(fontNames).map(([family, label]) =>
                        <option key={family} value={family}>{label}</option>)}
                    </select>
                    <div className="size-picker">
                      <FontSizeInput value={textSize} onCommit={n => editor.chain().setFontSize(n + 'pt').run()}
                        onDone={() => editor.commands.focus()}/>
                      <Dropdown compact label="글꼴 크기 목록">
                        {fontSteps.map(n => <MenuItem key={n}
                          onClick={() => editor.chain().focus().setFontSize(n + 'pt').run()}>
                          <span className={n === textSize ? 'current-choice' : undefined}>{n}</span>
                        </MenuItem>)}
                      </Dropdown>
                    </div>
                    <IconButton label="글꼴 크기 늘림" onClick={() => resizeText(1)}>
                      <span className="size-step up">A<sup>⌃</sup></span>
                    </IconButton>
                    <IconButton label="글꼴 크기 줄임" onClick={() => resizeText(-1)}>
                      <span className="size-step">A<sup>⌄</sup></span>
                    </IconButton>
                    <span className="tool-divider"/>
                    <IconButton label="서식 지우기"
                      onClick={() => editor.chain().focus().unsetAllMarks().clearNodes().run()}>
                      <RemoveFormatting/>
                    </IconButton>
                  </div>
                  <div className="button-row">
                    <IconButton
                      label={shortcut("굵게 (Ctrl+B)")}
                      active={editor.isActive("bold")}
                      onClick={() => editor.chain().focus().toggleBold().run()}
                    >
                      <Bold />
                    </IconButton>
                    <IconButton
                      label={shortcut("기울임꼴 (Ctrl+I)")}
                      active={editor.isActive("italic")}
                      onClick={() =>
                        editor.chain().focus().toggleItalic().run()
                      }
                    >
                      <Italic />
                    </IconButton>
                    <IconButton
                      label={shortcut("밑줄 (Ctrl+U)")}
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
                    <span className="tool-divider"/>
                    <ColorTool editor={editor} highlight color={marker} setColor={setMarker}/>
                    <ColorTool editor={editor} color={ink} setColor={setInk}/>
                  </div>
                </div>
              </Group>
              <Group label="단락" className="paragraph-group">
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
                    <span className="tool-divider"/>
                    <IconButton label="내어쓰기" onClick={() => setIndent(-24)}>
                      <IndentDecrease />
                    </IconButton>
                    <IconButton label="들여쓰기" onClick={() => setIndent(24)}>
                      <IndentIncrease />
                    </IconButton>
                    <span className="tool-divider"/>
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
                          title={`${label} (${mac ? '⌘' : 'Ctrl+'}${alignKeys[String(align)]})`}
                          active={editor.isActive({ textAlign: align }) || (align === 'left' && !paragraph.textAlign && editor.state.selection.empty)}
                          onClick={() => ribbonEdit(editor, chain => chain.setTextAlign(String(align)))}
                        >
                          <I />
                        </IconButton>
                      );
                    })}
                    <span className="tool-divider"/>
                    <Dropdown compact icon={<ListCollapse size={17}/>} label="줄 간격">
                      {["1", "1.15", "1.5", "2", "2.5", "3"].map((n) => (
                        <MenuItem
                          key={n} onClick={() => changeSpacing(n)}
                        >
                          <Check size={14} style={{ visibility: spacing === n ? 'visible' : 'hidden' }}/>
                          {n}
                        </MenuItem>
                      ))}
                    </Dropdown>
                  </div>
                </div>
              </Group>
              <Group label="스타일" className="styles-group">
                <div className="style-gallery">
                  {headingStyles.map(({ name, level }) => (
                    <button key={name} type="button" aria-label={name} aria-pressed={activeStyle(level)}
                      className={`style-choice ${activeStyle(level) ? "chosen" : ""}`}
                      data-level={level} onMouseDown={e => e.preventDefault()} onClick={() => activateStyle(level)}>
                      <span>가나다Aa</span><small>{name}</small>
                    </button>
                  ))}
                  <Dropdown compact label="스타일 더 보기" icon={<Heading1 size={22}/>} className="style-more">
                    <h4>스타일</h4>
                    {headingStyles.map(({ name, level }) => (
                      <MenuItem key={name} onClick={() => activateStyle(level)}>
                        <Check size={14} style={{ visibility: activeStyle(level) ? 'visible' : 'hidden' }}/>
                        <span className="style-example" data-level={level}>{name}</span>
                      </MenuItem>
                    ))}
                  </Dropdown>
                </div>
              </Group>
              <Group label="편집" className="edit-group">
                <div className="tools-stack">
                  <button title={shortcut("찾기 (Ctrl+F)")} aria-label="찾기"
                    onClick={() => openSearch("검색")}
                  >
                    <Search />
                    <span>찾기</span>
                  </button>
                  <button title={mac ? "바꾸기" : "바꾸기 (Ctrl+H)"} aria-label="바꾸기"
                    onClick={() => openSearch("바꾸기")}
                  >
                    <TextCursorInput />
                    <span>바꾸기</span>
                  </button>
                  <button title={shortcut("모두 선택 (Ctrl+A)")} aria-label="모두 선택"
                    onClick={() => editor.chain().focus().selectAll().run()}
                  >
                    <TextSelect />
                    <span>모두 선택</span>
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
                  label="페이지 나누기" title={mac ? '페이지 나누기 (⌘Enter)' : '페이지 나누기 (Ctrl+Enter)'}
                  icon={<BetweenHorizontalStart />}
                  onClick={insertBreak}
                />
              </Group>
              <Group label="표">
                <Dropdown label="표" icon={<Table2 size={28} />} columns={8} wide>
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
                        onFocus={() => {
                          setTableRows(Math.floor(i / 8) + 1);
                          setTableCols((i % 8) + 1);
                        }}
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
                <Dropdown label="텍스트 배치" icon={<WrapText size={25} />}>
                  {pictureFlows.map(({ key, label }) => <MenuItem key={key} onClick={() => {
                    const error = applyPictureFlow(editor, key);
                    if (error) notify(error);
                  }}>{label}</MenuItem>)}
                </Dropdown>
                <Tool
                  label="가로줄"
                  icon={<Minus size={28} />}
                  onClick={() =>
                    editor.chain().focus().setHorizontalRule().run()
                  }
                />
              </Group>
              <Group label="링크">
                <Tool label="목차·참조" title="목차, 캡션, 상호 참조, 각주 및 미주" icon={<ListChecks size={26}/>}
                  disabled={readOnly} onClick={()=>setModal('references')}/>
                <Tool
                  label="링크"
                  icon={<Link size={26} />}
                  onClick={openLink}
                />
              </Group>
              <Group label="메모">
                <Tool
                  label="새 메모" disabled={readOnly}
                  title={mac ? '새 메모 (⌘⌥M)' : '새 메모 (Ctrl+Alt+M)'}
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
                <Dropdown label="기호" icon={<span className="symbol">Ω</span>} columns={4}>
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
                <Tool label="구역 설정" title="구역 나누기, 용지, 다단 및 쪽 번호" icon={<LayoutTemplate />} onClick={() => setModal("section")} />
                <Tool
                  label="페이지 나누기" title={mac ? '페이지 나누기 (⌘Enter)' : '페이지 나누기 (Ctrl+Enter)'}
                  icon={<BetweenHorizontalStart />}
                  onClick={insertBreak}
                />
              </Group>
              <Group label="방향별 여백 · mm"><div className="layout-fields margin-fields">
                {(['top', 'right', 'bottom', 'left'] as const).map((side, i) => <label key={side}>
                  {['위', '오른쪽', '아래', '왼쪽'][i]}
                  <input aria-label={`${['위', '오른쪽', '아래', '왼쪽'][i]} 여백`} type="number" min="0" max="75" step="0.1" value={Number(editableMargins[side].toFixed(1))}
                    onChange={e => { const value = Number(e.target.value); if (Number.isFinite(value) && value >= 0 && value <= 75) setPageValue({ margins: { ...editableMargins, [side]: value } }); }} />
                </label>)}
              </div></Group>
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
                      aria-label="단락 줄 간격" value={spacing} title={spacing}
                      onChange={e => changeSpacing(e.target.value)}>
                      {Array.from(new Set(["1", "1.15", "1.5", "1.65", "2", "2.5", "3", spacing])).map((x) => (
                        <option key={x} value={x}>{Number.isFinite(Number(x)) ? Number(Number(x).toFixed(2)) : x}</option>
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
                <Tool label="누락 글꼴" icon={<Type size={25} />} onClick={() => setModal('fonts')} />
                <Tool
                  label="단어 개수"
                  icon={<TextCursorInput size={26} />}
                  onClick={() => setModal("stats")}
                />
              </Group>
              <Group label="변경 내용">
                <Tool label="변경 내용 추적" icon={<FilePenLine size={25}/>} active={!!wordTrackRevisions} disabled={readOnly}
                  title="본문과 표의 텍스트 삽입 및 삭제 추적" onClick={()=>setTracking(editor,!wordTrackRevisions)}/>
                <Tool label="문서 비교" icon={<GitCompare size={25}/>} onClick={()=>setModal('compare')}/>
                <Tool label="변경 검토" icon={<ListChecks size={25}/>} onClick={()=>setModal('review')}/>
              </Group>
              <Group label="메모">
                <Tool
                  label="새 메모" disabled={readOnly}
                  title={mac ? '새 메모 (⌘⌥M)' : '새 메모 (Ctrl+Alt+M)'}
                  icon={<MessageSquare size={26} />}
                  onClick={addComment}
                />
                <Tool label="이전 메모" icon={<ArrowUp/>} disabled={!comments.length} onClick={() => stepComment(-1)}/>
                <Tool label="다음 메모" icon={<ArrowDown/>} disabled={!comments.length} onClick={() => stepComment(1)}/>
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
            </>
          )}
          {tab === "보기" && (
            <>
              <Group label="보기">
                <Tool label="읽기 모드" icon={<BookOpen/>} active={readOnly} onClick={() => chooseReadMode(!readOnly)}/>
                <Tool label="인쇄 미리보기" icon={<Printer/>} onClick={showPreview}/>
              </Group>
              <Group label="표시">
                <div className="tools-stack view-options">
                  {[
                    { label: '눈금자', value: ruler, toggle: setRuler },
                    { label: '탐색 창', value: navigation, toggle: setNavigation },
                    { label: '편집 기호', value: marks, toggle: setMarks },
                  ].map(({ label, value, toggle }) =>
                    <button key={label} type="button" aria-pressed={value} onClick={() => toggle(!value)}>
                      <span aria-hidden="true">{value && <Check size={12}/>}</span>{label}
                    </button>
                  )}
                </div>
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
          {tab === "도움말" && (
            <>
              <Group label="도움말">
                <Tool label="명령 검색" icon={<Search/>} onClick={openCommands}/>
                <Tool label="단축키 안내" icon={<Keyboard/>} onClick={() => setModal('keys')}/>
              </Group>
              <Group label="Word Studio">
                <Tool label="업데이트 확인" icon={<RefreshCw/>} onClick={() => updates.show(true)}/>
                <Tool label="업데이트 설정" icon={<Settings/>} onClick={() => updates.show()}/>
                <Tool label="앱 정보" icon={<CircleHelp/>} onClick={() => setModal('about')}/>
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
          <RibbonPager key={tab}>{ribbonToggle}</RibbonPager>
        </div>
      )}
      <main className="workspace-shell" inert={fileMenu || !!printPreview}>
        {navigation && (
          <aside className="navigation-pane">
            <div className="pane-heading">
              <h3>탐색</h3>
              <IconButton
                label="탐색 창 닫기"
                onClick={closeNavigation}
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
                closeNavigation();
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
              {ruler && <PageRuler width={pageWidth} left={margins.left} right={margins.right}/>}
              <div
                data-hwp-comparison={hwpOriginal?.comparison}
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
          <aside className="comments-pane" ref={commentPane} aria-label="메모 창">
            <div className="pane-heading">
              <h3>메모</h3>
              <IconButton
                label="메모 창 닫기"
                onClick={() => setCommentsOpen(false)}
              >
                <X size={17} />
              </IconButton>
            </div>
            <button className="new-comment" disabled={readOnly} onClick={addComment}>
              <Plus size={15} />새 메모
            </button>
            {comments.length ? (
              comments.map((c) => (
                <article
                  key={c.id}
                  aria-current={activeComment === c.id || undefined}
                  onFocus={() => setActiveComment(c.id)}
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
                  <button onClick={() => showComment(c.id, true)}>본문으로 이동</button>
                  {c.author && <small>{c.author}{c.initials ? ` (${c.initials})` : ''}</small>}
                  {c.html ? <div className="comment-story" dangerouslySetInnerHTML={{ __html: sanitizeImportedHtml(c.html).html }} /> : <p>{c.text}</p>}
                  <button disabled={readOnly}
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
                    disabled={readOnly} title="메모 삭제"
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
          title="탐색 창 열기 또는 닫기"
          onClick={() => {
            setNavigation(!navigation);
            setNavTab("제목");
          }}
        >
          {printPreview ? `${printPreview.pages} 페이지 (인쇄)` : `${currentPage}/${pages} 페이지`}
        </button>
        <span className="status-divider" />
        <button title="문서 통계" onClick={() => setModal("stats")}>
          {words.toLocaleString()}개 단어
        </button>
        <span className="status-divider" />
        {!printPreview && !!fonts.report?.missing.length ?
          <FontNotice report={fonts.report} open={()=>setModal('fonts')} /> : <span>한국어</span>}
        {wordTrackRevisions && !printPreview && <button title="변경 검토 열기" onClick={()=>setModal("review")}>추적 중</button>}
        {painter.active
          ? <span role="status" className="painter-status"><Paintbrush size={14}/>
              {painter.repeat ? '서식 복사 반복' : '서식 복사'} · 적용할 글자를 선택하세요 (Esc 종료)
            </span>
          : <span className="local-status"><HardDrive size={14}/>{androidSession ? '이 기기' : '이 PC'}</span>}
        {busy && !hwpOperation && !fileOperation && <span role="status" className="busy-indicator inline-progress">문서 처리 중…</span>}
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
          title="확대/축소"
          aria-valuetext={Math.round(zoom) + "%"}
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
        <button className="zoom-value" title="100%로 돌아가기" onClick={() => changeZoom(100)}>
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
                aria-label="← 문서로 돌아가기"
                onClick={toggleFileMenu}
              >
                <ArrowLeft size={20}/>문서로 돌아가기
              </button>
              <h2>파일</h2>
              {actions.slice(0, 8).map((a) => (
                <button
                  key={a.name}
                  onClick={() => {
                    setFileMenu(false);
                    void a.action();
                  }}
                >
                  {a.icon && <a.icon size={17}/>}
                  {a.name}
                  <small>{shortcut(a.hint)}</small>
                </button>
              ))}
              {hwpOriginal && <button onClick={() => { setFileMenu(false); setHwpFile(hwpOriginal.file); }}><FileText size={17}/>한글 원본 보기</button>}
              <button className="backstage-divider" onClick={() => { setFileMenu(false); updates.show(true); }}><RefreshCw size={17}/>업데이트 확인</button>
              <button onClick={() => { setFileMenu(false); updates.show(); }}><Settings size={17}/>수동 업데이트·설정</button>
              <button
                onClick={() => {
                  setFileMenu(false);
                  setModal("about");
                }}
              >
                <CircleHelp size={17}/>앱 정보
              </button>
            </div>
            <div className="backstage-content">
              <h1>{title || '문서'}</h1>
              <p>복구용 사본은 이 기기에 자동으로 보관됩니다. 파일로 저장하려면 {mac ? '⌘S' : 'Ctrl+S'}를 누르세요.</p>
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
              {importNotes.length > 0 && <details className="import-notes">
                <summary>문서 가져오기 정보</summary>
                <ul>{importNotes.map((note, i) => <li key={i}>{note}</li>)}</ul>
              </details>}
              {hwpOriginal && <section aria-label="한글 편집 변환 안내">
                <details>
                  <summary>한글 변환 결과 · {hwpOriginal.comparison}</summary>
                  <p>변환 당시의 인쇄 미리보기 기준입니다. 편집 화면의 쪽 표시와 다를 수 있습니다. 한글 원본은 유지됩니다.</p>
                  <ul>{hwpOriginal.warnings.map((warning, i) => <li key={i}>{warning}</li>)}</ul>
                </details>
              </section>}
              <section className="save-formats" aria-label="저장 및 PDF 인쇄">
                <h3>다른 이름으로 저장 및 인쇄</h3>
                <div className="format-cards">
                  <button onClick={() => save('saveAs')}>
                    <FileText size={26}/><strong>Word 문서 (.docx)</strong>
                    <span>Microsoft Word에서 열고 편집</span>
                  </button>
                  <button onClick={() => print(true)}>
                    <FileDown size={26}/><strong>PDF 문서 (.pdf)</strong>
                    <span>인쇄 모양으로 PDF 만들기</span>
                  </button>
                </div>
                <h3>한글 파일과 일괄 변환</h3>
                <div className="format-cards">
                  <button onClick={() => convert('hwpx')}>
                    <FileText size={26}/><strong>한글 표준 문서 (.hwpx)</strong><span>표준 형식으로 사본 내보내기</span>
                  </button>
                  <button onClick={() => convert('hwp')}>
                    <FileText size={26}/><strong>한글 문서 (.hwp)</strong><span>HWP 5.x 사본 내보내기</span>
                  </button>
                  <button onClick={() => convert('batch')}>
                    <FolderOpen size={26}/><strong>폴더 일괄 변환</strong><span>문서와 변환 보고서를 ZIP으로 저장</span>
                  </button>
                </div>
                <p>기본 저장 형식은 Word 문서(.docx)입니다. 한글 파일은 별도 사본으로 내보냅니다.</p>
              </section>
              <h3 className="recent-title">최근 작업한 문서</h3>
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
      {conversion ? <ConversionDialog mode={conversion} snapshot={() => disk.snapshot().doc}
        close={() => setModal(null)} saved={notify}/> : modal && (
        <EditorDialog key={modal} dismiss={() => setModal(null)}>
          <section className={`dialog ${modal === "new" ? "template-dialog" : ""}`}>
            <div className="dialog-heading">
              <h2 id="editor-dialog-title">
                {
                  {
                    new: "새 문서",
                    link: "링크 삽입",
                    references: "목차 및 참조",
                    compare: "두 문서 비교",
                    review: "변경 검토",
                    fonts: "누락 글꼴 확인 및 치환",
                    section: "구역 설정",
                    header: "머리글 및 바닥글",
                    comment: "새 메모",
                    stats: "문서 통계",
                    about: "Word Studio",
                    keys: "단축키 안내",
                  }[modal as Exclude<typeof modal, Conversion>]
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
                    aria-label="링크 주소"
                    value={modalValue}
                    aria-invalid={linkError}
                    onChange={(e) => { setLinkError(false); setModalValue(e.target.value); }}
                    placeholder="https://example.com"
                  />
                </label>
                {linkError && <p role="alert">http, https, mailto 또는 tel 주소를 입력하세요</p>}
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
                        setLinkError(true);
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
            {modal==='references' && <ReferencesDialog editor={editor} page={page} notify={notify} close={()=>setModal(null)}/>}
            {modal === 'compare' && <DocumentCompare snapshot={()=>currentRef.current} close={()=>setModal(null)}/>}
            {modal === 'review' && <ReviewChanges editor={editor} readOnly={readOnly} close={()=>setModal(null)}/>}
            {modal === 'fonts' && <FontPanel audit={fonts} page={page} editor={editor} readOnly={readOnly}
              close={()=>setModal(null)} notify={notify}/>}
            {modal === "section" && <SectionDialog editor={editor} page={page} close={() => setModal(null)}
              apply={(next,tr) => { changeMetadata({page:next},tr); setModal(null); editor.commands.focus(); notify("구역 설정을 적용했습니다."); }} />}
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
                      setActiveComment(id);
                      setModal(null);
                      focusEditor();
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
            {modal === "keys" && (
              <div className="shortcut-list">
                {[
                  ['파일 열기', 'Ctrl+O'], ['저장', 'Ctrl+S'], ['다른 이름으로 저장', 'Ctrl+Shift+S'],
                  ['실행 취소', 'Ctrl+Z'], ['다시 실행', 'Ctrl+Y'],
                  ['인쇄', 'Ctrl+P'], ['문서에서 찾기', 'Ctrl+F'], ...(!mac ? [['바꾸기', 'Ctrl+H']] : []),
                  ['페이지 나누기', 'Ctrl+Enter'], ['새 메모', mac ? '⌘⌥M' : 'Ctrl+Alt+M'],
                  ['왼쪽 · 가운데 · 오른쪽 · 양쪽 맞춤', mac ? '⌘L / E / R / J' : 'Ctrl+L / E / R / J'],
                  ['링크 삽입', 'Ctrl+K'], ['명령 검색', mac ? '⌘⇧K' : 'Alt+Q / Ctrl+Shift+K'],
                  ['리본 메뉴 접기 또는 고정', 'Ctrl+F1'], ['리본 탭 이동', mac ? 'F10, ← →' : 'Alt 또는 F10, ← →'],
                  ['도구 선택', '↓, Tab, Enter'], ['문서로 돌아가기', 'Esc'],
                ].map(([label, keys]) =>
                  <div key={label}><span>{label}</span><kbd>{shortcut(keys)}</kbd></div>
                )}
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
        </EditorDialog>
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
      {(hwpOperation || fileOperation) && <div role="status" className={`busy-indicator ${hwpOperation && !fileOperation ? 'hwp-progress-floating' : ''}`}>
        {fileOperation ? <span className="file-operation-wait"><span className="file-operation-spinner" aria-hidden="true" />
          {fileOperation === 'open' ? '파일 선택창을 기다리는 중…'
            : fileOperation === 'print' ? '인쇄창을 기다리는 중…'
            : '저장 위치 선택창을 기다리는 중…'}</span>
          : hwpOperation ? <HwpProgressPanel operation={hwpOperation} /> : null}
      </div>}
    </div>
  );
}
