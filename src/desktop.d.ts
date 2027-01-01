export type NativeFileOperation = 'open' | 'save' | 'pdf' | 'print';
export type StudioUpdateAction = 'check' | 'download' | 'install' | 'cancel' | 'automatic' | 'release-page';
export interface StudioUpdateState {
  phase: 'idle' | 'checking' | 'available' | 'downloading' | 'verifying' | 'ready' | 'installing' | 'error';
  currentVersion: string;
  version: string | null;
  percent: number;
  transferred: number;
  total: number;
  checkedAt: number | null;
  result: 'latest' | 'available' | null;
  error: string | null;
  automatic: boolean;
  platform: string;
  packaged: boolean;
  supported: boolean;
}
export type DesktopFile = { name: string; data: Uint8Array; openId?: string; child?: boolean; conversion?: string };
export type DesktopRequest = DesktopFile | { seed: string; dirty: boolean };
export type EditorWindow = { id: string; windowId: number; title: string; dirty: boolean; active: boolean; format?: string };
declare global {
  interface Window {
    wordDesktop?: {
      paste?: () => Promise<void>;
      copyText?: (text: string) => Promise<void>;
      platform: string;
      getUpdateState?: () => Promise<StudioUpdateState>;
      updateAction?: (action: StudioUpdateAction, value?: boolean) => Promise<StudioUpdateState>;
      onUpdateState?: (callback: (state: StudioUpdateState) => void) => () => void;
      outlineFonts?: () => Promise<{ families: string[]; data: Uint8Array }[]>;
      readRecovery(): Promise<{ current: string; previous?: string; savedAt: string }[]>;
      saveRecovery(serialized: string): Promise<boolean>;
      updateDocument?(state: Pick<EditorWindow, 'id' | 'title' | 'dirty'>): void;
      listWindows?(): Promise<EditorWindow[]>;
      focusWindow?(id: number): Promise<boolean>;
      openEditor?(seed: { serialized: string; recent: boolean; dirty: boolean }): Promise<void>;
      resolveOpen?(id: string, action: 'forward' | 'accept' | 'protect' | 'discard'): Promise<void>;
      onSaveAndClose?(callback: () => void): () => void;
      verifyDocument?(): Promise<boolean>;
      saveFile(payload: {
        mode?: 'save' | 'saveAs' | 'export';
        name: string;
        extension: "docx" | "hwpx" | "hwp" | "zip";
        data: Uint8Array;
      }): Promise<boolean | { name: string }>;
      openFile(): Promise<DesktopFile | null>;
      onFileOperation?: (callback: (operation: NativeFileOperation | null) => void) => () => void;
      takeRequestedFile?: () => Promise<DesktopRequest | null>;
      openHwpCopy?: (payload: { name: string; data: Uint8Array; conversion: string }) => Promise<void>;
      windowReady?: (success: boolean) => Promise<void>;
      onOpenRequested?: (callback: () => void) => () => void;
      exportPdf(payload: {
        name: string;
        header?: string;
        footer?: string;
        pageNumbers?: boolean;
        margin?: number;
        paginated?: boolean;
      }): Promise<boolean>;
      print(): Promise<boolean>;
      setTheme(theme: "dark" | "light"): void;
      onMenu(callback: (action: string) => void): () => void;
    };
  }
}
