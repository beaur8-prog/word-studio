import { useEffect, useRef, useState } from 'react';
import type { ChainedCommands, Editor } from '@tiptap/core';
import { closeHistory } from '@tiptap/pm/history';

export const ribbonKeys: Record<string, string> = {
  파일: 'F', 홈: 'H', 삽입: 'N', 디자인: 'G', 레이아웃: 'P', 검토: 'R', 보기: 'W',
};
export const ribbonTabs = ['홈', '삽입', '디자인', '레이아웃', '검토', '보기', '도움말'];

export const alignKeys: Record<string, string> = { left: 'L', center: 'E', right: 'R', justify: 'J' };

// Keep tooltips, accessible labels and command hints consistent.
export function shortcutLabel(label: string, mac: boolean) {
  if (!mac) return label;
  return label.replace('Ctrl+Y', '⌘⇧Z').replace('Ctrl+', '⌘').replace('Shift+', '⇧').replace('Alt+', '⌥');
}

// Page breaks and paragraph commands must undo separately from text typed
// immediately before or after them, whether invoked by mouse or keyboard.
export function ribbonEdit(editor: Editor, edit: (chain: ChainedCommands) => ChainedCommands) {
  const chain = editor.chain().focus().command(({ tr }) => { closeHistory(tr); return true; });
  edit(chain).run();
  editor.view.dispatch(closeHistory(editor.state.tr));
}

// Only ProseMirror calls this handler. Keep browser and system shortcuts in
// text fields, comment boxes, dialogs and the document title untouched.
export function editorShortcut(event: KeyboardEvent, editor: Editor, mac: boolean, addComment: () => void, saveAs: () => void) {
  if (!editor.isEditable || editor.view.composing || event.defaultPrevented || event.isComposing ||
      event.keyCode === 229 || event.getModifierState('AltGraph')) return false;
  if (event.metaKey === event.ctrlKey) return false;
  const key = event.code.startsWith('Key') ? event.code.slice(3) : event.key.toUpperCase();
  if (event.shiftKey) {
    // The desktop shell handles Save As before DOM dispatch. In a web view,
    // consume it before the editor's built-in Mod-Shift-S strikethrough.
    if (event.altKey || key !== 'S') return false;
    if (!event.repeat) saveAs();
    return true;
  }
  if (mac ? !event.metaKey : !event.ctrlKey) return false;
  if (event.altKey) {
    if (key !== 'M') return false;
    if (!event.repeat) addComment();
    return true;
  }
  if (event.key === 'Enter') {
    // Within a floating text box Mod+Enter exits to its parent story.
    if (editor.isActive('documentTextBox')) return false;
    if (!event.repeat) ribbonEdit(editor, chain => chain.insertContent({ type: 'pageBreak' }));
    return true;
  }
  const alignment = Object.keys(alignKeys).find(name => alignKeys[name] === key);
  if (!alignment) return false;
  if (!event.repeat) ribbonEdit(editor, chain => chain.setTextAlign(alignment));
  return true;
}

type Options = {
  compact?: boolean;
  disabled: boolean;
  mac: boolean;
  file: boolean;
  openSearch: () => void;
  openFile: () => void;
  focusEditor: () => void;
  changeTab: (name: string) => void;
};

export function useRibbonNavigation(options: Options) {
  // A short Android window starts folded. Pinning it must not overwrite
  // the user's preference for the full-height editor.
  const normal = useState(false);
  const compact = useState(true);
  const [collapsed, setCollapsed] = options.compact ? compact : normal;
  const [temporary, setTemporary] = useState(false);
  const [tips, setTips] = useState(false);
  const nav = useRef<HTMLElement>(null);
  const bar = useRef<HTMLDivElement>(null);
  const dismiss = () => { setTemporary(false); setTips(false); };
  useEffect(() => { setTemporary(false); }, [options.compact]);
  const toggle = () => {
    dismiss();
    setCollapsed(value => !value);
  };
  const choose = (name: string) => {
    setTips(false);
    options.changeTab(name);
    if (collapsed) setTemporary(true);
  };
  const latest = useRef({ options, choose, temporary, tips, toggle });
  latest.current = { options, choose, temporary, tips, toggle };

  useEffect(() => {
    if (options.file || options.disabled) dismiss();
  }, [options.file, options.disabled]);

  useEffect(() => {
    let altAlone = false;
    let rightAlt = false;
    const cleanup = () => { altAlone = false; rightAlt = false; dismiss(); };
    const outside = (e: Event) => {
      const target = e.target as Node;
      if (!nav.current?.contains(target) && !bar.current?.contains(target)) cleanup();
      else setTips(false);
    };
    const toggleTips = () => {
      const { options, tips } = latest.current;
      if (options.file || options.disabled || !nav.current) return;
      if (tips) { dismiss(); options.focusEditor(); return; }
      setTips(true);
      nav.current.querySelector<HTMLButtonElement>('button.selected-tab[data-ribbon-tab]')?.focus({ preventScroll: true });
    };
    const down = (e: KeyboardEvent) => {
      const { options, choose, temporary, tips, toggle } = latest.current;
      if (e.code === 'AltRight') rightAlt = true;
      if (e.key !== 'Alt' || rightAlt) altAlone = false;
      if (options.disabled || e.defaultPrevented || e.isComposing || e.keyCode === 229 ||
          document.querySelector('dialog[open]')) return;
      if (e.key === 'Escape' && !options.file &&
          (tips || temporary || nav.current?.contains(e.target as Node) || bar.current?.contains(e.target as Node))) {
        e.preventDefault();
        cleanup();
        options.focusEditor();
        return;
      }
      if (rightAlt || e.shiftKey || e.getModifierState('AltGraph')) return;
      if (e.key === 'F1' && (e.ctrlKey || (options.mac && e.metaKey)) && !e.altKey) {
        if (options.file) return;
        e.preventDefault();
        if (!e.repeat) toggle();
        return;
      }
      if (e.ctrlKey || e.metaKey) return;
      if (e.key === 'F10' && !e.altKey) {
        e.preventDefault();
        if (!e.repeat) toggleTips();
        return;
      }
      // Option combinations enter characters on macOS. Right Alt may be
      // Hangul/English or AltGr, so only the left Alt key can show KeyTips.
      if (!options.mac && e.code === 'AltLeft' && !e.repeat) { altAlone = true; return; }
      if ((options.mac || !e.altKey) && !tips) return;
      const key = e.code.startsWith('Key') ? e.code.slice(3) : e.key.toUpperCase();
      const tab = Object.keys(ribbonKeys).find(name => ribbonKeys[name] === key);
      if (!tab && key !== 'Q') {
        if (tips && !e.repeat) setTips(false);
        return;
      }
      e.preventDefault();
      if (e.repeat) return;
      setTips(false);
      if (key === 'Q') options.openSearch();
      else if (tab === '파일') options.openFile();
      else if (tab) {
        choose(tab);
        nav.current?.querySelector<HTMLButtonElement>('[data-ribbon-tab="' + tab + '"]')?.focus();
      }
    };
    const up = (e: KeyboardEvent) => {
      if (e.code === 'AltRight') rightAlt = false;
      if (e.code !== 'AltLeft' || !altAlone) return;
      altAlone = false;
      if (!e.isComposing && !document.querySelector('dialog[open]')) toggleTips();
    };
    window.addEventListener('keydown', down);
    window.addEventListener('keyup', up);
    window.addEventListener('blur', cleanup);
    document.addEventListener('pointerdown', outside, true);
    return () => {
      window.removeEventListener('keydown', down);
      window.removeEventListener('keyup', up);
      window.removeEventListener('blur', cleanup);
      document.removeEventListener('pointerdown', outside, true);
    };
  }, []);

  function tabKey(e: React.KeyboardEvent<HTMLButtonElement>) {
    if (e.ctrlKey || e.altKey || e.metaKey || e.nativeEvent.isComposing) return;
    const nodes = Array.from(nav.current?.querySelectorAll<HTMLButtonElement>('[data-ribbon-tab]') ?? []);
    const i = nodes.indexOf(e.currentTarget);
    if (i < 0) return;
    const next = e.key === 'ArrowRight' ? (i + 1) % nodes.length
      : e.key === 'ArrowLeft' ? (i + nodes.length - 1) % nodes.length
      : e.key === 'Home' ? 0 : e.key === 'End' ? nodes.length - 1 : -1;
    if (next >= 0) {
      e.preventDefault();
      nodes[next].focus();
      const name = nodes[next].dataset.ribbonTab;
      if (name && name !== '파일') choose(name);
    } else if (e.key === 'ArrowDown') {
      e.preventDefault();
      const name = e.currentTarget.dataset.ribbonTab;
      if (name === '파일') options.openFile();
      else if (name) {
        choose(name);
        requestAnimationFrame(() => bar.current?.querySelector<HTMLElement>(
          'button:not(:disabled),select:not(:disabled),input:not([hidden]):not(:disabled)',
        )?.focus());
      }
    }
  }
  return { nav, bar, tips, collapsed, temporary, visible: !collapsed || temporary, toggle, choose, tabKey, dismiss };
}
