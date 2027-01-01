import { useEffect, useId, useLayoutEffect, useRef, useState } from 'react';
import type { ReactNode } from 'react';
import { Check, ChevronDown, Highlighter, RemoveFormatting, Type } from 'lucide-react';
import type { Editor } from '@tiptap/core';

// Menus are anchored to their buttons, outside the scrolling ribbon's clip.
// A pointer click leaves the document selection intact. Keyboard users can
// enter the choices with an arrow key and return to the trigger with Escape.
export function Dropdown({ label, icon, children, wide = false, compact, columns = 1, className = '', keepOpen = false }: {
  label: string; icon?: ReactNode; children: ReactNode; wide?: boolean;
  compact?: boolean; columns?: number; className?: string; keepOpen?: boolean;
}) {
  const [open, setOpen] = useState(false);
  const id = useId();
  const root = useRef<HTMLDivElement>(null);
  const trigger = useRef<HTMLButtonElement>(null);
  const panel = useRef<HTMLDivElement>(null);
  const entry = useRef<'first' | 'last' | null>(null);
  const choices = () => Array.from(panel.current?.querySelectorAll<HTMLButtonElement>('button:not(:disabled)') ?? []);
  const position = () => {
    const menu = panel.current, button = trigger.current;
    if (!menu || !button) return;
    const box = button.getBoundingClientRect();
    const viewport = window.visualViewport;
    const bottom = (viewport ? Math.min(innerHeight, viewport.offsetTop + viewport.height) : innerHeight) - 8;
    const bar = button.closest('.ribbon');
    // A short window or software keyboard can leave only the menu caption
    // below the trigger. Let the choices cover the ribbon, keeping tabs free.
    const preferred = box.bottom + 5;
    const top = bar ? Math.max(bar.getBoundingClientRect().top,
      Math.min(preferred, bottom - Math.min(144, menu.scrollHeight + 2))) : preferred;
    menu.style.maxHeight = Math.max(0, bottom - top) + 'px';
    menu.style.left = Math.max(8, Math.min(box.left, innerWidth - menu.offsetWidth - 8)) + 'px';
    menu.style.top = top + 'px';
  };
  // The quick toolbar can grow while its menu is still open.
  useLayoutEffect(() => { if (open) position(); });
  useLayoutEffect(() => {
    if (!open) return;
    const close = (e: Event) => {
      if (!root.current?.contains(e.target as Node)) setOpen(false);
    };
    const dismiss = (e: KeyboardEvent) => {
      if (e.isComposing || e.keyCode === 229) return;
      if (e.key === 'Escape') {
        e.preventDefault();
        e.stopPropagation();
        if (root.current?.contains(document.activeElement)) trigger.current?.focus();
        setOpen(false);
      } else if (e.ctrlKey || e.metaKey || e.altKey) setOpen(false);
    };
    if (entry.current) choices().at(entry.current === 'first' ? 0 : -1)?.focus();
    entry.current = null;
    window.addEventListener('resize', position);
    window.visualViewport?.addEventListener('resize', position);
    window.visualViewport?.addEventListener('scroll', position);
    document.addEventListener('scroll', position, true);
    document.addEventListener('keydown', dismiss, true);
    document.addEventListener('pointerdown', close);
    document.addEventListener('focusin', close);
    return () => {
      window.removeEventListener('resize', position);
      window.visualViewport?.removeEventListener('resize', position);
      window.visualViewport?.removeEventListener('scroll', position);
      document.removeEventListener('scroll', position, true);
      document.removeEventListener('keydown', dismiss, true);
      document.removeEventListener('pointerdown', close);
      document.removeEventListener('focusin', close);
    };
  }, [open]);
  return <div className={`dropdown ${wide ? 'wide' : ''} ${className}`} ref={root}>
    <button type="button" ref={trigger} title={label} aria-label={label}
      className={compact ? 'dropdown-button compact-drop' : icon ? 'tool dropdown-tool' : 'dropdown-button'}
      aria-controls={open ? id : undefined} aria-expanded={open}
      onMouseDown={e => e.preventDefault()}
      onClick={e => {
        if (!open && e.detail === 0) entry.current = 'first';
        setOpen(!open);
      }}
      onKeyDown={e => {
        if (e.key !== 'ArrowDown' && e.key !== 'ArrowUp') return;
        e.preventDefault();
        if (open) choices().at(e.key === 'ArrowDown' ? 0 : -1)?.focus();
        else { entry.current = e.key === 'ArrowDown' ? 'first' : 'last'; setOpen(true); }
      }}>
      {icon}<span className={compact ? 'ribbon-sr-only' : undefined}>{label}</span>
      <ChevronDown className="drop-indicator" size={12} />
    </button>
    {open && <div ref={panel} id={id} className="popover" role="group" aria-label={label}
      onKeyDown={e => {
        if (e.nativeEvent.isComposing || e.ctrlKey || e.metaKey || e.altKey) return;
        const buttons = choices(), current = buttons.indexOf(e.target as HTMLButtonElement);
        if (current < 0) return;
        const step: Record<string, number> = { ArrowDown: columns, ArrowUp: -columns, ArrowLeft: -1, ArrowRight: 1 };
        const next = e.key === 'Home' ? 0 : e.key === 'End' ? buttons.length - 1
          : e.key in step ? current + step[e.key] : null;
        if (next == null) return;
        e.preventDefault();
        e.stopPropagation();
        buttons[Math.max(0, Math.min(next, buttons.length - 1))].focus();
      }}
      onClick={e => {
        if (!keepOpen && (e.target as Element).closest('button')) {
          if (panel.current?.contains(document.activeElement)) trigger.current?.focus({ preventScroll: true });
          setOpen(false);
        }
      }}>
      {children}
    </div>}
  </div>;
}

export function MenuItem({ children, onClick }: { children: ReactNode; onClick: () => void }) {
  return <button type="button" className="menu-item" onMouseDown={e => e.preventDefault()} onClick={onClick}>
    {children}
  </button>;
}

const ink = [
  '#ffffff', '#000000', '#44546a', '#1f4e79', '#4472c4', '#ed7d31', '#a5a5a5', '#ffc000', '#5b9bd5', '#70ad47',
  '#f2f2f2', '#808080', '#d6dce4', '#bdd7ee', '#d9e2f3', '#fbe5d6', '#ededed', '#fff2cc', '#deebf7', '#e2f0d9',
  '#bfbfbf', '#404040', '#8497b0', '#2e75b6', '#2f5597', '#c65911', '#7b7b7b', '#bf9000', '#2e75b5', '#548235',
  '#c00000', '#ff0000', '#ff9900', '#ffff00', '#92d050', '#00b050', '#00b0f0', '#0070c0', '#002060', '#7030a0',
];
const markers = [
  '#ffff00', '#00ff00', '#00ffff', '#ff00ff', '#0000ff',
  '#ff0000', '#000080', '#008080', '#008000', '#800080',
  '#800000', '#808000', '#808080', '#c0c0c0', '#000000',
];

export function ColorTool({ editor, highlight = false, color, setColor }: {
  editor: Editor; highlight?: boolean; color: string; setColor: (value: string) => void;
}) {
  const name = highlight ? '텍스트 강조 색' : '글꼴 색';
  const Icon = highlight ? Highlighter : Type;
  const picker = useRef<HTMLInputElement>(null);
  const apply = (value: string) => {
    if (!editor.isEditable) return;
    setColor(value);
    const chain = editor.chain().focus();
    if (highlight) chain.setHighlight({ color: value }).run();
    else chain.setColor(value).run();
  };
  const clear = () => {
    if (!editor.isEditable) return;
    if (highlight) editor.chain().focus().unsetHighlight().run();
    else editor.chain().focus().unsetColor().run();
  };
  return <div className="ribbon-split">
    <button type="button" className="color-tool" title={name + ' 적용'} aria-label={name + ' 적용'}
      onMouseDown={e => e.preventDefault()} onClick={() => apply(color)}>
      <Icon/><i style={{ background: color }} />
    </button>
    <Dropdown compact label={name + ' 선택'} className="color-dropdown" columns={highlight ? 5 : 10}>
      <h4>{name}</h4>
      <div className="ribbon-swatches" style={{ gridTemplateColumns: `repeat(${highlight ? 5 : 10}, 1fr)` }}>
        {(highlight ? markers : ink).map(c =>
          <button key={c} type="button" title={c} aria-label={name + ' ' + c} aria-pressed={c === color}
            style={{ backgroundColor: c }} onMouseDown={e => e.preventDefault()} onClick={() => apply(c)}>
            {c === color && <Check size={15}/>}
          </button>)}
      </div>
      <MenuItem onClick={clear}><RemoveFormatting size={15}/>{highlight ? '색 없음' : '자동'}</MenuItem>
      <MenuItem onClick={() => picker.current?.click()}><span className="spectrum"/>{'다른 색…'}</MenuItem>
    </Dropdown>
    <input type="color" aria-label={name} ref={picker} hidden value={color} onChange={e => apply(e.target.value)}/>
  </div>;
}

const optionalTools = ['새 문서', '파일 열기', '인쇄 미리보기'] as const;
type QuickTool = typeof optionalTools[number];
const quickStorage = 'word-studio-quick-tools';
export function QuickTools({ tools }: { tools: Record<QuickTool, ReactNode> }) {
  const [enabled, setEnabled] = useState<QuickTool[]>(() => {
    try {
      const saved = JSON.parse(localStorage.getItem(quickStorage) || '[]');
      return optionalTools.filter(name => Array.isArray(saved) && saved.includes(name));
    } catch { return []; }
  });
  useEffect(() => {
    try { localStorage.setItem(quickStorage, JSON.stringify(enabled)); } catch { /* This window still works. */ }
  }, [enabled]);
  return <>
    {optionalTools.map(name => enabled.includes(name) && tools[name])}
    <Dropdown compact className="quick-customize" label="빠른 실행 도구 모음 사용자 지정" keepOpen>
      <h4>빠른 실행 도구 모음</h4>
      {optionalTools.map(name =>
        <button key={name} className="menu-item" type="button" aria-pressed={enabled.includes(name)}
          onClick={() => setEnabled(enabled.includes(name) ? enabled.filter(t => t !== name) : [...enabled, name])}>
          <Check size={15} style={{ visibility: enabled.includes(name) ? 'visible' : 'hidden' }}/>{name}
        </button>)}
    </Dropdown>
  </>;
}
