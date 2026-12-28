import { useEffect, useId, useLayoutEffect, useRef, useState } from 'react';
import { ArrowUpRight, Search, X } from 'lucide-react';
import type { LucideIcon } from 'lucide-react';
import { shortcutLabel } from './ribbon-navigation';

export interface StudioCommand {
  name: string;
  hint: string;
  icon?: LucideIcon;
  terms?: string;
  action: () => unknown;
}

const normalize = (value: string) => value.toLowerCase().replace(/\s+/g, '');

function rank(command: StudioCommand, query: string) {
  const name = normalize(command.name);
  if (name === query) return 0;
  if (name.startsWith(query)) return 1;
  if (name.includes(query)) return 2;
  return normalize(command.terms ?? '').includes(query) ? 3 : 4;
}

const suggestions = ['파일 열기', '저장', '찾기 및 바꾸기', '표 삽입', '그림 삽입', '줄 간격', '여백', '인쇄 미리보기'];

export function CommandSearch({ commands, dismiss, mac }: {
  commands: StudioCommand[]; dismiss: (restoreFocus: boolean) => void; mac: boolean;
}) {
  const [query, setQuery] = useState('');
  const [index, setIndex] = useState(0);
  const root = useRef<HTMLDivElement>(null);
  const listId = useId();
  const search = normalize(query);
  const results = search
    ? commands.filter(item => rank(item, search) < 4).sort((a, b) => rank(a, search) - rank(b, search))
    : suggestions.flatMap(name => commands.filter(command => command.name === name));
  const active = Math.min(index, results.length - 1);
  const current = active >= 0 ? listId + '-' + active : undefined;
  useLayoutEffect(() => {
    if (current) document.getElementById(current)?.scrollIntoView({ block: 'nearest' });
  }, [current, query]);
  useEffect(() => {
    const outside = (e: Event) => {
      if (!root.current?.contains(e.target as Node)) dismiss(false);
    };
    document.addEventListener('pointerdown', outside, true);
    document.addEventListener('focusin', outside);
    return () => {
      document.removeEventListener('pointerdown', outside, true);
      document.removeEventListener('focusin', outside);
    };
  }, [dismiss]);
  function run(item: StudioCommand) {
    dismiss(false);
    void item.action();
  }
  return <div ref={root} className="command-dialog" onKeyDown={e => {
    if (e.nativeEvent.isComposing || e.keyCode === 229 || e.ctrlKey || e.metaKey || e.altKey) return;
    if (e.key === 'Escape') {
      e.preventDefault(); e.stopPropagation(); dismiss(true);
    } else if (e.key === 'ArrowDown' || e.key === 'ArrowUp') {
      e.preventDefault();
      if (results.length) setIndex((active + (e.key === 'ArrowDown' ? 1 : -1) + results.length) % results.length);
    } else if (e.key === 'Enter' && e.target instanceof HTMLInputElement) {
      e.preventDefault();
      if (results[active]) run(results[active]);
    }
  }}>
    <div className="command-input">
      <Search size={17}/>
      <input autoFocus role="combobox" aria-expanded="true" aria-autocomplete="list"
        aria-controls={listId} aria-activedescendant={current}
        aria-label="명령 검색" placeholder="명령 검색…" autoComplete="off" value={query}
        onChange={e => { setQuery(e.target.value); setIndex(0); }}/>
      <button type="button" aria-label="명령 검색 닫기" title="닫기 (Esc)" onClick={() => dismiss(true)}>
        <X size={15}/>
      </button>
    </div>
    <div className="command-results">
      <div className="command-caption">{search ? '검색 결과' : '자주 쓰는 명령'}</div>
      <div role="listbox" id={listId} aria-label="명령 목록">
        {results.map((item, i) => {
          const Icon = item.icon ?? ArrowUpRight;
          return <button type="button" key={item.name} role="option" tabIndex={-1} id={listId + '-' + i}
            aria-selected={i === active} onMouseDown={e => e.preventDefault()} onClick={() => run(item)}>
            <Icon size={16}/><span>{item.name}</span>
            <kbd>{shortcutLabel(item.hint, mac)}</kbd>
          </button>;
        })}
      </div>
      {!results.length && <div role="status">일치하는 명령이 없습니다.</div>}
    </div>
  </div>;
}
