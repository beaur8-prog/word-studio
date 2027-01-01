import { useState } from 'react';
import type { Editor } from '@tiptap/core';
import type { Transaction } from '@tiptap/pm/state';
import { editSection, sectionAtCursor } from './section-edit';
import { pageMargins, paperDimensions, type PageSettings } from './types';
import './section-dialog.css';

export function SectionDialog({editor, page, apply, close}: {
  editor: Editor; page: PageSettings; apply(next: PageSettings, tr: Transaction): void; close(): void;
}) {
  const [current] = useState(() => sectionAtCursor(editor, page));
  const [draft, setDraft] = useState(current.page);
  const [split, setSplit] = useState(false);
  const [changeColumns, setChangeColumns] = useState(false);
  const [error, setError] = useState('');
  const set = (patch: Partial<PageSettings>) => setDraft(d => ({...d,...patch}));
  const count = draft.columns?.count ?? 1;
  const enable = (value: number) => {
    setChangeColumns(true);
    set({columns: value > 1 ? { count: value, space: draft.columns?.space ?? 32, balance:true } : undefined});
  };
  const text = (key: 'header'|'footer'|'evenHeader'|'evenFooter', label: string) =>
    <label>{label}<input value={draft[key] ?? ''} maxLength={1024}
      onChange={event => set({[key]:event.target.value, [key+'Html']:undefined})}/></label>;
  return <form className="section-setup" onSubmit={e => {
    e.preventDefault();
    try {
      const margins = pageMargins(draft);
      const available = (paperDimensions(draft)[0] - margins.left - margins.right) * 96 / 25.4;
      if (available <= (count - 1) * (draft.columns?.space ?? 0) + 12 * count)
        throw Error('현재 용지 폭에 맞게 단 수나 단 간격을 줄이세요.');
      const result = editSection(editor,page,draft,split,changeColumns);
      apply(result.page,result.tr);
    } catch (reason) { setError(reason instanceof Error ? reason.message : '구역을 적용하지 못했습니다.'); }
  }}>
    <label>적용 대상<select value={split?'new':'current'} onChange={event=>{
      const start = event.target.value === 'new'; setSplit(start);
      set({pageNumberStart:start?undefined:current.page.pageNumberStart});
    }}>
      <option value="current">현재 구역 ({current.index+1}/{current.length})</option>
      <option value="new">커서부터 새 구역 시작 (다음 쪽)</option>
    </select></label>
    <div className="section-pair">
      <label>구역 용지<select value={draft.size} onChange={e=>set({size:e.target.value as PageSettings['size'],docxPrintPaper:undefined})}>
        <option value="A4">A4</option><option value="Letter">Letter</option>
        {current.page.size==='Custom' && <option value="Custom">사용자 지정</option>}
      </select></label>
      <label>구역 방향<select value={draft.orientation} onChange={e=>set({orientation:e.target.value as PageSettings['orientation']})}>
        <option value="portrait">세로</option><option value="landscape">가로</option>
      </select></label>
      <label>단 수<select value={count} onChange={e=>enable(+e.target.value)}>{Array.from({length:12},(_,i)=>
        <option key={i} value={i+1}>{i+1}단</option>)}</select></label>
      <label>단 간격 (px)<input type="number" disabled={count===1} min={0} max={1000} value={draft.columns?.space ?? 0}
        onChange={e=>{setChangeColumns(true);set({columns:{count,space:+e.target.value,balance:true}});}}/></label>
      {text('header',draft.differentOddEven?'홀수 머리글':'구역 머리글')}
      {text('footer',draft.differentOddEven?'홀수 바닥글':'구역 바닥글')}
      {draft.differentOddEven && <>{text('evenHeader','짝수 머리글')}{text('evenFooter','짝수 바닥글')}</>}
    </div>
    <label className="section-check"><input type="checkbox" checked={!!draft.differentOddEven}
      onChange={e=>set({differentOddEven:e.target.checked})}/>홀수와 짝수 쪽 구분</label>
    <label className="section-check"><input type="checkbox" checked={draft.pageNumbers}
      onChange={e=>set({pageNumbers:e.target.checked,evenPageNumbers:e.target.checked})}/>구역 쪽 번호 표시</label>
    <label>쪽 번호 시작값<input type="number" min="0" max="65535" placeholder="앞 구역에서 이어서"
      value={draft.pageNumberStart ?? ''} onChange={e=>set({pageNumberStart:e.target.value===''?undefined:+e.target.value})}/></label>
    {error && <p role="alert">{error}</p>}
    <div className="dialog-actions"><button type="button" onClick={close}>취소</button><button className="primary" type="submit">적용</button></div>
  </form>;
}
