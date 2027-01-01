import { useState } from 'react';
import type { Editor } from '@tiptap/core';
import { addContents, insertCaption, insertNote, insertReference, referenceCatalog, refreshFields } from './reference-fields';
import type { PageSettings } from './types';
import './section-dialog.css';

const operations = { toc:'자동 목차', caption:'캡션', reference:'상호 참조', footnote:'각주', endnote:'미주', update:'목차와 참조 갱신' };

export function ReferencesDialog({editor,page,close,notify}:{
  editor:Editor;page:PageSettings;close():void;notify(message:string):void;
}) {
  const [catalog]=useState(()=>referenceCatalog(editor.state.doc));
  const headings=catalog.filter(t=>t.kind==='heading');
  const [action,setAction]=useState<keyof typeof operations>('toc');
  const [target,setTarget]=useState(0);
  const [depth,setDepth]=useState(3);
  const [pageOnly,setPageOnly]=useState(false);
  const [label,setLabel]=useState('그림');
  const [caption,setCaption]=useState('');
  const [note,setNote]=useState('');
  const [error,setError]=useState('');
  return <form className="section-setup reference-setup" onSubmit={event=>{
    event.preventDefault();
    try {
      if(!editor.isEditable)throw Error('편집 모드에서 참조를 추가하세요.');
      if(action==='toc')addContents(editor,page,depth);
      else if(action==='caption')insertCaption(editor,label,caption);
      else if(action==='reference')insertReference(editor,catalog[target],pageOnly);
      else if(action==='update')refreshFields(editor,page);
      else insertNote(editor,action,note);
      close();editor.commands.focus();
      if(action==='update')notify('목차와 참조를 갱신했습니다.');
    } catch(e) {setError(e instanceof Error?e.message:'참조를 추가할 수 없습니다.');}
  }}>
    <label>작업<select value={action} onChange={e=>{setAction(e.target.value as keyof typeof operations);setError('');}}>
      {Object.entries(operations).map(([key,value])=><option key={key} value={key}>{value}</option>)}
    </select></label>
    {action==='toc' && <>
      <label>표시할 제목<select value={depth} onChange={e=>setDepth(+e.target.value)}>
        {[1,2,3,4,5,6,7,8,9].map(n=><option key={n} value={n}>{n===1?'제목 1':'제목 1 ~ '+n}</option>)}
      </select></label>
      <p>{headings.some(i=>i.level<=depth)?'현재 문단 앞에 제목 '+headings.filter(i=>i.level<=depth).length+'개와 쪽 번호를 넣습니다.':'홈 탭에서 문단에 제목 스타일을 먼저 적용하세요.'}</p>
    </>}
    {action==='caption' && <>
      <label>종류<select value={label} onChange={e=>setLabel(e.target.value)}>{['그림','표','수식'].map(t=><option key={t}>{t}</option>)}</select></label>
      <label>설명<input value={caption} maxLength={1500} onChange={e=>setCaption(e.target.value)} placeholder="번호는 자동으로 매깁니다"/></label>
    </>}
    {action==='reference' && (catalog.length ? <>
      <label>참조 대상<select value={target} onChange={e=>setTarget(+e.target.value)}>
        {catalog.map((item,i)=><option key={i} value={i}>{item.kind==='heading'?'제목':item.kind==='caption'?'캡션':'책갈피'} · {item.label.slice(0,100)}</option>)}
      </select></label>
      <label>표시할 내용<select value={pageOnly?'page':'text'} onChange={e=>setPageOnly(e.target.value==='page')}>
        <option value="text">대상 문구 또는 캡션 번호</option><option value="page">쪽 번호</option>
      </select></label>
    </>:<p>제목이나 캡션, 책갈피를 먼저 추가하세요.</p>)}
    {(action==='footnote'||action==='endnote') && <label>{operations[action]} 내용<textarea rows={4} required value={note} maxLength={8000} onChange={e=>setNote(e.target.value)}/></label>}
    {action==='update' && <p>문서의 제목과 캡션에 따라 목차·번호·상호 참조를 갱신합니다. 편집 중 F9를 눌러도 됩니다.</p>}
    {error && <p role="alert">{error}</p>}
    <div className="dialog-actions"><button type="button" onClick={close}>취소</button>
      <button className="primary" type="submit" disabled={action==='reference'&&!catalog.length || action==='toc'&&!headings.some(i=>i.level<=depth)}>{action==='update'?'갱신':'삽입'}</button>
    </div>
  </form>;
}
