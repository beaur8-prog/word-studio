import { useEffect, useId, useRef, useState } from 'react';
import type { Editor } from '@tiptap/core';
import type { PageSettings } from './types';
import { auditDocumentFonts, availableReplacement, recommendedFont, replaceDocumentFonts, replacementChoices, type FontAudit } from './document-fonts';
import { documentMetadata, changeDocumentMetadata } from './document-history';
import './document-fonts.css';

export function useDocumentFonts(editor: Editor | null, page: PageSettings, identity: unknown, open: boolean) {
  const [report, setReport] = useState<FontAudit>();
  const [scan, request] = useState(0);
  const [error, fail] = useState(false);
  const previous = useRef(identity);
  useEffect(() => {
    if (!editor) return;
    if (previous.current !== identity) { previous.current = identity; setReport(undefined); }
    const controller = new AbortController();
    let timer: ReturnType<typeof setTimeout>;
    const refresh = () => {
      clearTimeout(timer);
      timer = setTimeout(async () => {
        if (editor.isDestroyed || controller.signal.aborted) return;
        try {
          const start = editor.state.doc;
          const result = await auditDocumentFonts(start, documentMetadata.getState(editor.state)?.page ?? page, controller.signal);
          if (!controller.signal.aborted && !editor.isDestroyed && editor.state.doc === start) {
            setReport(result); fail(false);
          }
        } catch { if (!controller.signal.aborted) fail(true); }
      }, open ? 0 : 430);
    };
    refresh();
    editor.on('update',refresh);
    return () => {controller.abort(); clearTimeout(timer); editor.off('update',refresh);};
  }, [editor,identity,open,page,scan]);
  return {report, error, refresh:() => request(i=>i+1)};
}

export function FontNotice({report, open}: {report?: FontAudit; open:()=>void}) {
  if (!report?.missing.length) return null;
  const list = report.missing.map(f=>f.name);
  return <button type="button" className="font-notice" title={list.join(', ')}
    aria-label={'누락 글꼴 ' + list.length + '개 보기'} onClick={open}>
    <span role="status">누락 글꼴 {list.length}개 · {list.slice(0,3).join(', ')}{list.length>3?' 외':''}</span>
  </button>;
}

export function FontPanel({editor, page, audit, readOnly, close, notify}: {
  editor: Editor; page: PageSettings; audit:ReturnType<typeof useDocumentFonts>; readOnly:boolean;
  close():void; notify(text:string):void;
}) {
  const [bulk, setBulk] = useState('Noto Sans KR');
  const [chosen, setChosen] = useState(new Map<string,string>());
  const [fit,setFit] = useState({measure:true, width:0, leading:0});
  const [error, setError] = useState(''), [busy,setBusy]=useState(false);
  const alive = useRef(true);
  useEffect(()=>{alive.current=true; return ()=>{alive.current=false;};},[]);
  const options = useId();
  const report = audit.report;
  if (audit.error) return <p role="alert">기기의 글꼴을 확인하지 못했습니다. 문서의 원래 글꼴은 그대로입니다.</p>;
  if (!report) return <p role="status">문서에 쓰인 글꼴을 확인하는 중…</p>;
  const missing = report.missing;
  const value = (key:string, name:string) => chosen.get(key) ?? recommendedFont(name);
  const apply = async () => {
    const start = editor.state;
    setBusy(true); setError('');
    try {
      const pairs = new Map<string,string>();
      for (const {key,name} of missing) {
        const target = value(key,name).trim();
        if (target) pairs.set(name,target);
      }
      if (!pairs.size) throw Error('치환할 글꼴을 선택하세요.');
      for (const target of new Set(pairs.values())) {
        if (!await availableReplacement(target)) throw Error(target + ' 글꼴을 이 기기에서 사용할 수 없습니다.');
        await document.fonts.load('16px ' + JSON.stringify(target),'한글 Aa');
      }
      if (!alive.current || editor.isDestroyed) return;
      if (start.doc !== editor.state.doc || !editor.isEditable || readOnly) throw Error('문서 상태가 바뀌었습니다. 다시 확인하세요.');
      const before = documentMetadata.getState(editor.state) ?? {page,comments:[]};
      const result = replaceDocumentFonts(editor, before.page, pairs, fit);
      if (!result.tr.docChanged && result.page === before.page) throw Error('바꿀 글꼴이 없습니다. 원본과 다른 글꼴을 선택하세요.');
      changeDocumentMetadata(editor, before, {...before,page:result.page},result.tr);
      audit.refresh(); close();
      notify('글꼴 치환 완료 · 글자 폭 보정 ' + result.widths + '곳 · 줄 간격 보정 ' + result.lines + '문단');
    } catch (e) { if (alive.current) setError(e instanceof Error ? e.message : '글꼴을 바꾸지 못했습니다.'); }
    finally { if (alive.current) setBusy(false); }
  };
  return <div className="font-panel">
    <p>사용 글꼴 {report.total}개 중 이 기기에서 원본을 찾지 못한 글꼴이 {missing.length}개입니다.
      {report.limited && ' 처음 256개까지 확인했습니다.'}</p>
    {!!missing.length && <>
      <p>빈칸으로 두면 기존 이름을 유지합니다. 내장 호환 글꼴은 설치 없이 표시됩니다.</p>
      <datalist id={options}>{replacementChoices.map(f=><option key={f} value={f}/>)}</datalist>
      <fieldset disabled={readOnly || busy}>
        <div className="font-bulk"><input aria-label="공통 대체 글꼴" list={options} value={bulk} onChange={e=>setBulk(e.target.value)}/>
          <button type="button" onClick={()=>setChosen(new Map(missing.map(f=>[f.key,bulk])))}>모두 지정</button>
          <button type="button" onClick={()=>setChosen(new Map())}>추천 복원</button></div>
        <div className="font-list">{missing.map(({key,name,compatible})=>
          <label key={key}><span>{name}{compatible && <small>내장 호환 글꼴 사용</small>}</span>
            <input aria-label={name+' 대체 글꼴'} list={options} value={value(key,name)} placeholder="변경 안 함"
              onChange={e=>setChosen(new Map(chosen).set(key,e.target.value))}/></label>)}</div>
        <label><input type="checkbox" checked={fit.measure} onChange={e=>setFit({...fit,measure:e.target.checked})}/>현재 표시 폭과 자동 줄 간격에 맞춰 보정</label>
        <details><summary>미세 조정</summary>
          <div className="font-fine">{(['width','leading'] as const).map(k=><label key={k}>{k==='width'?'글자 폭':'줄 간격'} (%)
            <input type="number" min="-10" max="10" step="0.5" value={fit[k]} onChange={e=>setFit({...fit,[k]:Math.max(-10,Math.min(10,Number(e.target.value)))})}/></label>)}</div>
          <p>본문과 표의 자간은 글자 크기의 ±12% 안에서 보정합니다. 원본에서 측정한 한글 줄 높이와 장평은 우선 유지합니다.</p>
        </details>
      </fieldset>
    </>}
    {error && <p role="alert">{error}</p>}
    <div className="dialog-actions">
      <button type="button" onClick={close}>닫기</button>
      {!!missing.length && !readOnly && <button type="button" className="primary" onClick={apply} disabled={busy}>{busy?'글꼴 확인 중…':'일괄 치환'}</button>}
    </div>
  </div>;
}
