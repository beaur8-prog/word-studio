import { useEffect, useLayoutEffect, useRef, useState } from 'react';
import { FileDown, FolderOpen, X } from 'lucide-react';
import { batchFormat, prepareBatch, prepareHancom, saveConversion,
  type BatchTarget, type Conversion, type ConversionResult } from './local-conversion';
import type { HwpProgress } from './hwp/progress';
import type { StudioDocument } from './types';
import './conversion-dialog.css';

export function ConversionDialog({ mode, snapshot, close, saved }: {
  mode: Conversion;
  snapshot(): StudioDocument;
  close(): void;
  saved(message: string): void;
}) {
  const ref = useRef<HTMLDialogElement>(null);
  const [files, select] = useState<File[]>([]);
  const [target, setTarget] = useState<BatchTarget>('auto');
  const [progress, setProgress] = useState<HwpProgress>();
  const [result, setResult] = useState<ConversionResult>();
  const [error, setError] = useState('');
  const [part, choosePart] = useState(0);
  const [savedParts, recordSave] = useState<string[]>([]);
  const volumes = result?.volumes;
  const selected = volumes?.[part] ?? result?.file;
  const [writing, setWriting] = useState(false);
  const active = useRef<AbortController | null>(null);
  const batch = mode === 'batch';
  const count = files.filter(f => batchFormat(f.name, target)).length;

  function dismiss() {
    if (writing) return;
    active.current?.abort();
    close();
  }
  async function prepare() {
    if (active.current) return;
    const controller = new AbortController();
    active.current = controller;
    const { signal } = controller;
    const report = (value: HwpProgress) => { if (!signal.aborted) setProgress(value); };
    setError('');
    setResult(undefined);
    choosePart(0);
    recordSave([]);
    report({ label: '변환을 준비하는 중…' });
    try {
      const output = mode === 'batch' ? await prepareBatch(files, target, signal, report)
        : await prepareHancom(snapshot(), mode, signal, report);
      if (!signal.aborted) setResult(output);
    } catch (reason) {
      if (!signal.aborted) setError(reason instanceof Error ? reason.message : String(reason));
    } finally {
      if (active.current === controller) { active.current = null; setProgress(undefined); }
    }
  }
  useLayoutEffect(() => {
    const dialog = ref.current!;
    dialog.showModal();
    return () => {
      dialog.close();
      active.current?.abort();
      active.current = null;
    };
  }, []);
  useEffect(() => {
    if (batch) return;
    const start = setTimeout(() => void prepare(), 0);
    return () => clearTimeout(start);
  }, []);
  async function save() {
    if (!result || !selected || writing) return;
    setWriting(true);
    setError('');
    try {
      const status = await saveConversion({ ...result, file: selected });
      if (status === 'cancelled') return;
      if (volumes && volumes.length > 1) {
        const done = savedParts.slice();
        done[part] = status === 'completed' ? '저장됨' : '다운로드 요청됨';
        recordSave(done);
        const next = volumes.findIndex((_, index) => !done[index]);
        if (next >= 0) choosePart(next);
        return;
      }
      saved(status === 'completed' ? selected.name + ' 사본을 저장했습니다.' : '다운로드를 요청했습니다. 완료 여부를 확인하세요.');
      close();
    } catch (reason) {
      setError(reason instanceof Error ? reason.message : String(reason));
    } finally { setWriting(false); }
  }
  const heading = batch ? '폴더 일괄 변환' : mode.toUpperCase() + '로 내보내기';
  return <dialog className="conversion-dialog" ref={ref} aria-label={heading}
    onCancel={event => { event.preventDefault(); dismiss(); }}>
    <header><h2>{heading}</h2><button type="button" disabled={writing} aria-label="닫기" onClick={dismiss}><X size={19}/></button></header>
    <section>
      <p>이 기기에서만 처리합니다. 원본과 편집 중인 문서는 그대로 두고 별도 사본을 만듭니다.</p>
      {batch && !progress && !result && <>
        <label>변환 방향
          <select value={target} onChange={e => setTarget(e.target.value as BatchTarget)}>
            <option value="auto">자동 · HWP/HWPX → DOCX, DOCX → HWPX</option>
            <option value="docx">HWP/HWPX → DOCX</option>
            <option value="hwpx">DOCX → HWPX</option>
            <option value="hwp">DOCX → HWP</option>
          </select>
        </label>
        <div className="conversion-inputs">
          {['폴더 선택', '여러 파일 선택'].map((text, index) => <label key={text}>
            <FolderOpen size={17}/>{text}
            <input aria-label={text} type="file" multiple {...(index === 0 ? { webkitdirectory: '' } : { accept: '.hwp,.hwpx,.docx' })}
              onChange={e => {
                const chosen = Array.from(e.target.files || []).filter(f => /\.(hwpx?|docx)$/i.test(f.name));
                select(chosen);
                setError(chosen.length ? '' : 'HWP, HWPX 또는 DOCX 파일을 선택하세요.');
                e.target.value = '';
              }}/>
          </label>)}
        </div>
        <p role="status">문서 {files.length}개 중 {count}개 변환 예정</p>
        <p>하위 폴더 구조를 유지하고 같은 이름에는 번호를 붙입니다. ZIP에 변환한 파일과 쪽 수·오류를 기록한 conversion-report.json이 포함됩니다.</p>
      </>}
      {progress && <div role="status"><p>{progress.label}</p>
        <progress value={progress.total ? progress.completed : undefined} max={progress.total || 1}/>
        {progress.total ? <small>{progress.completed} / {progress.total} {progress.unit}</small> : null}
      </div>}
      {result && <>
        <strong>{result.summary}</strong>
        {volumes && volumes.length > 1 ? <>
          <p>큰 묶음은 문서 단위로 나누어 ZIP {volumes.length}개로 만들었습니다. 각 ZIP을 따로 저장하세요.</p>
          <label>저장할 ZIP
            <select value={part} disabled={writing} onChange={event => choosePart(Number(event.target.value))}>
              {volumes.map((file, index) => <option key={index} value={index}>{file.name}{savedParts[index] ? ' · ' + savedParts[index] : ''}</option>)}
            </select>
          </label>
          <p role="status">{volumes.length}개 중 {savedParts.filter(Boolean).length}개 저장 또는 다운로드 요청
            {savedParts.includes('다운로드 요청됨') && ' · 브라우저의 다운로드 완료 여부를 확인하세요.'}</p>
        </> : <p>{result.file.name}</p>}
        {result.warnings.length > 0 && <ul>{result.warnings.map((warning, i) => <li key={i}>{warning}</li>)}</ul>}
      </>}
      {error && <p role="alert">{error}</p>}
    </section>
    <footer>
      <button onClick={dismiss} disabled={writing}>{progress ? '변환 중단' : savedParts.some(Boolean) ? '닫기' : '취소'}</button>
      {batch && result && <button disabled={writing} onClick={() => { setResult(undefined); setError(''); }}>다시 선택</button>}
      {batch && !progress && !result && <button className="primary" disabled={!count} onClick={() => void prepare()}>변환 시작</button>}
      {result && <button className="primary" disabled={writing} onClick={() => void save()}>
        <FileDown size={17}/>{writing ? '저장 중…' : result.extension.toUpperCase() + ' 파일 저장'}</button>}
    </footer>
  </dialog>;
}
