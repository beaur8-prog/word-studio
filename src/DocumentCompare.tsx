import { useEffect, useRef, useState } from 'react';
import type { StudioDocument } from './types';
import { compareParagraphs, inlineDifferences, snapshotParagraphs, type DiffRow } from './document-diff';
import { readLocalDocument } from './local-conversion';
import { formatDifferences } from './comparison-format';
import './document-compare.css';

const label = { insert: '추가', delete: '삭제', replace: '수정', format: '서식' };
const modes = ['all', 'replace', 'insert', 'delete', 'format'] as const;
function Difference({ row }: { row: DiffRow }) {
  const parts = inlineDifferences(row.before?.text || '', row.after?.text || '');
  const details = row.kind === 'format' ? formatDifferences(row.before!.format, row.after!.format) : [];
  return (
    <article data-diff={row.kind}>
      <strong>
        {label[row.kind]}
        {row.picturesChanged ? ' · 그림 변경' : ''}
      </strong>
      {[row.before, row.after].map((p, i) => (
        <div key={i} className="diff-side">
          {p && (
            <>
              <small>
                {i ? '비교' : '기준'} · {p.label}
              </small>
              <p>
                {parts[i].map(({ text, changed }, j) =>
                  !changed ? text : i ? <ins key={j}>{text}</ins> : <del key={j}>{text}</del>,
                )}
                {!p.text && <em>빈 문단</em>}
              </p>
              {!!details.length && (
                <dl>
                  {details.map(({ label, values }) => (
                    <div key={label}>
                      <dt>{label}</dt>
                      <dd>
                        {values[i] ?? <em>기본값</em>}
                        {values[i] === '' && <em>비어 있음</em>}
                      </dd>
                    </div>
                  ))}
                </dl>
              )}
            </>
          )}
        </div>
      ))}
    </article>
  );
}
export function DocumentCompare({ snapshot, close }: { snapshot: () => StudioDocument; close: () => void }) {
  const [source, setSource] = useState<File>(),
    [other, setOther] = useState<File>();
  const [format, setFormat] = useState(false);
  const [status, say] = useState(''),
    [error, fail] = useState(''),
    [warnings, warn] = useState<string[]>([]);
  const [rows, setRows] = useState<DiffRow[]>(),
    [page, go] = useState(0),
    [filter, choose] = useState<(typeof modes)[number]>('all');
  const controller = useRef<AbortController | null>(null);
  useEffect(
    () => () => {
      controller.current?.abort();
      controller.current = null;
    },
    [],
  );
  const reset = () => {
    setRows(undefined);
    fail('');
    warn([]);
    choose('all');
    go(0);
  };
  const run = async () => {
    if (!other || controller.current) return;
    reset();
    const job = (controller.current = new AbortController());
    const notes = new Set<string>();
    const read = async (file?: File) => {
      if (!file) return snapshotParagraphs(snapshot(), format);
      const result = await readLocalDocument(file, job.signal, ({ label }) => {
        if (!job.signal.aborted) say(file.name + ' · ' + label);
      });
      job.signal.throwIfAborted();
      for (const msg of result.warnings) notes.add(msg);
      return snapshotParagraphs(result.document, format);
    };
    try {
      say('기준 문서를 여는 중…');
      const before = await read(source);
      job.signal.throwIfAborted();
      say('비교 문서를 여는 중…');
      const after = await read(other);
      say('문단과 셀을 대조하는 중…');
      await new Promise<void>((resolve) => requestAnimationFrame(() => resolve()));
      job.signal.throwIfAborted();
      const result = compareParagraphs(before, after, format);
      setRows(result.changes);
      warn([...notes]);
    } catch (e) {
      if (!job.signal.aborted) fail(e instanceof Error ? e.message : '파일을 비교하지 못했습니다.');
    } finally {
      if (controller.current === job) {
        controller.current = null;
        say('');
      }
    }
  };
  const selected = filter === 'all' ? rows : rows?.filter((r) => r.kind === filter);
  const pages = Math.max(1, Math.ceil((selected?.length || 0) / 12));
  return (
    <div className="document-compare">
      <p>
        DOCX · HWPX · HWP의 최종 본문, 표 셀, 본문 그림과 각주·미주를 이 기기에서 비교합니다. 원본은 변경하지
        않습니다.
      </p>
      <div className="diff-inputs">
        {(['기준 문서', '비교 문서'] as const).map((text, i) => (
          <label key={text}>
            {text}
            <input
              type="file"
              accept=".docx,.hwpx,.hwp"
              disabled={!!status}
              aria-label={text}
              onChange={(e) => {
                reset();
                (i ? setOther : setSource)(e.target.files?.[0]);
              }}
            />
            {!i && !source && <small>선택하지 않으면 현재 편집본을 사용합니다.</small>}
          </label>
        ))}
      </div>
      {source && (
        <button
          type="button"
          disabled={!!status}
          onClick={(e) => {
            const field = e.currentTarget.parentElement!.querySelector<HTMLInputElement>('input[type=file]')!;
            field.value = '';
            setSource(undefined);
            reset();
          }}
        >
          현재 편집본을 기준으로
        </button>
      )}
      <label>
        <input
          type="checkbox"
          checked={format}
          disabled={!!status}
          onChange={(e) => {
            reset();
            setFormat(e.target.checked);
          }}
        />
        주요 서식과 쪽 설정도 비교
      </label>
      {error && <p role="alert">{error}</p>}
      {status && <p role="status">{status}</p>}
      {rows && (
        <>
          <strong role="status">
            {rows.length ? '차이 ' + rows.length + '건' : '비교 범위에서 차이가 없습니다.'}
          </strong>
          {rows.length > 0 && (
            <div className="diff-tabs">
              {modes
                .filter((k) => k !== 'format' || format)
                .map((k) => (
                  <button
                    key={k}
                    aria-pressed={filter === k}
                    onClick={() => {
                      choose(k);
                      go(0);
                    }}
                  >
                    {k === 'all' ? '전체 ' + rows.length : label[k] + ' ' + rows.filter((r) => r.kind === k).length}
                  </button>
                ))}
            </div>
          )}
          <div className="diff-list" key={filter + page}>
            {selected?.slice(page * 12, (page + 1) * 12).map((r, i) => (
              <Difference key={i} row={r} />
            ))}
          </div>
          {pages > 1 && (
            <div className="diff-tabs">
              <button disabled={!page} onClick={() => go(page - 1)}>
                이전
              </button>
              <span>
                {page + 1} / {pages}
              </span>
              <button disabled={page + 1 >= pages} onClick={() => go(page + 1)}>
                다음
              </button>
            </div>
          )}
          {!!warnings.length && (
            <details>
              <summary>가져오기 안내</summary>
              <ul>
                {warnings.map((w, i) => (
                  <li key={i}>{w}</li>
                ))}
              </ul>
            </details>
          )}
        </>
      )}
      <div className="dialog-actions">
        <button onClick={close}>닫기</button>
        {status ? (
          <button onClick={() => controller.current?.abort()}>비교 취소</button>
        ) : (
          <button className="primary" disabled={!other} onClick={run}>
            비교하기
          </button>
        )}
      </div>
    </div>
  );
}
