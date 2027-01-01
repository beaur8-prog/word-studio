import { useState } from 'react';
import type { Editor } from '@tiptap/core';
import { TextSelection } from '@tiptap/pm/state';
import { changeRanges, resolveChanges, type ChangeRange } from './revisions';
import { changeDocumentMetadata, documentMetadata } from './document-history';
import './review-changes.css';

export function setTracking(editor: Editor, active: boolean) {
  const before = documentMetadata.getState(editor.state);
  if (!before || !editor.isEditable) return;
  changeDocumentMetadata(
    editor,
    before,
    { ...before, wordTrackRevisions: active ? true : undefined },
    editor.state.tr.setMeta('studioStructure', true),
  );
}

export function ReviewChanges({ editor, readOnly, close }: { editor: Editor; readOnly: boolean; close(): void }) {
  const [page, setPage] = useState(0);
  const [pending, refresh] = useState(() => changeRanges(editor.state.doc));
  const [result, say] = useState('');
  const pages = Math.max(1, Math.ceil(pending.length / 25));
  const current = Math.min(page, pages - 1);
  const decide = (accept: boolean, only?: ChangeRange) => {
    const n = resolveChanges(editor, accept, only);
    refresh(changeRanges(editor.state.doc));
    say(
      n
        ? n + '건을 ' + (accept ? '수락' : '거절') + '했습니다. 실행 취소로 되돌릴 수 있습니다.'
        : '문서가 바뀌어 목록을 갱신했습니다.',
    );
  };
  const locate = (r: ChangeRange) => {
    if (!changeRanges(editor.state.doc).some((x) => x.id === r.id && x.from === r.from && x.to === r.to)) {
      refresh(changeRanges(editor.state.doc));
      return;
    }
    editor.view.dispatch(
      editor.state.tr.setSelection(TextSelection.create(editor.state.doc, r.from, r.to)).scrollIntoView(),
    );
    close();
    requestAnimationFrame(() => {
      if (!editor.isDestroyed) editor.view.focus();
    });
  };
  return (
    <div className="review-changes">
      <p>검토할 변경 {pending.length}건 · 본문과 표 셀의 글자 및 문단 나눔 변경</p>
      <p>편집 및 인쇄에는 최종 본문이 표시됩니다. 검토 이력은 DOCX 또는 Word Studio 백업에 저장됩니다.</p>
      <div role="status">{result}</div>
      <div className="review-list">
        {pending.slice(25 * current, 25 * (current + 1)).map((r) => (
          <article key={r.id + '-' + r.from} data-change={r.kind}>
            <div className="review-details">
              <strong>{r.kind === 'insert' ? '삽입' : '삭제'}</strong>
              <span>{r.author || '작성자 정보 없음'}</span>
              {r.date && <time dateTime={r.date}>{new Date(r.date).toLocaleString('ko-KR')}</time>}
            </div>
            <p>{r.text}</p>
            <div className="review-actions">
              <button onClick={() => locate(r)}>위치로 이동</button>
              {!readOnly && (
                <>
                  <button onClick={() => decide(true, r)}>수락</button>
                  <button onClick={() => decide(false, r)}>거절</button>
                </>
              )}
            </div>
          </article>
        ))}
      </div>
      {pages > 1 && (
        <div className="review-actions">
          <button disabled={current === 0} onClick={() => setPage(current - 1)}>
            이전
          </button>
          <span>
            {current + 1} / {pages}
          </span>
          <button disabled={current + 1 >= pages} onClick={() => setPage(current + 1)}>
            다음
          </button>
        </div>
      )}
      <div className="dialog-actions">
        {!readOnly && !!pending.length && (
          <>
            <button onClick={() => decide(false)}>모두 거절</button>
            <button onClick={() => decide(true)}>모두 수락</button>
          </>
        )}
        <button className="primary" onClick={close}>
          닫기
        </button>
      </div>
    </div>
  );
}
